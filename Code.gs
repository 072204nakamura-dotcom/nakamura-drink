/**
 * ドリンク台帳（洋食だいにんぐなかむら）— Google Apps Script
 *
 * はじめにやること（くわしくは「設定手順.md」）
 *  1) 関数「setup」を1回実行して、許可する
 *     （シート「商品」ができて、今あるワイン・ドリンク87品が入る。写真のフォルダもできる）
 *  2) アプリの「設定」で合言葉を決め、Gemini の APIキーを貼る
 *
 * 合言葉と APIキーは、このコードには書かずに「スクリプト プロパティ」に保存します。
 *   ADMIN_PASS      … 店側の画面に入る合言葉
 *   GEMINI_API_KEY  … 写真を読み取る AI（Google Gemini）の鍵
 *   GEMINI_MODEL    … 使う AI の型番（空なら gemini-2.5-flash）
 *
 * 読み書きは GET、写真だけ POST で受ける。POST の返事はブラウザに届かないので、
 * 読み取り結果は10分だけ取っておき、アプリが GET で取りに来る。
 */

const SPREADSHEET_ID = '1mXQsgrgtk2wddrvTetZK70BAe0Ni2l2ZGjTx28aQGSc';
const TZ = 'Asia/Tokyo';
const SHEET = '商品';
const HEAD = ['ID', '種別', '色', '商品名', '年', '産地', '説明', 'バッジ', '仕入税抜',
  '50ml', '100ml', 'ボトル', '単品価格', 'グラス販売', 'ボトル販売', '状態', '写真', '並び順', '更新日時'];
const STATES = ['販売中', '品切れ', '終売'];
const KINDS = ['ワイン', 'スパークリング', 'ビール', '日本酒', '焼酎', 'カクテル',
  'ノンアルコール', 'ソフトドリンク', '珈琲・お茶', 'その他'];

/* ---------- 共通の道具 ---------- */
function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function sheet_() { return ss_().getSheetByName(SHEET); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, v); }
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
// 秒まで持つ（ほかの人の変更との食い違いを見分けるため）
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }
// 先頭の = + - @ を外す（シートで式として動かないように）
function clean_(s, max) {
  return String(s === null || s === undefined ? '' : s).trim().replace(/^[=+\-@]+/, '').slice(0, max || 100);
}
// 数字だけ残す（「¥1,200」→「1200」）。数字が無ければ空
function num_(v) {
  const s = String(v === null || v === undefined ? '' : v).replace(/[^\d]/g, '');
  return s ? String(parseInt(s, 10)) : '';
}
function rows_() {
  const v = sheet_().getDataRange().getValues();
  const head = v.shift() || [];
  return v.map(function (r, i) {
    const o = { _row: i + 2 };
    head.forEach(function (h, j) { o[h] = r[j] === null || r[j] === undefined ? '' : String(r[j]); });
    return o;
  }).filter(function (o) { return o.ID; });
}
// 1行を文字のまま書く（年や価格が勝手に数値・日付に変わらないように）
function writeRow_(row, values) {
  sheet_().getRange(row, 1, 1, values.length).setNumberFormat('@').setValues([values]);
}

/* ---------- 最初に1回実行（もう一度実行しても、入っているデータはそのまま） ---------- */
function setup() {
  const ss = ss_();
  if (ss.getSpreadsheetTimeZone() !== TZ) ss.setSpreadsheetTimeZone(TZ);
  let sh = ss.getSheetByName(SHEET);
  if (!sh) sh = ss.insertSheet(SHEET);
  sh.getRange('A:Z').setNumberFormat('@');
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  sh.setFrozenRows(1);

  // 何も入っていなければ、今あるメニューの87品を入れる
  if (sh.getLastRow() < 2) {
    const t = now_();
    const vals = SEED.map(function (it) {
      return HEAD.map(function (h) { return h === '更新日時' ? t : String(it[h] === undefined ? '' : it[h]); });
    });
    sh.getRange(2, 1, vals.length, HEAD.length).setNumberFormat('@').setValues(vals);
  }
  // 最初からある空のシートは片づける
  const first = ss.getSheetByName('シート1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);

  photoFolder_();
  Logger.log('準備できました。商品 ' + rows_().length + ' 品。写真の保存先：' + photoFolder_().getUrl());
}

/* ---------- 入口 ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'list') return out_(publicList_());
    if (p.action === 'admin') return out_(admin_(p.data ? JSON.parse(p.data) : {}));
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

// 写真はURLに入らない大きさなので POST で受ける
function doPost(e) {
  let d = {};
  let res;
  try {
    d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!authOk_(d.pass)) {
      res = authErr_();
    } else if (d.op === 'ocr') {
      res = ocr_(d);
    } else {
      res = { ok: false, error: 'unknown op' };
    }
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  // no-cors で送られるので返事はブラウザに届かない。結果は ocrResult で読めるよう10分だけ残す
  const job = clean_(d.job, 40);
  if (job) CacheService.getScriptCache().put('ocr_' + job, JSON.stringify(res), 600);
  return out_(res);
}

// 合言葉の確認。15分のうちに10回まちがえたら、しばらく受け付けない（当てずっぽうで入られないように）
function authOk_(pass) {
  const p = prop_('ADMIN_PASS');
  if (!p) return false;
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('auth_fail') || 0);
  if (fails >= 10) return false;
  if (String(pass || '') === p) return true;
  cache.put('auth_fail', String(fails + 1), 900);
  return false;
}
function authErr_() {
  const locked = Number(CacheService.getScriptCache().get('auth_fail') || 0) >= 10;
  return { ok: false, code: 'auth', error: locked ? '何度もまちがえたので、15分ほど待ってからもう一度入れてください' : '合言葉が違います' };
}

/* ---------- お客様・閲覧用（仕入値は出さない） ---------- */
function toItem_(r, withCost) {
  const o = {};
  HEAD.forEach(function (h) { if (h !== '仕入税抜' || withCost) o[h] = r[h]; });
  return o;
}

function publicList_() {
  const items = rows_()
    .filter(function (r) { return r['状態'] !== '終売'; })
    .map(function (r) { return toItem_(r, false); });
  return { ok: true, items: items, at: now_() };
}

/* ---------- 店側（合言葉が要る） ---------- */
function admin_(d) {
  // 合言葉がまだ無いときだけ、最初の1回は合言葉を決められる
  if (d.op === 'status') {
    return { ok: true, hasPass: !!prop_('ADMIN_PASS'), hasKey: !!prop_('GEMINI_API_KEY') };
  }
  if (d.op === 'firstPass') {
    if (prop_('ADMIN_PASS')) return { ok: false, error: '合言葉はもう決まっています' };
    const np = clean_(d.newPass, 20);
    if (!/^[0-9A-Za-z]{4,20}$/.test(np)) return { ok: false, error: '合言葉は英数字4〜20文字にしてください' };
    setProp_('ADMIN_PASS', np);
    return { ok: true };
  }

  if (!authOk_(d.pass)) return authErr_();

  if (d.op === 'check') return { ok: true, hasKey: !!prop_('GEMINI_API_KEY') };

  if (d.op === 'list') {
    return { ok: true, items: rows_().map(function (r) { return toItem_(r, true); }), at: now_() };
  }

  if (d.op === 'state') {
    if (STATES.indexOf(d.state) < 0) return { ok: false, error: '状態が正しくありません' };
    return withLock_(function () {
      const r = find_(d.id);
      if (!r) return { ok: false, error: '見つかりません' };
      const sh = sheet_();
      const at = now_();
      sh.getRange(r._row, HEAD.indexOf('状態') + 1).setNumberFormat('@').setValue(d.state);
      sh.getRange(r._row, HEAD.indexOf('更新日時') + 1).setNumberFormat('@').setValue(at);
      return { ok: true, id: r.ID, state: d.state, at: at };
    });
  }

  if (d.op === 'save') return withLock_(function () { return save_(d.item || {}); });

  if (d.op === 'order') {
    const ids = (d.ids || []).map(String);
    return withLock_(function () {
      const sh = sheet_();
      const col = HEAD.indexOf('並び順') + 1;
      rows_().forEach(function (r) {
        const i = ids.indexOf(r.ID);
        if (i >= 0) sh.getRange(r._row, col).setNumberFormat('@').setValue(String(i + 1));
      });
      return { ok: true };
    });
  }

  if (d.op === 'ocrResult') {
    const v = CacheService.getScriptCache().get('ocr_' + clean_(d.job, 40));
    return v ? { ok: true, done: true, result: JSON.parse(v) } : { ok: true, done: false };
  }

  if (d.op === 'setKey') return setKey_(d.key);

  if (d.op === 'changePass') {
    const np = clean_(d.newPass, 20);
    if (!/^[0-9A-Za-z]{4,20}$/.test(np)) return { ok: false, error: '合言葉は英数字4〜20文字にしてください' };
    setProp_('ADMIN_PASS', np);
    return { ok: true };
  }

  return { ok: false, error: 'unknown op' };
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const res = fn();
    SpreadsheetApp.flush();
    return res;
  } finally {
    lock.releaseLock();
  }
}

function find_(id) {
  return rows_().filter(function (r) { return r.ID === String(id); })[0];
}

// 追加または上書き。IDが無ければ新しく番号をつける
function save_(it) {
  const name = clean_(it['商品名'], 60);
  if (!name) return { ok: false, error: '商品名を入れてください' };
  const kind = KINDS.indexOf(it['種別']) >= 0 ? it['種別'] : 'その他';
  const all = rows_();
  let r = it.ID ? all.filter(function (x) { return x.ID === String(it.ID); })[0] : null;
  if (it.ID && !r) return { ok: false, error: '見つかりません（' + it.ID + '）' };
  // 画面を開いたあとに、ほかの人が同じ商品を直していたら上書きしない
  if (r && it['更新日時'] && r['更新日時'] && String(it['更新日時']) !== r['更新日時']) {
    return {
      ok: false, code: 'conflict', item: toItem_(r, true),
      error: 'ほかの人が先にこの商品を直していました（' + r['更新日時'] + '）。最新の内容に入れ替えたので、もう一度直してください'
    };
  }

  let id = r ? r.ID : '';
  if (!id) {
    const pre = kind === 'ワイン' ? 'W' : 'D';
    const max = all.reduce(function (m, x) {
      return x.ID.charAt(0) === pre ? Math.max(m, parseInt(x.ID.slice(1), 10) || 0) : m;
    }, 0);
    id = pre + ('00' + (max + 1)).slice(-3);
  }
  const order = r ? r['並び順'] : String(all.reduce(function (m, x) {
    return Math.max(m, parseInt(x['並び順'], 10) || 0);
  }, 0) + 1);

  const v = {
    'ID': id,
    '種別': kind,
    '色': ['白', 'ロゼ', '赤', '泡', ''].indexOf(it['色']) >= 0 ? it['色'] : '',
    '商品名': name,
    '年': clean_(it['年'], 10),
    '産地': clean_(it['産地'], 60),
    '説明': clean_(it['説明'], 300),
    'バッジ': clean_(it['バッジ'], 20),
    '仕入税抜': num_(it['仕入税抜']),
    '50ml': num_(it['50ml']),
    '100ml': num_(it['100ml']),
    'ボトル': num_(it['ボトル']),
    '単品価格': clean_(it['単品価格'], 20),
    'グラス販売': it['グラス販売'] ? '○' : '',
    'ボトル販売': it['ボトル販売'] ? '○' : '',
    '状態': STATES.indexOf(it['状態']) >= 0 ? it['状態'] : '販売中',
    '写真': clean_(it['写真'], 80),
    '並び順': order,
    '更新日時': now_()
  };
  const values = HEAD.map(function (h) { return v[h]; });
  if (r) {
    writeRow_(r._row, values);
  } else {
    writeRow_(sheet_().getLastRow() + 1, values);
  }
  return { ok: true, id: id, item: v };
}

/* ---------- AIの鍵の登録 ---------- */
// 鍵の「形」は Google が変えることがあるので、形では判断しない。
// 実際に Gemini に1回たずねて、使えた鍵だけを保存する。
function setKey_(raw) {
  // 前後や途中の空白・改行・見えない文字は取り除く
  const k = String(raw || '').replace(/[\s​-‍﻿　]/g, '');
  if (!k) return { ok: false, error: '何も貼り付けられていません。もう一度コピーしてから貼り付けてください' };
  if (/[^\x21-\x7E]/.test(k)) {
    return { ok: false, error: '貼り付けたものに日本語などが混ざっています。鍵ではない文字がコピーされたようです。AI Studio の鍵の行のコピーボタンを押し直してください' };
  }
  if (k.length < 20) {
    return { ok: false, error: '貼り付けたものが短すぎます（' + k.length + '文字）。鍵の一部しかコピーされていないようです' };
  }
  if (k.length > 300) return { ok: false, error: '貼り付けたものが長すぎます（' + k.length + '文字）。鍵だけをコピーしてください' };

  const model = prop_('GEMINI_MODEL') || 'gemini-2.5-flash';
  let code = 0;
  let body = '';
  try {
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model, {
      method: 'get',
      headers: { 'x-goog-api-key': k },
      muteHttpExceptions: true
    });
    code = r.getResponseCode();
    body = r.getContentText().slice(0, 500);
  } catch (err) {
    return { ok: false, error: 'Google に確かめに行けませんでした。少し待ってからもう一度押してください' };
  }

  if (code === 200 || code === 429) {
    setProp_('GEMINI_API_KEY', k);
    return { ok: true };
  }
  if (code === 404) {
    // 鍵は通ったが型番が古い。鍵は保存して、型番のことを伝える
    setProp_('GEMINI_API_KEY', k);
    return { ok: true, warn: 'AIの型番（' + model + '）が見つかりませんでした。写真の読み取りで失敗したらクロちゃんに伝えてください' };
  }
  if (code === 400 && /API_KEY_INVALID|API key not valid/i.test(body)) {
    return { ok: false, error: 'Google がこの鍵を受け付けませんでした。コピーし直すか、AI Studio で新しい鍵を作ってください' };
  }
  if (code === 403) {
    return { ok: false, error: 'この鍵では Gemini が使えない設定になっています（403）。AI Studio で「API キーを作成」から新しい鍵を作ってください' };
  }
  return { ok: false, error: '鍵を確かめられませんでした（' + code + '）。クロちゃんに伝えてください' };
}

/* ---------- 写真を読み取る（Google Gemini） ---------- */
const OCR_PROMPT = [
  'この画像は、ワインのラベル写真、または酒類・飲料の納品書／見積書／請求書です。',
  '写っている商品をすべて、次の形のJSON配列だけで返してください。説明文は要りません。',
  '[{"商品名":"日本語のカタカナ表記。ラベルに日本語が無ければ、原語の読みをカタカナで",',
  '  "原語名":"ラベルや書類に書かれた原語の表記",',
  '  "種別":"ワイン|スパークリング|ビール|日本酒|焼酎|ノンアルコール|ソフトドリンク|その他",',
  '  "色":"白|ロゼ|赤|泡|（ワイン以外は空）",',
  '  "年":"ヴィンテージ4桁。無ければ空",',
  '  "産地":"国・地域（例：フランス・ボルドー）",',
  '  "品種":"ぶどう品種。分からなければ空",',
  '  "容量ml":"数字のみ",',
  '  "数量":"数字のみ",',
  '  "単価税抜":"1本あたりの税抜単価。数字のみ",',
  '  "単価税込":"1本あたりの税込単価。数字のみ"}]',
  '決まり：',
  '・読み取れない項目は空文字 "" にする。推測で値を作らない。',
  '・書類に合計金額しか無いときは、単価は空にする。',
  '・送料・値引き・消費税の行は商品に含めない。',
  '・ラベル写真で1本だけなら、配列の要素は1つ。'
].join('\n');

function ocr_(d) {
  const key = prop_('GEMINI_API_KEY');
  if (!key) return { ok: false, error: 'AIのAPIキーが未設定です。アプリの「設定」で登録してください' };
  const m = String(d.photo || '').match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+\/=]+)$/);
  if (!m) return { ok: false, error: '写真の形式が違います' };
  if (m[2].length > 8000000) return { ok: false, error: '写真が大きすぎます' };

  const photoId = savePhoto_(m[1], m[2], clean_(d.job, 40));
  const model = prop_('GEMINI_MODEL') || 'gemini-2.5-flash';
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post',
    contentType: 'application/json',
    headers: { 'x-goog-api-key': key },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: OCR_PROMPT }, { inline_data: { mime_type: m[1], data: m[2] } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0.1 }
    })
  });
  const code = r.getResponseCode();
  if (code !== 200) {
    let msg = 'AIの読み取りに失敗しました（' + code + '）';
    if (code === 400 || code === 403) msg += '。APIキーを確認してください';
    if (code === 404) msg += '。AIの型番（GEMINI_MODEL）が古い可能性があります';
    if (code === 429) msg += '。今日の無料の回数を使い切ったかもしれません。時間をおいてください';
    return { ok: false, error: msg, photo: photoId };
  }
  let list = [];
  try {
    const body = JSON.parse(r.getContentText());
    const text = body.candidates[0].content.parts.map(function (p) { return p.text || ''; }).join('');
    const parsed = JSON.parse(text.replace(/^```json\s*|\s*```$/g, ''));
    list = Array.isArray(parsed) ? parsed : [parsed];
  } catch (err) {
    return { ok: false, error: '読み取った内容を整理できませんでした。写真を撮り直してください', photo: photoId };
  }
  // 返ってきた文字をきれいにしてから渡す
  const items = list.slice(0, 40).map(function (x) {
    return {
      '商品名': clean_(x['商品名'], 60), '原語名': clean_(x['原語名'], 80),
      '種別': clean_(x['種別'], 20), '色': clean_(x['色'], 4), '年': clean_(x['年'], 10),
      '産地': clean_(x['産地'], 60), '品種': clean_(x['品種'], 60),
      '容量ml': num_(x['容量ml']), '数量': num_(x['数量']),
      '単価税抜': num_(x['単価税抜']), '単価税込': num_(x['単価税込'])
    };
  }).filter(function (x) { return x['商品名'] || x['原語名']; });
  return { ok: true, items: items, photo: photoId };
}

/* ---------- 写真の保存 ---------- */
function savePhoto_(mime, b64, job) {
  const ext = mime === 'image/png' ? '.png' : (mime === 'image/webp' ? '.webp' : '.jpg');
  const name = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmmss') + '_' + (job || 'photo') + ext;
  const file = photoFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); // アプリで写真を見るため
  return file.getId();
}

function photoFolder_() {
  const id = prop_('PHOTO_FOLDER');
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (e) {
      // フォルダを消してしまったときは作り直す
    }
  }
  const folder = DriveApp.createFolder('ドリンク台帳の写真');
  setProp_('PHOTO_FOLDER', folder.getId());
  return folder;
}
