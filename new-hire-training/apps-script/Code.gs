/**
 * 入社前研修アプリ 進捗保存用 Google Apps Script
 *
 * 使い方
 * 1. Googleスプレッドシートを新規作成 →「拡張機能」→「Apps Script」
 * 2. このコードを貼り付け、下の ADMIN_KEY を講師用のパスコードに変更して保存
 * 3. 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」
 *      次のユーザーとして実行：自分
 *      アクセスできるユーザー：全員
 * 4. 表示された「ウェブアプリのURL」を index.html の CONFIG.GAS_URL に貼り付ける
 *
 * 受講者の記録は「progress」シートに1人1行で保存されます。
 */
const SHEET = 'progress';
const ADMIN_KEY = 'change-me'; // ← 必ず変更してください

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) {
    s = ss.insertSheet(SHEET);
    s.appendRow(['id', 'name', 'updated', 'data']);
  }
  return s;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = e.parameter || {};
  const rows = sheet_().getDataRange().getValues();
  if (p.action === 'get') {
    for (let r = 1; r < rows.length; r++) {
      if (String(rows[r][0]) === String(p.id)) return out_({ok: true, data: JSON.parse(rows[r][3])});
    }
    return out_({ok: true, data: null});
  }
  if (p.action === 'all') {
    if (p.key !== ADMIN_KEY) return out_({ok: false, error: 'auth'});
    const list = [];
    for (let r = 1; r < rows.length; r++) {
      try { list.push(JSON.parse(rows[r][3])); } catch (err) {}
    }
    return out_({ok: true, list: list});
  }
  return out_({ok: false, error: 'bad request'});
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ok: false}); }
  if (body.action !== 'save' || !body.id || !body.data) return out_({ok: false});
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_();
    const rows = s.getDataRange().getValues();
    const vals = [String(body.id), String(body.data.name || ''), new Date(), JSON.stringify(body.data)];
    for (let r = 1; r < rows.length; r++) {
      if (String(rows[r][0]) === String(body.id)) {
        s.getRange(r + 1, 1, 1, 4).setValues([vals]);
        return out_({ok: true});
      }
    }
    s.appendRow(vals);
    return out_({ok: true});
  } finally {
    lock.releaseLock();
  }
}
