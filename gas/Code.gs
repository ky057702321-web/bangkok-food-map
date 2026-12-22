// バンコク旅行 2026：3人で共有するデータの置き場所
// 使い方：このコードを Apps Script に貼り付けて、ウェブアプリとしてデプロイする
const KEY = 'bkk2026-yama-kazu-ozeki';
const KINDS = ['ex', 'st', 'todo', 'fav'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('data');
  if (!s) { s = ss.insertSheet('data'); s.appendRow(['種類', 'ID', '中身', '更新日時']); s.setFrozenRows(1); }
  return s;
}
function readAll_(rows) {
  const out = {};
  rows.forEach(function (r, i) {
    if (i === 0 || KINDS.indexOf(r[0]) < 0) return;
    try { (out[r[0]] = out[r[0]] || {})[String(r[1]).replace(/^i:/, '')] = JSON.parse(r[2]); } catch (e) {}
  });
  return out;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return json_({ ok: true, data: readAll_(sheet_().getDataRange().getValues()) });
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== KEY) return json_({ ok: false, error: 'key' });
    const s = sheet_();
    const rows = s.getDataRange().getValues();
    (body.ops || []).slice(0, 50).forEach(function (op) {
      if (KINDS.indexOf(op.k) < 0 || op.id == null) return;
      const id = 'i:' + String(op.id).slice(0, 200);
      const at = rows.findIndex(function (r, i) { return i > 0 && r[0] === op.k && r[1] === id; });
      if (op.v === null) {
        if (at > 0) { s.deleteRow(at + 1); rows.splice(at, 1); }
      } else {
        const j = JSON.stringify(op.v).slice(0, 5000);
        if (at > 0) { s.getRange(at + 1, 3, 1, 2).setValues([[j, new Date()]]); rows[at][2] = j; }
        else { s.appendRow([op.k, id, j, new Date()]); rows.push([op.k, id, j, new Date()]); }
      }
    });
    return json_({ ok: true, data: readAll_(rows) });
  } finally {
    lock.releaseLock();
  }
}
