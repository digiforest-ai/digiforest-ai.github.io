/**
 * みんなのネタ箱（DigiForest）— スプレッドシート側の仕組み
 * https://digiforestai.com/taiken/neta/kyoyu/
 *
 * このスプレッドシートの「ネタ箱」シートに、仲間が入れたネタが1行ずつたまります。
 * ネタはこのスプレッドシートにだけ保存され、DigiForestには届きません。
 */
const SHEET_NAME = "ネタ箱";
const HEAD = ["id", "日付", "質問", "ネタ", "書いた人", "入れた日時"];
const MAX_ITEMS = 300; // 画面に出す件数の上限（新しい順）

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange("A:E").setNumberFormat("@"); // 文字のまま保存（日付や数式に化けないように）
    sh.hideColumns(1);
  }
  return sh;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 先頭が = + - @ の文字は数式として動かないように ' を付ける
function safe_(v, max) {
  let s = String(v == null ? "" : v).replace(/\r\n?/g, "\n").trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function doGet() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return out_({ ok: true, items: [] });
  const rows = sh.getRange(2, 1, last - 1, 5).getDisplayValues();
  const items = rows
    .filter(r => r[0] && r[3])
    .map(r => ({ id: r[0], d: r[1], q: r[2], t: r[3].replace(/^'/, ""), w: r[4] }))
    .reverse()
    .slice(0, MAX_ITEMS);
  return out_({ ok: true, items });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false }); }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    if (body.action === "add") {
      const t = safe_(body.t, 500);
      if (!t) return out_({ ok: false });
      const id = Utilities.getUuid();
      sh.appendRow([id, safe_(body.d, 10), safe_(body.q, 100), t, safe_(body.w, 12), new Date()]);
      return out_({ ok: true, id });
    }
    if (body.action === "del") {
      const last = sh.getLastRow();
      if (last < 2) return out_({ ok: false });
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(body.id)) { sh.deleteRow(i + 2); return out_({ ok: true }); }
      }
      return out_({ ok: false });
    }
    return out_({ ok: false });
  } finally {
    lock.releaseLock();
  }
}
