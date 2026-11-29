/**
 * Google Apps Script لصفحة "قادة جورجيوس"
 * الأعمدة في الشيت: A = الاسم، B = رقم الهاتف، C = وقت التسجيل
 */
const SHEET_NAME = "التسجيل";

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(["الاسم", "رقم الهاتف", "وقت التسجيل"]);
    sh.getRange("B:B").setNumberFormat("@");
    sh.setFrozenRows(1);
  }
  return sh;
}

function readRows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 3).getValues()
    .filter(r => r[0] !== "" || r[1] !== "")
    .map(r => ({
      name: String(r[0]),
      phone: normPhone_(r[1]),
      at: r[2] instanceof Date ? r[2].getTime() : (r[2] || null)
    }));
}

function normPhone_(v) {
  let p = String(v).replace(/[^\d+]/g, "");
  if (/^1\d{9}$/.test(p)) p = "0" + p; // لو الشيت شال الصفر اللي في الأول
  return p;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, rows: readRows_(getSheet_()) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || "{}");
    const name = String(body.name || "").trim().replace(/\s+/g, " ").slice(0, 100);
    const phone = normPhone_(body.phone || "").slice(0, 16);
    if (name.length < 2 || phone.length < 8) return json_({ ok: false, error: "invalid" });

    const sh = getSheet_();
    const rows = readRows_(sh);
    if (rows.some(r => r.phone === phone)) return json_({ ok: false, error: "duplicate" });

    sh.appendRow([name, "'" + phone, new Date()]);
    rows.push({ name: name, phone: phone, at: Date.now() });
    return json_({ ok: true, rows: rows });
  } catch (err) {
    return json_({ ok: false, error: "server" });
  } finally {
    lock.releaseLock();
  }
}
