// Family expenses – Google Sheets backend.
// Secret family key. The same key is in config.js.
const KEY = "your-family-code";

const H = ["id","type","amt","cat","who","pay","date","note","ts"];

// Creates the "Family expenses data" Google Sheet in your Drive the first time, then reuses it.
function ss_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty("SHEET_ID");
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create("Family expenses data");
  props.setProperty("SHEET_ID", ss.getId());
  return ss;
}

// Run this once from the editor (select "setup" and press Run) to create the sheet and see its link.
function setup() {
  const ss = ss_();
  sheet_("expenses", H);
  sheet_("settings", ["json"]);
  Logger.log("Sheet ready: " + ss.getUrl());
}

function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange("A:Z").setNumberFormat("@");
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold");
    sh.setFrozenRows(1);
  }
  return sh;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function day_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd");
  return String(v);
}

function list_() {
  const sh = sheet_("expenses", H);
  const v = sh.getDataRange().getValues();
  const expenses = v.slice(1).filter(r => r[0] !== "").map(r => ({
    id: String(r[0]), type: String(r[1]), amt: Number(r[2]), cat: String(r[3]), who: String(r[4]),
    pay: String(r[5]), date: day_(r[6]), note: String(r[7]), ts: Number(r[8]) || 0
  }));
  const st = sheet_("settings", ["json"]);
  const raw = st.getRange(2, 1).getValue();
  let settings = null;
  try { settings = raw ? JSON.parse(raw) : null; } catch (e) {}
  return { ok: true, expenses, settings };
}

function doGet(e) {
  if ((e.parameter || {}).key !== KEY) return out_({ ok: false, error: "wrong key" });
  return out_(list_());
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: "bad request" }); }
  if (b.key !== KEY) return out_({ ok: false, error: "wrong key" });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_("expenses", H);
    const findRow = id => {
      const n = sh.getLastRow();
      if (n < 2) return -1;
      const ids = sh.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(id));
      return i < 0 ? -1 : i + 2;
    };
    if (b.action === "put") {
      const it = b.item || {};
      if (!it.id || !(Number(it.amt) > 0)) return out_({ ok: false, error: "bad item" });
      const row = H.map(h => it[h] == null ? "" : String(it[h]));
      const r = findRow(it.id);
      const target = sh.getRange(r > 0 ? r : sh.getLastRow() + 1, 1, 1, H.length);
      target.setNumberFormat("@").setValues([row]);
    } else if (b.action === "del") {
      const r = findRow(b.id);
      if (r > 0) sh.deleteRow(r);
    } else if (b.action === "settings") {
      sheet_("settings", ["json"]).getRange(2, 1).setNumberFormat("@").setValue(JSON.stringify(b.data || {}));
    } else {
      return out_({ ok: false, error: "unknown action" });
    }
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
