/**
 * FilmWorks lager – server (Google Apps Script)
 * Klistras in i Tillägg → Apps Script i kalkylarket "FilmWorks lager".
 * Skriptegenskap ACCESS_CODE = koden alla loggar in med.
 * Distribueras som webbapp: Kör som "Jag", Åtkomst "Alla".
 *
 * Datan ligger i fliken "docs" (startdatan importerades från docs.csv): kolumn A = samling, B = id, C = JSON, D = ändrad.
 */
var SHEET = "docs";
var MAX_FAILS = 10, LOCK_SECONDS = 900;

function doGet() {
  return ContentService.createTextOutput("FilmWorks lager – servern är igång.");
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents || "{}");
    out = handle(req);
  } catch (err) {
    out = { error: "server", message: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle(req) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get("fails") || 0);
  if (fails >= MAX_FAILS) return { error: "locked" };
  var code = PropertiesService.getScriptProperties().getProperty("ACCESS_CODE");
  if (!code) return { error: "server", message: "ACCESS_CODE saknas i skriptegenskaperna" };
  if (String(req.code || "") !== code) {
    cache.put("fails", String(fails + 1), LOCK_SECONDS);
    return { error: "badcode" };
  }
  var p = req.payload || {};
  switch (req.action) {
    case "login": return { ok: true };
    case "list": return list(p.rev);
    case "write": return write(p.ops || []);
    default: return { error: "server", message: "Okänd åtgärd: " + req.action };
  }
}

function sheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(["samling", "id", "json", "ändrad"]); sh.setFrozenRows(1); }
  return sh;
}
function rev() { return Number(PropertiesService.getScriptProperties().getProperty("REV") || 0); }
function bump() { var r = rev() + 1; PropertiesService.getScriptProperties().setProperty("REV", String(r)); return r; }

function readAll(sh) {
  var last = sh.getLastRow(), rows = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  var idx = {}, docs = {};
  rows.forEach(function (r, i) {
    if (!r[0]) return;
    var k = r[0] + "/" + r[1]; idx[k] = i + 2;
    (docs[r[0]] = docs[r[0]] || {})[r[1]] = JSON.parse(r[2]);
  });
  return { idx: idx, docs: docs };
}

function list(clientRev) {
  var r = rev();
  if (clientRev != null && Number(clientRev) === r) return { rev: r, same: true };
  return { rev: r, docs: readAll(sheet()).docs };
}

/* update: objekt slås ihop på djupet, null tar bort nyckeln */
function merge(base, d) {
  var o = (base && typeof base === "object" && !Array.isArray(base)) ? base : {};
  Object.keys(d).forEach(function (k) {
    var v = d[k];
    if (v === null) delete o[k];
    else if (typeof v === "object" && !Array.isArray(v)) o[k] = merge(o[k], v);
    else o[k] = v;
  });
  return o;
}

function write(ops) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet(), all = readAll(sh), now = new Date();
    var dels = [];
    ops.forEach(function (op) {
      var k = op.col + "/" + op.id, row = all.idx[k];
      var cur = all.docs[op.col] && all.docs[op.col][op.id];
      if (op.op === "delete") { if (row) dels.push(row); if (cur) delete all.docs[op.col][op.id]; return; }
      var next = op.op === "update" ? merge(cur ? JSON.parse(JSON.stringify(cur)) : {}, op.data || {}) : (op.data || {});
      (all.docs[op.col] = all.docs[op.col] || {})[op.id] = next;
      var vals = [[op.col, op.id, JSON.stringify(next), now]];
      if (row) sh.getRange(row, 1, 1, 4).setValues(vals);
      else { sh.appendRow(vals[0]); all.idx[k] = sh.getLastRow(); }
    });
    dels.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    return { ok: true, rev: bump() };
  } finally { lock.releaseLock(); }
}
