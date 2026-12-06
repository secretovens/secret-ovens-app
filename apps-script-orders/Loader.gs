// ============================================================
//  Secret Ovens – ONLINE ORDERS inbox · AUTO-UPDATE LOADER
//  Paste THIS into Apps Script once (replace everything), Save, then
//  Deploy → Manage deployments → ✏️ → Version: New version → Deploy.
//  After that you never paste code again: the real code (Code.gs) is
//  downloaded from GitHub by itself, so updates go live within 5 minutes.
//  If GitHub cannot be reached, the last working copy is used.
// ============================================================
var SO_CODE_URL = "https://raw.githubusercontent.com/secretovens/secret-ovens-app/main/apps-script-orders/Code.gs";
var SO_LOADED = false;

function soLoad_() {
  if (SO_LOADED) return;
  var cache = CacheService.getScriptCache(), code = cache.get("so_code");
  if (!code) {
    try {
      var r = UrlFetchApp.fetch(SO_CODE_URL + "?v=" + Math.floor(Date.now() / 300000), { muteHttpExceptions: true });
      var t = r.getContentText();
      // only use it if it really is the order-inbox code
      if (r.getResponseCode() === 200 && t.indexOf("function handlePost_") >= 0 && t.indexOf("function placeOrder_") >= 0) { code = t; soKeep_(t); }
    } catch (e) {}
    if (!code) code = soKept_();
    if (code && code.length < 95000) cache.put("so_code", code, 300);
  }
  if (!code) throw new Error("Order inbox code could not be loaded from GitHub");
  (0, eval)(code);
  SO_LOADED = true;
}
// last working copy, kept in Script Properties (split into pieces: 9 KB limit per piece)
function soKeep_(t) {
  var p = PropertiesService.getScriptProperties(), n = Math.ceil(t.length / 8000), o = {};
  for (var i = 0; i < n; i++) o["so_code_" + i] = t.slice(i * 8000, (i + 1) * 8000);
  o.so_code_n = String(n); p.setProperties(o, false);
}
function soKept_() {
  var p = PropertiesService.getScriptProperties(), n = Number(p.getProperty("so_code_n") || 0), s = "";
  for (var i = 0; i < n; i++) s += p.getProperty("so_code_" + i) || "";
  return s;
}
function doGet(e) { soLoad_(); return handleGet_(e); }
function doPost(e) { soLoad_(); return handlePost_(e); }
// lists the Google services the inbox uses, so Google asks for the right permissions (never runs)
function soPermissions_() { SpreadsheetApp.getActiveSpreadsheet(); CacheService.getScriptCache(); LockService.getScriptLock(); ContentService.createTextOutput(""); UrlFetchApp.fetch(""); Utilities.getUuid(); PropertiesService.getScriptProperties(); }
