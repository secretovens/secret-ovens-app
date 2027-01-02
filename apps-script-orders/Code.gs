// ============================================================
//  Secret Ovens – ONLINE ORDERS inbox (customer app ⇄ POS)
//  You do NOT paste this file any more. The Google Script runs Loader.gs,
//  which downloads THIS file from GitHub by itself (every 5 minutes at most),
//  so every update here goes live automatically.
//  (Pasting this file directly also still works.)
// ============================================================
//  Tabs (created automatically):
//    Orders  – every app order (one row per order)
//    Setup   – POS key, menu snapshot, settings, Razorpay keys
//  To connect a NEW laptop / POS, clear the "POS key" cell in the Setup tab.
// ============================================================

const ORD_SHEET = "Orders";
const ORD_HEADERS = ["Order no", "Placed at", "Name", "Mobile", "Type", "Items", "Total ₹", "UPI / payment ref", "Note", "Status", "Status time", "Ready by", "Reason", "Token", "Prep min", "Secret", "Items JSON", "Payment", "Razorpay order", "Delivery address", "Distance km", "Delivery fee ₹", "Location", "Packaging ₹", "Amount to match ₹", "WhatsApp offers", "Pickup code", "Rider", "Scheduled for", "Reward ₹"];
const C = { id: 0, at: 1, name: 2, phone: 3, mode: 4, items: 5, total: 6, utr: 7, note: 8, st: 9, stAt: 10, ready: 11, reason: 12, kot: 13, prep: 14, tok: 15, json: 16, pay: 17, rzp: 18, addr: 19, km: 20, fee: 21, loc: 22, pack: 23, payAmt: 24, offers: 25, code: 26, rider: 27, sched: 28, rew: 29 };
const SETUP_SHEET = "Setup";
const LIVE_MS = 3 * 60 * 1000;               // POS counts as "online" if it called in the last 3 minutes
const STATUSES = ["new", "accepted", "ready", "out", "done", "rejected", "cancelled", "expired"];  // "expired" = UPI order whose money never came (auto, after PAY_WAIT_MIN)  // "out" = out for delivery  // "unpaid" = card/UPI payment started but not finished (never shown to the POS)

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function ordSheet_() {
  let sh = ss_().getSheetByName(ORD_SHEET);
  if (!sh) {
    sh = ss_().insertSheet(ORD_SHEET);
    sh.getRange(1, 1, 1, ORD_HEADERS.length).setValues([ORD_HEADERS]).setFontWeight("bold").setBackground("#0E3B2C").setFontColor("#F0D48A");
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("@"); sh.getRange("D:D").setNumberFormat("@"); sh.getRange("H:H").setNumberFormat("@");
    sh.hideColumns(C.tok + 1, 2);
  }
  if (sh.getMaxColumns() < ORD_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), ORD_HEADERS.length - sh.getMaxColumns());
  if (String(sh.getRange(1, C.rew + 1).getValue()) !== ORD_HEADERS[C.rew]) sh.getRange(1, C.addr + 1, 1, ORD_HEADERS.length - C.addr).setValues([ORD_HEADERS.slice(C.addr)]).setFontWeight("bold").setBackground("#0E3B2C").setFontColor("#F0D48A");
  return sh;
}
// Setup tab: column A = key, column B = value (long values are split over several cells)
function setupSheet_() {
  let sh = ss_().getSheetByName(SETUP_SHEET);
  if (!sh) {
    sh = ss_().insertSheet(SETUP_SHEET);
    sh.getRange(1, 1, 7, 2).setValues([["POS key", ""], ["Last POS contact", ""], ["Menu", ""], ["Settings", ""], ["Menu version", ""], ["Razorpay Key ID", ""], ["Razorpay Key Secret", ""]]);
    sh.getRange("A:A").setFontWeight("bold"); sh.setColumnWidth(1, 160); sh.setColumnWidth(2, 420);
  }
  if (!sh.getRange(6, 1).getValue()) sh.getRange(6, 1, 2, 1).setValues([["Razorpay Key ID"], ["Razorpay Key Secret"]]);
  if (!sh.getRange(8, 1).getValue()) sh.getRange(8, 1, 2, 1).setValues([["Cashfree App ID"], ["Cashfree Secret Key"]]);
  if (!sh.getRange(10, 1).getValue()) sh.getRange(10, 1, 2, 1).setValues([["OTP Customer ID (Message Central)"], ["OTP Auth Token or password (Message Central)"]]);
  return sh;
}
const ROW = { key: 1, hb: 2, menu: 3, cfg: 4, mv: 5, rzpId: 6, rzpSecret: 7, cfId: 8, cfSecret: 9, otpId: 10, otpKey: 11, alertTopic: 12 };
// which online payment gateway is set up: Cashfree first, else Razorpay, else none
function gw_() { if (getVal_(ROW.cfId) && getVal_(ROW.cfSecret)) return "cf"; if (getVal_(ROW.rzpId) && getVal_(ROW.rzpSecret)) return "rzp"; return ""; }
const CHUNK = 45000;
function getVal_(r) {
  const cache = CacheService.getScriptCache(), c = cache.get("v" + r);
  if (c !== null) return c;
  const sh = setupSheet_(), last = Math.max(2, sh.getLastColumn());
  const v = sh.getRange(r, 2, 1, last - 1).getValues()[0].map(String).join("");
  if (v.length < 90000) cache.put("v" + r, v, 300);
  return v;
}
function setVal_(r, v) {
  v = String(v); const sh = setupSheet_(), parts = [];
  for (let i = 0; i < v.length; i += CHUNK) parts.push(v.slice(i, i + CHUNK));
  if (!parts.length) parts.push("");
  const old = Math.max(1, sh.getLastColumn() - 1);
  sh.getRange(r, 2, 1, Math.max(old, parts.length)).clearContent();
  sh.getRange(r, 2, 1, parts.length).setValues([parts]);
  const cache = CacheService.getScriptCache();
  if (v.length < 90000) cache.put("v" + r, v, 300); else cache.remove("v" + r);
}
function menu_() { try { return JSON.parse(getVal_(ROW.menu) || "null"); } catch (e) { return null; } }
function cfg_() { try { return JSON.parse(getVal_(ROW.cfg) || "{}"); } catch (e) { return {}; } }
function hb_() { return Number(getVal_(ROW.hb)) || 0; }

function fmt12_(hm) { const p = String(hm || "").split(":"), h = Number(p[0]) || 0; return ((h % 12) || 12) + ":" + (p[1] || "00") + (h < 12 ? " AM" : " PM"); }
function istNow_() { return Utilities.formatDate(new Date(), "Asia/Kolkata", "HH:mm"); }
// weekly off (every / alternate week) and holiday dates, set in the billing app (owner 28 Dec 2026)
function offDay_(off, ymd){ off = off || {}; if ((off.dates || []).indexOf(ymd) >= 0) return true; const wd = Number(off.wd); if (!(wd >= 0 && wd <= 6)) return false;
  const [y, m, d] = ymd.split('-').map(Number), t = Date.UTC(y, m - 1, d); if (new Date(t).getUTCDay() !== wd) return false; if (Number(off.every) !== 2 || !/^\d{4}-\d{2}-\d{2}$/.test(off.from || '')) return true;
  const [fy, fm, fd] = off.from.split('-').map(Number), wk = Math.round((t - Date.UTC(fy, fm - 1, fd)) / 604800000); return wk % 2 === 0; }
const ymdIST_ = t => Utilities.formatDate(new Date(t || Date.now()), "Asia/Kolkata", "yyyy-MM-dd");
function openNow_(cfg) {
  if (cfg.paused) return false;
  if (offDay_(cfg.off, ymdIST_())) return false;
  const o = cfg.open || "13:00", c = cfg.close || "22:45", n = istNow_();
  return o <= c ? (n >= o && n <= c) : (n >= o || n <= c);
}
// Ready time = longest dish + a little for every extra portion + extra when the kitchen is busy
// (same formula as the website and the POS; the POS sends the live kitchen load every 20 seconds)
function prepFor_(cfg, lines) {
  const p = cfg.prep || {}, def = Number(p.def) || 20, rules = p.rules || [];
  let m = 0, qty = 0;
  lines.forEach(function (l) {
    const hay = (l.n + " " + (l.s || "")).toLowerCase();  // dish name + section (not the big group: "Breads, Rice & Thali" must not make naan a thali)
    let t = def;
    for (let i = 0; i < rules.length; i++) if (rules[i].m && hay.indexOf(String(rules[i].m).toLowerCase()) >= 0) { t = Number(rules[i].min) || def; break; }
    m = Math.max(m, t); qty += Number(l.q) || 1;
  });
  const extra = Math.min(Number(p.extraMax == null ? 5 : p.extraMax), Math.max(0, qty - 1) * Number(p.extra == null ? 1 : p.extra));
  const load = Number(cfg.load) || 0, rush = Math.min(Number(p.busyMax == null ? 10 : p.busyMax), Math.floor(load / 3) * Number(p.busy == null ? 5 : p.busy));
  return Math.round((m || def) + extra + rush);
}
function rowObj_(r, full) {
  const o = { id: String(r[C.id]), st: String(r[C.st]), stAt: Number(r[C.stAt]) || 0, ready: Number(r[C.ready]) || 0, reason: String(r[C.reason] || ""), kot: String(r[C.kot] || ""), prep: Number(r[C.prep]) || 0, total: Number(r[C.total]) || 0, at: r[C.at] instanceof Date ? r[C.at].getTime() : Number(r[C.at]) || 0 };
  o.pay = String(r[C.pay] || "upi");
  o.km = Number(r[C.km]) || 0; o.fee = Number(r[C.fee]) || 0; o.pack = Number(r[C.pack]) || 0; o.payAmt = String(r[C.payAmt] || ""); o.code = String(r[C.code] || "").replace(/^'/, ""); o.sched = Number(r[C.sched]) || 0; o.rew = Number(r[C.rew]) || 0;
  if (full) { o.addr = String(r[C.addr] || ""); o.loc = String(r[C.loc] || ""); o.name = String(r[C.name]); o.phone = String(r[C.phone]).replace(/^'/, ""); o.mode = String(r[C.mode]); o.utr = String(r[C.utr] || "").replace(/^'/, ""); o.note = String(r[C.note] || ""); try { o.items = JSON.parse(r[C.json] || "[]"); } catch (e) { o.items = []; } }
  return o;
}
function findRow_(sh, id) {
  const n = sh.getLastRow(); if (n < 2) return 0;
  const from = Math.max(2, n - 1500);                    // only recent orders are searched
  const ids = sh.getRange(from, 1, n - from + 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === id) return from + i;
  return 0;
}

// ---------------- GET: customer app reads the menu and its order status ----------------
function doGet(e) { return handleGet_(e); }
function handleGet_(e) {
  const p = (e && e.parameter) || {};
  if (p.a === "ping") return json_({ ok: true });   // wakes the script up before a login
  try {
    if (p.a === "menu") {
      const cfg = cfg_(), hb = hb_(), live = Date.now() - hb < LIVE_MS;
      if (!live) { const ck = CacheService.getScriptCache(); if (!ck.get("offchk")) { ck.put("offchk", "1", 60); ownerChecks_([]); } }   // a customer just saw "Not taking orders" → tell the owner
      return json_({ ok: true, menu: menu_(), cfg: publicCfg_(cfg), live: live, open: live && openNow_(cfg), paused: !!cfg.paused, now: Date.now(), pairs: pairs_() });
    }
    if (p.a === "st") {
      sweepMaybe_();
      const sh = ordSheet_(), r = findRow_(sh, String(p.id || ""));
      if (!r) return json_({ ok: false, error: "notfound" });
      let row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
      if (String(row[C.tok]) !== String(p.t || "")) return json_({ ok: false, error: "notfound" });
      if (String(row[C.st]) === "unpaid" && row[C.rzp]) { const lock = LockService.getScriptLock(); if (lock.tryLock(10000)) { try { rzpCheck_(sh, r); row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0]; } finally { lock.releaseLock(); } } }
      const o = rowObj_(row, true); o.live = Date.now() - hb_() < LIVE_MS; o.now = Date.now(); if (o.st === "done") o.rated = Number(PropertiesService.getScriptProperties().getProperty("rate_" + o.id) || 0) || 0;
      if (o.st === "out" && row[C.rider]) { const rd = riderById_(String(row[C.rider])); if (rd) { const ps = riderPos_(rd.id); o.rider = { name: rd.name, phone: String(rd.phone || ""), picked: Number(PropertiesService.getScriptProperties().getProperty("rpk_" + o.id) || 0) }; try { const is = JSON.parse(PropertiesService.getScriptProperties().getProperty("riss_" + o.id) || "null"); if (is) o.rider.issue = is; } catch (e) { } if (ps && Date.now() - ps.at < 10 * 60000) { o.rider.lat = ps.lat; o.rider.lng = ps.lng; o.rider.at = ps.at; } } }
      return json_({ ok: true, order: o });
    }
    return json_({ ok: true, app: "secret-ovens-orders", v: 1, now: Date.now() });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}
function publicCfg_(c) {
  return { fssai: String(c.fssai || ""), owner: String(c.owner || ""), allowManual: c.allowManual === true, maxOrder: Number(c.maxOrder) || 3000, payWait: Number(c.payWait) || 20, delivery: c.delivery || { on: false }, rlat: c.lat || "", rlng: c.lng || "", rzp: !!gw_(), gw: gw_(), cookRefund: cookPct_(c), off: c.off || { wd: -1 }, cashMax: Number(c.cashMax) || 0, load: Number(c.load) || 0, upi: c.upi || "", payee: c.payee || "Secret Ovens", prep: c.prep || { def: 30, rules: [] }, open: c.open || "13:00", close: c.close || "22:45", phone: c.phone || "", address: c.address || "", maps: c.maps || "", lat: c.lat || "", lng: c.lng || "", review: c.review || "", insta: c.insta || "", minOrder: Number(c.minOrder) || 0, notice: c.notice || "" };
}

// ---------------- POST ----------------
function doPost(e) { return handlePost_(e); }
function handlePost_(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "bad" }); }
  if (b.a === "rpick") { try { const rd = riderAuth_(b); if (!rd) return json_({ ok: false, error: "auth" }); { const sh = ordSheet_(), rr = findRow_(sh, String(b.id || "")); if (!rr || String(sh.getRange(rr, C.rider + 1).getValue()) !== String(rd.id)) return json_({ ok: false, error: "notyours" }); } PropertiesService.getScriptProperties().setProperty("rpk_" + String(b.id || "").slice(0, 20), String(Date.now())); return json_({ ok: true }); } catch (err) { return json_({ ok: false, error: String(err) }); } }
  if (b.a === "rsync") { try { return json_(riderSync_(b)); } catch (err) { return json_({ ok: false, error: String(err) }); } }
  // login / account reads don't wait behind the billing app's sync (OTP was taking ~20 s)
  try {
    if (b.a === "auth_start") return json_(authStart_(b));
    if (b.a === "auth_verify") return json_(authVerify_(b));
    if (b.a === "me") return json_(me_(b));
    if (b.a === "me_orders") return json_(meOrders_(b));
    if (b.a === "rotp_start") return json_(riderOtpStart_(b));
    if (b.a === "rotp_verify") return json_(riderOtpVerify_(b));
    if (b.a === "rme") return json_(riderMe_(b));
    if (b.a === "rlogout") return json_(riderLogout_(b));
    if (b.a === "geo") return json_(geo_(b));
  } catch (err) { return json_({ ok: false, error: "server", msg: "Something went wrong. Please try again." }); }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return json_({ ok: false, error: "busy" }); }
  try {
    if (b.a === "order") return json_(placeOrder_(b));
    if (b.a === "pos") return json_(pos_(b));
    if (b.a === "rzp_verify") return json_(rzpVerify_(b));
    if (b.a === "cf_verify") return json_(cfVerify_(b));
    if (b.a === "cancel") return json_(cancel_(b));
    if (b.a === "rate") return json_(rate_(b));
    if (b.a === "me_save") return json_(meSave_(b));
    if (b.a === "logout") return json_(logout_(b));
    if (b.a === "me_delete") return json_(meDelete_(b));
    if (b.a === "rlogin") return json_(riderLogin_(b));
    if (b.a === "rdone") return json_(riderDone_(b));
    if (b.a === "rissue") return json_(riderIssue_(b));
    return json_({ ok: false, error: "unknown" });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}

// Customer places an order (after paying by UPI). Prices are taken from the POS menu, never from the phone.

// ---- Rewards (owner 28 Dec 2026, changed 31 Dec): ₹50 off every 5th order of a logged-in customer ----
// Counted per mobile: orders that were paid and not cancelled / rejected / expired. Worked out here, never trusted from the phone.
const REW_EVERY = 5, REW_AMT = 50, REW_MIN = 0, REW_OK = { done: 1 };   // (31 Dec, owner) launch offer: every 5th order ₹50 off, no minimum; only COMPLETED orders count (cancel/refund can't farm it)   // (31 Dec) only COMPLETED orders of ₹150+ items count — stops 9 tiny or cancelled orders earning ₹50
function rewardInfo_(phone) {
  const sh = ordSheet_(), n = sh.getLastRow(); let cnt = 0, used = 0, held = false;
  if (n >= 2) { const from = Math.max(2, n - 5000), rows = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length).getValues();
    rows.forEach(function (r) { if (String(r[C.phone]).replace(/^'/, "") !== phone) return; const st = String(r[C.st]), rew = Number(r[C.rew]) || 0;
      if (REW_OK[st] && (Number(r[C.total]) || 0) + rew >= REW_MIN) cnt++;
      if (rew > 0 && ["new", "accepted", "ready", "out", "done"].indexOf(st) >= 0) used++;
      else if (st === "unpaid" && rew > 0 && Date.now() - (Number(r[C.stAt]) || 0) < 15 * 60000) held = true; }); }
  const credits = Math.floor((cnt + 1) / REW_EVERY) - used, now = credits > 0 && !held;
  return { count: cnt, left: now ? 0 : Math.max(1, REW_EVERY - ((cnt + 1) % REW_EVERY || REW_EVERY)), now: now, amt: REW_AMT, every: REW_EVERY, min: REW_MIN };
}
function placeOrder_(b) {
  const cfg = cfg_(), menu = menu_(), live = Date.now() - hb_() < LIVE_MS;
  if (!menu || !menu.items) return { ok: false, error: "closed", msg: "Online ordering is not open yet." };
  if (!live || !openNow_(cfg)) return { ok: false, error: "closed", msg: cfg.paused ? "We are not taking app orders right now." : "We are closed right now." };
  { // (31 Dec) (2 Jan) "App orders until" in the billing app is the real last-order time (lastOrderMin can still add a gap) (an "order for later" is checked against its own time)
    const tm = function (s) { const p = String(s || "").split(":"); return Number(p[0]) * 60 + Number(p[1] || 0); };
    const o = tm(cfg.open || "13:00"), cl = tm(cfg.close || "22:45"), n = tm(istNow_()), last = Number(cfg.lastOrderMin) >= 0 ? Number(cfg.lastOrderMin) : 0;
    const left = o <= cl ? cl - n : (n >= o ? 1440 - n + cl : cl - n);
    if (!b.when && left >= 0 && left < last) return { ok: false, error: "closing", msg: "Sorry, the kitchen closes at " + fmt12_(cfg.close || "22:45") + ". Last app orders are " + last + " minutes before that." };
  }
  const acct = b.tok ? sessUser_(b.tok) : null;
  if (b.tok && !acct) return { ok: false, error: "login", msg: "Please log in again to place your order." };
  if (acct) b.phone = acct.phone;
  const name = String(b.name || "").trim().slice(0, 40), phone = String(b.phone || "").replace(/\D/g, "").slice(-10);
  if (name.length < 2 || !/^[6-9]\d{9}$/.test(phone) || /[<>]|https?:|www\./i.test(name)) return { ok: false, error: "details" };
  if ((cfg.block || []).indexOf(phone) >= 0) return { ok: false, error: "blocked", msg: "Please call the restaurant on " + (cfg.phone || "7678490341") + " to place this order." };
  if (/[<>]|https?:|www\./i.test(String(b.note || "") + " " + JSON.stringify(b.addr || {}))) return { ok: false, error: "addr", msg: "Please don't put links or special symbols in the address or note." };
  const byId = {}; menu.items.forEach(function (it) { byId[it.id] = it; });
  const lines = [], gone = [];
  (b.items || []).slice(0, 40).forEach(function (x) {
    const it = byId[x.id], q = Math.min(20, Math.max(1, Math.floor(Number(x.q) || 0)));
    if (!it) { gone.push(String(x.n || "an item")); return; }
    const v = (it.v || []).filter(function (vv) { return String(vv[0]) === String(x.vl || ""); })[0];
    if (!v || it.a === false) { gone.push(it.n); return; }
    lines.push({ id: it.id, n: it.n, vl: String(v[0]), p: Number(v[1]), q: q, note: String(x.note || "").trim().slice(0, 80), s: it.s, g: it.g });
  });
  if (gone.length) return { ok: false, error: "menu", msg: "Not available right now: " + gone.join(", ") };
  if (!lines.length) return { ok: false, error: "empty" };
  const itemTotal = lines.reduce(function (a, l) { return a + l.p * l.q; }, 0);
  // ---- home delivery: distance and fee are worked out HERE from the customer's pin, never trusted from the phone
  let dl = null;
  if (b.mode === "delivery") {
    const D = cfg.delivery || {}, rl = Number(cfg.lat), rg = Number(cfg.lng), la = Number(b.lat), lg = Number(b.lng);
    if (!D.on) return { ok: false, error: "mode", msg: "Home delivery is not available right now. Please choose Takeaway or Send my rider." };
    if (!isFinite(rl) || !isFinite(rg) || !rl || !rg) return { ok: false, error: "mode", msg: "Home delivery is not set up yet." };
    if (!isFinite(la) || !isFinite(lg) || Math.abs(la) > 90 || Math.abs(lg) > 180 || (!la && !lg)) return { ok: false, error: "loc", msg: "Please set your delivery location on the map." };
    const km = roadKm_(rl, rg, la, lg);
    if (km > (Number(D.maxKm) || 5)) return { ok: false, error: "far", msg: "Sorry, we deliver up to " + (Number(D.maxKm) || 5) + " km. Your location is about " + km + " km away." };
    const a = b.addr || {}, house = String(a.house || "").trim().slice(0, 80), area = String(a.area || "").trim().slice(0, 120), mark = String(a.landmark || "").trim().slice(0, 80), cty = cleanTxt_(a.city, 60), apin = (String(a.pin || "").match(/^\d{6}$/) || [""])[0];
    if (house.length < 1 || area.length < 3) return { ok: false, error: "addr", msg: "Please enter your house / flat number and area." };
    if (Number(D.minOrder) && itemTotal < Number(D.minOrder)) return { ok: false, error: "min", msg: "Minimum order for home delivery is ₹" + D.minOrder + "." };
    // ordering for someone else: their name and mobile go with the address so our rider can call them
    let forWho = "";
    if (a.forName || a.forPhone) { const fn = String(a.forName || "").trim().slice(0, 40), fp = String(a.forPhone || "").replace(/\D/g, "");
      if (!/^[A-Za-z\u0900-\u097F .'-]{2,40}$/.test(fn) || !/^[6-9]\d{9}$/.test(fp)) return { ok: false, error: "addr", msg: "Please enter the receiver's name and 10-digit mobile number." };
      forWho = " · Deliver to: " + fn + " (" + fp + ")"; }
    dl = { km: km, fee: itemTotal >= freeAbove_(D) ? 0 : deliveryFee_(D, km), addr: house + ", " + area + (mark ? " (" + (/^(near|opp|opposite|behind|beside|next to)\b/i.test(mark) ? mark : "near " + mark) + ")" : "") + (cty && area.toLowerCase().indexOf(cty.toLowerCase()) < 0 ? ", " + cty : "") + (apin ? " - " + apin : "") + forWho + (a.pinOk === true ? " · 📍 pin confirmed by customer" : ""), loc: la.toFixed(6) + "," + lg.toFixed(6) };
  }
  // owner (19 Dec): flat packaging on every app order — takeaway, rider and home delivery
  const pack = Math.max(0, Math.round(Number((cfg.delivery || {}).pack) || 0));
  const rw = acct ? rewardInfo_(phone) : null, rew = rw && rw.now && itemTotal >= REW_MIN ? Math.min(REW_AMT, itemTotal) : 0;
  const total = itemTotal + pack + (dl ? dl.fee : 0) - rew, maxOrder = Number(cfg.maxOrder) || 3000;
  if (total > maxOrder) return { ok: false, error: "max", msg: "For orders above ₹" + maxOrder + " please call us on " + (cfg.phone || "7678490341") + "." };
  const pay = b.pay === "cash" ? "cash" : b.pay === "rzp" ? "rzp" : "upi", self = b.mode === "self";
  // owner's rule (6 Dec 2026): every order is paid first — no "pay at counter", so no food is wasted on no-shows
  if (pay === "cash") return { ok: false, error: "pay", msg: "Please pay online (UPI or card) to place the order." };
  if (pay === "upi" && !cfg.upi) return { ok: false, error: "pay", msg: "UPI is not available right now." };
  // owner (19 Dec): an order may reach the restaurant only after the money is confirmed, so plain UPI/QR orders are off unless the owner switches them on
  // owner (28 Dec 2026): when the gateway is on, every order pays through it — no direct UPI / QR
  if (pay === "upi" && gw_()) return { ok: false, error: "pay", msg: "Please tap Pay online to pay." };
  if (pay === "upi" && cfg.allowManual !== true) return { ok: false, error: "pay", msg: "Please pay online with UPI or card in the app." };
  // direct UPI: the 12-digit UPI reference (UTR) is required, and one UTR can be used only once
  const utr = String(b.utr || "").replace(/\D/g, "");
  // (owner, 6 Dec 2026: UTR is optional — the counter checks the UPI app before Accept)
  // ---- order for later (owner 28 Dec 2026): 45 min to 36 h ahead, inside opening hours, 15-min slots ----
  let when = 0;
  if (b.when != null && b.when !== "" && b.when !== 0) {
    when = Math.round(Number(b.when));
    if (!isFinite(when) || when % 60000 !== 0 || when < Date.now() + 40 * 60000 || when > Date.now() + 36 * 3600000) return { ok: false, error: "when", msg: "Please pick a later time (at least 45 minutes from now, up to tomorrow)." };
    const hm = Utilities.formatDate(new Date(when), "Asia/Kolkata", "HH:mm"), o = String(cfg.open || "13:00"), c = String(cfg.close || "22:45");
    if (offDay_(cfg.off, ymdIST_(when))) return { ok: false, error: "when", msg: "We are closed on that day. Please pick another day." };
    if (!(o <= c ? (hm >= o && hm <= c) : (hm >= o || hm <= c))) return { ok: false, error: "when", msg: "We are closed at that time. Please pick a time between " + o + " and " + c + "." };
  }
  const gw = gw_();
  if (pay === "rzp" && !gw) return { ok: false, error: "pay", msg: "Card payment is not available right now." };
  // direct UPI/QR: the phone adds 11–49 paise so every order has its own amount to find in Paytm (₹296.37)
  const paise = pay === "upi" ? Math.round((Number(b.total) - total) * 100) : 0;
  if (paise < 0 || paise > 49 || (pay !== "upi" && paise !== 0)) return { ok: false, error: "price", total: total, msg: "Prices were updated. Please check your cart." };
  const payAmt = pay === "upi" && paise ? (total + paise / 100).toFixed(2) : "";
  if (itemTotal < (Number(cfg.minOrder) || 0)) return { ok: false, error: "min", msg: "Minimum order is ₹" + cfg.minOrder };

  const sh = ordSheet_(), n = sh.getLastRow();
  // simple spam guard: at most 3 waiting orders per mobile, 25 waiting in total
  if (n >= 2) {
    const from = Math.max(2, n - 300), rows = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length).getValues();
    let mine = 0, all = 0;
    let dup = false;
    rows.forEach(function (r) { if (String(r[C.st]) === "new") { all++; if (String(r[C.phone]).replace(/^'/, "") === phone) mine++; } if (pay === "upi" && utr.length === 12 && String(r[C.utr]).replace(/\D/g, "") === utr) dup = true; });
    if (dup) return { ok: false, error: "utr", msg: "This UPI reference number was already used for another order." };
    // (31 Dec) double payment guard: the phone closed the app during payment and the customer orders again.
    // If an earlier unpaid order of this number (last 30 min) has in fact been paid, open that one instead.
    for (let i = rows.length - 1; i >= 0; i--) { const r = rows[i];
      if (String(r[C.phone]).replace(/^'/, "") !== phone || String(r[C.st]) !== "unpaid" || !r[C.rzp] || Date.now() - (Number(r[C.stAt]) || 0) > 30 * 60000) continue;
      try { rzpCheck_(sh, from + i); } catch (e) { }
      const st2 = String(sh.getRange(from + i, C.st + 1).getValue());
      if (st2 !== "unpaid" && st2 !== "expired") return { ok: false, error: "paidbefore", id: String(r[C.id]), t: String(r[C.tok]), msg: "Your earlier order " + r[C.id] + " is already paid — we are opening it. No need to pay again." };
    }
    if (mine >= 2 || all >= 25) return { ok: false, error: "busy", msg: "You already have orders waiting. Please call us." };
  }
  let id = String(b.id || "").replace(/[^A-Z0-9]/g, "").slice(0, 14);
  if (!/^SO\d{8}$/.test(id) || findRow_(sh, id)) id = "SO" + Utilities.formatDate(new Date(), "Asia/Kolkata", "ddMM") + String(Math.floor(1000 + Math.random() * 9000));
  const tok = Utilities.getUuid().replace(/-/g, "").slice(0, 16), prep = prepFor_(cfg, lines), now = Date.now();
  const code = String(1000 + Math.floor(Math.random() * 9000)), offers = b.offers === true ? "Yes" : "No";
  const txt = lines.map(function (l) { return l.q + " × " + l.n + (l.vl ? " (" + l.vl + ")" : "") + (l.note ? " [" + l.note + "]" : ""); }).join("\n");
  const mode = dl ? "Home delivery" : self ? "Takeaway (customer collects)" : "Customer's rider";
  let rz = null;
  let cf = null;
  if (pay === "rzp" && gw === "cf") {
    // Cashfree: our order no. is also Cashfree's order id; the customer comes back to the app after paying
    let ret = String(b.ret || "").split("?")[0].split("#")[0];
    if (!/^https:\/\/[\w.-]+(\/[\w.\-]*)*\/?$/.test(ret) || ret.length > 180) ret = "https://secretovens.github.io/secret-ovens-app/order/";
    cf = cfApi_("post", "/orders", { order_id: id, order_amount: total, order_currency: "INR", customer_details: { customer_id: "c" + phone, customer_phone: phone, customer_name: name.slice(0, 40) }, order_meta: { return_url: ret + "?cfo=" + id, payment_methods: b.pm === "card" ? "cc,dc,ccc,nb" : "upi" }, order_note: "Secret Ovens " + id });
    if (!cf || !cf.payment_session_id) return { ok: false, error: "pay", msg: "Online payment could not start. Please try again." };
  } else if (pay === "rzp") {
    rz = rzpApi_("post", "/orders", { amount: total * 100, currency: "INR", receipt: id, payment_capture: 1, notes: { order: id, name: name, phone: phone } });
    if (!rz || !rz.id) return { ok: false, error: "pay", msg: "Card payment could not start. Please try UPI." };
  }
  const payTxt = pay === "cash" ? "Cash at counter" : pay === "rzp" ? "Online (not paid yet)" : "UPI (check app)";
  sh.appendRow([id, new Date(now), name, "'" + phone, mode, txt, total, "'" + String(b.utr || "").replace(/[^\w]/g, "").slice(0, 22), String(b.note || "").trim().slice(0, 120), pay === "rzp" ? "unpaid" : "new", now, "", "", "", prep, tok,
    JSON.stringify(lines.map(function (l) { return { id: l.id, n: l.n, vl: l.vl, p: l.p, q: l.q, note: l.note }; })), payTxt, rz ? rz.id : cf ? "cf:" + id : "",
    dl ? dl.addr : "", dl ? dl.km : "", dl ? dl.fee : "", dl ? dl.loc : "", pack || "", payAmt, offers, "'" + code, "", when || "", rew || ""]);
  const out = { ok: true, id: id, t: tok, prep: prep, total: total, payAmt: payAmt, code: code, fee: dl ? dl.fee : 0, pack: pack, km: dl ? dl.km : 0, rew: rew };
  if (rz) out.rzp = { key: getVal_(ROW.rzpId), order_id: rz.id, amount: total * 100 };
  if (cf) out.cf = { sid: cf.payment_session_id, mode: cfSandbox_() ? "sandbox" : "production" };
  return out;
}

// The restaurant POS calls this every ~20 seconds: heartbeat, menu/settings, status updates; gets new orders back.
function pos_(b) {
  const key = String(b.key || "");
  if (key.length < 16) return { ok: false, error: "key" };
  const saved = getVal_(ROW.key);
  if (!saved) setVal_(ROW.key, key);                  // first POS to connect is remembered
  else if (saved !== key) return { ok: false, error: "key", msg: "This inbox is connected to another POS. Clear the POS key in the Setup tab to reconnect." };
  setVal_(ROW.hb, Date.now());
  if (b.menu && b.menu.items) { setVal_(ROW.menu, JSON.stringify(b.menu)); setVal_(ROW.mv, b.menu.v || ""); }
  if (b.cfg) setVal_(ROW.cfg, JSON.stringify(b.cfg));
  const sh = ordSheet_(), n = sh.getLastRow(), done = [];
  if (n >= 2) {
    const from = Math.max(2, n - 600), rng = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length), rows = rng.getValues();
    const idx = {}; rows.forEach(function (r, i) { idx[String(r[C.id])] = i; });
    const conflicts = [];
    (b.ups || []).forEach(function (u) {
      const i = idx[String(u.id)]; if (i === undefined || STATUSES.indexOf(u.st) < 0) return;
      const r = from + i;
      // the customer cancelled before the restaurant's "accepted" arrived: keep the cancel, tell the POS
      if (String(rows[i][C.st]) === "cancelled" && (isCustCancel_(rows[i][C.reason]) || isAutoCancel_(rows[i][C.reason])) && u.st !== "cancelled") { conflicts.push(String(u.id)); done.push(String(u.id)); return; }
      const cur = String(rows[i][C.st]);
      if (u.st === "done" && cur !== "done") { try { if (cur === "out") logDelivery_(rows[i], "Counter (billing app)"); logCustomer_(rows[i]); } catch (e) {} }
      if (cur === "done" && (u.st === "out" || u.st === "done" || String(rows[i][C.reason]) === AUTO_CL)) { done.push(String(u.id)); return; }   // the rider already delivered it from his app
      if (u.rider !== undefined && String(u.rider) !== String(rows[i][C.rider] || "")) { sh.getRange(r, C.rider + 1).setValue(String(u.rider || "")); rows[i][C.rider] = String(u.rider || ""); }
      let reason = String(u.reason || "").slice(0, 120);
      if (u.st === "rejected" && /^Paid online/.test(String(rows[i][C.pay] || ""))) reason = (reason ? reason + " · " : "") + (rzpRefund_(sh, r) ? "refunded online ✓" : "refund due");   // a failed refund is marked and retried by the safety sweep   // restaurant declined a paid order → money back automatically
      sh.getRange(r, C.st + 1, 1, 5).setValues([[u.st, Date.now(), u.ready ? new Date(Number(u.ready)) : rows[i][C.ready] || "", reason, u.kot !== undefined && u.kot !== "" ? String(u.kot) : String(rows[i][C.kot] || "")]]);   // an update without ready time / token keeps the old ones
      rows[i][C.st] = u.st; done.push(String(u.id));
    });
    // UPI order whose money never arrived: cancel it by itself, so no food is cooked for it
    const waitMs = (Number((cfg_() || {}).payWait) || PAY_WAIT_MIN) * 60000;
    rows.forEach(function (r, i) { if (String(r[C.st]) === "new" && String(r[C.pay] || "").indexOf("UPI") === 0 && Date.now() - (Number(r[C.stAt]) || 0) > waitMs && Date.now() - (Number(r[C.stAt]) || 0) < 6 * 3600000) {
      sh.getRange(from + i, C.st + 1, 1, 4).setValues([["expired", Date.now(), "", "Payment not received — order cancelled"]]); rows[i][C.st] = "expired"; rows[i][C.stAt] = Date.now(); } });
    sweepRows_(sh, from, rows);
    let checks = 0;
    rows.forEach(function (r, i) { if (checks < 3 && String(r[C.st]) === "unpaid" && r[C.rzp] && Date.now() - (Number(r[C.stAt]) || 0) > 15000 && Date.now() - (Number(r[C.stAt]) || 0) < 3600000) { checks++; if (rzpCheck_(sh, from + i)) rows[i] = sh.getRange(from + i, 1, 1, ORD_HEADERS.length).getValues()[0]; } });
    const out = rows.filter(function (r) { return String(r[C.st]) === "new" && Date.now() - (Number(r[C.stAt]) || 0) < 6 * 3600000; }).map(function (r) { return rowObj_(r, true); });
    const cancels = rows.filter(function (r) { return String(r[C.st]) === "cancelled" && isCustCancel_(r[C.reason]) && Date.now() - (Number(r[C.stAt]) || 0) < 24 * 3600000; }).map(function (r) { return rowObj_(r, true); });
    const expired = rows.filter(function (r) { return (String(r[C.st]) === "expired" || (String(r[C.st]) === "cancelled" && isAutoCancel_(r[C.reason]))) && Date.now() - (Number(r[C.stAt]) || 0) < 24 * 3600000; }).map(function (r) { return String(r[C.id]); });
    const rdone = rows.filter(function (r) { return String(r[C.st]) === "done" && String(r[C.reason]).indexOf("Delivered by ") === 0 && Date.now() - (Number(r[C.stAt]) || 0) < 24 * 3600000; }).map(function (r) { return { id: String(r[C.id]), by: String(r[C.reason]).slice(13), at: Number(r[C.stAt]) || Date.now() }; });
    privacySweep_(sh);
    const autoRef = rows.filter(function (r) { return String(r[C.st]) === "cancelled" && isAutoCancel_(r[C.reason]) && Date.now() - (Number(r[C.stAt]) || 0) < 24 * 3600000; }).map(function (r) { return String(r[C.id]); });
    ownerChecks_(rows); todayMaybe_();
    let alerts = []; try { alerts = JSON.parse(CacheService.getScriptCache().get("alog") || "[]").filter(function (x) { return Date.now() - x.at < 2 * 3600000 && x.k !== "posoff"; }); } catch (e) { }
    return { ok: true, alerts: alerts, riders: ridersLive_(), rdone: rdone, rzp: !!gw_(), gw: gw_(), orders: out, cancels: cancels, expired: expired, autoRef: autoRef, conflicts: conflicts, done: done, menuV: getVal_(ROW.mv), now: Date.now() };
  }
  return { ok: true, riders: ridersLive_(), rdone: [], rzp: !!gw_(), gw: gw_(), orders: [], cancels: [], expired: [], conflicts: [], done: done, menuV: getVal_(ROW.mv), now: Date.now() };
}



// ---------------- owner phone alerts (31 Dec 2026) ----------------
// Free "ntfy" app on the owner's phone (Play Store / App Store) → subscribe to the topic in Setup B12.
// Sent with the web access the script already has (no new Google permission). Same alert at most once per 20 min.
// Alerts never carry a customer's name, number or address.
function alertTopic_() {
  let t = String(getVal_(ROW.alertTopic) || "").trim();
  if (!/^[A-Za-z0-9_-]{8,64}$/.test(t)) {
    t = "secret-ovens-" + Utilities.getUuid().replace(/-/g, "").slice(0, 12);
    try { const sh = setupSheet_(); if (!sh.getRange(12, 1).getValue()) sh.getRange(12, 1).setValue("Phone alerts — ntfy app topic (subscribe to this)"); } catch (e) { }
    setVal_(ROW.alertTopic, t);
  }
  return t;
}
function alert_(key, msg) {
  try {
    const c = CacheService.getScriptCache(); if (c.get("al_" + key)) return false; c.put("al_" + key, "1", 1200);
    try { const L = JSON.parse(c.get("alog") || "[]").filter(function (x) { return Date.now() - x.at < 2 * 3600000; }); L.push({ k: key, at: Date.now(), msg: String(msg).slice(0, 220) }); c.put("alog", JSON.stringify(L.slice(-15)), 21600); } catch (e) { }   // (31 Dec) shown inside the billing app too
    UrlFetchApp.fetch("https://ntfy.sh/" + alertTopic_(), { method: "post", payload: String(msg).slice(0, 300), headers: { Title: "Secret Ovens", Priority: "high", Tags: "rotating_light" }, muteHttpExceptions: true });
    try { setupSheet_().getRange(12, 3).setValue(Utilities.formatDate(new Date(), "Asia/Kolkata", "dd MMM HH:mm") + " · last alert: " + String(msg).slice(0, 120)); } catch (e) { }
    return true;
  } catch (e) { return false; }
}

// ---------------- "Today" tab (owner, 30 Dec 2026: "I can't see the orders in the sheet") ----------------
// Orders tab keeps every order at the BOTTOM. This tab is the easy view: today's orders, newest on top,
// in plain words. Rebuilt by itself at most once a minute while the billing app or the customer app is open.
const TODAY_SHEET = "Today";
const TODAY_HEADERS = ["Time", "Order no", "Customer", "Mobile", "Type", "Items", "Total ₹", "Payment", "Status", "Rider", "Delivery / pickup code"];
const ST_WORDS = { unpaid: "Waiting for payment", new: "NEW – accept in billing app", accepted: "Cooking", ready: "Ready", out: "Out for delivery", done: "Completed ✓", rejected: "Rejected (refunded)", cancelled: "Cancelled", expired: "Payment not received" };
function todayMaybe_(force) {
  const c = CacheService.getScriptCache(); if (!force && c.get("today")) return; c.put("today", "1", 55);
  try {
    const sh = ordSheet_(), n = sh.getLastRow(), today = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
    const rows = n >= 2 ? sh.getRange(Math.max(2, n - 400), 1, n - Math.max(2, n - 400) + 1, ORD_HEADERS.length).getValues() : [];
    const list = rows.filter(function (r) { const at = r[C.at] instanceof Date ? r[C.at] : new Date(Number(r[C.at]) || 0); return r[C.id] && Utilities.formatDate(at, "Asia/Kolkata", "yyyy-MM-dd") === today; }).reverse();
    let money = 0, live = 0, due = 0; list.forEach(function (r) { if (/refund due/.test(String(r[C.reason] || ""))) due++; });
    const out = list.map(function (r) {
      const s = String(r[C.st]), rd = r[C.rider] ? riderById_(String(r[C.rider])) : null, paid = s !== "unpaid" && s !== "expired";
      if (s === "done") money += Number(r[C.total]) || 0;
      if (["new", "accepted", "ready", "out"].indexOf(s) >= 0) live++;
      const at = r[C.at] instanceof Date ? r[C.at] : new Date(Number(r[C.at]) || 0);
      return [Utilities.formatDate(at, "Asia/Kolkata", "h:mm a"), String(r[C.id]), String(r[C.name]), String(r[C.phone]), String(r[C.mode]), String(r[C.items]).slice(0, 300), Number(r[C.total]) || 0,
        paid ? "Paid online ✓" : (s === "expired" ? "Not paid" : "Waiting"), (ST_WORDS[s] || s) + (r[C.reason] && /cancel|reject|refund|deliver/i.test(String(r[C.reason])) ? " · " + String(r[C.reason]).slice(0, 60) : ""),
        rd ? rd.name : (r[C.rider] ? String(r[C.rider]) : ""), String(r[C.code] || "")];
    });
    let t = ss_().getSheetByName(TODAY_SHEET);
    if (!t) { t = ss_().insertSheet(TODAY_SHEET, 0); }
    t.clear();
    t.getRange(1, 1).setValue("TODAY · " + Utilities.formatDate(new Date(), "Asia/Kolkata", "d MMM yyyy") + " · " + list.length + " orders · " + live + " running · ₹" + money + " completed · updated " + Utilities.formatDate(new Date(), "Asia/Kolkata", "h:mm a") + (due ? "  ⚠ " + due + " REFUND PENDING (retrying by itself)" : "") + "  (full record: Orders tab, newest at the bottom)").setFontWeight("bold").setFontColor("#0E3B2C");
    t.getRange(2, 1, 1, TODAY_HEADERS.length).setValues([TODAY_HEADERS]).setFontWeight("bold").setBackground("#0E3B2C").setFontColor("#F0D48A");
    if (out.length) t.getRange(3, 1, out.length, TODAY_HEADERS.length).setValues(out);
    t.setFrozenRows(2);
    // (31 Dec) Orders tab: show a warning before anyone edits/sorts it by hand (the apps still write to it)
    const P = PropertiesService.getScriptProperties();
    try { alertTopic_(); } catch (e3) { }   // makes Setup B12 (phone alerts topic) the first time
    if (!P.getProperty("ordProt")) { try { const os = ordSheet_(); if (!os.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) os.protect().setDescription("Written by the apps — please don't edit, sort or delete rows. Use the Today tab.").setWarningOnly(true); P.setProperty("ordProt", "1"); } catch (e2) { } }
  } catch (e) {}
}

// ---------------- privacy: keep customer details only as long as needed (DPDP Act 2023) ----------------
// After 90 days: address, map location and notes are wiped. After 365 days: name and mobile too,
// unless the customer ticked "Send me offers on WhatsApp". Item, amount and date stay for the accounts.
const PAY_WAIT_MIN = 20, KEEP_ADDR_DAYS = 90, KEEP_CONTACT_DAYS = 365;
function privacySweep_(sh) {
  const P = PropertiesService.getScriptProperties(), today = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
  if (P.getProperty("privacySweep") === today) return;
  P.setProperty("privacySweep", today);
  try { const cs = ss_().getSheetByName(CUST_SHEET), cn = cs ? cs.getLastRow() : 0;
    if (cn >= 2) cs.getRange(2, 1, cn - 1, CUST_HEADERS.length).getValues().forEach(function (r, i) {
      const age = (Date.now() - new Date(r[3]).getTime()) / 86400000;
      if (age > KEEP_CONTACT_DAYS && String(r[7]) !== "Yes" && String(r[0])) cs.getRange(i + 2, 1, 1, 2).setValues([["", "(removed)"]]);
    }); } catch (e) {}
  const n = sh.getLastRow(); if (n < 2) return;
  const rows = sh.getRange(2, 1, n - 1, ORD_HEADERS.length).getValues(), now = Date.now();
  rows.forEach(function (r, i) {
    const age = (now - new Date(r[C.at]).getTime()) / 86400000; if (!(age > KEEP_ADDR_DAYS)) return;
    if (r[C.addr] || r[C.loc] || r[C.note]) { sh.getRange(i + 2, C.addr + 1, 1, 1).setValue(""); sh.getRange(i + 2, C.loc + 1, 1, 1).setValue(""); sh.getRange(i + 2, C.note + 1, 1, 1).setValue(""); }
    if (age > KEEP_CONTACT_DAYS && String(r[C.offers]) !== "Yes" && String(r[C.phone])) sh.getRange(i + 2, C.name + 1, 1, 2).setValues([["(removed)", ""]]);
  });
}

// ---------------- Razorpay (cards + UPI, checked automatically) ----------------
// Put your Razorpay Key ID and Key Secret in the Setup tab (Razorpay Dashboard → Account & Settings → API Keys).
function rzpApi_(method, path, payload) {
  const id = getVal_(ROW.rzpId), sec = getVal_(ROW.rzpSecret);
  if (!id || !sec) return null;
  const opt = { method: method, muteHttpExceptions: true, headers: { Authorization: "Basic " + Utilities.base64Encode(id + ":" + sec) }, contentType: "application/json" };
  if (payload) opt.payload = JSON.stringify(payload);
  const res = UrlFetchApp.fetch("https://api.razorpay.com/v1" + path, opt);
  try { return JSON.parse(res.getContentText()); } catch (e) { return null; }
}
// automatic refund through Razorpay (online-paid orders only). Money goes back to the same UPI / card.
// owner (28 Dec 2026): refund % when the customer cancels while the food is cooking (not yet ready) — like Zomato/Swiggy, but kinder
function cookPct_(c) { const n = Number((c || {}).cookRefund); return isFinite(n) && String((c || {}).cookRefund) !== "" && (c || {}).cookRefund != null ? Math.min(100, Math.max(0, Math.round(n))) : 50; }
function rzpRefund_(sh, r, amt) {
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0], payId = String(row[C.utr] || "").replace(/^'/, "");
  if (amt === undefined) amt = Number(row[C.total]);
  if (!(amt > 0)) return false;
  if (String(row[C.rzp]).indexOf("cf:") === 0) return cfRefund_(row, amt);
  if (String(row[C.pay] || "").indexOf("Paid online") !== 0 || payId.indexOf("pay_") !== 0 || /refunded online/i.test(String(row[C.reason] || ""))) return false;
  const res = rzpApi_("post", "/payments/" + encodeURIComponent(payId) + "/refund", { amount: Math.round(amt * 100), speed: "optimum", notes: { order: String(row[C.id]) } }) || {};
  return !!res.id;
}
function hex_(bytes) { return bytes.map(function (b) { return ("0" + (b & 255).toString(16)).slice(-2); }).join(""); }
function markPaid_(sh, r, payId, method) {
  sh.getRange(r, C.st + 1, 1, 2).setValues([["new", Date.now()]]);
  sh.getRange(r, C.utr + 1).setValue("'" + payId);
  sh.getRange(r, C.pay + 1).setValue("Paid online ✓ " + (method === "card" ? "Card" : method === "upi" ? "UPI" : (method || "")));
}
// customer's phone sends the Razorpay result; the signature proves it is real
function rzpVerify_(b) {
  const sh = ordSheet_(), r = findRow_(sh, String(b.id || ""));
  if (!r) return { ok: false, error: "notfound" };
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
  if (String(row[C.tok]) !== String(b.t || "")) return { ok: false, error: "notfound" };
  if (String(row[C.st]) !== "unpaid") return { ok: true, already: true };
  const sec = getVal_(ROW.rzpSecret), oid = String(row[C.rzp]);
  if (String(b.order_id) !== oid) return { ok: false, error: "verify" };
  const sig = hex_(Utilities.computeHmacSha256Signature(oid + "|" + String(b.payment_id || ""), sec));
  if (sig !== String(b.signature || "")) return { ok: false, error: "verify", msg: "Payment could not be verified." };
  const p = rzpApi_("get", "/payments/" + encodeURIComponent(b.payment_id)) || {};
  markPaid_(sh, r, String(b.payment_id), p.method);
  return { ok: true };
}
// if the customer closed the page after paying, ask Razorpay directly
function rzpCheck_(sh, r) {
  const oid = String(sh.getRange(r, C.rzp + 1).getValue() || ""); if (!oid) return false;
  if (oid.indexOf("cf:") === 0) return cfCheck_(sh, r);
  const res = rzpApi_("get", "/orders/" + encodeURIComponent(oid) + "/payments");
  const paid = res && res.items ? res.items.filter(function (p) { return p.status === "captured" || p.status === "authorized"; })[0] : null;
  if (!paid) return false;
  markPaid_(sh, r, paid.id, paid.method);
  return true;
}

// ---------------- Cashfree (UPI, cards, net banking — checked with Cashfree's server) ----------------
// Put your Cashfree App ID and Secret Key in the Setup tab (Cashfree Dashboard → Developers → API Keys).
// Test keys (App ID starting with "TEST") talk to Cashfree's sandbox; live keys to the real gateway.
function cfSandbox_() { return /^TEST/i.test(getVal_(ROW.cfId)); }
function cfApi_(method, path, payload) {
  const id = getVal_(ROW.cfId), sec = getVal_(ROW.cfSecret);
  if (!id || !sec) return null;
  const opt = { method: method, muteHttpExceptions: true, contentType: "application/json", headers: { "x-client-id": id, "x-client-secret": sec, "x-api-version": "2023-08-01" } };
  if (payload) opt.payload = JSON.stringify(payload);
  const res = UrlFetchApp.fetch((cfSandbox_() ? "https://sandbox.cashfree.com/pg" : "https://api.cashfree.com/pg") + path, opt);
  try { return JSON.parse(res.getContentText()); } catch (e) { return null; }
}
// paid only if Cashfree itself says PAID for the full amount — the phone's word is never trusted
function cfCheck_(sh, r) {
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0], oid = String(row[C.rzp]).slice(3);
  if (!oid || String(row[C.st]) !== "unpaid") return false;
  const o = cfApi_("get", "/orders/" + encodeURIComponent(oid));
  if (!o || o.order_status !== "PAID" || Math.abs(Number(o.order_amount) - Number(row[C.total])) > 0.001) return false;
  const ps = cfApi_("get", "/orders/" + encodeURIComponent(oid) + "/payments") || [];
  const p = (Array.isArray(ps) ? ps : []).filter(function (x) { return x.payment_status === "SUCCESS"; })[0] || {};
  const grp = String(p.payment_group || "");
  markPaid_(sh, r, "cf_" + (p.cf_payment_id || oid), /upi/i.test(grp) ? "upi" : /card/i.test(grp) ? "card" : grp.replace(/_/g, " "));
  return true;
}
function cfVerify_(b) {
  const sh = ordSheet_(), r = findRow_(sh, String(b.id || ""));
  if (!r) return { ok: false, error: "notfound" };
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
  if (String(row[C.tok]) !== String(b.t || "")) return { ok: false, error: "notfound" };
  if (String(row[C.st]) !== "unpaid") return { ok: true, already: true, paid: String(row[C.st]) !== "cancelled" };
  return cfCheck_(sh, r) ? { ok: true, paid: true } : { ok: true, paid: false };
}
// automatic refund (restaurant declined / customer cancelled) — money goes back to the same UPI / card
function cfRefund_(row, amt) {
  if (String(row[C.pay] || "").indexOf("Paid online") !== 0 || /refunded online/i.test(String(row[C.reason] || ""))) return false;
  const oid = String(row[C.rzp]).slice(3);
  const res = cfApi_("post", "/orders/" + encodeURIComponent(oid) + "/refunds", { refund_amount: Math.round(Number(amt) * 100) / 100, refund_id: ("R" + oid).replace(/[^A-Za-z0-9]/g, "").slice(0, 40), refund_note: "Order " + oid + " refund", refund_speed: "STANDARD" }) || {};
  return !!(res && (res.cf_refund_id || res.refund_id || /already exist/i.test(String(res.message || ""))));   // a retry of a refund that already went through counts as done
}

// ---------------- customer cancels (only before the restaurant accepts) ----------------
function isCustCancel_(reason) { return String(reason || "").indexOf("Cancelled by customer") === 0; }
// ---- Safety net (owner 29 Dec 2026) ----
// 1) A paid order the restaurant never accepted → cancelled with a FULL refund after AUTO_REFUND_MIN (scheduled: 30 min before its time).
// 2) An order accepted but never finished → closed after AUTO_CLOSE_H hours, so the customer's app stops showing it as live.
const AUTO_REFUND_MIN = 10, AUTO_CLOSE_H = 4, AUTO_RF = "Restaurant did not accept in time — full refund", AUTO_CL = "Closed automatically";
function isAutoCancel_(reason) { return String(reason || "").indexOf(AUTO_RF) === 0; }
function sweepRows_(sh, from, rows) {
  const now = Date.now(), c = cfg_() || {}, wait = Math.min(30, Math.max(5, Number(c.autoRefundMin) || AUTO_REFUND_MIN)) * 60000; let n = 0;
  rows.forEach(function (r, i) {
    const st = String(r[C.st]), at = Number(r[C.stAt]) || 0, sched = Number(r[C.sched]) || 0;
    if (st === "new" && /^Paid online/.test(String(r[C.pay] || ""))) {
      const due = sched ? Math.max(at + wait, sched - 30 * 60000) : at + wait;
      if (now > due && now - at < 7 * 864e5) {
        const ok = rzpRefund_(sh, from + i);
        const why = AUTO_RF + " of ₹" + Math.round(Number(r[C.total]) || 0) + (ok ? " · refunded online ✓" : " · refund due");
        sh.getRange(from + i, C.st + 1, 1, 4).setValues([["cancelled", now, "", why]]); rows[i][C.st] = "cancelled"; rows[i][C.stAt] = now; rows[i][C.reason] = why; n++;
      }
    } else if ((st === "cancelled" || st === "rejected") && /refund due/.test(String(r[C.reason] || "")) && now - at < 3 * 864e5) {
      // (31 Dec) a refund that failed (e.g. not enough balance at Cashfree) is tried again every 10 min for 3 days; the owner is alerted
      const ck = CacheService.getScriptCache(), k = "rfx_" + r[C.id];
      if (!ck.get(k)) { ck.put(k, "1", 600);
        const m = String(r[C.reason]).match(/refund ₹(\d+(?:\.\d+)?) of/), amt = m ? Number(m[1]) : undefined;
        if (rzpRefund_(sh, from + i, amt)) { const why = String(r[C.reason]).replace(/refund due/, "refunded online ✓"); sh.getRange(from + i, C.reason + 1).setValue(why); rows[i][C.reason] = why; }
        else alert_("refund", "⚠ Refund for order " + r[C.id] + " (₹" + (amt || Number(r[C.total]) || 0) + ") is failing. Check Cashfree balance. It will retry by itself."); }
    } else if ((st === "accepted" || st === "ready" || st === "out") && now - at > AUTO_CLOSE_H * 3600000 && !(sched && sched > now - 3600000)) {
      sh.getRange(from + i, C.st + 1, 1, 4).setValues([["done", now, "", AUTO_CL]]); rows[i][C.st] = "done"; rows[i][C.stAt] = now; rows[i][C.reason] = AUTO_CL; n++;
    }
  });
  return n;
}

// owner alerts that need nobody to be watching (31 Dec): billing app off in opening hours; paid order waiting 3+ min
function ownerChecks_(rows) {
  try {
    const cfg = cfg_() || {}, now = Date.now(), hb = hb_();
    if (openNow_(cfg) && hb && now - hb > 5 * 60000) alert_("posoff", "⚠ Billing app is not connected since " + Utilities.formatDate(new Date(hb), "Asia/Kolkata", "h:mm a") + ". Customers see 'Not taking orders'. Open the billing app / check internet.");
    (rows || []).forEach(function (r) {
      if (String(r[C.st]) === "new" && /^Paid online/.test(String(r[C.pay] || "")) && !Number(r[C.sched]) && now - (Number(r[C.stAt]) || 0) > 3 * 60000 && now - (Number(r[C.stAt]) || 0) < 15 * 60000)
        alert_("wait_" + r[C.id], "🔔 Order " + r[C.id] + " (₹" + (Number(r[C.total]) || 0) + ") waiting " + Math.round((now - Number(r[C.stAt])) / 60000) + " min. Accept in the billing app — it is refunded by itself at 10 min.");
    });
  } catch (e) { }
}
// run from customer/rider reads too (not only when the billing app is online) — at most once a minute
function sweepMaybe_() {
  const c = CacheService.getScriptCache(); if (c.get("sweep")) return; c.put("sweep", "1", 60);
  const lock = LockService.getScriptLock(); if (!lock.tryLock(5000)) return;
  try { const sh = ordSheet_(), n = sh.getLastRow(); if (n < 2) return; const from = Math.max(2, n - 600), rows = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length).getValues(); sweepRows_(sh, from, rows); ownerChecks_(rows); todayMaybe_(); }
  catch (e) { } finally { lock.releaseLock(); }
}
function cancel_(b) {
  const sh = ordSheet_(), r = findRow_(sh, String(b.id || ""));
  if (!r) return { ok: false, error: "notfound" };
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
  if (String(row[C.tok]) !== String(b.t || "")) return { ok: false, error: "notfound" };
  const st = String(row[C.st]);
  if (st === "cancelled") return { ok: true, already: true };
  // owner (28 Dec 2026): before accept → full refund; while cooking (accepted, not ready) → part refund; ready / out / done → no cancel
  if (st !== "new" && st !== "unpaid" && st !== "accepted") return { ok: false, error: "late", msg: "Your food is ready, so the order can't be cancelled now. Please call us." };
  const online = String(row[C.pay] || "").indexOf("Paid online") === 0;
  if (st === "accepted") {
    if (!online) return { ok: false, error: "late", msg: "The kitchen has already started your order. Please call us." };
    const total = Number(row[C.total]) || 0, pct = cookPct_(cfg_()), amt = Math.round(total * pct) / 100;
    if (b.pct !== undefined && Number(b.pct) !== pct) return { ok: false, error: "changed", pct: pct, amt: amt, msg: "The refund for cancelling now is ₹" + amt + " (" + pct + "%). Please confirm again." };
    const auto2 = amt > 0 && rzpRefund_(sh, r, amt);
    sh.getRange(r, C.st + 1, 1, 4).setValues([["cancelled", Date.now(), "", "Cancelled by customer while cooking — refund ₹" + amt + " of ₹" + total + " (" + pct + "%)" + (amt > 0 ? (auto2 ? " — refunded online ✓" : " — refund due") : "")]]);
    return { ok: true, refund: amt > 0, auto: auto2, amt: amt, pct: pct };
  }
  const paid = st === "new" && String(row[C.pay] || "").indexOf("Cash") < 0;
  const auto = paid && rzpRefund_(sh, r);   // paid online → refund starts at once, no one has to do it by hand
  sh.getRange(r, C.st + 1, 1, 4).setValues([["cancelled", Date.now(), "", paid ? (auto ? "Cancelled by customer — refunded online ✓" : "Cancelled by customer — refund due") : "Cancelled by customer"]]);
  return { ok: true, refund: paid, auto: auto, amt: paid ? Number(row[C.total]) : 0, pct: 100 };
}

// ---------------- home delivery: distance and charge ----------------
// straight-line distance × 1.3 (roads are not straight), rounded up to 0.1 km
function roadKm_(a1, o1, a2, o2) {
  const R = 6371, t = Math.PI / 180, da = (a2 - a1) * t, dn = (o2 - o1) * t;
  const h = Math.sin(da / 2) * Math.sin(da / 2) + Math.cos(a1 * t) * Math.cos(a2 * t) * Math.sin(dn / 2) * Math.sin(dn / 2);
  return Math.ceil(2 * R * Math.asin(Math.sqrt(h)) * 1.3 * 10) / 10;
}
// fixed charge for the first few km, then a charge for every extra km (started km counts as a full km)
// (2 Jan, owner) home delivery is FREE (whole range) when the food total is ₹799 or more; billing app can set delivery.freeAbove later
function freeAbove_(D) { const v = Number((D || {}).freeAbove); return v > 0 ? v : 799; }
function deliveryFee_(D, km) {
  const baseKm = Number(D.baseKm) || 2, baseFee = Number(D.baseFee) || 0, perKm = Number(D.perKm) || 0;
  return Math.round(km <= baseKm ? baseFee : baseFee + Math.ceil(km - baseKm) * perKm);
}

// ============================================================
//  RIDER APP (docs/rider): our own delivery boys
//  Riders are added in the billing app (Settings → Delivery riders) with a 4-digit PIN.
//  Only a hash of the PIN reaches this sheet. A rider sees ONLY the orders the counter gave him,
//  and only while they are out for delivery. His location is kept only as "last seen"
//  (one point, overwritten), and only while his duty is ON.
// ============================================================
function ridersAll_() { return ((cfg_() || {}).riders || []).filter(function (r) { return r && r.id; }); }
function ridersCfg_() { return ((cfg_() || {}).riders || []).filter(function (r) { return r && r.id && r.on !== false; }); }
function riderById_(id) { return ridersCfg_().filter(function (r) { return String(r.id) === String(id); })[0] || null; }
function riderPos_(id) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("rpos_" + id) || "null"); } catch (e) { return null; } }
function ridersLive_() { return ridersCfg_().map(function (r) { const p = riderPos_(r.id) || {}; return { id: r.id, lat: p.lat || null, lng: p.lng || null, acc: p.acc || null, at: p.at || 0, duty: !!p.duty, seen: p.seen || 0, since: p.since || 0, sub: riderSub_(r.id) }; }); }
function riderSub_(id) { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("rsub_" + id) || "null"); } catch (e) { return null; } }
function sha256hex_(t) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8)); }
function riderAuth_(b) {
  const rd = riderById_(String(b.rid || "")); if (!rd) return null;
  const tok = PropertiesService.getScriptProperties().getProperty("rtok_" + rd.id);
  return tok && String(b.t || "") === tok ? rd : null;
}
function riderLogin_(b) {
  const P = PropertiesService.getScriptProperties(), phone = String(b.phone || "").replace(/\D/g, "").slice(-10), pin = String(b.pin || "");
  const rd = ridersCfg_().filter(function (r) { return String(r.phone || "").replace(/\D/g, "").slice(-10) === phone; })[0];
  if (!rd || !/^\d{4}$/.test(pin)) return { ok: false, error: "login", msg: "Wrong mobile number or PIN" };
  const fk = "rfail_" + rd.id, f = JSON.parse(P.getProperty(fk) || '{"n":0,"until":0}');
  if (f.until > Date.now()) return { ok: false, error: "locked", msg: "Too many wrong tries. Try after " + Math.ceil((f.until - Date.now()) / 60000) + " min, or ask the restaurant." };
  if (sha256hex_(rd.id + ":" + pin) !== String(rd.pinH || "")) {
    f.n++; if (f.n >= 5) { f.n = 0; f.until = Date.now() + 15 * 60000; }
    P.setProperty(fk, JSON.stringify(f));
    return { ok: false, error: "login", msg: "Wrong mobile number or PIN" };
  }
  P.deleteProperty(fk);
  return riderSession_(rd, false);
}
// "Use my current location" → area, city, state, PIN (Google Maps geocoder built into Apps Script; no key, no cost)
function geo_(b) {
  const lat = Number(b.lat), lng = Number(b.lng);
  if (!isFinite(lat) || !isFinite(lng) || lat < 6 || lat > 38 || lng < 68 || lng > 98) return { ok: false, error: "where", msg: "Location must be in India." };
  const c = CacheService.getScriptCache(), key = "geo_" + lat.toFixed(4) + "_" + lng.toFixed(4), hit = c.get(key); if (hit) return JSON.parse(hit);
  const g = Number(c.get("geo_rl") || 0); if (g >= 60) return { ok: false, error: "wait", msg: "Please try again in a minute." }; c.put("geo_rl", String(g + 1), 60);
  let res; try { res = Maps.newGeocoder().setLanguage("en").setRegion("in").reverseGeocode(lat, lng); } catch (e) { return { ok: false, error: "geo", msg: "Could not find your address. Please type it." }; }
  const list = (res && res.results) || []; if (!list.length) return { ok: false, error: "geo", msg: "Could not find your address. Please type it." };
  const pick = function (type) { for (let i = 0; i < list.length; i++) { const cs = list[i].address_components || []; for (let j = 0; j < cs.length; j++) if ((cs[j].types || []).indexOf(type) >= 0) return cs[j].long_name; } return ""; };
  const parts = [pick("premise"), pick("route"), pick("neighborhood"), pick("sublocality_level_2"), pick("sublocality_level_1")].filter(function (v, i, A) { return v && !/^unnamed/i.test(v) && A.indexOf(v) === i; });
  const city = pick("locality") || pick("administrative_area_level_3") || pick("administrative_area_level_2");
  const out = { ok: true, area: cleanTxt_(parts.join(", "), 120), city: cleanTxt_(city, 60), state: cleanTxt_(pick("administrative_area_level_1"), 40), pin: (pick("postal_code").match(/\d{6}/) || [""])[0], full: cleanTxt_(list[0].formatted_address || "", 200) };
  c.put(key, JSON.stringify(out), 21600); return out;
}
function riderSession_(rd, verified) {
  const P = PropertiesService.getScriptProperties();
  const tok = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  P.setProperty("rtok_" + rd.id, tok);   // one phone at a time: logging in on a new phone logs the old one out
  let m = {}; try { m = JSON.parse(P.getProperty("rmeta_" + rd.id) || "{}"); } catch (e) { }
  m.joined = m.joined || Date.now(); m.last = Date.now(); if (verified) m.ver = true; P.setProperty("rmeta_" + rd.id, JSON.stringify(m));
  const c = cfg_();
  return { ok: true, rid: rd.id, t: tok, name: rd.name, phone: String(rd.phone || "").replace(/\D/g, "").slice(-10), verified: !!m.ver, shop: { phone: c.phone || "", lat: c.lat || "", lng: c.lng || "", name: c.payee || "Secret Ovens" } };
}
// Rider login with OTP (owner 29 Dec 2026). Only mobiles the owner added in the billing app (Settings → Riders) can log in.
function riderByPhone_(phone) { return ridersCfg_().filter(function (r) { return String(r.phone || "").replace(/\D/g, "").slice(-10) === phone; })[0] || null; }
function riderOtpStart_(b) {
  const phone = String(b.phone || "").replace(/\D/g, "").slice(-10);
  if (!/^[6-9]\d{9}$/.test(phone)) return { ok: false, error: "phone", msg: "Enter a valid 10-digit mobile number." };
  if (!riderByPhone_(phone)) return { ok: false, error: "notrider", msg: "This number is not a rider of Secret Ovens. Ask the restaurant to add you." };
  return otpSend_(phone);   // {otp:false} when OTP is not set up → the app asks for the PIN instead
}
function riderOtpVerify_(b) {
  const phone = String(b.phone || "").replace(/\D/g, "").slice(-10), rd = riderByPhone_(phone);
  if (!rd) return { ok: false, error: "notrider", msg: "This number is not a rider of Secret Ovens. Ask the restaurant to add you." };
  if (!otpKeys_()) return { ok: false, error: "nootp", msg: "OTP is not set up. Log in with your PIN." };
  const ck = otpCheck_(phone, b.code); if (!ck.ok) return ck;
  return riderSession_(rd, true);
}
function riderLogout_(b) { const rd = riderAuth_(b); if (rd) PropertiesService.getScriptProperties().deleteProperty("rtok_" + rd.id); return { ok: true }; }
// Rider's own account: profile, numbers and delivery history (from the Deliveries tab, his rows only)
function riderMe_(b) {
  const rd = riderAuth_(b); if (!rd) return { ok: false, error: "auth" };
  const P = PropertiesService.getScriptProperties(), phone = String(rd.phone || "").replace(/\D/g, "").slice(-10);
  let m = {}; try { m = JSON.parse(P.getProperty("rmeta_" + rd.id) || "{}"); } catch (e) { }
  const sh = tab_(DLV_SHEET, DLV_HEADERS), n = sh.getLastRow(), mine = [];
  if (n >= 2) { const from = Math.max(2, n - 6000), v = sh.getRange(from, 1, n - from + 1, DLV_HEADERS.length).getValues();
    v.forEach(function (r) { if (String(r[4]).replace(/^'/, "").replace(/\D/g, "").slice(-10) !== phone) return;
      const at = r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime(); if (!isFinite(at)) return;
      mine.push({ at: at, id: String(r[1]).replace(/^'/, ""), kot: String(r[2] || ""), out: String(r[5] || ""), done: String(r[6] || ""), mins: Number(r[7]) || 0, km: Number(r[8]) || 0, by: String(r[11] || "") }); }); }
  mine.sort(function (a, b2) { return b2.at - a.at; });
  const ymd = function (t) { return Utilities.formatDate(new Date(t), "Asia/Kolkata", "yyyy-MM-dd"); }, today = ymd(Date.now()), now = Date.now();
  const st = { today: 0, week: 0, month: 0, all: mine.length, kmMonth: 0, minsAvg: 0 }; let ms = 0, mc = 0;
  mine.forEach(function (d) { const age = now - d.at; if (ymd(d.at) === today) st.today++; if (age < 7 * 864e5) st.week++;
    if (age < 30 * 864e5) { st.month++; st.kmMonth += d.km; if (d.mins > 0 && d.mins < 240) { ms += d.mins; mc++; } } });
  st.kmMonth = Math.round(st.kmMonth * 10) / 10; st.minsAvg = mc ? Math.round(ms / mc) : 0;
  // full details of each recent delivery: items, amounts, payment, area, times, rating. Customer mobile is never sent; name only as "Rahul S."
  const hist = mine.slice(0, 80), ids = {}; hist.forEach(function (d) { ids[d.id] = 1; });
  const os = ordSheet_(), on = os.getLastRow(), info = {};
  if (on >= 2 && hist.length) { const of = Math.max(2, on - 4000), ov = os.getRange(of, 1, on - of + 1, ORD_HEADERS.length).getValues();
    ov.forEach(function (r) { const id = String(r[C.id]); if (!ids[id]) return;
      const a = String(r[C.addr] || "").replace(/ · Deliver to: .+?\(\d{10}\)/, "").replace(/ · 📍.*$/, "").split(",").map(function (x) { return x.trim(); }).filter(Boolean);
      let items = []; try { items = JSON.parse(r[C.json] || "[]").map(function (i) { return { n: String(i.n || ""), vl: String(i.vl || ""), q: Number(i.q) || 0 }; }); } catch (e) { }
      const nm = String(r[C.name] || "").trim().split(/\s+/), pay = String(r[C.pay] || "");
      info[id] = { area: a.slice(-2).join(", ").slice(0, 60), items: items, n: items.reduce(function (s2, i) { return s2 + i.q; }, 0), amt: Number(r[C.total]) || 0, fee: Number(r[C.fee]) || 0,
        pack: Number(r[C.pack]) || 0, cash: /cash/i.test(pay), cust: nm[0] ? (nm[0] + (nm[1] ? " " + nm[1].charAt(0) + "." : "")).slice(0, 24) : "", placed: r[C.at] instanceof Date ? r[C.at].getTime() : 0, note: String(r[C.note] || "").slice(0, 120) }; });
    try { const rs = tab_("Ratings", RATE_HEADERS), rn = rs.getLastRow(); if (rn >= 2) rs.getRange(Math.max(2, rn - 3000), 2, rn - Math.max(2, rn - 3000) + 1, 3).getValues().forEach(function (x) { const id = String(x[0]); if (info[id]) { info[id].stars = Number(x[1]) || 0; info[id].tags = String(x[2] || "").slice(0, 80); } }); } catch (e) { } }
  let amtM = 0, feeM = 0;
  hist.forEach(function (d) { const x = info[d.id] || {}; d.area = x.area || ""; d.items = x.items || []; d.n = x.n || 0; d.amt = x.amt || 0; d.fee = x.fee || 0; d.pack = x.pack || 0; d.cash = !!x.cash; d.cust = x.cust || ""; d.placed = x.placed || 0; d.note = x.note || ""; d.stars = x.stars || 0; d.tags = x.tags || "";
    d.check = /code checked/.test(d.by) ? (d.by.match(/(\d+) m from door/) ? "code · " + d.by.match(/(\d+) m from door/)[1] + " m from door" : "code") : (d.by ? "restaurant" : ""); delete d.by;
    if (now - d.at < 30 * 864e5) { amtM += d.amt; feeM += d.fee; } });
  st.amtMonth = amtM; st.feeMonth = feeM;
  return { ok: true, me: { name: rd.name, phone: phone, verified: !!m.ver, joined: m.joined || 0, last: m.last || 0 }, stats: st, hist: hist };
}
function riderJobs_(rd) {
  const sh = ordSheet_(), n = sh.getLastRow(); if (n < 2) return { jobs: [], today: 0 };
  const from = Math.max(2, n - 400), rows = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length).getValues();
  const day = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd"); let today = 0;
  const jobs = [];
  rows.forEach(function (r) {
    if (String(r[C.rider]) !== String(rd.id)) return;
    const st = String(r[C.st]), at = Number(r[C.stAt]) || 0;
    if (st === "done" && Utilities.formatDate(new Date(at), "Asia/Kolkata", "yyyy-MM-dd") === day) today++;
    if (st !== "out" || Date.now() - at > 8 * 3600000) return;
    const addr = String(r[C.addr] || ""), m = addr.match(/ · Deliver to: (.+?) \((\d{10})\)/);
    let items = []; try { items = JSON.parse(r[C.json] || "[]").map(function (i) { return { n: i.n, vl: i.vl || "", q: i.q }; }); } catch (e) {}
    const pay = String(r[C.pay] || "");
    jobs.push({ id: String(r[C.id]), kot: String(r[C.kot] || ""), name: String(r[C.name]), phone: String(r[C.phone]).replace(/^'/, ""),
      to: m ? { name: m[1], phone: m[2] } : null, addr: addr.replace(/ · Deliver to: .+?\(\d{10}\)/, "").replace(/ · 📍 pin confirmed by customer/, ""),
      loc: String(r[C.loc] || ""), km: Number(r[C.km]) || 0, items: items, note: String(r[C.note] || ""), total: Number(r[C.total]) || 0,
      cash: /cash/i.test(pay) ? Number(r[C.total]) || 0 : 0, since: at, issue: (function () { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("riss_" + r[C.id]) || "null"); } catch (e) { return null; } })() });
  });
  return { jobs: jobs, today: today };
}
function riderSync_(b) {
  const rd = riderAuth_(b); if (!rd) return { ok: false, error: "auth" };
  const P = PropertiesService.getScriptProperties(), old = riderPos_(rd.id) || {}, duty = b.duty === true, since = duty ? (old.duty && old.since ? old.since : Date.now()) : 0;   // when his duty started: first come, first served
  const lat = Number(b.lat), lng = Number(b.lng), good = duty && isFinite(lat) && isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && (lat !== 0 || lng !== 0);
  P.setProperty("rpos_" + rd.id, JSON.stringify(good ? { lat: Math.round(lat * 1e5) / 1e5, lng: Math.round(lng * 1e5) / 1e5, acc: Math.round(Number(b.acc) || 0), at: Date.now(), duty: true, seen: Date.now(), since: since }
    : { lat: duty ? old.lat || null : null, lng: duty ? old.lng || null : null, acc: duty ? old.acc || null : null, at: duty ? old.at || 0 : 0, duty: duty, seen: Date.now(), since: since }));   // duty OFF = location removed
  if (b.sub) { try { const sb = typeof b.sub === "string" ? JSON.parse(b.sub) : b.sub;   // his phone's push address (for order alerts when the app is closed)
    if (sb && /^https:\/\//.test(sb.endpoint || "") && sb.keys && sb.keys.p256dh && sb.keys.auth && JSON.stringify(sb).length < 1500) P.setProperty("rsub_" + rd.id, JSON.stringify({ endpoint: sb.endpoint, keys: { p256dh: sb.keys.p256dh, auth: sb.keys.auth } })); } catch (e) {} }
  const j = riderJobs_(rd), c = cfg_();
  // (31 Dec) "Picked up" never lost: the phone re-sends the orders it picked (a tap made without internet), and once
  // the rider is 300 m+ from the restaurant with an order, the order counts as picked up even if he forgot to tap
  const want = Array.isArray(b.picked) ? b.picked.map(String) : [], sla = Number(c.lat), slo = Number(c.lng);
  const away = good && sla && slo && roadKm_(lat, lng, sla, slo) / 1.3 > 0.3 && (Number(b.acc) || 0) < 150;
  j.jobs.forEach(function (x) {
    if (P.getProperty("rpk_" + x.id)) { x.picked = true; return; }
    if (want.indexOf(String(x.id)) >= 0 || away) { P.setProperty("rpk_" + x.id, String(Date.now())); x.picked = true; }
  });
  return { ok: true, vapid: c.vapid || "", name: rd.name, jobs: j.jobs, today: j.today, live: Date.now() - hb_() < LIVE_MS, shop: { phone: c.phone || "", lat: c.lat || "", lng: c.lng || "" }, now: Date.now() };
}
function riderDone_(b) {
  const rd = riderAuth_(b); if (!rd) return { ok: false, error: "auth" };
  const sh = ordSheet_(), r = findRow_(sh, String(b.id || ""));
  if (!r) return { ok: false, error: "notfound", msg: "Order not found" };
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
  if (String(row[C.rider]) !== String(rd.id)) return { ok: false, error: "notyours", msg: "This order is not given to you" };
  if (String(row[C.st]) === "done") return { ok: true, already: true };
  if (String(row[C.st]) !== "out") return { ok: false, error: "state", msg: "This order is not out for delivery any more. Call the restaurant." };
  const P = PropertiesService.getScriptProperties(), ck = "rcode_" + row[C.id], tries = Number(P.getProperty(ck) || 0);
  if (tries >= 5) return { ok: false, error: "locked", msg: "Too many wrong codes. Call the restaurant." };
  const want = String(row[C.code] || "").replace(/^'/, "");
  if (!/^\d{4}$/.test(want)) return { ok: false, error: "nocode", msg: "This order has no delivery code. Call the restaurant." };
  if (String(b.code || "") !== want) { P.setProperty(ck, String(tries + 1)); return { ok: false, error: "code", msg: "Wrong code. Ask the customer again.", left: 4 - tries }; }
  // the rider must be at the customer's place (checked with his phone's location, when we have it)
  const home = String(row[C.loc] || "").match(/(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)/), la = Number(b.lat), lo = Number(b.lng);
  let far = null;
  if (home && isFinite(la) && isFinite(lo) && (la || lo)) far = roadKm_(la, lo, Number(home[1]), Number(home[2])) / 1.3;
  // (31 Dec) the code is right but he is away from the customer's map pin: the pin is often wrong — let him confirm, record it, tell the owner
  if (far !== null && far > 3) return { ok: false, error: "far", msg: "Code is correct, but you are " + far.toFixed(1) + " km from the customer's map pin. That is too far — call the restaurant." };
  if (far !== null && far > 0.5 && !b.force) return { ok: false, error: "far", codeOk: true, km: Math.round(far * 10) / 10, msg: "Code is correct, but you are " + far.toFixed(1) + " km from the customer's map pin. If the customer is with you, tap 'Deliver anyway'." };
  P.deleteProperty(ck); P.deleteProperty("riss_" + row[C.id]);
  const pinOff = far !== null && far > 0.5;
  sh.getRange(r, C.st + 1, 1, 4).setValues([["done", Date.now(), row[C.ready] || "", "Delivered by " + String(rd.name).slice(0, 40) + (pinOff ? " · " + far.toFixed(1) + " km from map pin (rider confirmed)" : "")]]);
  if (pinOff) alert_("pin_" + row[C.id], "ℹ Order " + row[C.id] + " delivered by " + rd.name + " " + far.toFixed(1) + " km away from the customer's map pin (code was correct).");
  try { logDelivery_(row, "Rider app (code checked" + (far === null ? ", no location" : ", " + Math.round(far * 1000) + " m from " + (pinOff ? "map pin — rider confirmed" : "door")) + ")"); logCustomer_(row); } catch (e) {}
  return { ok: true };
}


// (31 Dec) rider can't hand over: customer not answering / wrong address / refused. Order stays "out";
// the customer's app asks them to call, the owner gets an alert and decides in the billing app. why "" clears it.
const ISSUE_WHY = { noanswer: "Customer is not answering the phone", address: "Can't find the address", refused: "Customer refused the order" };
function riderIssue_(b) {
  const rd = riderAuth_(b); if (!rd) return { ok: false, error: "auth" };
  const sh = ordSheet_(), r = findRow_(sh, String(b.id || "")); if (!r) return { ok: false, error: "notfound" };
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
  if (String(row[C.rider]) !== String(rd.id)) return { ok: false, error: "notyours", msg: "This order is not given to you" };
  if (String(row[C.st]) !== "out") return { ok: false, error: "state", msg: "This order is not out for delivery any more." };
  const P = PropertiesService.getScriptProperties(), k = "riss_" + row[C.id];
  if (!b.why) { P.deleteProperty(k); return { ok: true, cleared: true }; }
  const why = ISSUE_WHY[b.why]; if (!why) return { ok: false, error: "why" };
  P.setProperty(k, JSON.stringify({ why: b.why, text: why, at: Date.now(), rider: rd.name }));
  alert_("iss_" + row[C.id] + b.why, "🛵 " + rd.name + " at order " + row[C.id] + ": " + why + ". Call the customer, then close or cancel the order in the billing app.");
  return { ok: true };
}

// ============================================================
//  RECORDS (owner, 20 Dec 2026: "keep all the records")
//  Deliveries tab: one row for every home delivery — rider, times, minutes, km, amount.
//  Customers tab: one row per customer mobile — name, first/last order, number of orders, total spent.
//  Orders tab (above) keeps every order. Privacy rules (DPDP Act) still apply: customer name/mobile
//  are cleared after 365 days without an order unless they said yes to WhatsApp offers.
// ============================================================
const DLV_SHEET = "Deliveries", CUST_SHEET = "Customers";
const DLV_HEADERS = ["Date", "Order no", "Token", "Rider", "Rider mobile", "Out at", "Delivered at", "Minutes taken", "Distance km", "Order ₹", "Delivery fee ₹", "Marked by"];
const CUST_HEADERS = ["Mobile", "Name", "First order", "Last order", "Orders", "Total spent ₹", "Last way", "WhatsApp offers"];
function tab_(name, headers) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#0E3B2C").setFontColor("#F0D48A"); sh.setFrozenRows(1); }
  return sh;
}
function logDelivery_(row, by) {
  const rd = ridersAll_().filter(function (x) { return String(x.id) === String(row[C.rider] || ""); })[0], out = Number(row[C.stAt]) || Date.now(), now = Date.now();
  tab_(DLV_SHEET, DLV_HEADERS).appendRow([new Date(now), "'" + String(row[C.id]), String(row[C.kot] || ""), rd ? rd.name : "(no rider app)", rd ? "'" + rd.phone : "",
    Utilities.formatDate(new Date(out), "Asia/Kolkata", "HH:mm"), Utilities.formatDate(new Date(now), "Asia/Kolkata", "HH:mm"), Math.max(0, Math.round((now - out) / 60000)),
    Number(row[C.km]) || "", Number(row[C.total]) || 0, Number(row[C.fee]) || 0, by]);
}
// ---------------- ratings (customer rates a completed order once) ----------------
const RATE_HEADERS = ["Date", "Order no", "Stars", "Liked / issues", "Comment", "Name", "Mobile", "Order ₹"];
const RATE_TAGS = ["Tasty", "Hot & fresh", "Good packing", "Value for money", "Quick", "Cold food", "Late", "Less quantity", "Wrong / missing item", "Too spicy", "Too oily"];
function rate_(b) {
  const sh = ordSheet_(), r = findRow_(sh, String(b.id || ""));
  if (!r) return { ok: false, error: "notfound" };
  const row = sh.getRange(r, 1, 1, ORD_HEADERS.length).getValues()[0];
  if (String(row[C.tok]) !== String(b.t || "")) return { ok: false, error: "notfound" };
  if (String(row[C.st]) !== "done") return { ok: false, error: "notdone", msg: "You can rate once the order is completed." };
  const stars = Math.round(Number(b.stars));
  if (!(stars >= 1 && stars <= 5)) return { ok: false, error: "stars", msg: "Please choose 1 to 5 stars." };
  const tags = (Array.isArray(b.tags) ? b.tags : []).map(String).filter(function (x) { return RATE_TAGS.indexOf(x) >= 0; }).slice(0, 6);
  const text = String(b.text || "").replace(/[\u0000-\u001f<>]/g, " ").replace(/^[=+\-@]+/, "").trim().slice(0, 300);
  const props = PropertiesService.getScriptProperties(), k = "rate_" + String(row[C.id]);
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    if (props.getProperty(k)) return { ok: true, already: true };
    props.setProperty(k, String(stars));
    tab_("Ratings", RATE_HEADERS).appendRow([new Date(), String(row[C.id]), stars, tags.join(", "), text, String(row[C.name]), "'" + String(row[C.phone]).replace(/^'/, ""), Number(row[C.total]) || 0]);
  } finally { lock.releaseLock(); }
  return { ok: true };
}
// ---------------- customer accounts: mobile login (OTP the first time on a phone), profile, saved addresses ----------------
// OTP is sent by Message Central VerifyNow when its Customer ID + key are in the Setup tab (rows 10–11).
// Until then a customer can still log in with name + mobile, but the account is marked "not verified".
const ACC_SHEET = "Accounts";
const ACC_HEADERS = ["Mobile", "Name", "Email", "Joined", "Last login", "Verified", "Sessions", "Saved addresses", "Status"];
const A = { phone: 0, name: 1, email: 2, joined: 3, last: 4, ver: 5, sess: 6, addrs: 7, st: 8 };
function accSheet_() { const sh = tab_(ACC_SHEET, ACC_HEADERS); sh.getRange("A:A").setNumberFormat("@"); return sh; }
function accFind_(phone) { const sh = accSheet_(), n = sh.getLastRow(); if (n < 2) return 0; const v = sh.getRange(2, 1, n - 1, 1).getValues(); for (let i = 0; i < v.length; i++) if (String(v[i][0]).replace(/^'/, "") === phone) return i + 2; return 0; }
function accRow_(r) { const v = accSheet_().getRange(r, 1, 1, ACC_HEADERS.length).getValues()[0]; let ad = []; try { ad = JSON.parse(v[A.addrs] || "[]"); } catch (e) { } return { r: r, phone: String(v[A.phone]).replace(/^'/, ""), name: String(v[A.name] || ""), email: String(v[A.email] || ""), ver: String(v[A.ver]) === "Yes", sess: String(v[A.sess] || ""), addrs: ad, st: String(v[A.st] || "") }; }
function pubUser_(u) { return { phone: u.phone, name: u.name, email: u.email, verified: u.ver, addrs: u.addrs }; }
function sessUser_(tok) {
  tok = String(tok || ""); if (!/^[A-Za-z0-9_-]{30,80}$/.test(tok)) return null;
  const h = sha256hex_("sess:" + tok), c = CacheService.getScriptCache(), ph = c.get("sess_" + h);
  const r = ph ? accFind_(ph) : 0; if (r) { const u = accRow_(r); if (u.sess.indexOf(h) >= 0 && u.st !== "deleted") return u; }
  const sh = accSheet_(), n = sh.getLastRow(); if (n < 2) return null;
  const v = sh.getRange(2, 1, n - 1, A.sess + 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][A.sess] || "").indexOf(h) >= 0) { const u = accRow_(i + 2); if (u.st === "deleted") return null; c.put("sess_" + h, u.phone, 21600); return u; }
  return null;
}
function otpNote_(msg) { try { setupSheet_().getRange(10, 3).setValue(Utilities.formatDate(new Date(), "Asia/Kolkata", "dd MMM HH:mm") + " · " + String(msg).replace(/[A-Za-z0-9_\-]{40,}/g, "[hidden]").slice(0, 300)); } catch (e) { } }
function otpKeys_() { const id = String(getVal_(ROW.otpId) || "").trim(), k = String(getVal_(ROW.otpKey) || "").trim(); return id && k ? { id: id, key: k } : null; }
function mcToken_(K) {
  // B11 can hold either the console's "Auth Token" (API Credentials → Generate Auth Token; long, starts with eyJ) — used as is —
  // or the account password, which is exchanged for a token.
  if (/^eyJ[\w-]+\.[\w-]+\.[\w-]+$/.test(K.key) || K.key.length > 60) return K.key;
  const c = CacheService.getScriptCache(), t = c.get("mc_tok"); if (t) return t;
  const res = UrlFetchApp.fetch("https://cpaas.messagecentral.com/auth/v1/authentication/token?customerId=" + encodeURIComponent(K.id) + "&key=" + encodeURIComponent(Utilities.base64Encode(K.key)) + "&scope=NEW&country=91", { method: "get", muteHttpExceptions: true });
  let j = {}; try { j = JSON.parse(res.getContentText()); } catch (e) { }
  const tok = j.token || j.authToken || (j.data && (j.data.token || j.data.authToken)); if (tok) c.put("mc_tok", tok, 3 * 3600);
  else otpNote_("Token failed · HTTP " + res.getResponseCode() + " · " + (j.message || j.error || "") + " · code " + (j.responseCode || "") + " → check B10 (Customer ID) and B11 (key/password)");
  return tok || null;
}
function authStart_(b) {
  const phone = String(b.phone || "").replace(/\D/g, "").slice(-10);
  if (!/^[6-9]\d{9}$/.test(phone)) return { ok: false, error: "phone", msg: "Enter a valid 10-digit mobile number." };
  if (!otpKeys_()) { alert_("otpoff", "⚠ Customer login is OFF: OTP keys (Setup B10/B11) are empty. Fill them now."); return { ok: false, error: "otpoff", msg: "Login is not available right now. Please call " + ((cfg_() || {}).phone || "7678490341") + " to order." }; }
  return otpSend_(phone);
}
function otpSend_(phone) {
  const K = otpKeys_(); if (!K) return { ok: true, otp: false };
  const c = CacheService.getScriptCache(), rk = "otp_rl_" + phone, n = Number(c.get(rk) || 0);
  if (n >= 3) return { ok: false, error: "wait", msg: "Too many OTP requests. Please try again in 10 minutes." };
  const g = Number(c.get("otp_rl_all") || 0); if (g >= 40) return { ok: false, error: "wait", msg: "Please try again in a minute." };
  const dk = "otp_d_" + phone, dn = Number(c.get(dk) || 0), da = Number(c.get("otp_d_all") || 0);
  if (dn >= 8) return { ok: false, error: "wait", msg: "Too many OTP requests for this number today. Please call us." };
  if (da >= 400) { alert_("otpcap", "⚠ 400 OTPs sent in 6 hours — someone may be misusing login. OTP paused for 6 h."); return { ok: false, error: "wait", msg: "Login is busy right now. Please try again later or call us." }; }
  c.put(rk, String(n + 1), 600); c.put("otp_rl_all", String(g + 1), 60); c.put(dk, String(dn + 1), 21600); c.put("otp_d_all", String(da + 1), 21600);
  const tok = mcToken_(K); if (!tok) return { ok: false, error: "otp", msg: "Could not send OTP right now. Please try again." };
  const res = UrlFetchApp.fetch("https://cpaas.messagecentral.com/verification/v3/send?countryCode=91&flowType=SMS&otpLength=4&mobileNumber=" + phone, { method: "post", headers: { authToken: tok }, muteHttpExceptions: true });
  let j = {}; try { j = JSON.parse(res.getContentText()); } catch (e) { }
  const d = j.data || j, vid = d.verificationId || d.verficationId;
  if (!vid) { alert_("otpfail", "⚠ OTP SMS not going (HTTP " + res.getResponseCode() + "). Customers cannot log in. Check Message Central balance / token."); otpNote_("Send failed · HTTP " + res.getResponseCode() + " · " + (j.message || "") + " · code " + (j.responseCode || "")); if (res.getResponseCode() === 401) c.remove("mc_tok"); return { ok: false, error: "otp", msg: "Could not send OTP right now. Please try again." }; }
  c.put("otp_" + phone, JSON.stringify({ vid: String(vid), tries: 0 }), 600); otpNote_("OK · last OTP sent");
  return { ok: true, otp: true, len: 4, wait: 30 };
}
function authVerify_(b) {
  const phone = String(b.phone || "").replace(/\D/g, "").slice(-10);
  if (!/^[6-9]\d{9}$/.test(phone)) return { ok: false, error: "phone", msg: "Enter a valid 10-digit mobile number." };
  const ck = otpCheck_(phone, b.code); if (!ck.ok) return ck; const verified = ck.verified;
  return accLogin_(phone, verified);
}
function otpCheck_(phone, codeIn) {   // → {ok:true, verified} | error. verified=false only when no OTP keys are set
  const K = otpKeys_(); let verified = false;
  if (!K) return { ok: false, error: "otpoff", msg: "Login is not available right now. Please call us to order." };   // (31 Dec) never log in without an OTP
  if (K) {
    const c = CacheService.getScriptCache(), raw = c.get("otp_" + phone); if (!raw) return { ok: false, error: "expired", msg: "OTP expired. Tap Resend." };
    const o = JSON.parse(raw); if (o.tries >= 5) { c.remove("otp_" + phone); return { ok: false, error: "expired", msg: "Too many wrong tries. Tap Resend for a new OTP." }; }
    const code = String(codeIn || "").replace(/\D/g, ""); if (!/^\d{4,8}$/.test(code)) return { ok: false, error: "code", msg: "Enter the OTP." };
    const tok = mcToken_(K); if (!tok) return { ok: false, error: "otp", msg: "Could not check the OTP right now. Please try again." };
    const res = UrlFetchApp.fetch("https://cpaas.messagecentral.com/verification/v3/validateOtp?verificationId=" + encodeURIComponent(o.vid) + "&code=" + code, { method: "get", headers: { authToken: tok }, muteHttpExceptions: true });
    let j = {}; try { j = JSON.parse(res.getContentText()); } catch (e) { }
    const d = j.data || j;
    if (d.verificationStatus !== "VERIFICATION_COMPLETED") { o.tries++; c.put("otp_" + phone, JSON.stringify(o), 600); return { ok: false, error: "code", msg: Number(j.responseCode) === 705 ? "OTP expired. Tap Resend." : "Wrong OTP. Please check and try again." }; }
    c.remove("otp_" + phone); verified = true;
  }
  return { ok: true, verified: verified };
}
function accLogin_(phone, verified) {
  const lk = LockService.getScriptLock(); try { lk.waitLock(20000); } catch (e) { return { ok: false, error: "busy", msg: "Please try again." }; }
  try {
  const sh = accSheet_(); let r = accFind_(phone);
  if (!r) { sh.appendRow(["'" + phone, "", "", new Date(), new Date(), verified ? "Yes" : "No", "", "[]", ""]); r = sh.getLastRow(); }
  const u = accRow_(r);
  const tok = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "").slice(0, 16), h = sha256hex_("sess:" + tok);
  const sess = [h].concat(u.sess ? u.sess.split(",").filter(Boolean) : []).slice(0, 3).join(",");   // up to 3 phones logged in
  sh.getRange(r, A.last + 1, 1, 3).setValues([[new Date(), verified || u.ver ? "Yes" : "No", sess]]);
  if (u.st === "deleted") sh.getRange(r, A.st + 1).setValue("");
  u.ver = verified || u.ver; u.st = "";
  return { ok: true, tok: tok, user: pubUser_(u), isNew: !u.name };
  } finally { lk.releaseLock(); }
}
function me_(b) { const u = sessUser_(b.tok); return u ? { ok: true, user: pubUser_(u) } : { ok: false, error: "login" }; }
const cleanTxt_ = (t, n) => String(t || "").replace(/[\u0000-\u001f<>]/g, " ").replace(/^[=+\-@]+/, "").replace(/\s+/g, " ").trim().slice(0, n);
function meSave_(b) {
  const u = sessUser_(b.tok); if (!u) return { ok: false, error: "login" };
  const name = cleanTxt_(b.name, 40), email = cleanTxt_(b.email, 80).toLowerCase();
  if (!/^[\p{L} .'-]{2,40}$/u.test(name)) return { ok: false, error: "name", msg: "Please enter your name (letters only)." };
  if (email && !/^[^\s@]+@[^\s@]+\.[a-z]{2,}$/i.test(email)) return { ok: false, error: "email", msg: "Please enter a valid email or leave it empty." };
  let addrs = u.addrs;
  if (Array.isArray(b.addrs)) {
    addrs = b.addrs.slice(0, 6).map(function (a) { a = a || {}; const lat = Number(a.lat), lng = Number(a.lng);
      return { id: cleanTxt_(a.id, 12) || Utilities.getUuid().slice(0, 8), lbl: ["Home", "Work", "Other"].indexOf(a.lbl) >= 0 ? a.lbl : "Other", house: cleanTxt_(a.house, 80), area: cleanTxt_(a.area, 120), landmark: cleanTxt_(a.landmark, 80), city: cleanTxt_(a.city, 60), state: cleanTxt_(a.state, 40), pin: (String(a.pin || "").match(/^\d{6}$/) || [""])[0], lat: lat >= 6 && lat <= 38 ? lat : "", lng: lng >= 68 && lng <= 98 ? lng : "" }; })
      .filter(function (a) { return a.house.length >= 2 && a.area.length >= 3; });
  }
  accSheet_().getRange(u.r, A.name + 1, 1, 2).setValues([[name, email]]);
  accSheet_().getRange(u.r, A.addrs + 1).setValue(JSON.stringify(addrs));
  u.name = name; u.email = email; u.addrs = addrs; return { ok: true, user: pubUser_(u) };
}
// all orders of this mobile number (so My Orders works on any phone the customer logs in on)
function meOrders_(b) {
  sweepMaybe_();
  const u = sessUser_(b.tok); if (!u) return { ok: false, error: "login" };
  const sh = ordSheet_(), n = sh.getLastRow(); if (n < 2) return { ok: true, orders: [], reward: rewardInfo_(u.phone) };
  const from = Math.max(2, n - 3000), rows = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length).getValues(), out = [];
  for (let i = rows.length - 1; i >= 0 && out.length < 40; i--) { const r = rows[i]; if (String(r[C.phone]).replace(/^'/, "") !== u.phone) continue; if (String(r[C.st]) === "unpaid" && Date.now() - (Number(r[C.stAt]) || 0) > 15 * 60000) continue;
    let items = []; try { items = JSON.parse(r[C.json] || "[]").map(function (l) { return { n: l.n, vl: l.vl, q: l.q, p: l.p }; }); } catch (e) { }
    out.push({ id: String(r[C.id]), t: String(r[C.tok]), at: r[C.at] instanceof Date ? r[C.at].getTime() : Number(r[C.at]) || 0, total: Number(r[C.total]) || 0, st: String(r[C.st]), mode: /delivery/i.test(r[C.mode]) ? "delivery" : /rider/i.test(r[C.mode]) ? "rider" : "self", pay: /cash/i.test(r[C.pay]) ? "cash" : "rzp", fee: Number(r[C.fee]) || 0, pack: Number(r[C.pack]) || 0, addr: String(r[C.addr] || ""), when: Number(r[C.sched]) || 0, rew: Number(r[C.rew]) || 0, code: /^(accepted|ready|out)$/.test(String(r[C.st])) ? String(r[C.code] || "").replace(/^'/, "") : "", items: items }); }
  return { ok: true, orders: out, reward: rewardInfo_(u.phone) };
}
function logout_(b) { const u = sessUser_(b.tok); if (!u) return { ok: true }; const h = sha256hex_("sess:" + String(b.tok)); accSheet_().getRange(u.r, A.sess + 1).setValue(u.sess.split(",").filter(function (x) { return x && x !== h; }).join(",")); CacheService.getScriptCache().remove("sess_" + h); return { ok: true }; }
// "Delete my account" (privacy law): name, email, addresses and logins are wiped; past orders stay for tax records
function meDelete_(b) { const u = sessUser_(b.tok); if (!u) return { ok: false, error: "login" }; accSheet_().getRange(u.r, A.name + 1, 1, 8).setValues([["(deleted)", "", "", "", "No", "", "[]", "deleted"]]); return { ok: true }; }
// "goes well with": dishes customers actually order together (last ~1500 paid orders), refreshed every 6 h
function pairs_() {
  const c = CacheService.getScriptCache(), hit = c.get("pairs_v1"); if (hit) { try { return JSON.parse(hit); } catch (e) { } }
  const out = {};
  try {
    const sh = ordSheet_(), n = sh.getLastRow();
    if (n >= 2) {
      const from = Math.max(2, n - 1500), rows = sh.getRange(from, 1, n - from + 1, ORD_HEADERS.length).getValues(), cnt = {};
      rows.forEach(function (r) { if (["unpaid", "cancelled", "expired", "rejected"].indexOf(String(r[C.st])) >= 0) return;
        let ids = []; try { ids = JSON.parse(r[C.json] || "[]").map(function (l) { return String(l.id || ""); }).filter(Boolean); } catch (e) { }
        ids = ids.filter(function (x, i) { return ids.indexOf(x) === i; }).slice(0, 12);
        ids.forEach(function (a) { ids.forEach(function (b2) { if (a !== b2) { cnt[a] = cnt[a] || {}; cnt[a][b2] = (cnt[a][b2] || 0) + 1; } }); }); });
      Object.keys(cnt).forEach(function (a) { const top = Object.keys(cnt[a]).filter(function (b2) { return cnt[a][b2] >= 2; }).sort(function (x, y) { return cnt[a][y] - cnt[a][x]; }).slice(0, 5); if (top.length) out[a] = top; });
    }
  } catch (e) { }
  try { c.put("pairs_v1", JSON.stringify(out), 21600); } catch (e) { }
  return out;
}
function logCustomer_(row) {
  const phone = String(row[C.phone] || "").replace(/\D/g, "").slice(-10); if (!/^\d{10}$/.test(phone)) return;
  const sh = tab_(CUST_SHEET, CUST_HEADERS), n = sh.getLastRow(), amt = Number(row[C.total]) || 0, mode = String(row[C.mode] || ""), offers = String(row[C.offers] || "No");
  if (n >= 2) {
    const ph = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ph.length; i++) if (String(ph[i][0]).replace(/\D/g, "") === phone) {
      const r = i + 2, cur = sh.getRange(r, 1, 1, CUST_HEADERS.length).getValues()[0];
      sh.getRange(r, 2, 1, 7).setValues([[String(row[C.name]), cur[2], new Date(), (Number(cur[4]) || 0) + 1, (Number(cur[5]) || 0) + amt, mode, offers === "Yes" ? "Yes" : cur[7] || "No"]]);
      return;
    }
  }
  sh.appendRow(["'" + phone, String(row[C.name]), new Date(), new Date(), 1, amt, mode, offers]);
}
