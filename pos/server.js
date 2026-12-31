/*
 * Secret Ovens POS — local server
 * Runs on the counter laptop. Laptop, tablets and phones on the restaurant Wi-Fi open it in a browser.
 * Uses only Node.js built-in modules (no internet / npm install needed).
 *
 * Start:  node server.js      (or double-click START-Windows.bat)
 */
'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');
const net = require('net');
const crypto = require('crypto');
const { execFile } = require('child_process');

const PORT = Number(process.env.PORT) || 8080;
const ROOT = __dirname;
const DATA = path.join(ROOT, 'data');
const BACKUPS = path.join(DATA, 'backups');
const ARCHIVE = path.join(DATA, 'archive');
const F_DB = path.join(DATA, 'db.json');
const F_AUTH = path.join(DATA, 'auth.json');
const F_PRN = path.join(DATA, 'printers.json');
for (const d of [DATA, BACKUPS, ARCHIVE]) fs.mkdirSync(d, { recursive: true });

/* ---------------- file helpers (atomic writes so a power cut never corrupts data) ---------------- */
function readJSON(f, def) { try { return JSON.parse(fs.readFileSync(f, 'utf8')); } catch (e) { return def; } }
function writeJSON(f, obj) {
  const tmp = f + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(obj));
  try { fs.renameSync(tmp, f); } catch (e) { fs.copyFileSync(tmp, f); fs.unlinkSync(tmp); }
}
const pad2 = n => String(n).padStart(2, '0');
const dkey = t => { const d = new Date(t); return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()); };
const sha = s => crypto.createHash('sha256').update('secret-ovens::' + s).digest('hex');

/* ---------------- state ---------------- */
let db = readJSON(F_DB, null);           // { version, data } — data is created by the app on first start
/* v2.33: North Indian roti combos come with Baby Naan + Baby Lachcha Parantha (owner's request, applied once) */
if (db && db.data && db.data.settings && !db.data.settings.migBabyBread) {
  const sw = t => String(t || '').replace(/\b(Butter |Plain )?Naan\b/g, 'Baby Naan').replace(/\bLa[a-z]*ch[a-z]* Para[a-z]*tha\b/gi, 'Baby Lachcha Parantha').replace(/Baby Baby /g, 'Baby ');
  for (const it of db.data.menu || []) {
    if (it.deleted || !/roti combo/i.test(it.name + ' ' + (it.sec || ''))) continue;
    for (const e of it.extras || []) e.name = sw(e.name);
    it.note = sw(it.note);
  }
  db.data.settings.migBabyBread = true; db.version++; writeJSON(F_DB, db);
}
// v2.4: customer bill prints only on request, no office copy (owner's choice) — applied once to existing data
/* v2.13: cold drinks ₹10 / ₹20 / ₹40 and water bottle ₹10 / ₹20 (owner's request, applied once) */
if (db && db.data && db.data.settings && !db.data.settings.migDrinks) {
  const m = db.data.menu = db.data.menu || [];
  const put = (name, vs) => { const it = m.find(x => x.name === name && !x.deleted); if (it) it.variants = vs; else m.push({ id: Date.now().toString(36) + Math.random().toString(36).slice(2, 7), cat: 'Drinks', sec: 'Cold Drinks & Water', name, note: '', station: 'CH', variants: vs, extras: [], available: true, deleted: false }); };
  put('Cold Drink', [{ label: '₹10', price: 10 }, { label: '₹20', price: 20 }, { label: '₹40', price: 40 }]);
  put('Water Bottle', [{ label: '₹10', price: 10 }, { label: '₹20', price: 20 }]);
  db.data.settings.migDrinks = true; db.version++; writeJSON(F_DB, db);
}
if (db && db.data && db.data.settings && db.data.settings.billOnAsk === undefined) { db.data.settings.billOnAsk = true; db.data.settings.officeCopy = false; db.version++; writeJSON(F_DB, db); }
let auth = readJSON(F_AUTH, null);
if (!auth) { auth = { pins: { owner: sha('1111'), counter: sha('2222') }, pinsDefault: true }; }
if (!auth.pins.staff) { auth.pins.staff = sha('3333'); auth.pinsDefault = true; } /* v2.12: Staffing login */
writeJSON(F_AUTH, auth);
const DEFAULT_PINS = { owner: '1111', counter: '2222', staff: '3333' };
const isOwnerRole = r => r === 'owner' || r === 'partner';
let printers = readJSON(F_PRN, null);
if (!printers) {
  printers = {
    1: { name: 'Billing counter', mode: 'preview', ip: '', port: 9100, share: '', width: 48 },
    2: { name: 'North Indian kitchen', mode: 'preview', ip: '', port: 9100, share: '', width: 48 },
    3: { name: 'Chinese section', mode: 'preview', ip: '', port: 9100, share: '', width: 48 },
    4: { name: 'Tandoor (chaap + roti)', mode: 'preview', ip: '', port: 9100, share: '', width: 48 }
  };
  writeJSON(F_PRN, printers);
}

/* sessions: token -> { role, created, last } */
const sessions = new Map();
const OWNER_IDLE_MS = 15 * 60 * 1000, SESSION_MAX_MS = 16 * 60 * 60 * 1000;
const fails = new Map(); // ip -> { n, until }
function lockedFor(ip) { const f = fails.get(ip); return f && f.until > Date.now() ? Math.ceil((f.until - Date.now()) / 1000) : 0; }
/* each lockout doubles: 1 min, 2, 4 … up to 1 hour, so guessing a code is not possible */
function failed(ip) { const f = fails.get(ip) || { n: 0, until: 0, level: 0 }; f.n++; if (f.n >= 5) { f.until = Date.now() + Math.min(3600000, 60000 * 2 ** f.level); f.level++; f.n = 0; } fails.set(ip, f); return f.until > Date.now(); }
const isLoop = a => a === '127.0.0.1' || a === '::1' || a === '::ffff:127.0.0.1';
/* requests through the internet link (Cloudflare tunnel) carry the visitor's real address */
function clientInfo(req) { const raw = req.socket.remoteAddress || ''; const cf = req.headers['cf-connecting-ip']; return cf && isLoop(raw) ? { ip: 'net:' + cf, remote: true } : { ip: raw, remote: false }; }
function getSession(req) {
  const t = req.headers['x-token']; if (!t) return null;
  const s = sessions.get(t); if (!s) return null;
  const now = Date.now();
  if (now - s.created > SESSION_MAX_MS || (isOwnerRole(s.role) && now - s.last > OWNER_IDLE_MS)) { sessions.delete(t); return null; }
  s.last = now; return s;
}

/* server-side audit (security events that must not depend on the browser) */
const pendingAudit = [];
function audit(role, action, detail, alert) { pendingAudit.push({ at: Date.now(), role, action, detail, alert: !!alert }); }
function flushAudit() {
  if (!db || !pendingAudit.length) return;
  db.data.audit = db.data.audit || [];
  db.data.audit.push(...pendingAudit.splice(0));
  db.version++; persist();
}

/* ---------------- persistence, archive, backups ---------------- */
const ACTIVE_DAYS = 3;          // orders older than this move to data/archive (keeps the app fast for years)
const AUDIT_KEEP = 3000;
function persist() {
  const d = db.data; let changed = false;
  // archive finished orders older than ACTIVE_DAYS
  const cutoff = Date.now() - ACTIVE_DAYS * 86400000;
  const keep = [], move = {};
  for (const o of d.orders || []) {
    const t = o.paidAt || (o.cancel && o.cancel.at) || o.createdAt;
    if (o.status !== 'open' && t < cutoff) (move[dkey(t)] = move[dkey(t)] || []).push(o); else keep.push(o);
  }
  for (const day in move) {
    const f = path.join(ARCHIVE, 'orders-' + day + '.json');
    const old = readJSON(f, []); const ids = new Set(old.map(o => o.id));
    writeJSON(f, old.concat(move[day].filter(o => !ids.has(o.id))));
  }
  if (keep.length !== (d.orders || []).length) changed = true;
  d.orders = keep;
  if (d.audit && d.audit.length > AUDIT_KEEP) {
    changed = true;
    const extra = d.audit.splice(0, d.audit.length - AUDIT_KEEP);
    const f = path.join(ARCHIVE, 'audit-' + dkey(Date.now()).slice(0, 7) + '.jsonl');
    fs.appendFileSync(f, extra.map(a => JSON.stringify(a)).join('\n') + '\n');
  }
  if (changed) db.version++;
  writeJSON(F_DB, db);
  cloudDirty = true;
  // one backup per day (kept 60 days)
  const bf = path.join(BACKUPS, 'db-' + dkey(Date.now()) + '.json');
  if (!fs.existsSync(bf)) {
    try { fs.copyFileSync(F_DB, bf); } catch (e) {}
    try { const all = fs.readdirSync(BACKUPS).filter(f => f.startsWith('db-')).sort(); while (all.length > 60) fs.unlinkSync(path.join(BACKUPS, all.shift())); } catch (e) {}
  }
  return changed;
}
setInterval(() => { try { if (db) persist(); } catch (e) { console.error(e); } }, 60 * 60 * 1000);
/* ---------------- CLOUD BACKUP: copy everything into the Google Drive for desktop folder ----------------
   Google Drive for desktop (signed in with the restaurant's Gmail) uploads that folder to the cloud by itself.
   No password or Google login is ever stored in this app. */
const F_CLOUD = path.join(DATA, 'cloud.json');
let cloud = readJSON(F_CLOUD, { folder: '', lastOk: 0, lastError: '', lastErrorAt: 0, lastAlertAt: 0 });
let cloudDirty = true, cloudBusy = false;
function cloudCandidates() {
  const out = [], home = os.homedir();
  if (process.platform === 'win32') for (const L of 'DEFGHIJKLMNOPQRSTUVWXYZ') out.push(L + ':\\My Drive');
  out.push(path.join(home, 'Google Drive', 'My Drive'), path.join(home, 'My Drive'), path.join(home, 'Google Drive'));
  try { const cs = path.join(home, 'Library', 'CloudStorage'); for (const d of fs.readdirSync(cs)) if (d.startsWith('GoogleDrive')) out.push(path.join(cs, d, 'My Drive')); } catch (e) {}
  return out.filter(p => { try { return fs.statSync(p).isDirectory(); } catch (e) { return false; } });
}
const csvq = v => { const s = String(v == null ? '' : v); return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; };
const csv = rows => '﻿' + rows.map(r => r.map(csvq).join(',')).join('\r\n') + '\r\n';
const TYPE_NAMES = { dine: 'Dine-in', take: 'Takeaway', zomato: 'Zomato', carpack: 'Car - Pack', careat: 'Car - Eat', swiggy: 'Swiggy', own: 'Own App' };
function orderNet(o) { const sub = (o.lines || []).reduce((s, l) => s + l.price * l.qty, 0); const disc = Math.round(sub * (o.discountPct || 0) / 100); return { sub, disc, net: sub - disc }; }
function ordersOfDay(day) {
  const seen = new Set(), out = [];
  for (const o of [...(db ? db.data.orders : []), ...readJSON(path.join(ARCHIVE, 'orders-' + day + '.json'), [])]) if (!seen.has(o.id)) { seen.add(o.id); out.push(o); }
  return out.filter(o => o.billNo && o.paidAt && dkey(o.paidAt) === day);
}
/* v2.37: most-ordered dishes of the last 30 days (for the "⭐ Popular" section on the billing screen), cached 30 min */
let popCache = { at: 0, items: [] };
function popularItems() {
  if (Date.now() - popCache.at < 30 * 60000 && popCache.items.length) return popCache.items;
  const cnt = {};
  for (let i = 0; i < 30; i++) for (const o of ordersOfDay(dkey(Date.now() - i * 86400000))) {
    if (o.status === 'cancelled') continue;
    for (const l of o.lines || []) { if (!l.itemId) continue; const c = cnt[l.itemId] = cnt[l.itemId] || { id: l.itemId, q: 0 }; c.q += Number(l.qty) || 0; }
  }
  popCache = { at: Date.now(), items: Object.values(cnt).sort((a, b) => b.q - a.q).slice(0, 60) };
  return popCache.items;
}
function writeFileSafe(f, text) { fs.mkdirSync(path.dirname(f), { recursive: true }); const t = f + '.tmp'; fs.writeFileSync(t, text); try { fs.renameSync(t, f); } catch (e) { fs.copyFileSync(t, f); fs.unlinkSync(t); } }
function billsCSV(day) {
  const rows = [['Bill no', 'Date', 'Time', 'Order', 'Table', 'KOT', 'Items', 'Subtotal', 'Discount %', 'Discount', 'Net amount', 'Cash', 'UPI', 'Card', 'Zomato', 'Swiggy', 'Status', 'Cancel reason', 'Customer mobile']];
  for (const o of ordersOfDay(day).sort((a, b) => a.billNo - b.billNo)) {
    const t = orderNet(o), pm = {}; (o.payments || []).forEach(p => pm[p.mode] = (pm[p.mode] || 0) + p.amount);
    const d = new Date(o.paidAt);
    rows.push([o.billNo, day, String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'), TYPE_NAMES[o.type] || o.type, o.table || '', o.kot, (o.lines || []).map(l => l.qty + ' x ' + l.name).join('; '), t.sub, o.discountPct || 0, t.disc, t.net,
      pm.Cash || 0, pm.UPI || 0, pm.Card || 0, pm.Zomato || 0, pm.Swiggy || 0, o.status === 'paid' ? 'Paid' : 'Cancelled', o.cancel ? o.cancel.reason : '', o.phone || '']);
  }
  return csv(rows);
}
function daySummaryRow(day) {
  const os2 = ordersOfDay(day), paid = os2.filter(o => o.status === 'paid'), pm = {};
  paid.forEach(o => (o.payments || []).forEach(p => pm[p.mode] = (pm[p.mode] || 0) + p.amount));
  const net = paid.reduce((s, o) => s + orderNet(o).net, 0), disc = paid.reduce((s, o) => s + orderNet(o).disc, 0);
  const dd = (db.data.days || {})[day] || {}, op = dd.opening ? dd.opening.amount + (dd.opening.adjust || []).reduce((s, a) => s + a.amount, 0) : '';
  const mv = dd.moves || [], cin = mv.filter(m => m.type === 'in').reduce((s, m) => s + m.amount, 0), cout = mv.filter(m => m.type === 'out').reduce((s, m) => s + m.amount, 0);
  const cl = (db.data.closings || []).filter(c => c.date === day).slice(-1)[0];
  return [day, paid.length, net, pm.Cash || 0, pm.UPI || 0, pm.Card || 0, pm.Zomato || 0, pm.Swiggy || 0, disc, os2.filter(o => o.status === 'cancelled').length, op, cin, cout, cl ? cl.expected : '', cl ? cl.counted : '', cl ? cl.diff : '', cl && cl.handover != null ? cl.handover : '', cl && cl.keep != null ? cl.keep : ''];
}
function monthCSV(ym) {
  const rows = [['Date', 'Bills', 'Net sales', 'Cash', 'UPI', 'Card', 'Zomato', 'Swiggy', 'Discounts', 'Cancelled bills', 'Opening cash', 'Cash in', 'Cash out', 'Expected cash', 'Counted cash', 'Short(-)/Extra(+)', 'Handed to owner', 'Left for next day']];
  const [y, m] = ym.split('-').map(Number), last = new Date(y, m, 0).getDate(), todayK = dkey(Date.now());
  const tot = new Array(10).fill(0);
  for (let i = 1; i <= last; i++) { const day = ym + '-' + String(i).padStart(2, '0'); if (day > todayK) break; const r = daySummaryRow(day); if (!r[1] && r[10] === '') continue; rows.push(r); for (let k = 1; k <= 9; k++) tot[k] += Number(r[k]) || 0; }
  rows.push(['TOTAL', ...tot.slice(1)]);
  return csv(rows);
}
function cloudSync(force) {
  if (!db || !cloud.folder || cloudBusy || (!cloudDirty && !force)) return { ok: !cloud.lastError, skipped: true };
  cloudBusy = true;
  try {
    if (!fs.statSync(cloud.folder).isDirectory()) throw new Error('Folder not found');
    const base = path.join(cloud.folder, 'SecretOvens'), today = dkey(Date.now()), ym = today.slice(0, 7);
    writeFileSafe(path.join(base, 'live', 'db.json'), JSON.stringify(db));
    writeFileSafe(path.join(base, 'backups', ym, 'db-' + today + '.json'), JSON.stringify(db));
    for (const f of fs.readdirSync(ARCHIVE)) { const src = path.join(ARCHIVE, f), dst = path.join(base, 'archive', f); let need = true; try { need = fs.statSync(dst).size !== fs.statSync(src).size; } catch (e) {} if (need) { fs.mkdirSync(path.dirname(dst), { recursive: true }); fs.copyFileSync(src, dst); } }
    const y = dkey(Date.now() - 86400000);
    writeFileSafe(path.join(base, 'reports', ym, 'bills-' + today + '.csv'), billsCSV(today));
    writeFileSafe(path.join(base, 'reports', y.slice(0, 7), 'bills-' + y + '.csv'), billsCSV(y));
    writeFileSafe(path.join(base, 'reports', ym, 'month-summary-' + ym + '.csv'), monthCSV(ym));
    if (y.slice(0, 7) !== ym) writeFileSafe(path.join(base, 'reports', y.slice(0, 7), 'month-summary-' + y.slice(0, 7) + '.csv'), monthCSV(y.slice(0, 7)));
    writeFileSafe(path.join(base, 'README.txt'), 'Secret Ovens POS - cloud copy\r\n\r\nreports\\  : open the .csv files in Google Sheets or Excel (daily bills, monthly summary).\r\nbackups\\  : one full backup per day. To restore: Owner > Settings > Devices & backup > Restore from file > choose a db-....json\r\nlive\\db.json : the latest full data (updated every few minutes).\r\narchive\\  : older orders.\r\n\r\nDo not edit these files by hand.\r\nLast updated: ' + new Date().toLocaleString('en-IN') + '\r\n');
    cloud.lastOk = Date.now(); cloud.lastError = ''; cloudDirty = false;
    writeJSON(F_CLOUD, cloud); return { ok: true };
  } catch (e) {
    cloud.lastError = e.message; cloud.lastErrorAt = Date.now();
    if (Date.now() - (cloud.lastAlertAt || 0) > 3600000) { cloud.lastAlertAt = Date.now(); audit('system', 'cloud_failed', 'Google Drive backup failed: ' + e.message + ' (folder: ' + cloud.folder + ')', true); setTimeout(flushAudit, 10); }
    writeJSON(F_CLOUD, cloud); return { ok: false, error: e.message };
  } finally { cloudBusy = false; }
}
setInterval(() => { try { cloudSync(false); } catch (e) {} }, 5 * 60 * 1000);
setTimeout(() => { try { cloudSync(true); } catch (e) {} }, 15000);


/* ---------------- security rules for the counter login ----------------
   The counter can take orders and bills, but cannot change settings, prices, menu,
   paid/cancelled bills, cash closings already submitted, or delete any log entry. */
const J = x => JSON.stringify(x);
function validate(role, oldD, newD) {
  if (!oldD) return ['owner', 'partner', 'counter', 'staff'].includes(role) ? null : 'Not allowed';
  // nobody can delete or rewrite the activity log
  const oa = oldD.audit || [], na = newD.audit || [];
  if (na.length < oa.length || J(na.slice(0, oa.length)) !== J(oa)) return 'Activity log cannot be changed';
  // sequences only go up
  if ((newD.seq.kot | 0) < (oldD.seq.kot | 0) || (newD.seq.bill | 0) < (oldD.seq.bill | 0)) return 'Bill numbers cannot go back';
  // finished orders cannot be edited (except add-on counter / owner cancelling a bill)
  const nmap = new Map((newD.orders || []).map(o => [o.id, o]));
  for (const o of oldD.orders || []) {
    const n = nmap.get(o.id);
    if (!n) { if (o.status === 'open' && !(o.lines || []).some(l => l.sentAt)) continue; return 'Orders cannot be deleted'; }
    if (o.status === 'paid' || o.status === 'cancelled') {
      const a = { ...o, kotCount: 0 }, b = { ...n, kotCount: 0 };
      if (isOwnerRole(role) && o.status === 'paid' && n.status === 'cancelled') { b.status = 'paid'; delete b.cancel; delete a.cancel; }
      if (!o.handedAt) { delete b.handedAt; delete b.handedBy; } // marking a parcel 'handed over' once is allowed
      if (!o.deliveredAt) { delete b.deliveredAt; delete b.deliveredBy; } // v2.36: marking a home delivery 'delivered' once is allowed
      if (!o.deliveredAt && a.web && b.web) { a.web = { ...a.web }; b.web = { ...b.web }; for (const k of ['rider', 'riderName', 'riderAt', 'riderAuto', 'manualRider']) { delete a.web[k]; delete b.web[k]; } } // v2.42: choosing / changing the delivery rider is allowed until delivered
      const noServe = l => { const c = { ...l }; delete c.servedAt; return c; }; a.lines = (a.lines || []).map(noServe); b.lines = (b.lines || []).map(noServe); // ticking served/ready is allowed
      if (J(a) !== J(b)) return 'A finished bill cannot be edited';
    }
  }
  if (isOwnerRole(role)) return null;
  /* v2.12 staffing: attendance (att), advances (adv), salary payments (salPaid), staff list (staff) */
  const STAFF_KEYS = ['staff', 'att', 'adv', 'salPaid'];
  const stripStaff = d => { const c = { ...d }; for (const k of STAFF_KEYS) delete c[k]; delete c.audit; return c; };
  const appendOnly = (a, b) => { a = a || []; b = b || []; return b.length >= a.length && J(b.slice(0, a.length)) === J(a); };
  if (role === 'staff') {
    if (J(stripStaff(oldD)) !== J(stripStaff(newD))) return 'The Staffing login can only change attendance, advances and staff';
    const os = new Map((oldD.staff || []).map(x => [x.id, x])), ns = new Set((newD.staff || []).map(x => x.id));
    for (const id of os.keys()) if (!ns.has(id)) return 'Staff cannot be deleted';
    for (const x of newD.staff || []) { const o = os.get(x.id); if (o && Number(o.salary) !== Number(x.salary)) return 'Only the owner can change a salary'; }
    if (!appendOnly(oldD.adv, newD.adv)) return 'Advances cannot be changed or deleted (ask the owner)';
    if (!appendOnly(oldD.salPaid, newD.salPaid)) return 'Salary payments cannot be changed';
    return null;
  }
  // counter-only rules
  for (const k of STAFF_KEYS) if (J(oldD[k] || null) !== J(newD[k] || null)) return 'Only the Owner or Staffing login can change staff records';
  if (J(oldD.settings) !== J(newD.settings)) return 'Only the owner can change settings';
  const om = oldD.menu || [], nm = newD.menu || [];
  if (om.length !== nm.length) return 'Only the owner can change the menu';
  for (let i = 0; i < om.length; i++) if (J({ ...om[i], available: 0 }) !== J({ ...nm[i], available: 0 })) return 'Only the owner can change the menu';
  const oc = oldD.closings || [], nc = newD.closings || [];
  if (nc.length < oc.length || J(nc.slice(0, oc.length)) !== J(oc)) return 'Submitted cash counts cannot be changed';
  for (const o of oldD.orders || []) { const n = nmap.get(o.id); if (n && o.status === 'paid' && n.status !== 'paid') return 'Only the owner can cancel a paid bill'; }
  const od = oldD.days || {}, nd = newD.days || {};
    for (const k of Object.keys(od)) {
    const x = od[k], y = nd[k]; if (!y) return 'Cash records cannot be deleted';
    /* v2.6: opening cash of any day can be entered or changed (every change is in the activity log) */
    const xm = x.moves || [], ym = y.moves || []; if (ym.length < xm.length || J(ym.slice(0, xm.length)) !== J(xm)) return 'Cash in/out entries cannot be changed';
  }
  return null;
}

/* ---------------- ESC/POS printing ---------------- */
const ESC = '\x1b', GS = '\x1d';
const asc = s => String(s == null ? '' : s).replace(/₹/g, 'Rs.').replace(/[–—·]/g, '-').replace(/[^\x20-\x7e\n]/g, '');
function wrap(text, w) { const out = []; for (const para of asc(text).split('\n')) { let line = ''; for (const word of para.split(' ')) { if ((line + ' ' + word).trim().length > w) { if (line) out.push(line); line = word.length > w ? word.slice(0, w) : word; } else line = (line + ' ' + word).trim(); } out.push(line); } return out; }
function lr(l, r, w) { l = asc(l); r = asc(r); const space = w - r.length - 1; if (l.length > space) l = l.slice(0, space); return l + ' '.repeat(Math.max(1, w - l.length - r.length)) + r; }
/* v2.30: small pictures on the KOT — order type (bike / car / phone) and a bag next to PACK. Drawn here (1-bit), printed as raster (GS v 0). */
const KICONS = {
car: [
'......##########........',
'.....#....#.....#.......',
'....#.....#......#......',
'...#......#.......#.....',
'..#.......#........####.',
'.######################.',
'########################',
'##..####################',
'##..####################',
'########################',
'#####....#######....####',
'.###.####.#####.####.##.',
'....######.....######...',
'....######.....######...',
'.....####.......####....',
],
bike: [
'..................###...',
'...................#....',
'...................#....',
'..................##....',
'.#######.........##.....',
'.#######........###.....',
'...###.........####.....',
'...############.###.....',
'..##################....',
'.####################...',
'.#####..........#####...',
'..####..........####....',
'.######........######...',
'##....##......##....##..',
'#..##..#......#..##..#..',
'#..##..#......#..##..#..',
'##....##......##....##..',
'.######........######...',
],
bag: [
'......######......',
'.....##....##.....',
'....##......##....',
'....#........#....',
'..##############..',
'..##############..',
'..###.######.###..',
'..##############..',
'..##############..',
'..##############..',
'..##############..',
'..##############..',
'..##############..',
'...############...',
],
phone: [
'..##########..',
'.############.',
'.##........##.',
'.##........##.',
'.##........##.',
'.##........##.',
'.##........##.',
'.##........##.',
'.##........##.',
'.##........##.',
'.############.',
'.#####..#####.',
'.############.',
'..##########..',
],
};
const KFONT = {P:['####.','#...#','#...#','####.','#....','#....','#....'],A:['.###.','#...#','#...#','#####','#...#','#...#','#...#'],C:['.####','#....','#....','#....','#....','#....','.####'],K:['#...#','#..#.','#.#..','##...','#.#..','#..#.','#...#'],' ':['.....','.....','.....','.....','.....','.....','.....']};
function grid(rows, sc){ const h = rows.length, w = rows[0].length, out = []; for (let y = 0; y < h * sc; y++){ let r = ''; for (let x = 0; x < w * sc; x++) r += rows[Math.floor(y / sc)][Math.floor(x / sc)] === '#' ? '#' : '.'; out.push(r); } return out; }
function hcat(parts, gap){ const h = Math.max(...parts.map(p => p.length)), out = []; for (let y = 0; y < h; y++){ out.push(parts.map(p => { const off = Math.floor((h - p.length) / 2), r = p[y - off]; return r || '.'.repeat(p[0].length); }).join('.'.repeat(gap))); } return out; }
function textRows(t, sc){ return hcat(t.split('').map(c => grid(KFONT[c] || KFONT[' '], sc)), sc); }
function raster(rows, align){ const w0 = rows[0].length, w = Math.ceil(w0 / 8) * 8, bpr = w / 8, h = rows.length, buf = Buffer.alloc(bpr * h);
  rows.forEach((r, y) => { for (let x = 0; x < w0; x++) if (r[x] === '#') buf[y * bpr + (x >> 3)] |= 0x80 >> (x & 7); });
  return ESC + 'a' + (align || '\x01') + GS + 'v0' + '\x00' + String.fromCharCode(bpr & 255, bpr >> 8, h & 255, h >> 8) + buf.toString('latin1') + '\n'; }
const KOT_ICON = { take: 'bike', carpack: 'car', careat: 'car', own: 'phone' };
const PACK_BADGE = (() => { const r = hcat([grid(KICONS.bag, 2), textRows('PACK', 4)], 12); return raster(r.map(x => '........' + x), '\x00'); })();
function buildKOT(p, w) {
  let s = ESC + '@' + ESC + 'a' + '\x01';
  s += asc(p.title) + '\n';
  if (p.icon && KOT_ICON[p.icon] && !p.noGfx) s += raster(grid(KICONS[KOT_ICON[p.icon]], 5)) + ESC + 'a' + '\x01'; /* v2.30 */
  if (p.big) s += GS + 'B' + '\x01' + GS + '!' + '\x22' + ' ' + asc(p.big) + ' ' + GS + '!' + '\x00' + GS + 'B' + '\x00' + '\n'; /* v2.30: ZOMATO / SWIGGY in huge white-on-black */
  if (p.banner) s += GS + 'B' + '\x01' + GS + '!' + '\x11' + ' ' + asc(p.banner) + ' ' + GS + '!' + '\x00' + GS + 'B' + '\x00' + '\n';
  s += GS + '!' + '\x11' + asc('KOT ' + p.kot) + '\n' + asc(p.where) + '\n' + GS + '!' + '\x00';
  s += asc(p.time) + '\n' + ESC + 'a' + '\x00' + '-'.repeat(w) + '\n';
  s += GS + '!' + '\x11';
  for (const it of p.items) { for (const line of wrap(it.qty + ' x ' + it.name, Math.floor(w / 2))) s += line + '\n';
    if (it.pack) { if (p.noGfx) s += GS + '!' + '\x01' + ESC + 'E' + '\x01' + '  ** ' + (typeof it.pack === 'string' ? it.pack : 'PACK') + ' **\n' + ESC + 'E' + '\x00' + GS + '!' + '\x11'; else s += GS + '!' + '\x00' + PACK_BADGE + GS + '!' + '\x11'; } /* v2.25; v2.30 bag + PACK picture */
    if (it.note) { s += GS + '!' + '\x01' + ESC + 'E' + '\x01'; for (const line of wrap('  >> ' + it.note, w)) s += line + '\n'; s += ESC + 'E' + '\x00' + GS + '!' + '\x11'; } } /* v2.14: customer's note (no onion…) */
  s += GS + '!' + '\x00' + '-'.repeat(w) + '\n\n\n\n' + GS + 'V' + 'B' + '\x00';
  return s;
}
function center(t, w) { t = asc(t); return t.length >= w ? t.slice(0, w) : ' '.repeat(Math.floor((w - t.length) / 2)) + t; }
function rasterLogo(lg, w) {
  try {
    const data = Buffer.from(lg.b64, 'base64'); const bpr = lg.w / 8;
    if (!lg.w || lg.w % 8 || data.length !== bpr * lg.h || lg.w > 576) return '';
    return ESC + 'a' + '\x01' + GS + 'v0' + '\x00' + String.fromCharCode(bpr & 255, bpr >> 8, lg.h & 255, lg.h >> 8) + data.toString('latin1') + '\n';
  } catch (e) { return ''; }
}
function qrCode(url) {
  const d = asc(url).slice(0, 300), len = d.length + 3;
  return ESC + 'a' + '\x01' + GS + '(k' + '\x04\x00\x31\x41\x32\x00' + GS + '(k' + '\x03\x00\x31\x43\x06' + GS + '(k' + '\x03\x00\x31\x45\x31' +
    GS + '(k' + String.fromCharCode(len & 255, len >> 8) + '\x31\x50\x30' + d + GS + '(k' + '\x03\x00\x31\x51\x30' + '\n';
}
function buildBill(p, w) {
  const sh = p.shop, B1 = ESC + 'E' + '\x01', B0 = ESC + 'E' + '\x00', BIG = GS + '!' + '\x11', TALL = GS + '!' + '\x01', N = GS + '!' + '\x00', C = ESC + 'a' + '\x01', L = ESC + 'a' + '\x00';
  const dash = '-'.repeat(w) + '\n', dbl = '='.repeat(w) + '\n';
  const itemsBlock = () => {
    let s = lr('Item', 'Qty   Amount', w) + '\n' + dash;
    for (const l of p.lines) {
      const right = String(l.qty).padStart(3) + '  ' + String(l.qty * l.price).padStart(7);
      const nl = wrap(l.name, w - right.length - 1); s += lr(nl[0], right, w) + '\n'; for (const x of nl.slice(1)) s += '  ' + x + '\n';
    }
    s += dash + lr('Items', String(p.items), w) + '\n' + lr('Subtotal', 'Rs.' + p.sub, w) + '\n';
    if (p.disc) s += lr('Discount (' + p.discPct + '%)', '-Rs.' + p.disc, w) + '\n';
    for (const c of p.chg || []) s += lr(String(c.name).slice(0, w - 10), 'Rs.' + c.amount, w) + '\n'; /* v2.36 delivery charge */
    s += B1 + TALL + lr('TOTAL', 'Rs.' + p.net, w) + '\n' + N + B0 + asc('Paid: ' + p.paid) + '\n';
    return s;
  };
  let s = ESC + '@';
  if (!p.fancy) {   // plain office copy
    s += C + B1 + asc(sh.name.toUpperCase()) + '\n' + B0 + (sh.fssai ? 'FSSAI Lic. No. ' + asc(sh.fssai) + '\n' : '') + B1 + asc(p.tag) + B0 + '\n' + L + dash + lr('Bill #' + p.billNo, p.date, w) + '\n' + asc(p.label) + '\n' + dash + itemsBlock() + '\n\n\n' + GS + 'V' + 'B' + '\x00';
    return s;
  }
  if (p.logo) s += rasterLogo(p.logo, w);
  s += C + B1 + BIG + asc(sh.name.toUpperCase()) + '\n' + N + B0 + center('~ ' + sh.tag + ' ~', w).trim() + '\n';
  for (const t of wrap(sh.address + ' | ' + sh.phone, w)) s += t + '\n';
  if (sh.gstin) s += 'GSTIN ' + asc(sh.gstin) + '\n';
  if (sh.fssai) s += 'FSSAI Lic. No. ' + asc(sh.fssai) + '\n';
  s += L + dbl + B1 + lr('BILL #' + p.billNo, p.date, w) + B0 + '\n' + asc(p.label) + '\n' + asc(p.tag === 'CUSTOMER COPY' ? '' : p.tag) + (p.tag === 'CUSTOMER COPY' ? '' : '\n') + dash;
  s += itemsBlock() + dbl;
  if (p.mood) s += C + B1 + 'MOOD METER' + B0 + '\n' + L + 'Before  [##........] Hungry\n' + 'After   [##########] GOOD MOOD!\n' + dash;
  if (p.fun) { s += C; for (const t of wrap('"' + p.fun + '"', w - 4)) s += t + '\n'; s += L + dash; }
  if (p.comeback) { s += C + B1 + '* YOUR COMEBACK TICKET *' + B0 + '\n'; for (const t of wrap(p.comeback, w - 4)) s += t + '\n'; s += L + dash; }
  if (p.reviewUrl) s += qrCode(p.reviewUrl) + C + 'Loved it? Scan & rate us on Google\n';
  s += C + asc('Insta ' + sh.insta) + '\n' + '100% Pure Veg - Thank you, foodie!\n\n\n\n' + GS + 'V' + 'B' + '\x00';
  return s;
}
function buildTest(n, pr, w) {
  return ESC + '@' + ESC + 'a' + '\x01' + GS + '!' + '\x11' + 'TEST PRINT\nPRINTER ' + n + '\n' + GS + '!' + '\x00' + asc(pr.name) + '\n' + new Date().toLocaleString('en-IN') + '\n' + '-'.repeat(w) + '\nSecret Ovens POS is connected.\n\n\n\n' + GS + 'V' + 'B' + '\x00';
}
function sendRaw(pr, bytes) {
  return new Promise((resolve, reject) => {
    const buf = Buffer.from(bytes, 'latin1');
    if (pr.mode === 'network') {
      if (!pr.ip) return reject(new Error('No IP address set'));
      const sock = net.connect({ host: pr.ip, port: Number(pr.port) || 9100 });
      let done = false; const finish = e => { if (done) return; done = true; sock.destroy(); e ? reject(e) : resolve(); };
      sock.setTimeout(6000, () => finish(new Error('Printer did not answer (check power / Wi-Fi / IP)')));
      sock.on('error', e => finish(new Error('Cannot reach printer: ' + e.code)));
      sock.on('connect', () => sock.end(buf, () => setTimeout(() => finish(), 200)));
      return;
    }
    const tmp = path.join(os.tmpdir(), 'so-print-' + crypto.randomBytes(4).toString('hex') + '.bin');
    fs.writeFileSync(tmp, buf);
    const done = (err) => { try { fs.unlinkSync(tmp); } catch (e) {} err ? reject(err) : resolve(); };
    if (pr.mode === 'windows') {
      if (!pr.share) return done(new Error('No shared printer name set'));
      execFile('cmd', ['/c', 'copy', '/b', tmp, '\\\\localhost\\' + pr.share], { windowsHide: true, timeout: 15000 }, (e, out, er) => done(e ? new Error('Windows printer "' + pr.share + '" failed: ' + (er || e.message).toString().trim()) : null));
    } else if (pr.mode === 'cups') {
      if (!pr.share) return done(new Error('No printer name set'));
      execFile('lp', ['-d', pr.share, '-o', 'raw', tmp], { timeout: 15000 }, (e, out, er) => done(e ? new Error('Printer "' + pr.share + '" failed: ' + (er || e.message).toString().trim()) : null));
    } else done(new Error('preview'));
  });
}
const printQueue = new Map(); // printer -> promise chain, so slips never mix on one printer
function queuePrint(n, bytes) {
  // queue per physical printer: if several stations share one printer, slips print one after another
  const pr = printers[n] || {}, key = pr.mode === 'network' ? 'net:' + pr.ip + ':' + (pr.port || 9100) : (pr.mode || '') + ':' + String(pr.share || pr.name || n).toLowerCase();
  const prev = printQueue.get(key) || Promise.resolve();
  const p = prev.catch(() => {}).then(() => sendRaw(pr, bytes));
  printQueue.set(key, p); return p;
}

/* ---------------- http ---------------- */
function lanUrls() {
  const out = [];
  for (const list of Object.values(os.networkInterfaces())) for (const a of list || []) if (a.family === 'IPv4' && !a.internal) out.push('http://' + a.address + ':' + PORT);
  return out;
}
function send(res, code, obj) { const b = JSON.stringify(obj); res.writeHead(code, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' }); res.end(b); }
function body(req) {
  return new Promise((resolve, reject) => {
    let size = 0; const chunks = [];
    req.on('data', c => { size += c.length; if (size > 25e6) { reject(new Error('Too large')); req.destroy(); } else chunks.push(c); });
    req.on('end', () => { try { resolve(chunks.length ? JSON.parse(Buffer.concat(chunks).toString('utf8')) : {}); } catch (e) { reject(new Error('Bad JSON')); } });
  });
}

/* ---------------- AUTO-UPDATE (v2.5) ----------------
   New versions are published to GitHub (secretovens/secret-ovens-app, folder pos/).
   The app checks every 10 minutes. It installs by itself at night (11:30 PM – 10:30 AM) when no order
   is running, and (v2.22) also in the day when the counter is idle: no running / waiting order, no new
   app order and nobody has used the app for 10 minutes. Or right away with "Install update now".
   Every file is checked (SHA-256) before it is used, the old files are kept in data/app-backup,
   and only app files are replaced — bills, menu, settings and codes in data/ are never touched. */
const https = require('https');
const APP_VERSION = '2.57';
const UPD_BASE = process.env.SO_UPD_BASE || 'https://raw.githubusercontent.com/secretovens/secret-ovens-app/main/pos/';
const F_UPD = path.join(DATA, 'update.json');
let upd = Object.assign({ auto: true, lastCheck: 0, latest: '', notes: '', lastError: '', lastUpdated: 0, from: '' }, readJSON(F_UPD, {}));
const saveUpd = () => { try { writeJSON(F_UPD, upd); } catch (e) {} };
function fetchBuf(u, hops = 0) {
  return new Promise((ok, no) => {
    const r = (u.startsWith('http:') ? http : https).get(u, { headers: { 'User-Agent': 'SecretOvensPOS/' + APP_VERSION, 'Cache-Control': 'no-cache' }, timeout: 20000 }, res => {
      if ([301, 302, 307, 308].includes(res.statusCode) && res.headers.location && hops < 5) { res.resume(); return fetchBuf(new URL(res.headers.location, u).toString(), hops + 1).then(ok, no); }
      if (res.statusCode !== 200) { res.resume(); return no(new Error('server answered ' + res.statusCode)); }
      const c = []; res.on('data', d => c.push(d)); res.on('end', () => ok(Buffer.concat(c))); res.on('error', no);
    });
    r.on('timeout', () => r.destroy(new Error('no internet (timeout)'))); r.on('error', e => no(new Error(e.code === 'ENOTFOUND' || e.code === 'EAI_AGAIN' ? 'no internet' : e.message)));
  });
}
const vparts = v => String(v || '0').split('.').map(n => parseInt(n, 10) || 0);
function isNewer(a, b) { const x = vparts(a), y = vparts(b); for (let i = 0; i < Math.max(x.length, y.length); i++) { if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0); } return false; }
const UPD_FILE_OK = f => /^(server\.js|SecretOvens\.vbs|INTERNET-LINK-Windows\.bat|UNINSTALL-Secret-Ovens\.bat|uninstall\.ps1|SETUP-GUIDE\.html|public\/[\w.-]+)$/.test(f);
let updating = false;
async function checkUpdate(apply) {
  upd.lastCheck = Date.now();
  try {
    const man = JSON.parse((await fetchBuf(UPD_BASE + 'version.json?t=' + Date.now())).toString('utf8'));
    upd.latest = String(man.version || ''); upd.notes = String(man.notes || ''); upd.lastError = ''; saveUpd();
    if (!isNewer(man.version, APP_VERSION)) return { ok: true, upToDate: true };
    if (!apply) return { ok: true, available: true };
    return await applyUpdate(man);
  } catch (e) { upd.lastError = e.message; saveUpd(); return { ok: false, error: e.message }; }
}
async function applyUpdate(man) {
  if (updating) return { ok: false, error: 'An update is already being installed' };
  updating = true;
  const stage = path.join(DATA, 'update-tmp');
  try {
    const files = man.files || {}, names = Object.keys(files);
    if (!names.length || !names.every(UPD_FILE_OK)) throw new Error('the update list is not valid');
    fs.rmSync(stage, { recursive: true, force: true }); fs.mkdirSync(path.join(stage, 'public'), { recursive: true });
    for (const f of names) {
      const b = await fetchBuf(UPD_BASE + f + '?v=' + encodeURIComponent(man.version));
      if (crypto.createHash('sha256').update(b).digest('hex') !== files[f]) throw new Error('download check failed for ' + f + ' (try again in a few minutes)');
      fs.writeFileSync(path.join(stage, f), b);
    }
    if (files['server.js']) await new Promise((ok, no) => execFile(process.execPath, ['--check', path.join(stage, 'server.js')], e => e ? no(new Error('the new version has an error, so it was not installed')) : ok()));
    const bak = path.join(DATA, 'app-backup', 'v' + APP_VERSION); fs.mkdirSync(path.join(bak, 'public'), { recursive: true });
    for (const f of names) { const cur = path.join(ROOT, f); if (fs.existsSync(cur)) fs.copyFileSync(cur, path.join(bak, f)); }
    for (const f of names) fs.copyFileSync(path.join(stage, f), path.join(ROOT, f));
    fs.rmSync(stage, { recursive: true, force: true });
    upd.lastUpdated = Date.now(); upd.from = APP_VERSION; upd.lastError = ''; saveUpd();
    audit('system', 'update', 'App updated v' + APP_VERSION + ' → v' + man.version + (man.notes ? ': ' + man.notes : ''), true); flushAudit();
    setTimeout(restartSelf, 800);
    return { ok: true, updated: true, version: man.version };
  } catch (e) {
    try { fs.rmSync(stage, { recursive: true, force: true }); } catch (x) {}
    upd.lastError = e.message; saveUpd(); audit('system', 'update_failed', 'Update failed: ' + e.message, true); flushAudit();
    return { ok: false, error: e.message };
  } finally { updating = false; }
}
const F_SESS = path.join(DATA, 'sessions-restart.json');
function restartSelf() {
  try { writeJSON(F_SESS, { at: Date.now(), list: [...sessions] }); } catch (e) {}
  try { server.close(); if (server.closeAllConnections) server.closeAllConnections(); } catch (e) {}
  setTimeout(() => {
    try {
      const env = Object.assign({}, process.env, { SO_RESTART: '1' }), vbs = path.join(ROOT, 'SecretOvens.vbs');
      let ch;
      /* v2.9: on Windows restart through the same launcher the Desktop icon uses (hidden, survives this process ending) */
      if (process.platform === 'win32' && fs.existsSync(vbs)) ch = require('child_process').spawn('wscript.exe', [vbs, '/server'], { cwd: ROOT, detached: true, stdio: 'ignore', windowsHide: true, env });
      else { const out = fs.openSync(path.join(DATA, 'server.log'), 'a'); ch = require('child_process').spawn(process.execPath, [path.join(ROOT, 'server.js')], { cwd: ROOT, detached: true, stdio: ['ignore', out, out], windowsHide: true, env }); }
      ch.unref();
    } catch (e) { console.error('restart failed', e); }
    process.exit(0);
  }, 1200);
}
/* logins survive an update restart (only if the restart happened in the last 2 minutes) */
try { const sr = readJSON(F_SESS, null); if (sr && Date.now() - sr.at < 120000) for (const [t, x] of sr.list) sessions.set(t, x); fs.rmSync(F_SESS, { force: true }); } catch (e) {}
const quietHours = () => { const d = new Date(), m = d.getHours() * 60 + d.getMinutes(); return m >= 23 * 60 + 30 || m < 10 * 60 + 30; };
const orderRunning = () => !!(db && (db.data.orders || []).some(o => o.status === 'open' || (o.web && o.web.delivery && o.status === 'paid' && !o.deliveredAt && Date.now() - (o.paidAt || 0) < 3 * 3600000) || (o.status === 'paid' && !o.handedAt && o.type !== 'dine' && o.type !== 'careat' && Date.now() - (o.paidAt || 0) < 3 * 3600000)));
let lastUse = Date.now();                       /* last time anyone changed something (any POST) */
const idleNow = () => Date.now() - lastUse > 10 * 60000 && !orderRunning() && !(typeof webPending === 'function' && webPending().length);
async function autoUpdateTick() {
  if (updating) return;
  const r = await checkUpdate(false);
  if (r.available && upd.auto && (quietHours() ? !orderRunning() : idleNow())) await checkUpdate(true);
}
setTimeout(() => autoUpdateTick().catch(() => {}), 60000);
setInterval(() => autoUpdateTick().catch(() => {}), 10 * 60 * 1000);

/* ---------------- ONLINE ORDERS (v2.19): Secret Ovens' own customer app ----------------
   Customers order + pay by UPI on the website (docs/order). Orders wait in a Google Sheet "inbox"
   (apps-script-orders/Code.gs). This laptop calls the inbox every 20 seconds:
     → sends a heartbeat (so the website shows "Open"), the menu (prices + out-of-stock) and settings
     → sends status changes (accepted / ready / picked up / rejected) so the customer sees them live
     ← gets new orders, which pop up on the counter screen with a sound.
   Only the counter decides: it checks the UPI payment, then Accept → KOT prints like any other order. */
const F_WEB = path.join(DATA, 'ownapp.json'), F_WEBO = path.join(DATA, 'weborders.json');
const WEB_DEF = { url: '', on: true, key: '', upi: '', payee: 'Secret Ovens', prep: { def: 20, rules: [{ m: 'Momos', min: 15 }], extra: 1, extraMax: 5, busy: 5, busyMax: 10 }, cashMax: 1000, delivery: { on: true, baseKm: 1, baseFee: 20, perKm: 8, maxKm: 5, minOrder: 0, minsPerKm: 4, pack: 0 }, allowManual: false, block: [], maxOrder: 3000, payWait: 20, open: '13:00', close: '22:45', paused: false, maps: '', lat: '', lng: '', minOrder: 0, notice: '' };
let web = Object.assign({}, WEB_DEF, readJSON(F_WEB, {}));
if (!web.key) { web.key = crypto.randomBytes(18).toString('hex'); writeJSON(F_WEB, web); }
/* v2.24 (owner, 6 Dec): ready time momos 15 min, everything else 20 min; small extras only (one-time change of saved settings) */
// owner, 18 Dec 2026: delivery ₹20 up to 2 km, then ₹8/km, max 5 km, packaging ₹10 — replaces the untouched placeholder prices
// owner, 19 Dec 2026 (later): no packaging charge at all
if (!web.migPack0) { web.delivery = Object.assign({}, WEB_DEF.delivery, web.delivery || {}, { pack: 0 }); web.migPack0 = true; writeJSON(F_WEB, web); }
if (!web.mig248) { web.autoAssign = false; web.mig248 = true; writeJSON(F_WEB, web); }   // owner 20 Dec: the counter chooses the rider (auto-assign off; can be turned on in Settings)
// owner, 19 Dec 2026: ₹20 covers the first 1 km (not 2); ₹10 packaging on every app order
if (!web.migDlv19) { const d = web.delivery = Object.assign({}, WEB_DEF.delivery, web.delivery || {}); if (d.baseKm === 2 && d.baseFee === 20) d.baseKm = 1; if (d.pack == null) d.pack = 10; d.minOrder = 0; web.migDlv19 = true; writeJSON(F_WEB, web); }
if (!web.migDlv18) { const d = web.delivery || {}; if (!d.baseFee || (d.baseFee === 30 && d.perKm === 10)) web.delivery = Object.assign({}, WEB_DEF.delivery, { on: true, maxKm: d.maxKm || 5, minsPerKm: d.minsPerKm || 4 }); if (web.delivery.pack == null) web.delivery.pack = 10; web.migDlv18 = true; writeJSON(F_WEB, web); }
if (!web.migPrep20) { web.prep = { def: 20, rules: [{ m: 'Momos', min: 15 }], extra: 1, extraMax: 5, busy: 5, busyMax: 10 }; web.migPrep20 = true; writeJSON(F_WEB, web); }
let webo = Object.assign({ list: [], pushed: {} }, readJSON(F_WEBO, {}));
const webSt = { lastOk: 0, lastErr: '', lastErrAt: 0, busy: false, menuSent: '', cfgSent: '', menuAt: 0, alertAt: 0 };
const saveWeb = () => writeJSON(F_WEB, web), saveWebo = () => writeJSON(F_WEBO, webo);
const webPending = () => webo.list.filter(o => o.st === 'new');
function webMenu() {
  const items = ((db && db.data.menu) || []).filter(m => !m.deleted && m.variants && m.variants.length).map(m => ({ id: m.id, n: m.name, g: m.cat || 'Other', s: m.sec || m.cat || 'Other', d: m.note || '', v: m.variants.map(v => [String(v.label || ''), Number(v.price) || 0]), a: m.available !== false }));
  const v = crypto.createHash('sha1').update(JSON.stringify(items)).digest('hex').slice(0, 12);
  return { v, items };
}
function webCfg() {
  const s = (db && db.data.settings) || {};
  /* kitchen load = orders whose food is still being cooked (makes the ready time longer when busy) */
  const load = ((db && db.data.orders) || []).filter(o => (o.status === 'open' || (o.status === 'paid' && !o.handedAt && Date.now() - (o.paidAt || 0) < 3 * 3600000)) && o.lines.some(l => l.sentAt && !l.servedAt)).length;
  return { load, fssai: s.fssai || '', owner: web.owner || '', allowManual: web.allowManual === true, cookRefund: web.cookRefund == null ? 50 : web.cookRefund, delivery: Object.assign({ on: false }, web.delivery || {}), cashMax: Number(web.cashMax) || 0, upi: web.upi, payee: web.payee || s.name || 'Secret Ovens', prep: web.prep, open: web.open, close: web.close, off: web.off || { wd: -1 }, paused: !!web.paused, maps: web.maps, lat: web.lat, lng: web.lng, minOrder: Number(web.minOrder) || 0, notice: web.notice || '', block: web.block || [], maxOrder: Number(web.maxOrder) || 3000, payWait: Number(web.payWait) || 20,
    riders: (web.riders || []).filter(r => r.on !== false).map(r => ({ id: r.id, name: r.name, phone: r.phone, pinH: r.pinH })), vapid: (web.riders || []).length ? vapidKeys().pub : '',
    phone: s.phone || '', address: s.address || '', review: s.reviewUrl || '', insta: s.insta || '' };
}
/* what the customer should see for each accepted order, worked out from the POS order itself */
function webStatusOf(w) {
  if (w.st === 'rejected') return { st: 'rejected', reason: w.reason || '' };
  if (w.st === 'custcancel') return w.refund ? { st: 'cancelled', reason: 'Cancelled by customer · ' + (w.refunded ? '₹' + (w.refAmt != null ? w.refAmt : w.total) + ' refunded to your UPI' : 'your ₹' + (w.refAmt != null ? w.refAmt : w.total) + ' will be refunded to the same UPI soon') } : null;
  if (w.st !== 'accepted') return null;
  const o = db && (db.data.orders || []).find(x => x.id === w.orderId);
  if (!o) return { st: 'accepted', ready: w.ready, kot: w.kot };
  if (o.status === 'cancelled') return { st: 'cancelled', reason: (o.cancel && o.cancel.reason) || 'Cancelled by the restaurant', kot: w.kot };
  if (w.delivery) { /* home delivery: handed to our delivery boy = out for delivery; then delivered */
    const rider = (o.web && o.web.rider) || '';
    if (o.deliveredAt) return { st: 'done', ready: w.ready, kot: w.kot, rider };
    if (o.handedAt) return { st: 'out', ready: w.ready, kot: w.kot, rider };
  }
  if (o.handedAt) return { st: 'done', ready: w.ready, kot: w.kot };
  if (o.lines.length && o.lines.every(l => l.servedAt)) return { st: 'ready', ready: w.ready, kot: w.kot };
  return { st: 'accepted', ready: w.ready, kot: w.kot };
}
function postJSON(u, obj, hops = 0) {
  return new Promise((ok, no) => {
    const data = Buffer.from(JSON.stringify(obj)), x = new URL(u);
    const r = (x.protocol === 'http:' ? http : https).request({ method: 'POST', hostname: x.hostname, port: x.port || undefined, path: x.pathname + x.search, headers: { 'Content-Type': 'text/plain;charset=utf-8', 'Content-Length': data.length, 'User-Agent': 'SecretOvensPOS/' + APP_VERSION }, timeout: 25000 }, res => {
      /* Google answers a POST with a redirect to the result, which is read with GET */
      if ([301, 302, 303, 307, 308].includes(res.statusCode) && res.headers.location && hops < 5) { res.resume(); return fetchBuf(new URL(res.headers.location, u).toString()).then(b => { try { ok(JSON.parse(b.toString('utf8'))); } catch (e) { no(new Error('the inbox did not answer properly — is the link right and deployed for "Anyone"?')); } }, no); }
      const c = []; res.on('data', d => c.push(d)); res.on('end', () => { const t = Buffer.concat(c).toString('utf8'); if (res.statusCode !== 200) return no(new Error('inbox answered ' + res.statusCode)); try { ok(JSON.parse(t)); } catch (e) { no(new Error('the inbox did not answer properly — is the link right and deployed for "Anyone"?')); } });
    });
    r.on('timeout', () => r.destroy(new Error('no internet (timeout)'))); r.on('error', e => no(new Error(e.code === 'ENOTFOUND' || e.code === 'EAI_AGAIN' ? 'no internet' : e.message)));
    r.end(data);
  });
}
async function webSync() {
  if (!db || !web.url || !web.on || webSt.busy) return { ok: false, skipped: true };
  webSt.busy = true;
  try {
    const ups = [];
    const keyOf = {};
    for (const w of webo.list) { const s = webStatusOf(w); if (!s) continue; const k = JSON.stringify(s); if (webo.pushed[w.id] !== k) { ups.push(Object.assign({ id: w.id }, s)); keyOf[w.id] = k; } }
    const m = webMenu(), cfg = webCfg(), ck = JSON.stringify(cfg), body = { a: 'pos', key: web.key, ups };
    if (m.v !== webSt.menuSent || Date.now() - webSt.menuAt > 30 * 60000) body.menu = m;
    if (ck !== webSt.cfgSent || body.menu) body.cfg = cfg;
    const r = await postJSON(web.url, body);
    if (!r.ok) throw new Error(r.msg || (r.error === 'key' ? 'this inbox belongs to another POS' : r.error || 'inbox error'));
    if (body.menu) { webSt.menuSent = m.v; webSt.menuAt = Date.now(); }
    if (body.cfg) webSt.cfgSent = ck;
    for (const u of ups) if ((r.done || []).includes(u.id)) webo.pushed[u.id] = keyOf[u.id];
    if (Array.isArray(r.riders)) webSt.riders = r.riders;
    pushNewJobs(ups.filter(u => (r.done || []).includes(u.id)));
    /* customer cancelled before we accepted (or just as we accepted) → refund reminder on the counter */
    let cancelled = 0;
    for (const c of r.cancels || []) {
      let w = webo.list.find(x => x.id === c.id);
      if (!w) { w = { id: c.id, at: c.at || Date.now(), got: Date.now(), name: c.name, phone: c.phone, mode: c.mode, items: c.items || [], total: c.total, utr: c.utr, note: c.note, prep: c.prep || 30, pay: 'upi', payTxt: c.pay || '' }; webo.list.push(w); }
      if (w.st === 'custcancel') continue;
      const late = w.st === 'accepted';
      const autoRef = /refunded online/i.test(c.reason || ''), pm = String(c.reason || '').match(/refund ₹([\d.]+)/), refAmt = pm ? Number(pm[1]) : undefined;
      Object.assign(w, { st: 'custcancel', refAmt, refund: (refAmt === undefined || refAmt > 0) && !/cash/i.test(c.pay || '') && !/not paid/i.test(c.pay || ''), refunded: autoRef, refundedAt: autoRef ? Date.now() : undefined, refundedBy: autoRef ? ((webSt.gw === 'cf' ? 'Cashfree' : 'Razorpay') + ' (automatic)') : undefined, cancAt: Date.now(), late });
      if (webo.pushed[w.id]) delete webo.pushed[w.id];
      cancelled++;
      audit('system', 'app_cancel', 'App order ' + w.id + ' (' + w.name + ', ₹' + w.total + ') CANCELLED by the customer' + (late ? ' after it was accepted — stop cooking and cancel the bill' : '') + (w.refund ? ' — refund ₹' + (refAmt != null ? refAmt + ' of ₹' + w.total : w.total) + ' to ' + w.phone : refAmt === 0 ? ' — no refund (food was ready / 0% setting)' : ''), true);
    }
    webSt.rzp = !!r.rzp; webSt.gw = r.gw || (r.rzp ? 'rzp' : '');
    if (Array.isArray(r.alerts)) webSt.alerts = r.alerts;   /* v2.57: inbox alerts (rider stuck, refund failing, OTP down, order waiting) shown on the counter */
    /* v2.42 rider app: live positions, and orders the rider delivered himself (customer's code checked by the inbox) */
    if (Array.isArray(r.riders)) webSt.riders = r.riders;
    let rd = 0;
    for (const x of r.rdone || []) {
      const w = webo.list.find(z => z.id === x.id), o = w && db && (db.data.orders || []).find(z => z.id === w.orderId);
      if (!o || o.deliveredAt) continue;
      const t = Math.min(Date.now(), Number(x.at) || Date.now());
      if (!o.handedAt) { o.handedAt = t; o.handedBy = 'rider'; }
      o.deliveredAt = t; o.deliveredBy = 'rider: ' + String(x.by || '').slice(0, 40); o.web.codeOk = true; rd++;
      audit('system', 'app_delivered', 'App order ' + x.id + ' (token ' + o.kot + ') delivered by ' + String(x.by || 'rider') + ' — code checked in the rider app', false);
    }
    if (rd) { db.version++; persist(); flushAudit(); }
    autoDispatch();
    /* UPI orders whose money never came: the inbox cancelled them by itself */
    for (const id of r.expired || []) { const w = webo.list.find(x => x.id === id); if (w && (w.st === 'new' || w.st === 'accepting')) { w.st = 'expired'; w.expAt = Date.now(); cancelled++; audit('system', 'app_expired', 'App order ' + w.id + ' (' + w.name + ', ₹' + w.total + ') cancelled — ' + ((r.autoRef || []).includes(id) ? 'not accepted in time, the customer got a full refund automatically' : 'payment not received in time'), false); } }
    if (cancelled) flushAudit();
    let fresh = 0;
    for (const o of r.orders || []) {
      if (webo.list.some(x => x.id === o.id)) continue;
      webo.list.push({ id: o.id, at: o.at || Date.now(), got: Date.now(), name: o.name, phone: o.phone, mode: o.mode, items: o.items || [], total: o.total, utr: o.utr, note: o.note, prep: o.prep || 30, delivery: /delivery/i.test(o.mode || ''), addr: o.addr || '', km: o.km || 0, fee: o.fee || 0, pack: o.pack || 0, payAmt: o.payAmt || '', code: o.code || '', loc: o.loc || '', sched: Number(o.sched) || 0, rew: Math.max(0, Math.min(500, Number(o.rew) || 0)), pay: /^paid online/i.test(o.pay || '') ? 'online' : /cash/i.test(o.pay || '') ? 'cash' : 'upi', payTxt: o.pay || '', st: 'new' });
      fresh++;
    }
    /* keep 3 days of app orders here (the full record stays in the Google Sheet) */
    const cut = Date.now() - 3 * 86400000, before = webo.list.length;
    webo.list = webo.list.filter(x => (x.got || x.at) > cut || x.st === 'new' || (x.st === 'custcancel' && ((x.refund && !x.refunded) || (x.late && !x.lateOk))));
    for (const id of Object.keys(webo.pushed)) if (!webo.list.some(x => x.id === id)) delete webo.pushed[id];
    if (fresh || cancelled || ups.length || before !== webo.list.length) saveWebo();
    if (fresh) { audit('system', 'app_order', fresh + ' new order(s) from the Secret Ovens app', false); flushAudit(); }
    webSt.lastOk = Date.now(); webSt.lastErr = '';
    return { ok: true, fresh };
  } catch (e) {
    webSt.lastErr = e.message; webSt.lastErrAt = Date.now();
    if (Date.now() - webSt.alertAt > 3600000 && Date.now() - (webSt.lastOk || 0) > 10 * 60000) { webSt.alertAt = Date.now(); audit('system', 'app_offline', 'Online orders could not connect: ' + e.message + ' — customers see "closed" until this works again', true); flushAudit(); }
    return { ok: false, error: e.message };
  } finally { webSt.busy = false; }
}
/* v2.47 WEB PUSH to the rider's phone (works even when his app is closed, as long as duty is ON).
   Standard Web Push: VAPID (RFC 8292) + aes128gcm payload encryption (RFC 8291), Node built-ins only. */
const b64u = b => Buffer.from(b).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64u = s => Buffer.from(String(s).replace(/-/g, '+').replace(/_/g, '/'), 'base64');
function vapidKeys() {
  if (web.vapid && web.vapid.pub && web.vapid.jwk) return web.vapid;
  const { publicKey, privateKey } = crypto.generateKeyPairSync('ec', { namedCurve: 'prime256v1' });
  const j = publicKey.export({ format: 'jwk' });
  web.vapid = { pub: b64u(Buffer.concat([Buffer.from([4]), unb64u(j.x), unb64u(j.y)])), jwk: privateKey.export({ format: 'jwk' }) };
  saveWeb(); return web.vapid;
}
function pushEncrypt(payload, p256dh, auth, fixed) {
  const ua = unb64u(p256dh), authS = unb64u(auth), ecdh = crypto.createECDH('prime256v1');
  if (fixed) ecdh.setPrivateKey(unb64u(fixed.priv)); else ecdh.generateKeys();
  const asPub = ecdh.getPublicKey(), secret = ecdh.computeSecret(ua), salt = fixed ? unb64u(fixed.salt) : crypto.randomBytes(16);
  const hm = (k, d) => crypto.createHmac('sha256', k).update(d).digest();
  const ikm = hm(hm(authS, secret), Buffer.concat([Buffer.from('WebPush: info\0'), ua, asPub, Buffer.from([1])]));
  const prk = hm(salt, ikm);
  const cek = hm(prk, Buffer.concat([Buffer.from('Content-Encoding: aes128gcm\0'), Buffer.from([1])])).slice(0, 16);
  const nonce = hm(prk, Buffer.concat([Buffer.from('Content-Encoding: nonce\0'), Buffer.from([1])])).slice(0, 12);
  const c = crypto.createCipheriv('aes-128-gcm', cek, nonce);
  const ct = Buffer.concat([c.update(Buffer.concat([Buffer.from(payload), Buffer.from([2])])), c.final(), c.getAuthTag()]);
  const rs = Buffer.alloc(4); rs.writeUInt32BE(4096);
  return Buffer.concat([salt, rs, Buffer.from([asPub.length]), asPub, ct]);
}
function sendPush(sub, data) {
  return new Promise(ok => {
    try {
      if (!sub || !/^https:\/\//.test(sub.endpoint || '') || !sub.keys) return ok(false);
      const v = vapidKeys(), u = new URL(sub.endpoint), now = Math.floor(Date.now() / 1000);
      const unsigned = b64u(JSON.stringify({ typ: 'JWT', alg: 'ES256' })) + '.' + b64u(JSON.stringify({ aud: u.origin, exp: now + 12 * 3600, sub: 'mailto:secretovens.app@gmail.com' }));
      const sig = crypto.sign('sha256', Buffer.from(unsigned), { key: crypto.createPrivateKey({ key: v.jwk, format: 'jwk' }), dsaEncoding: 'ieee-p1363' });
      const body = pushEncrypt(JSON.stringify(data), sub.keys.p256dh, sub.keys.auth);
      const req = https.request(u, { method: 'POST', timeout: 10000, headers: { 'Content-Type': 'application/octet-stream', 'Content-Encoding': 'aes128gcm', 'Content-Length': body.length, TTL: '600', Urgency: 'high',
        Authorization: 'vapid t=' + unsigned + '.' + b64u(sig) + ', k=' + v.pub } }, res => { res.resume(); ok(res.statusCode < 300); });
      req.on('error', () => ok(false)); req.on('timeout', () => { req.destroy(); ok(false); }); req.end(body);
    } catch (e) { ok(false); }
  });
}
const PUSHED = new Set();
function pushNewJobs(ups) {   /* after the inbox has the order as "out" with this rider, ring his phone */
  for (const u of ups) {
    if (u.st !== 'out' || !u.rider) continue;
    const k = u.id + ':' + u.rider; if (PUSHED.has(k)) continue; PUSHED.add(k);
    const live = (webSt.riders || []).find(x => x.id === u.rider), w = webo.list.find(x => x.id === u.id);
    if (live && live.sub) sendPush(live.sub, { t: 'job', id: u.id, kot: u.kot || '', addr: (w && w.addr) || '', km: (w && w.km) || '' }).then(okd => { if (!okd) PUSHED.delete(k); });
  }
}
/* v2.44 AUTO-ASSIGN (like Zomato's queue): when a home-delivery app order is all ready, it goes to a FREE rider
   whose app is open with duty ON. v2.46 (owner: "equal deliveries"): the rider with the FEWEST deliveries today goes first;
   if equal, the one who has been waiting longest (duty on / last delivery).
   No free rider → it waits; the counter can still choose by hand. Owner can switch this off in Settings. */
function autoDispatch() {
  try {
    if (!db || web.autoAssign !== true || !(web.riders || []).length) return;   // v2.48: OFF unless the owner turns it on (counter chooses the rider)
    const live = webSt.riders || [], orders = db.data.orders || [], now = Date.now();
    const todo = orders.filter(o => o.web && o.web.delivery && !o.handedAt && !o.deliveredAt && o.status !== 'cancelled' && !o.web.rider && !o.web.manualRider && o.lines.length && o.lines.every(l => l.sentAt && l.servedAt));
    if (!todo.length) return;
    const busy = id => orders.some(z => z.web && z.web.rider === id && z.handedAt && !z.deliveredAt && z.status !== 'cancelled');
    const d0 = new Date(); d0.setHours(0, 0, 0, 0);
    const todayCount = id => orders.filter(o => o.web && o.web.rider === id && o.handedAt >= d0.getTime() && o.status !== 'cancelled').length;
    const lastDel = id => orders.reduce((m, o) => o.web && o.web.rider === id && o.deliveredAt > m ? o.deliveredAt : m, 0);
    let n = 0;
    for (const o of todo) {
      const free = (web.riders || []).filter(r => r.on !== false).map(r => ({ r, p: live.find(x => x.id === r.id) || {} }))
        .filter(x => x.p.duty && riderReachable(x.p, now) && !busy(x.r.id))
        .sort((a, b) => (todayCount(a.r.id) - todayCount(b.r.id)) || (Math.max(a.p.since || 0, lastDel(a.r.id)) - Math.max(b.p.since || 0, lastDel(b.r.id))));   // fewest deliveries today first, then whoever waited longest
      if (!free.length) break;
      const r = free[0].r;
      Object.assign(o.web, { rider: r.id, riderName: r.name, riderAt: now, riderAuto: true }); o.handedAt = now; o.handedBy = 'auto: ' + r.name; n++;
      audit('system', 'app_rider', 'App order ' + o.web.id + ' (token ' + o.kot + ') ready — given automatically to rider ' + r.name, false);
    }
    if (n) { db.version++; persist(); flushAudit(); webSyncSoon(); }
  } catch (e) { console.error('autoDispatch', e); }
}
setInterval(autoDispatch, 8000);
/* a rider can take an order if his duty is ON and either his app is open now, or his phone can get our push alert */
function riderReachable(p, now) { return now - (p.seen || 0) < 120000 || (!!p.sub && now - (p.seen || 0) < 12 * 3600000); }
function webSyncSoon(n) { if (webSt.busy) { if ((n || 0) < 10) setTimeout(() => webSyncSoon((n || 0) + 1), 1500); return; } webSync().catch(() => {}); }
/* riders for the counter screen: who is on duty, where, and which orders he carries */
function ridersView() {
  const live = webSt.riders || [], orders = (db && db.data.orders) || [];
  return (web.riders || []).map(r => { const p = live.find(x => x.id === r.id) || {};
    const jobs = orders.filter(o => o.web && o.web.rider === r.id && o.handedAt && !o.deliveredAt && o.status !== 'cancelled').map(o => ({ id: o.id, kot: o.kot, wid: o.web.id, loc: o.web.loc || '', addr: o.web.addr || '', since: o.handedAt }));
    const d0 = new Date(); d0.setHours(0, 0, 0, 0); const today = orders.filter(o => o.web && o.web.rider === r.id && o.deliveredAt >= d0.getTime()).length;
    return { id: r.id, name: r.name, phone: r.phone, on: r.on !== false, duty: !!p.duty, appOpen: Date.now() - (p.seen || 0) < 120000, alert: !!p.sub, reach: !!p.duty && riderReachable(p, Date.now()), since: p.since || 0, lat: p.lat || null, lng: p.lng || null, acc: p.acc || null, at: p.at || 0, seen: p.seen || 0, jobs, today }; });
}
setInterval(() => { webSync().catch(() => {}); }, 3000);   // v2.45: new paid orders reach the counter within seconds
setTimeout(() => { webSync().catch(() => {}); }, 5000);
const hhmm = v => /^([01]\d|2[0-3]):[0-5]\d$/.test(String(v)) ? String(v) : null;

const STATIC = { '/': 'index.html', '/index.html': 'index.html', '/manifest.json': 'manifest.json', '/icon.svg': 'icon.svg', '/icon-192.png': 'icon-192.png', '/favicon.ico': 'icon.ico' };
const MIME = { '.html': 'text/html; charset=utf-8', '.json': 'application/json', '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon' };

const server = http.createServer(async (req, res) => {
  if (req.method === 'POST') lastUse = Date.now();
  const url = new URL(req.url, 'http://x');
  const p = url.pathname, ci = clientInfo(req), ip = ci.ip;
  try {
    if (req.method === 'GET' && STATIC[p]) {
      const f = path.join(ROOT, 'public', STATIC[p]);
      res.writeHead(200, { 'Content-Type': MIME[path.extname(f)] || 'text/plain', 'Cache-Control': 'no-store', 'X-Frame-Options': 'DENY' });
      return fs.createReadStream(f).pipe(res);
    }
    if (!p.startsWith('/api/')) { res.writeHead(404); return res.end('Not found'); }

    if (p === '/api/login' && req.method === 'POST') {
      const b = await body(req); const lk = lockedFor(ip);
      if (lk) return send(res, 429, { error: 'Locked. Try after ' + lk + ' sec' });
      if (ci.remote && b.role === 'counter') { audit('counter', 'login_failed', 'Counter login tried from the internet link (' + ip + ') — blocked', true); flushAudit(); return send(res, 403, { error: 'Counter login works only inside the restaurant Wi-Fi' }); }
      if (!auth.pins[b.role] || sha(String(b.pin || '')) !== auth.pins[b.role]) {
        const nowLocked = failed(ip); audit(b.role || '?', 'login_failed', 'Wrong code for ' + (b.role || '?') + ' from ' + ip, nowLocked); flushAudit();
        return send(res, 401, { error: nowLocked ? 'Too many wrong tries. Locked for 60 sec' : 'Wrong code' });
      }
      fails.delete(ip);
      const token = crypto.randomBytes(24).toString('hex'); sessions.set(token, { role: b.role, created: Date.now(), last: Date.now() });
      audit(b.role, 'login', b.role + ' logged in ' + (ci.remote ? 'from outside (internet link)' : 'at restaurant (' + ip + ')'), ci.remote); flushAudit();
      return send(res, 200, { token, role: b.role, pinsDefault: auth.pinsDefault });
    }
    if (p === '/api/hasdata' && req.method === 'GET') return send(res, 200, { has: !!db, pinsDefault: auth.pinsDefault, logo: db && db.data.settings && db.data.settings.logo || '' });

    const s = getSession(req);
    if (!s) return send(res, 401, { error: 'Please log in again' });

    if (p === '/api/logout') { sessions.delete(req.headers['x-token']); audit(s.role, 'logout', s.role + ' logged out', false); flushAudit(); return send(res, 200, { ok: true }); }
    if (p === '/api/me') return send(res, 200, { role: s.role, pinsDefault: auth.pinsDefault });
    if (p === '/api/version') return send(res, 200, { version: db ? db.version : 0, app: APP_VERSION, wal: (webSt.alerts || []).map(x => x.at).join(), web: s.role === 'staff' ? 0 : webPending().length, webr: s.role === 'staff' ? 0 : webo.list.filter(w => w.st === 'custcancel' && ((w.refund && !w.refunded) || (w.late && !w.lateOk))).length });
    if (p === '/api/data' && req.method === 'GET') return send(res, 200, { version: db ? db.version : 0, data: db ? db.data : null });
    if (p === '/api/data' && req.method === 'POST') {
      const b = await body(req);
      if (!b.data || !b.data.settings || !Array.isArray(b.data.orders) || !Array.isArray(b.data.menu)) return send(res, 400, { error: 'Bad data' });
      if (db && b.version !== db.version) return send(res, 409, { error: 'Changed on another device', version: db.version });
      const why = validate(s.role, db && db.data, b.data);
      if (why) { audit(s.role, 'blocked', 'Blocked change: ' + why, true); flushAudit(); return send(res, 403, { error: why }); }
      const closingAdded = db && (b.data.closings || []).length > (db.data.closings || []).length;
      db = { version: (db ? db.version : 0) + 1, data: b.data }; const reload = persist();
      setTimeout(autoDispatch, 400);   // v2.44: a home-delivery order just became ready → give it to a free rider
      if (closingAdded) setTimeout(() => cloudSync(true), 200);
      return send(res, 200, { version: db.version, reload });
    }
    if (p === '/api/verify-owner' && req.method === 'POST') {
      const b = await body(req); const lk = lockedFor(ip);
      if (lk) return send(res, 429, { ok: false, error: 'Locked. Try after ' + lk + ' sec' });
      if (sha(String(b.pin || '')) === auth.pins.owner) { fails.delete(ip); return send(res, 200, { ok: true }); }
      failed(ip); return send(res, 200, { ok: false, error: 'Wrong owner code' });
    }
    if (p === '/api/printers' && req.method === 'GET') return send(res, 200, { printers });
    if (p === '/api/print' && req.method === 'POST') {
      const b = await body(req); const results = [];
      await Promise.all((b.jobs || []).map(async (j, i) => {
        const pr = printers[j.printer];
        if (!pr || pr.mode === 'preview') { results[i] = { ok: false, preview: true }; return; }
        try {
          const bytes = j.type === 'bill' ? buildBill(j.payload, pr.width || 48) : buildKOT(j.payload, pr.width || 48);
          await queuePrint(j.printer, bytes); results[i] = { ok: true };
        } catch (e) { results[i] = { ok: false, error: 'Printer ' + j.printer + ': ' + e.message }; audit(s.role, 'print_failed', 'Printer ' + j.printer + ' (' + pr.name + '): ' + e.message, true); }
      }));
      flushAudit();
      return send(res, 200, { results });
    }
    if (p === '/api/cloudstatus') return send(res, 200, { on: !!cloud.folder, lastOk: cloud.lastOk, error: cloud.lastError });
    /* ---------- app orders (counter + owner) ---------- */
    if (p.startsWith('/api/web') && s.role === 'staff') return send(res, 403, { error: 'Not allowed' });
    if (p === '/api/web' && req.method === 'GET') {
      const now = Date.now();
      for (const w of webo.list) if (w.st === 'accepting' && now - (w.claimAt || 0) > 120000) w.st = 'new'; /* a device that claimed and then failed */
      return send(res, 200, { riders: ridersView(), autoAssign: web.autoAssign === true, rzp: !!webSt.rzp, gw: webSt.gw || '', payWait: Number(web.payWait) || 20, on: !!(web.url && web.on), url: !!web.url, paused: !!web.paused, lastOk: webSt.lastOk, error: webSt.lastErr, pending: webPending(), alerts: webSt.alerts || [], refunds: webo.list.filter(w => w.st === 'custcancel' && ((w.refund && !w.refunded) || (w.late && !w.lateOk))), recent: webo.list.filter(w => w.st !== 'new').slice(-15).reverse() });
    }
    if (p === '/api/web/act' && req.method === 'POST') {
      const b = await body(req), w = webo.list.find(x => x.id === String(b.id || ''));
      if (!w) return send(res, 404, { error: 'Order not found' });
      if (b.act === 'claim') { if (w.st !== 'new') return send(res, 409, { error: w.st === 'accepting' ? 'Another device is accepting this order' : 'This order was already ' + w.st }); w.st = 'accepting'; w.claimAt = Date.now(); saveWebo(); return send(res, 200, { ok: true }); }
      if (b.act === 'refunded') { if (w.st !== 'custcancel') return send(res, 409, { error: 'This order was not cancelled by the customer' }); w.refunded = true; w.lateOk = true; w.refAt = Date.now(); w.refBy = s.role; saveWebo();
        audit(s.role, 'app_refund', 'Refund of ₹' + (w.refAmt != null ? w.refAmt : w.total) + ' for cancelled app order ' + w.id + ' (' + w.name + ') marked as done', false); flushAudit(); setTimeout(() => webSync().catch(() => {}), 300); return send(res, 200, { ok: true }); }
      if (b.act === 'lateok') { if (w.st !== 'custcancel') return send(res, 409, { error: 'Not a cancelled order' }); w.lateOk = true; saveWebo(); audit(s.role, 'app_cancel_seen', 'Cancelled-while-cooking app order ' + w.id + ' handled (cooking stopped)', false); flushAudit(); return send(res, 200, { ok: true }); }
      if (b.act === 'block') { const ph = String(w.phone || '').replace(/\D/g, '').slice(-10); if (!/^[6-9]\d{9}$/.test(ph)) return send(res, 400, { error: 'No mobile number on this order' });
        web.block = [...new Set([...(web.block || []), ph])]; saveWeb(); webSt.cfgSent = '';
        if (w.st === 'new' || w.st === 'accepting') Object.assign(w, { st: 'rejected', reason: 'Please call the restaurant to order', rejAt: Date.now(), rejBy: s.role });
        saveWebo(); audit(s.role, 'app_block', 'Mobile ' + ph + ' blocked from app orders (order ' + w.id + ', ' + w.name + ')', true); flushAudit(); setTimeout(() => webSync().catch(() => {}), 300); return send(res, 200, { ok: true }); }
      if (b.act === 'release') { if (w.st === 'accepting') { w.st = 'new'; saveWebo(); } return send(res, 200, { ok: true }); }
      if (b.act === 'accept') { if (w.st !== 'accepting' && w.st !== 'new') return send(res, 409, { error: 'This order was already ' + w.st });
        Object.assign(w, { st: 'accepted', orderId: String(b.orderId || ''), kot: String(b.kot || ''), ready: Number(b.ready) || Date.now() + (w.prep || 30) * 60000, accAt: Date.now(), accBy: s.role }); saveWebo();
        audit(s.role, 'app_accept', 'App order ' + w.id + ' (' + w.name + ', ₹' + w.total + ') accepted — token ' + w.kot, false); flushAudit(); setTimeout(() => webSync().catch(() => {}), 300); return send(res, 200, { ok: true }); }
      if (b.act === 'reject') { if (w.st !== 'new' && w.st !== 'accepting') return send(res, 409, { error: 'This order was already ' + w.st });
        const reason = String(b.reason || 'Not accepted').slice(0, 120); Object.assign(w, { st: 'rejected', reason, rejAt: Date.now(), rejBy: s.role }); saveWebo();
        audit(s.role, 'app_reject', 'App order ' + w.id + ' (' + w.name + ', ₹' + w.total + ') rejected: ' + reason, true); flushAudit(); setTimeout(() => webSync().catch(() => {}), 300); return send(res, 200, { ok: true }); }
      return send(res, 400, { error: 'Unknown action' });
    }
    if (p === '/api/web/pause' && req.method === 'POST') { /* counter can pause app orders when the kitchen is overloaded */
      const b = await body(req); web.paused = !!b.paused; saveWeb(); audit(s.role, 'app_pause', 'App orders ' + (web.paused ? 'PAUSED' : 'resumed'), web.paused); flushAudit(); setTimeout(() => webSync().catch(() => {}), 200); return send(res, 200, { ok: true, paused: web.paused });
    }
    if (p === '/api/popular' && req.method === 'GET') return send(res, 200, { items: popularItems() }); /* v2.37: counter too */
    if (p === '/api/info') return send(res, 200, { urls: lanUrls(), port: PORT, dataFolder: DATA, backups: fs.readdirSync(BACKUPS).filter(f => f.startsWith('db-')).length });

    /* ---------- owner only ---------- */
    if (!isOwnerRole(s.role)) return send(res, 403, { error: 'Owner only' });
    if (p === '/api/printers' && req.method === 'POST') {
      const b = await body(req);
      for (const n of ['1', '2', '3', '4']) if (b.printers && b.printers[n]) {
        const x = b.printers[n];
        printers[n] = { name: String(x.name || printers[n].name).slice(0, 40), mode: ['preview', 'network', 'windows', 'cups'].includes(x.mode) ? x.mode : 'preview', ip: String(x.ip || '').trim().slice(0, 64), port: Number(x.port) || 9100, share: String(x.share || '').trim().slice(0, 64), width: [32, 42, 48].includes(Number(x.width)) ? Number(x.width) : 48 };
      }
      writeJSON(F_PRN, printers); audit(s.role, 'settings', 'Printer settings changed', false); flushAudit();
      return send(res, 200, { printers });
    }
    if (p === '/api/printers/test' && req.method === 'POST') {
      const b = await body(req); const pr = printers[b.printer];
      if (!pr) return send(res, 400, { error: 'No such printer' });
      if (pr.mode === 'preview') return send(res, 200, { ok: false, error: 'This printer is set to "Preview only". Choose LAN/Wi-Fi or USB first.' });
      try { await queuePrint(b.printer, buildTest(b.printer, pr, pr.width || 48)); return send(res, 200, { ok: true }); }
      catch (e) { return send(res, 200, { ok: false, error: e.message }); }
    }
    if (p === '/api/pin' && req.method === 'POST') {
      const b = await body(req);
      if (!['owner', 'counter', 'staff'].includes(b.role) || !/^\d{4,8}$/.test(String(b.pin))) return send(res, 400, { error: 'Code must be 4-8 digits' });
      if (b.role === 'owner' && s.role !== 'owner') return send(res, 403, { error: 'Only the owner can change the owner code' });
      const h = sha(String(b.pin));
      if (Object.entries(auth.pins).some(([r, x]) => r !== b.role && x === h)) return send(res, 400, { error: 'Another login already uses this code' });
      auth.pins[b.role] = h;
      auth.pinsDefault = Object.entries(DEFAULT_PINS).some(([r, p]) => auth.pins[r] === sha(p));
      writeJSON(F_AUTH, auth);
      for (const [t, x] of sessions) if (x.role === b.role && t !== req.headers['x-token']) sessions.delete(t);
      audit(s.role, 'pin_change', 'Code changed for ' + b.role, true); flushAudit();
      return send(res, 200, { ok: true, pinsDefault: auth.pinsDefault });
    }
    if (p === '/api/update' && req.method === 'GET') { if (!isOwnerRole(s.role)) return send(res, 403, { error: 'Owner only' }); return send(res, 200, { version: APP_VERSION, upd, updating, available: isNewer(upd.latest, APP_VERSION) }); }
    if (p === '/api/update' && req.method === 'POST') {
      if (!isOwnerRole(s.role)) return send(res, 403, { error: 'Owner only' });
      const b = await body(req);
      if (typeof b.auto === 'boolean') { upd.auto = b.auto; saveUpd(); audit(s.role, 'settings', 'Automatic updates ' + (b.auto ? 'ON' : 'OFF'), !b.auto); flushAudit(); return send(res, 200, { ok: true, upd }); }
      const r = await checkUpdate(!!b.install);
      return send(res, 200, Object.assign({ version: APP_VERSION, upd }, r));
    }
    if (p === '/api/orders' && req.method === 'GET') {
      const day = String(url.searchParams.get('date') || '');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) return send(res, 400, { error: 'Bad date' });
      return send(res, 200, { orders: readJSON(path.join(ARCHIVE, 'orders-' + day + '.json'), []) });
    }
    if (p === '/api/web/kick' && req.method === 'POST') { webSyncSoon(); return send(res, 200, { ok: true }); }
    if (p === '/api/web/riders' && req.method === 'POST') { /* v2.42: owner adds / changes delivery riders (PIN is stored only as a hash) */
      if (s.role !== 'owner') return send(res, 403, { error: 'Only the owner can change riders' });
      const b = await body(req), list = Array.isArray(b.riders) ? b.riders.slice(0, 30) : null;
      if (!list) return send(res, 400, { error: 'bad' });
      const old = web.riders || [], out = [], phones = new Set();
      for (const x of list) {
        const name = String(x.name || '').replace(/[<>"]/g, '').trim().slice(0, 30), phone = String(x.phone || '').replace(/\D/g, '').slice(-10), pin = String(x.pin || '').trim();
        if (name.length < 2) return send(res, 400, { error: 'Rider name is missing' });
        if (!/^[6-9]\d{9}$/.test(phone)) return send(res, 400, { error: name + ': enter a 10-digit mobile number' });
        if (phones.has(phone)) return send(res, 400, { error: 'Two riders have the same mobile number' }); phones.add(phone);
        const was = old.find(r => r.id === x.id), id = was ? was.id : 'r' + crypto.randomBytes(4).toString('hex');
        if (pin && !/^\d{4}$/.test(pin)) return send(res, 400, { error: name + ': PIN must be 4 digits' });
        if (pin && /^(\d)\1{3}$|^(1234|0123|2345|4321|9876)$/.test(pin)) return send(res, 400, { error: name + ': PIN is too easy (like 1111 or 1234). Choose another.' });
        if (!pin && !was) return send(res, 400, { error: name + ': set a 4-digit PIN' });
        out.push({ id, name, phone, on: x.on !== false, pinH: pin ? crypto.createHash('sha256').update(id + ':' + pin).digest('hex') : was.pinH });
      }
      web.riders = out; if (typeof b.auto === 'boolean') web.autoAssign = b.auto; saveWeb(); webSt.cfgSent = ''; audit(s.role, 'settings', 'Delivery riders saved (' + out.length + ')', false); flushAudit();
      webSync().catch(() => {});
      return send(res, 200, { ok: true, riders: ridersView() });
    }
    if (p === '/api/web/config' && req.method === 'GET') return send(res, 200, { riders: ridersView(), cfg: Object.assign({}, web, { key: undefined, riders: undefined, vapid: undefined }), lastOk: webSt.lastOk, error: webSt.lastErr, menuItems: webMenu().items.length });
    if (p === '/api/web/config' && req.method === 'POST') {
      const b = await body(req), x = b.cfg || {}, url = String(x.url || '').trim();
      if (url && !/^https:\/\/script\.google(usercontent)?\.com\/macros\/s\/[\w-]+\/exec$/.test(url)) return send(res, 400, { error: 'The inbox link should look like https://script.google.com/macros/s/…/exec' });
      const rules = (Array.isArray(x.rules) ? x.rules : []).map(r => ({ m: String(r.m || '').trim().slice(0, 30), min: Math.min(180, Math.max(5, Math.round(Number(r.min) || 0))) })).filter(r => r.m).slice(0, 20);
      const xo = x.off || {}, offDates = [...new Set(String(xo.dates || '').split(/[\s,]+/).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d)))].sort().slice(-60);
      web.off = { wd: [0, 1, 2, 3, 4, 5, 6].includes(Number(xo.wd)) ? Number(xo.wd) : -1, every: Number(xo.every) === 2 ? 2 : 1, from: /^\d{4}-\d{2}-\d{2}$/.test(xo.from || '') ? xo.from : '', dates: offDates };
      if (web.off.every === 2 && web.off.wd >= 0 && !web.off.from) return send(res, 400, { error: 'For "alternate weeks", pick one date that is an off day.' });
      if (web.off.from && new Date(web.off.from + 'T00:00:00Z').getUTCDay() !== web.off.wd && web.off.wd >= 0) return send(res, 400, { error: 'The off-day date must fall on the chosen weekday.' });
      Object.assign(web, { url, on: x.on !== false, upi: String(x.upi || '').trim().slice(0, 60), payee: String(x.payee || '').trim().slice(0, 40) || 'Secret Ovens',
        prep: { def: Math.min(180, Math.max(5, Math.round(Number(x.def) || 30))), rules, extra: Math.min(10, Math.max(0, Number(x.extra) || 0)), extraMax: Math.min(60, Math.max(0, Math.round(Number(x.extraMax) || 0))), busy: Math.min(20, Math.max(0, Math.round(Number(x.busy) || 0))), busyMax: Math.min(60, Math.max(0, Math.round(Number(x.busyMax) || 0))) }, cashMax: Math.max(0, Math.round(Number(x.cashMax) || 0)), open: hhmm(x.open) || web.open, close: hhmm(x.close) || web.close,
        delivery: { on: !!x.dOn, baseKm: Math.min(20, Math.max(0, Number(x.dBaseKm) || 0)), baseFee: Math.min(500, Math.max(0, Math.round(Number(x.dBaseFee) || 0))), perKm: Math.min(200, Math.max(0, Math.round(Number(x.dPerKm) || 0))), maxKm: Math.min(30, Math.max(1, Number(x.dMaxKm) || 5)), minOrder: Math.max(0, Math.round(Number(x.dMin) || 0)), minsPerKm: Math.min(15, Math.max(1, Number(x.dMinsKm) || 4)), pack: Math.min(100, Math.max(0, Math.round(Number(x.dPack) || 0))) },
        maps: String(x.maps || '').trim().slice(0, 300), lat: String(x.lat || '').trim().slice(0, 20), lng: String(x.lng || '').trim().slice(0, 20), minOrder: Math.max(0, Math.round(Number(x.minOrder) || 0)), notice: String(x.notice || '').trim().slice(0, 140),
        cookRefund: Math.min(100, Math.max(0, Math.round(x.cookRefund == null || x.cookRefund === '' ? 50 : Number(x.cookRefund) || 0))),
        block: [...new Set(String(x.block || '').split(/[\s,]+/).map(v => v.replace(/\D/g, '').slice(-10)).filter(v => /^[6-9]\d{9}$/.test(v)))].slice(0, 500), maxOrder: Math.min(50000, Math.max(500, Math.round(Number(x.maxOrder) || 3000))), payWait: Math.min(60, Math.max(10, Math.round(Number(x.payWait) || 20))), allowManual: x.allowManual === true, owner: String(x.owner || '').replace(/[<>]/g, '').trim().slice(0, 60) });
      if (b.newKey) web.key = crypto.randomBytes(18).toString('hex');
      saveWeb(); webSt.menuSent = ''; webSt.cfgSent = ''; audit(s.role, 'settings', 'Online orders settings saved' + (url ? '' : ' (no inbox link)'), false); flushAudit();
      const r = url && web.on ? await webSync() : { ok: true };
      return send(res, 200, { ok: true, test: r, lastOk: webSt.lastOk, error: webSt.lastErr });
    }
    if (p === '/api/cloud' && req.method === 'GET') return send(res, 200, { cloud, candidates: cloudCandidates() });
    if (p === '/api/cloud' && req.method === 'POST') {
      const b = await body(req); const f = String(b.folder || '').trim();
      if (f) { try { if (!fs.statSync(f).isDirectory()) throw 0; } catch (e) { return send(res, 400, { error: 'This folder does not exist on the laptop: ' + f }); } }
      cloud.folder = f; cloud.lastError = ''; writeJSON(F_CLOUD, cloud); audit(s.role, 'settings', f ? 'Google Drive backup folder set: ' + f : 'Google Drive backup turned off', !f); flushAudit();
      let pulled = 0;
      if (f) { try { const ca = path.join(f, 'SecretOvens', 'archive'); for (const x of fs.readdirSync(ca)) { if (!/^(orders|audit)-[\d-]+\.jsonl?$/.test(x)) continue; const dst = path.join(ARCHIVE, x); if (!fs.existsSync(dst)) { fs.copyFileSync(path.join(ca, x), dst); pulled++; } } } catch (e) {} }
      const r = f ? cloudSync(true) : { ok: true }; r.pulled = pulled;
      return send(res, 200, { cloud, result: r });
    }
    if (p === '/api/cloud/now' && req.method === 'POST') { const r = cloudSync(true); return send(res, 200, { cloud, result: r }); }
    if (p === '/api/backup' && req.method === 'GET') {
      res.writeHead(200, { 'Content-Type': 'application/json', 'Content-Disposition': 'attachment; filename="secret-ovens-backup-' + dkey(Date.now()) + '.json"' });
      return res.end(JSON.stringify(db));
    }
    if (p === '/api/restore' && req.method === 'POST') {
      const b = await body(req); const d = b.data && b.data.data ? b.data.data : b.data;
      if (!d || !d.settings || !Array.isArray(d.orders) || !Array.isArray(d.menu)) return send(res, 400, { error: 'This is not a valid backup' });
      if (db) writeJSON(path.join(BACKUPS, 'before-restore-' + Date.now() + '.json'), db);
      d.audit = d.audit || []; d.audit.push({ at: Date.now(), role: s.role, action: 'restore', detail: 'Data restored from backup', alert: true });
      db = { version: (db ? db.version : 0) + 1, data: d }; persist();
      return send(res, 200, { ok: true, version: db.version });
    }
    return send(res, 404, { error: 'Unknown' });
  } catch (e) {
    console.error(e); return send(res, 500, { error: 'Server error: ' + e.message });
  }
});

server.listen(PORT, '0.0.0.0', () => {
  try { fs.writeFileSync(path.join(DATA, 'server.pid'), String(process.pid)); } catch (e) {}
  console.log('\n  ==========================================');
  console.log('   SECRET OVENS POS v' + APP_VERSION + ' is running');
  console.log('  ==========================================');
  console.log('   On this laptop :  http://localhost:' + PORT);
  for (const u of lanUrls()) console.log('   Tablet / phone :  ' + u);
  console.log('\n   Keep this window open while the restaurant is working.');
  console.log('   Data folder    :  ' + DATA + '\n');
});
let listenTries = 0;
server.on('error', e => { if (e.code === 'EADDRINUSE' && process.env.SO_RESTART && listenTries++ < 20) { setTimeout(() => server.listen(PORT, '0.0.0.0'), 1000); return; } console.error('\n  Could not start: ' + (e.code === 'EADDRINUSE' ? 'the app is already running (port ' + PORT + ' busy). Close the other window first.' : e.message)); process.exit(1); });
