/** @OnlyCurrentDoc */
const COMPANY = 'PT. KELOLA PANGAN INDONESIA';

// The app page now lives outside Apps Script (see doPost below). This deployment runs as the owner
// for anyone, so it must NOT serve the old page: google.script.run calls from it would skip sign-in.
function doGet() {
  return HtmlService.createHtmlOutput('<p style="font:16px sans-serif;padding:20px">StokPas has moved. Open the new StokPas link.</p>')
    .setTitle('StokPas');
}
// Email of the person making the current request. For API calls from the standalone page it is the
// Google account verified in doPost; for the old Apps Script page it is the signed-in user.
var REQ_EMAIL = '';
function me_() {
  if (REQ_EMAIL) return REQ_EMAIL;
  return Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '';
}
function norm_(s) { return String(s || '').replace(/\s+/g, ' ').trim().toUpperCase(); }
function r6_(x) { return Math.round(Number(x) * 1e6) / 1e6; }

// ---------- units ----------
// Units tab: A Code, B Name, C Base UoM, D UoM 2, E Ratio 2, F UoM 3, G Ratio 3
// Ratio = how many BASE units are in one of that unit (e.g. CTN 120 = 120 PCS).
function unitMaps_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Units');
  const byCode = {}, byName = {};
  if (!sh || sh.getLastRow() < 2) return { byCode: byCode, byName: byName };
  sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(r => {
    const list = [], seen = {};
    const add = (u, ratio) => {
      u = String(u || '').trim().toUpperCase(); ratio = Number(ratio);
      if (!u || !(ratio > 0) || seen[u]) return;
      seen[u] = 1; list.push({ u: u, r: ratio });
    };
    add(r[2], 1); add(r[3], r[4]); add(r[5], r[6]);
    if (!list.length) return;
    list.sort((a, b) => b.r - a.r);
    const code = String(r[0]).trim(), name = norm_(r[1]);
    if (code && !byCode[code]) byCode[code] = list;
    if (name && !byName[name]) byName[name] = list;
  });
  return { byCode: byCode, byName: byName };
}
function unitsFor_(code, name, maps) {
  return maps.byCode[String(code || '').trim()] || maps.byName[norm_(name)] || null;
}
// Helper2 tab: A Product name, E Storage, F Code
function storageMap_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Helper2');
  const byCode = {}, byName = {}, list = [];
  if (!sh || sh.getLastRow() < 2) return { byCode: byCode, byName: byName, list: list };
  sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => {
    const s = String(r[4]).trim();
    if (!s) return;
    if (list.indexOf(s) < 0) list.push(s);
    const code = String(r[5]).trim(), name = norm_(r[0]);
    if (code && !byCode[code]) byCode[code] = s;
    if (name && !byName[name]) byName[name] = s;
  });
  return { byCode: byCode, byName: byName, list: list };
}
function storageOf_(code, name, sm) {
  return sm.byCode[String(code || '').trim()] || sm.byName[norm_(name)] || '';
}
function itemRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Items'), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, 2).getValues()
    .filter(r => r[1]).map(r => ({ c: String(r[0]).trim(), n: String(r[1]) }));
}

function getData() {
  const ss = SpreadsheetApp.getActive(), maps = unitMaps_(), sm = storageMap_();
  const items = itemRows_().map(i => ({ c: i.c, n: i.n, us: unitsFor_(i.c, i.n, maps), s: storageOf_(i.c, i.n, sm) }));
  const li = ss.getSheetByName('Lists'), m = li.getLastRow() - 1;
  const L = m < 1 ? [] : li.getRange(2, 1, m, 2).getValues();
  return {
    email: me_(),
    items: items,
    storages: sm.list,
    outlets: L.map(r => r[0]).filter(String).map(String),
    uoms: L.map(r => r[1]).filter(String).map(String)
  };
}

// ---------- stock ----------
function baseQty_(r) {              // r = Log row; column I = base qty, blank on old rows
  return (r[8] === '' || r[8] === null || r[8] === undefined) ? Number(r[5]) : Number(r[8]);
}
function getStock(product) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Log');
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  let bal = 0;
  sh.getRange(2, 1, n, 10).getValues().forEach(r => {
    if (r[3] === product) bal += (r[2] === 'IN' ? 1 : -1) * baseQty_(r);
  });
  return r6_(bal);
}

// ---------- stock list (all products) ----------
// asOf: '' = now (every Log row), or 'yyyy-MM-dd' = balance up to the end of that day.
// storage: '' = all storages. Read only, nothing is written to the sheet.
function getStockAll(asOf, storage) {
  asOf = String(asOf || '').trim();
  if (asOf && !/^\d{4}-\d{2}-\d{2}$/.test(asOf)) throw new Error('Invalid date.');
  storage = String(storage || '').trim();
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName('Log'), n = sh.getLastRow() - 1;
  const maps = unitMaps_(), sm = storageMap_(), codeOf = {}, prod = {}, order = [];
  itemRows_().forEach(i => {
    if (!(i.n in codeOf)) codeOf[i.n] = i.c;
    if (!prod[i.n]) { prod[i.n] = { n: i.n, b: 0, i: 0, o: 0, last: '' }; order.push(i.n); }
  });
  if (n > 0) sh.getRange(2, 1, n, 10).getValues().forEach(r => {
    const type = r[2];
    if (type !== 'IN' && type !== 'OUT') return;
    const name = String(r[3]);
    if (!name) return;
    const base = baseQty_(r);
    if (!(base >= 0)) return;
    const ts = r[0] instanceof Date ? r[0] : new Date(r[0]);
    const ok = !isNaN(ts.getTime());
    const day = ok ? Utilities.formatDate(ts, tz, 'yyyy-MM-dd') : '';
    if (asOf && (!day || day > asOf)) return;
    let p = prod[name];
    if (!p) { p = prod[name] = { n: name, b: 0, i: 0, o: 0, last: '' }; order.push(name); }
    if (type === 'IN') { p.b += base; p.i += base; } else { p.b -= base; p.o += base; }
    if (day > p.last) p.last = day;
  });
  const rows = order.map(k => prod[k]).map(p => {
    const code = codeOf[p.n] || '';
    return { c: code, n: p.n, s: storageOf_(code, p.n, sm), us: unitsFor_(code, p.n, maps),
             b: r6_(p.b), mv: !!(p.i || p.o), last: p.last };
  }).filter(x => !storage || x.s === storage)
    .sort((a, b) => a.n < b.n ? -1 : a.n > b.n ? 1 : 0);
  return { asOf: asOf, storage: storage, rows: rows, email: me_(), company: COMPANY, tz: tz,
           at: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm') };
}

function saveRows(type, outlet, lines) {
  if (['IN', 'OUT'].indexOf(type) < 0) throw new Error('Invalid type.');
  if (type === 'OUT' && !outlet) throw new Error('Customer is required for OUT.');
  if (!lines || !lines.length || lines.length > 200) throw new Error('Nothing to save.');
  const email = me_();
  if (!email) throw new Error('Your email was not detected. Sign in with your Google account.');
  const maps = unitMaps_(), codeOf = {}, itemOf = {};
  itemRows_().forEach(i => { if (!(i.n in codeOf)) codeOf[i.n] = i.c; const k = norm_(i.n); if (!itemOf[k]) itemOf[k] = i.n; });
  // Only customers in the Lists tab and products in the Items tab can be saved.
  if (outlet) {
    const o = outletNames_().find(x => norm_(x) === norm_(outlet));
    if (!o) throw new Error('Customer "' + outlet + '" is not in the customer list. Add it to the Lists tab first.');
    outlet = o;
  }
  const now = new Date();
  const rows = lines.map(l => {
    const q = Number(l.q), u = String(l.u || '').trim().toUpperCase();
    if (!l.n || !u || !(q > 0)) throw new Error('Each line needs a product, quantity above 0 and UoM.');
    const known = itemOf[norm_(l.n)];
    if (!known) throw new Error('Product "' + l.n + '" is not in the Items list. Add it to the sheet first.');
    l = { n: known, q: l.q, u: l.u };
    const us = unitsFor_(codeOf[String(l.n)], l.n, maps);
    let ratio = 1, baseU = '';
    if (us) {
      const m = us.find(x => x.u === u);
      if (!m) throw new Error(u + ' is not a valid UoM for ' + l.n);
      ratio = m.r;
      const b = us.find(x => x.r === 1); baseU = b ? b.u : '';
    }
    return { name: String(l.n), q: q, u: u, base: r6_(q * ratio), baseU: baseU };
  });
  const out = rows.map(x => [now, email, type, x.name, outlet || '', x.q, x.u, '', x.base, x.baseU]);   // H (photo) left blank
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Log');
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, out.length, 10).setValues(out);
    // Column K = running balance text. Copy the formula from K2 so new rows get it too.
    if (start > 2 && sh.getRange('K2').getFormula())
      sh.getRange('K2').copyTo(sh.getRange(start, 11, out.length, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return out.length;
}

// ---------- daily mutation report ----------
function getReport(fromS, toS, storage) {
  const re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(fromS) || !re.test(toS)) throw new Error('Invalid date.');
  if (fromS > toS) { const t = fromS; fromS = toS; toS = t; }
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  const sh = ss.getSheetByName('Log'), n = sh.getLastRow() - 1;
  const maps = unitMaps_(), sm = storageMap_(), codeOf = {};
  storage = String(storage || '').trim();
  itemRows_().forEach(i => { if (!(i.n in codeOf)) codeOf[i.n] = i.c; });
  const prod = {};
  if (n > 0) sh.getRange(2, 1, n, 10).getValues().forEach(r => {
    const ts = r[0] instanceof Date ? r[0] : new Date(r[0]);
    if (isNaN(ts.getTime())) return;
    const day = Utilities.formatDate(ts, tz, 'yyyy-MM-dd');
    if (day > toS) return;
    const type = r[2];
    if (type !== 'IN' && type !== 'OUT') return;
    const name = String(r[3]), base = baseQty_(r);
    if (!(base >= 0)) return;
    if (storage && storageOf_(codeOf[name], name, sm) !== storage) return;
    const p = prod[name] || (prod[name] = { n: name, open: 0, i: 0, o: 0, tx: [] });
    if (day < fromS) p.open += (type === 'IN' ? 1 : -1) * base;
    else {
      if (type === 'IN') p.i += base; else p.o += base;
      p.tx.push({ t: Utilities.formatDate(ts, tz, 'yyyy-MM-dd HH:mm'), e: String(r[1]), ty: type,
                  o: String(r[4]), q: Number(r[5]), u: String(r[6]) });
    }
  });
  const rows = Object.keys(prod).map(k => prod[k]).filter(p => p.i || p.o).map(p => {
    const code = codeOf[p.n] || '';
    p.tx.sort((a, b) => a.t < b.t ? -1 : a.t > b.t ? 1 : 0);
    return { c: code, n: p.n, s: storageOf_(code, p.n, sm), us: unitsFor_(code, p.n, maps), tx: p.tx,
             open: r6_(p.open), i: r6_(p.i), o: r6_(p.o), close: r6_(p.open + p.i - p.o) };
  }).sort((a, b) => a.n < b.n ? -1 : a.n > b.n ? 1 : 0);
  return { from: fromS, to: toS, storage: storage, rows: rows, email: me_(), company: COMPANY, tz: tz };
}

function outletNames_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Lists'), n = sh.getLastRow() - 1;
  return n < 1 ? [] : sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])).filter(x => x.trim());
}

// ---------- add new customer / product ----------
// Turned off: products and customers must be added in the sheet itself.
function lastIdx_(vals) {
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i]).trim() !== '') return i;
  return -1;
}
function noteNew_(ss, type, name) {
  const sh = ss.getSheetByName('New entries') || ss.insertSheet('New entries');
  if (sh.getLastRow() === 0) sh.appendRow(['Timestamp', 'User email', 'Type', 'Name']);
  sh.appendRow([new Date(), me_(), type, name]);
}
function addOutlet(name) {
  throw new Error('Adding new customers from the app is turned off. Add it to the Lists tab in the sheet.');
  name = norm_(name);
  if (name.length < 2 || name.length > 120) throw new Error('Name must be 2 to 120 characters.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Lists');
    const n = Math.max(sh.getLastRow() - 1, 1);
    const vals = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]));
    const found = vals.find(v => norm_(v) === name);
    if (found) return found;
    sh.getRange(lastIdx_(vals) + 3, 1).setValue(name);
    noteNew_(ss, 'OUTLET', name);
    SpreadsheetApp.flush();
    return name;
  } finally { lock.releaseLock(); }
}
function addProduct(name) {
  throw new Error('Adding new products from the app is turned off. Add it to the Items tab in the sheet.');
  name = norm_(name);
  if (name.length < 2 || name.length > 160) throw new Error('Name must be 2 to 160 characters.');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('Items');
    const n = Math.max(sh.getLastRow() - 1, 1);
    const vals = sh.getRange(2, 2, n, 1).getValues().map(r => String(r[0]));
    const found = vals.find(v => norm_(v) === name);
    if (found) return found;
    sh.getRange(lastIdx_(vals) + 3, 2).setValue(name);   // code in column A stays empty
    noteNew_(ss, 'PRODUCT', name);
    SpreadsheetApp.flush();
    return name;
  } finally { lock.releaseLock(); }
}


// ---------- scan order (RawBreak) ----------
// RawBreak tab: A Order no, C Order date, E Customer, G Item code, I Item name, K Qty, M UoM.
// One order can be on many rows; every row whose column A matches is returned. Read only.
function getOrder(no) {
  no = norm_(no);
  if (!no || no.length > 60) throw new Error('Enter an order number.');
  const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('RawBreak');
  if (!sh) throw new Error('The RawBreak tab was not found.');
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const tz = ss.getSpreadsheetTimeZone(), maps = unitMaps_();
  const byCode = {}, byName = {};
  itemRows_().forEach(i => {
    if (i.c && !byCode[i.c]) byCode[i.c] = i;
    const k = norm_(i.n); if (!byName[k]) byName[k] = i;
  });
  const vals = sh.getRange(2, 1, n, 13).getValues();
  let date = '', cust = '';
  const lines = [], seen = {};
  vals.forEach(r => {
    if (norm_(r[0]) !== no) return;
    if (!cust) cust = String(r[4]).replace(/\s+/g, ' ').trim();
    if (!date) date = r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'dd MMM yyyy') : String(r[2]).trim();
    const code = String(r[6]).trim(), raw = String(r[8]).replace(/\s+/g, ' ').trim();
    if (!code && !raw) return;
    const it = byCode[code] || byName[norm_(raw)] || null;   // use the Items spelling so Log matches
    const name = it ? it.n : raw, c = it ? it.c : code;
    const q = Number(String(r[10]).replace(',', '.')) || 0;
    const u = String(r[12]).trim().toUpperCase();
    const key = name + '|' + u;
    if (seen[key]) { seen[key].q = r6_(seen[key].q + q); return; }
    const l = { c: c, n: name, q: q, u: u, us: unitsFor_(c, name, maps), known: !!it };
    seen[key] = l; lines.push(l);
  });
  if (!lines.length) return null;
  const outs = ss.getSheetByName('Lists').getRange(2, 1, Math.max(ss.getSheetByName('Lists').getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]));
  const match = outs.find(o => norm_(o) === norm_(cust));
  return { no: no, date: date, customer: match || cust, custKnown: !!match, lines: lines };
}

// Balance in base units for several products, one pass over Log. Read only.
function getStockMany(names) {
  const want = {}; (names || []).slice(0, 300).forEach(x => { want[String(x)] = 0; });
  const sh = SpreadsheetApp.getActive().getSheetByName('Log'), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 10).getValues().forEach(r => {
    const k = String(r[3]);
    if (!(k in want) || (r[2] !== 'IN' && r[2] !== 'OUT')) return;
    want[k] += (r[2] === 'IN' ? 1 : -1) * baseQty_(r);
  });
  Object.keys(want).forEach(k => { want[k] = r6_(want[k]); });
  return want;
}

// =====================================================================
// JSON API for the standalone StokPas page (live camera needs a page outside Apps Script).
// Deploy: Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
// Every request must carry a Google sign-in token. The token is checked with Google, and the
// email must be listed in column A of the "Users" tab (the script owner is always allowed).
// Script property OAUTH_CLIENT_ID = the OAuth Web client ID used by the page.
// =====================================================================
const API_FNS = { getData: getData, getStock: getStock, getStockAll: getStockAll, saveRows: saveRows,
  getReport: getReport, getOrder: getOrder, getStockMany: getStockMany };

function doPost(e) {
  let body;
  try { body = JSON.parse(e && e.postData ? e.postData.contents : '{}'); }
  catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  let email;
  try { email = verifyToken_(String(body.token || '')); }
  catch (err) { return json_({ ok: false, auth: true, error: err.message }); }
  if (!isAllowed_(email)) return json_({ ok: false, auth: true, denied: true,
    error: email + ' is not allowed to use StokPas. Ask the admin to add it to the Users tab.' });
  const fn = API_FNS[String(body.fn || '')];
  if (!fn) return json_({ ok: false, error: 'Unknown action.' });
  REQ_EMAIL = email;
  try { return json_({ ok: true, result: fn.apply(null, Array.isArray(body.args) ? body.args : []) }); }
  catch (err) { return json_({ ok: false, error: err && err.message ? err.message : String(err) }); }
  finally { REQ_EMAIL = ''; }
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function verifyToken_(tok) {
  if (!tok || tok.length > 4096) throw new Error('Please sign in.');
  const clientId = PropertiesService.getScriptProperties().getProperty('OAUTH_CLIENT_ID');
  if (!clientId) throw new Error('The server is not set up: script property OAUTH_CLIENT_ID is missing.');
  const key = 'tok:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  const cache = CacheService.getScriptCache(), hit = cache.get(key);
  if (hit) return hit;
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tok),
    { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Your sign-in has expired. Please sign in again.');
  const t = JSON.parse(res.getContentText()), now = Math.floor(Date.now() / 1000), exp = Number(t.exp) || 0;
  if (t.aud !== clientId) throw new Error('Sign-in was for a different app.');
  if (['accounts.google.com', 'https://accounts.google.com'].indexOf(t.iss) < 0) throw new Error('Bad sign-in.');
  if (String(t.email_verified) !== 'true' || !t.email) throw new Error('Your Google email is not verified.');
  if (exp <= now + 30) throw new Error('Your sign-in has expired. Please sign in again.');
  const email = String(t.email).toLowerCase();
  cache.put(key, email, Math.min(exp - now - 30, 3000));
  return email;
}
// Users tab: A Email (header in row 1). Cached for 5 minutes.
function isAllowed_(email) {
  email = String(email || '').toLowerCase();
  if (!email) return false;
  if (email === String(Session.getEffectiveUser().getEmail()).toLowerCase()) return true;
  const cache = CacheService.getScriptCache();
  let list = cache.get('users');
  if (list === null) {
    const sh = SpreadsheetApp.getActive().getSheetByName('Users');
    const n = sh ? sh.getLastRow() - 1 : 0;
    list = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim().toLowerCase()).filter(String).join('\n') : '';
    cache.put('users', list, 300);
  }
  return list.split('\n').indexOf(email) >= 0;
}

// Run this once from the Apps Script editor (choose testSetup, click Run, allow everything).
// It checks the StokPas server setup and writes the result to the execution log.
function testSetup() {
  const out = [];
  const cid = PropertiesService.getScriptProperties().getProperty('OAUTH_CLIENT_ID');
  out.push('OAUTH_CLIENT_ID: ' + (cid ? 'OK (' + cid.slice(0, 12) + '...)' : 'MISSING'));
  try {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=test', { muteHttpExceptions: true });
    out.push('Google sign-in check: OK (connection works, HTTP ' + r.getResponseCode() + ')');
  } catch (e) { out.push('Google sign-in check: FAILED ' + e.message); }
  const sh = SpreadsheetApp.getActive().getSheetByName('Users');
  out.push('Users tab: ' + (sh ? Math.max(sh.getLastRow() - 1, 0) + ' email(s)' : 'MISSING (only the owner can sign in)'));
  out.push('Owner: ' + Session.getEffectiveUser().getEmail());
  Logger.log(out.join('\n'));
  return out.join('\n');
}
