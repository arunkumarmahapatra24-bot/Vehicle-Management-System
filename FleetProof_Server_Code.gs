/**
 * FleetProof server — Google Apps Script attached to the FleetProof Google Sheet.
 * Every user of the GitHub page reads and writes this one Sheet through this script.
 *
 * Install (once):
 *   1. Open the Sheet → Extensions → Apps Script. Delete what's there, paste this file, Save.
 *   2. Choose the function "setup" in the toolbar and press Run. Allow the permissions.
 *   3. Deploy → New deployment → type "Web app".
 *        Execute as: Me      Who has access: Anyone
 *      Press Deploy and copy the Web app URL (ends in /exec).
 *   4. Paste that URL into SCRIPT_URL in CONFIG at the top of index.html on GitHub.
 *
 * After changing this script later: Deploy → Manage deployments → ✎ → Version: New version → Deploy.
 * (The URL stays the same.)
 *
 * The Sheet itself does NOT need to be shared publicly. People sign in with FleetProof
 * usernames kept in the hidden "Users" tab; QR scans only ever see one vehicle.
 */

const TABS = {
  Vehicles: ['Reg No', 'Type', 'Make', 'Model', 'Year', 'Department', 'Site', 'Driver', 'Route', 'Location', 'Status', 'Photo URL',
    'RC No', 'RC Expiry', 'RC Link', 'Insurance No', 'Insurance Expiry', 'Insurance Link', 'PUC No', 'PUC Expiry', 'PUC Link',
    'Fitness No', 'Fitness Expiry', 'Fitness Link', 'Road Tax No', 'Road Tax Expiry', 'Road Tax Link', 'Permit No', 'Permit Expiry', 'Permit Link',
    'FE Type', 'FE Capacity', 'FE Serial', 'FE Last Inspection', 'FE Next Due', 'Odometer', 'Next Service Due', 'Next Service Km', 'Notes',
    'ID', 'Updated', 'Updated By', 'FleetProof Data'],
  Drivers: ['Name', 'Phone', 'Licence No', 'Category', 'Licence Expiry', 'Issue Date', 'Department', 'Site', 'Photo URL', 'Status', 'ID', 'Updated', 'Updated By'],
  FuelLog: ['ID', 'Reg No', 'Date', 'Odometer', 'Litres', 'Amount', 'Station', 'Added By', 'Added On'],
  ServiceLog: ['ID', 'Reg No', 'Date', 'Odometer', 'Type', 'Work', 'Vendor', 'Cost', 'Next Service Date', 'Next Service Km', 'Added By', 'Added On'],
  GateLog: ['ID', 'Date', 'Time', 'Gate', 'Direction', 'Reg No', 'Result', 'Reasons', 'Driver', 'Checked By'],
  Trend: ['Date', 'Score', 'Vehicles', 'Fully Compliant', 'Expired', 'Due 30 Days', 'Detail'],
  Settings: ['Key', 'Value'],
  Users: ['Username', 'Name', 'Role', 'Department', 'Password Hash', 'Must Change', 'Updated']
};
// who may write to which tab
const WRITE = { Vehicles: ['admin'], Drivers: ['admin'], FuelLog: ['admin'], ServiceLog: ['admin'], GateLog: ['admin', 'gate'], Trend: ['admin', 'viewer', 'gate'], Settings: ['admin'] };
const GATE_DAYS = 60;

/* ───────── one-time setup ───────── */
function setup() {
  const book = SpreadsheetApp.getActive();
  Object.keys(TABS).forEach(function (name) {
    let s = book.getSheetByName(name);
    if (!s) s = book.insertSheet(name);
    const want = TABS[name];
    if (s.getLastRow() === 0) {
      s.getRange(1, 1, 1, want.length).setValues([want]);
    } else {
      const have = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
      const miss = want.filter(function (h) { return have.map(hk).indexOf(hk(h)) < 0 && !aliasPresent(name, h, have); });
      if (miss.length) s.getRange(1, have.length + 1, 1, miss.length).setValues([miss]);
    }
    s.getRange(1, 1, 1, s.getLastColumn()).setFontWeight('bold');
    s.setFrozenRows(1);
    // plain text everywhere: dates and numbers round-trip exactly, no locale surprises
    s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).setNumberFormat('@');
  });
  const users = book.getSheetByName('Users');
  if (users.getLastRow() < 2) users.appendRow(['admin', 'Administrator', 'admin', '', sha256('fp|admin|Admin@VGU1'), 'TRUE', String(Date.now())]);
  users.hideSheet();
  secret(); folder();
  return 'FleetProof is set up. Now deploy as a Web app (Deploy → New deployment).';
}
// an existing "Vehicle No" column counts as "Reg No", etc.
function aliasPresent(tab, h, have) {
  const al = { 'Reg No': ['regno', 'registrationno', 'registrationnumber', 'vehicleno', 'vehiclenumber', 'vehicle', 'regnumber'], 'Department': ['dept'], 'Licence No': ['licenseno', 'dlno', 'licence', 'license'], 'Licence Expiry': ['licenseexpiry', 'dlexpiry', 'validupto'] };
  const a = al[h]; if (!a) return false; const hv = have.map(hk); return a.some(function (x) { return hv.indexOf(x) >= 0; });
}

/* ───────── HTTP ───────── */
function doGet() { return out({ ok: true, app: 'FleetProof', msg: 'FleetProof server is running.' }); }
function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    const fn = ACTIONS[b.action];
    if (!fn) throw err('Unknown action ' + b.action);
    const r = fn(b) || {};
    r.ok = true; return out(r);
  } catch (x) {
    return out({ ok: false, error: x.message || String(x), code: x.code || 'error', current: x.current || null });
  }
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function err(m, code, current) { const e = new Error(m); e.code = code; e.current = current; return e; }

const ACTIONS = {
  ping: function () { return { now: Date.now() }; },
  login: function (b) {
    const u = findUser(b.u);
    if (!u || u.h !== b.h) throw err('Username or password is wrong.', 'login');
    return { token: makeToken(u.u), user: pubUser(u) };
  },
  read: function (b) {
    const me = auth(b.token);
    const t = {};
    ['Vehicles', 'Drivers', 'FuelLog', 'ServiceLog', 'Trend', 'Settings'].forEach(function (n) { t[n] = readTab(n); });
    const g = readTab('GateLog'), cut = ymd(new Date(Date.now() - GATE_DAYS * 864e5)), di = g[0].map(hk).indexOf('date');
    t.GateLog = [g[0]].concat(g.slice(1).filter(function (r) { return String(r[di]) >= cut; }));
    return { tabs: t, user: pubUser(me), now: Date.now() };
  },
  // QR scan: no sign-in, one vehicle only
  public: function (b) {
    const v = readTab('Vehicles'), h = v[0], ri = h.map(hk), rc = keyIndex(h, 'Reg No'), sc = ri.indexOf('status');
    const row = v.slice(1).filter(function (r) { return norm(r[rc]) === norm(b.reg); })[0];
    if (!row) return { found: false };
    if (sc >= 0 && /^(inactive|deleted|sold|scrapped|condemned)$/i.test(row[sc])) return { found: false, inactive: true };
    const res = { found: true, hdr: h, row: row };
    const dcol = ri.indexOf('driver');
    if (dcol >= 0 && row[dcol]) {
      const d = readTab('Drivers'), dh = d[0], li = keyIndex(dh, 'Licence No'), ni = dh.map(hk).indexOf('name');
      const dr = d.slice(1).filter(function (r) { return (li >= 0 && norm(r[li]) === norm(row[dcol])) || (ni >= 0 && String(r[ni]).trim().toLowerCase() === String(row[dcol]).trim().toLowerCase()); })[0];
      if (dr) { const keep = ['name', 'category', 'licenceexpiry', 'licenseexpiry', 'photourl']; res.dhdr = dh; res.drow = dr.map(function (c, i) { return keep.indexOf(hk(dh[i])) >= 0 ? c : ''; }); }
    }
    return res;
  },
  upsert: function (b) {
    const me = auth(b.token); can(me, b.tab);
    return withLock(function () { return upsert(b.tab, b.keys, b.row, b.ver, b.isNew, me.u); });
  },
  saveVehicle: function (b) {
    const me = auth(b.token); can(me, 'Vehicles');
    return withLock(function () {
      const r = b.row ? upsert('Vehicles', b.keys, b.row, b.ver, b.isNew, me.u) : {};
      const now = String(Date.now());
      if ((b.addFuel || []).length) appendRows('FuelLog', b.addFuel.map(function (x) { x['Added By'] = me.u; x['Added On'] = now; return x; }));
      if ((b.addMaint || []).length) appendRows('ServiceLog', b.addMaint.map(function (x) { x['Added By'] = me.u; x['Added On'] = now; return x; }));
      if ((b.delFuel || []).length) deleteIds('FuelLog', b.delFuel);
      if ((b.delMaint || []).length) deleteIds('ServiceLog', b.delMaint);
      return r;
    });
  },
  saveSettings: function (b) {
    const me = auth(b.token); can(me, 'Settings');
    return withLock(function () {
      const s = sh('Settings'), d = s.getDataRange().getValues();
      Object.keys(b.settings || {}).forEach(function (k) {
        const v = JSON.stringify(b.settings[k]); let i = -1;
        for (let r = 1; r < d.length; r++) if (d[r][0] === k) { i = r; break; }
        if (i > 0) s.getRange(i + 1, 2).setValue(v); else { s.appendRow([k, v]); d.push([k, v]); }
      });
      return {};
    });
  },
  upload: function (b) {
    const me = auth(b.token); if (['admin'].indexOf(me.role) < 0) throw err('Only administrators can upload photos.', 'role');
    const blob = Utilities.newBlob(Utilities.base64Decode(b.data), b.mime || 'image/jpeg', b.name || ('photo_' + Date.now() + '.jpg'));
    const f = folder().createFile(blob);
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
    catch (x) { try { f.setSharing(DriveApp.Access.DOMAIN_WITH_LINK, DriveApp.Permission.VIEW); } catch (y) {} }
    return { id: f.getId(), url: 'https://drive.google.com/thumbnail?id=' + f.getId() + '&sz=w800' };
  },
  users: function (b) { const me = auth(b.token); admin(me); return { users: allUsers().map(pubUser) }; },
  saveUser: function (b) {
    const me = auth(b.token); admin(me);
    const u = String(b.u || '').toLowerCase().replace(/[^a-z0-9._-]/g, '');
    if (!u) throw err('Username can use letters, numbers, dot, dash and underscore.');
    if (['admin', 'viewer', 'gate'].indexOf(b.role) < 0) throw err('Unknown role');
    return withLock(function () {
      const ex = findUser(u);
      if (b.isNew && ex) throw err('That username exists.');
      if (!ex && !b.h) throw err('Set a password for the new user.');
      const row = { 'Username': u, 'Name': b.name || '', 'Role': b.role, 'Department': b.dept || '', 'Updated': String(Date.now()) };
      if (b.h) { row['Password Hash'] = b.h; row['Must Change'] = b.mustChange ? 'TRUE' : 'FALSE'; }
      if (ex && ex.role === 'admin' && b.role !== 'admin' && allUsers().filter(function (x) { return x.role === 'admin'; }).length < 2) throw err('Keep at least one administrator.');
      upsertRaw('Users', [['Username', u]], row);
      return {};
    });
  },
  delUser: function (b) {
    const me = auth(b.token); admin(me);
    if (norm(b.u) === norm(me.u)) throw err('You can’t remove yourself.');
    return withLock(function () { deleteWhere('Users', 'Username', b.u); return {}; });
  },
  changePw: function (b) {
    const me = auth(b.token);
    if (me.h !== b.old) throw err('Current password is wrong.', 'login');
    return withLock(function () { upsertRaw('Users', [['Username', me.u]], { 'Password Hash': b.h, 'Must Change': 'FALSE', 'Updated': String(Date.now()) }); return {}; });
  }
};

/* ───────── sheet helpers ───────── */
function sh(n) { const s = SpreadsheetApp.getActive().getSheetByName(n); if (!s) throw err('The "' + n + '" tab is missing. Run setup in Apps Script.'); return s; }
function hk(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }
function norm(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function ymd(d) { return Utilities.formatDate(d, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd'); }
function readTab(n) {
  const s = sh(n); if (s.getLastRow() === 0) return [TABS[n] || []];
  const tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return s.getDataRange().getValues().map(function (r) {
    return r.map(function (c) { if (c instanceof Date) return c.getFullYear() < 1901 ? Utilities.formatDate(c, tz, 'HH:mm:ss') : Utilities.formatDate(c, tz, 'yyyy-MM-dd'); return c; });
  });
}
function keyIndex(hdr, name) {
  const h = hdr.map(hk), i = h.indexOf(hk(name)); if (i >= 0) return i;
  const al = { regno: ['registrationno', 'registrationnumber', 'vehicleno', 'vehiclenumber', 'vehicle', 'regnumber', 'vehicleregno'], licenceno: ['licenseno', 'dlno', 'licence', 'license', 'dlnumber'] }[hk(name)] || [];
  for (let k = 0; k < al.length; k++) { const j = h.indexOf(al[k]); if (j >= 0) return j; }
  return -1;
}
function ensureCols(s, hdr, names) {
  const miss = names.filter(function (k) { return keyIndex(hdr, k) < 0; });
  if (miss.length) {
    s.getRange(1, hdr.length + 1, 1, miss.length).setValues([miss]).setFontWeight('bold');
    s.getRange(1, hdr.length + 1, s.getMaxRows(), miss.length).setNumberFormat('@');
    hdr = hdr.concat(miss);
  }
  return hdr;
}
function findRow(data, hdr, keys) {
  for (let k = 0; k < keys.length; k++) {
    const col = keyIndex(hdr, keys[k][0]), val = norm(keys[k][1]);
    if (col < 0 || !val) continue;
    for (let i = 1; i < data.length; i++) if (norm(data[i][col]) === val) return i;
  }
  return -1;
}
// versioned write: refuses if someone else saved the row after this user loaded it
function upsert(tab, keys, row, ver, isNew, who) {
  const s = sh(tab), data = s.getDataRange().getValues();
  let hdr = data[0].map(String);
  hdr = ensureCols(s, hdr, Object.keys(row).concat(['Updated', 'Updated By']));
  const ri = findRow(data, hdr, keys || []);
  const ui = keyIndex(hdr, 'Updated'), st = keyIndex(hdr, 'Status');
  if (ri > 0) {
    const cur = data[ri];
    const deleted = st >= 0 && /^(deleted|inactive|sold|scrapped)$/i.test(String(cur[st]));
    if (isNew && !deleted && tab !== 'GateLog' && tab !== 'Trend') throw err('Someone already added this record.', 'conflict', rowObj(hdr, cur));
    const curVer = +cur[ui] || 0;
    if (!isNew && ver != null && curVer > +ver) throw err('Someone else changed this record after you opened it.', 'conflict', rowObj(hdr, cur));
  }
  const now = String(Date.now());
  const arr = ri > 0 ? data[ri].slice() : hdr.map(function () { return ''; });
  while (arr.length < hdr.length) arr.push('');
  Object.keys(row).forEach(function (k) { const c = keyIndex(hdr, k); if (c >= 0) arr[c] = row[k] == null ? '' : String(row[k]); });
  arr[ui] = now; arr[keyIndex(hdr, 'Updated By')] = who || '';
  if (ri > 0) s.getRange(ri + 1, 1, 1, hdr.length).setValues([arr]);
  else s.appendRow(arr);
  return { updated: +now };
}
function upsertRaw(tab, keys, row) {
  const s = sh(tab), data = s.getDataRange().getValues(); let hdr = data[0].map(String);
  hdr = ensureCols(s, hdr, Object.keys(row));
  const ri = findRow(data, hdr, keys);
  const arr = ri > 0 ? data[ri].slice() : hdr.map(function () { return ''; });
  while (arr.length < hdr.length) arr.push('');
  Object.keys(row).forEach(function (k) { arr[keyIndex(hdr, k)] = String(row[k]); });
  if (ri > 0) s.getRange(ri + 1, 1, 1, hdr.length).setValues([arr]); else s.appendRow(arr);
}
function rowObj(hdr, r) { const o = {}; hdr.forEach(function (h, i) { o[h] = r[i]; }); return o; }
function appendRows(tab, objs) {
  const s = sh(tab), data = s.getDataRange().getValues(); let hdr = data[0].map(String);
  const keys = {}; objs.forEach(function (o) { Object.keys(o).forEach(function (k) { keys[k] = 1; }); });
  hdr = ensureCols(s, hdr, Object.keys(keys));
  const idi = keyIndex(hdr, 'ID'), have = {};
  if (idi >= 0) data.slice(1).forEach(function (r) { have[r[idi]] = 1; });
  const rows = objs.filter(function (o) { return !o.ID || !have[o.ID]; }).map(function (o) { return hdr.map(function (h) { const k = Object.keys(o).filter(function (x) { return hk(x) === hk(h); })[0]; return k ? String(o[k] == null ? '' : o[k]) : ''; }); });
  if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, hdr.length).setValues(rows);
}
function deleteIds(tab, ids) { const set = {}; ids.forEach(function (i) { set[i] = 1; }); deleteRowsWhere(tab, 'ID', function (v) { return set[v]; }); }
function deleteWhere(tab, col, val) { deleteRowsWhere(tab, col, function (v) { return norm(v) === norm(val); }); }
function deleteRowsWhere(tab, col, test) {
  const s = sh(tab), data = s.getDataRange().getValues(), c = keyIndex(data[0].map(String), col); if (c < 0) return;
  for (let i = data.length - 1; i >= 1; i--) if (test(data[i][c])) s.deleteRow(i + 1);
}
function withLock(fn) { const l = LockService.getScriptLock(); l.waitLock(25000); try { return fn(); } finally { SpreadsheetApp.flush(); l.releaseLock(); } }

/* ───────── users & sessions ───────── */
function allUsers() {
  const d = readTab('Users'), h = d[0].map(hk);
  const ix = function (n) { return h.indexOf(n); };
  return d.slice(1).filter(function (r) { return r[ix('username')]; }).map(function (r) {
    return { u: String(r[ix('username')]).toLowerCase(), name: r[ix('name')], role: r[ix('role')] || 'viewer', dept: r[ix('department')] || '', h: String(r[ix('passwordhash')]), mustChange: /^true$/i.test(String(r[ix('mustchange')])) };
  });
}
function findUser(u) { u = String(u || '').toLowerCase().trim(); return allUsers().filter(function (x) { return x.u === u; })[0] || null; }
function pubUser(u) { return { u: u.u, name: u.name, role: u.role, dept: u.dept, mustChange: u.mustChange }; }
function secret() { const p = PropertiesService.getScriptProperties(); let s = p.getProperty('FP_SECRET'); if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('FP_SECRET', s); } return s; }
function sign(u, exp) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(u + '|' + exp, secret())); }
function makeToken(u) { const exp = Date.now() + 30 * 864e5; return u + '|' + exp + '|' + sign(u, exp); }
function auth(t) {
  const p = String(t || '').split('|');
  if (p.length !== 3) throw err('Please sign in.', 'auth');
  if (+p[1] < Date.now() || sign(p[0], p[1]) !== p[2]) throw err('Your session has expired. Sign in again.', 'auth');
  const u = findUser(p[0]); if (!u) throw err('This user no longer exists.', 'auth');
  return u;
}
function admin(me) { if (me.role !== 'admin') throw err('Only administrators can do that.', 'role'); }
function can(me, tab) { const w = WRITE[tab]; if (!w) throw err('Unknown tab ' + tab); if (w.indexOf(me.role) < 0) throw err('Your role can’t change ' + tab + '.', 'role'); }
function sha256(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function folder() {
  const p = PropertiesService.getScriptProperties(); const id = p.getProperty('FP_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('FleetProof files'); p.setProperty('FP_FOLDER', f.getId()); return f;
}
