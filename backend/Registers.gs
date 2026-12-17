
/* =====================================================================
 * Registers: fast, read-only views over Google Form response sheets
 * (Incoming material, QC job cards, Dispatch, ...). Configured in the
 * "Registers" tab of the database. Access is controlled through an Apps
 * item whose link is "#reg:<register id>".
 * ===================================================================== */
var REG_TTL = 21600; // cached copy kept up to 6 h; reloaded as soon as the sheet changes

function registers_() { return rows_('Registers'); }
function regFor_(me, id) {
  var r = registers_().filter(function (x) { return x.id === id; })[0];
  if (!r) throw new Error('Register not found.');
  if (me.role !== 'admin') {
    var ok = allowed_(me, rows_('Apps')).some(function (i) { return i.url === '#reg:' + id; });
    if (!ok) throw new Error('You do not have access to this register.');
  }
  return r;
}
function bigPut_(key, obj, ttl) {
  var s = JSON.stringify(obj), c = CacheService.getScriptCache(), parts = {}, n = Math.ceil(s.length / 90000);
  for (var i = 0; i < n; i++) parts[key + '_' + i] = s.substr(i * 90000, 90000);
  parts[key + '_n'] = String(n);
  try { c.putAll(parts, ttl); } catch (e) {}
}
function bigGet_(key) {
  var c = CacheService.getScriptCache(), n = Number(c.get(key + '_n') || 0); if (!n) return null;
  var keys = []; for (var i = 0; i < n; i++) keys.push(key + '_' + i);
  var got = c.getAll(keys), s = ''; for (var j = 0; j < n; j++) { if (got[keys[j]] == null) return null; s += got[keys[j]]; }
  return JSON.parse(s);
}
function driveIds_(v) {
  var out = [], re = /[-\w]{25,}/g, m, s = String(v || '');
  if (s.indexOf('drive.google.com') < 0 && s.indexOf('docs.google.com') < 0) return out;
  while ((m = re.exec(s))) out.push(m[0]);
  return out;
}
/** Loads a register sheet into {cols, photoCols, rows} with newest first. Cached. */
function regData_(r, fresh) {
  var key = 'reg_' + r.id, c = CacheService.getScriptCache();
  if (!fresh) {
    var hit = bigGet_(key);
    if (hit) {
      // Cheap change check (at most once a minute): reload only if the sheet was edited after our copy.
      if (Date.now() - hit.at < 120000 || c.get('chk_' + r.id)) return hit;
      var lu = 0; try { lu = DriveApp.getFileById(r.sheetId).getLastUpdated().getTime(); } catch (e) {}
      c.put('chk_' + r.id, '1', 60);
      if (lu && lu <= hit.at) return hit;
    }
  }
  if (r.kind === 'fms') return fmsBuild_(r, key);
  var ss = SpreadsheetApp.openById(r.sheetId), sh = ss.getSheetByName(r.tab), form = '';
  try { var fu = ss.getFormUrl(), fm = fu && fu.match(/\/forms\/d\/([-\w]+)/); if (fm) form = 'https://docs.google.com/forms/d/' + fm[1] + '/viewform'; } catch (e) {}
  var v = sh.getDataRange().getValues(), d = sh.getDataRange().getDisplayValues();
  var head = d.shift(); v.shift();
  var cols = head.map(function (h) { return String(h).replace(/\s+/g, ' ').trim(); });
  var photo = {};
  d.forEach(function (row) { row.forEach(function (c, k) { if (driveIds_(c).length) photo[k] = 1; }); });
  // Timestamp column: column A by default, or the column named in tsField.
  var tsK = 0, firstK = 1;
  if (r.tsField) { var tn = norm_(r.tsField); cols.forEach(function (c, k) { if (norm_(c) === tn) tsK = k; }); firstK = 0; }
  // Long JSON blobs (app data columns) are never shown.
  var skip = {};
  cols.forEach(function (c, k) { for (var j = 0; j < Math.min(d.length, 5); j++) { var s = String(d[j][k] || ''); if (s.length > 150 && /^[\[{]/.test(s)) skip[k] = 1; } });
  list_(r.hideFields).forEach(function (h) { var hn = norm_(h); cols.forEach(function (c, k) { if (norm_(c) === hn) skip[k] = 1; }); });
  var rows = [];
  for (var i = 0; i < d.length; i++) {
    if (!d[i].join('').trim()) continue;
    var ts = tsOf_(v[i][tsK]), f = {}, ph = [];
    cols.forEach(function (c, k) {
      if (skip[k]) return;
      if (photo[k]) { driveIds_(d[i][k]).forEach(function (id) { ph.push({ id: id, g: c }); }); }
      else if (k >= firstK && String(d[i][k]).trim() !== '') f[c] = d[i][k];
    });
    rows.push({ n: i + 2, ts: ts, f: f, ph: ph });
  }
  rows.sort(function (a, b) { return b.ts - a.ts || b.n - a.n; });
  var out = { cols: cols.filter(function (c, k) { return k >= firstK && !photo[k] && !skip[k]; }), photoCols: cols.filter(function (c, k) { return photo[k] && !skip[k]; }), rows: rows, form: form, at: Date.now() };
  bigPut_(key, out, REG_TTL);
  return out;
}
function tsOf_(tv) {
  if (tv instanceof Date) return tv.getTime();
  var m = String(tv || '').match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0)).getTime();
  return Date.parse(tv) || 0;
}
function norm_(s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); }
function field_(row, name) { if (!name) return ''; var n = norm_(name); for (var k in row.f) if (norm_(k) === n) return row.f[k]; return ''; }
function list_(s) { s = String(s || ''); return s.split(s.indexOf('|') >= 0 ? '|' : ',').map(function (x) { return x.trim(); }).filter(String); }

/** Main register query: filters, search, stats, facets and one page of rows. */
function regQuery_(me, q) {
  var r = regFor_(me, q.id), data = regData_(r, !!q.fresh && !q.offset), rows = data.rows;
  if (r.kind === 'fms') return { ok: true, kind: 'fms', reg: { id: r.id, title: r.title, titleField: r.titleField, subtitleField: r.subtitleField, keyFields: list_(r.keyFields), qtyField: r.qtyField, dueField: r.statusField, sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '' }, form: data.form || '', key: data.key, steps: data.steps, orders: data.orders, stats: { total: data.orders.length }, rows: [], at: data.at };
  var tz = TZ, today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), now = Date.now();
  var facetNames = list_(r.filters), flagH = Number(r.flagHours || 0);
  var fv = String(r.flagValue || ''), fm = fv.match(/^\s*(<=|>=|<|>)\s*(-?[\d.]+)\s*$/);
  function fhit(v) { if (!fm) return norm_(v) === norm_(fv); var n = parseFloat(String(v).replace(/[^0-9.\-]/g, '')), t = Number(fm[2]); if (isNaN(n) || String(v).trim() === '') return false; return fm[1] === '<=' ? n <= t : fm[1] === '>=' ? n >= t : fm[1] === '<' ? n < t : n > t; }
  function flagged(x) { return r.flagField && fhit(field_(x, r.flagField)) && (!flagH || (now - x.ts) > flagH * 3600e3); }
  var from = Number(q.from || 0), to = Number(q.to || 0), s = norm_(q.q), fs = q.filters || {};
  var hits = rows.filter(function (x) {
    if (from && x.ts < from) return false;
    if (to && x.ts > to) return false;
    for (var k in fs) if (fs[k] && norm_(field_(x, k)) !== norm_(fs[k])) return false;
    if (q.flagged && !flagged(x)) return false;
    if (s) { var hay = norm_(Object.keys(x.f).map(function (k) { return x.f[k]; }).join(' ')); if (hay.indexOf(s) < 0) return false; }
    return true;
  });
  var weekAgo = now - 7 * 864e5, qty = {};
  var stats = { total: rows.length, shown: hits.length, today: 0, week: 0, flagged: 0, photos: 0 };
  rows.forEach(function (x) {
    if (x.ts && Utilities.formatDate(new Date(x.ts), tz, 'yyyy-MM-dd') === today) stats.today++;
    if (x.ts > weekAgo) stats.week++;
    if (flagged(x)) stats.flagged++;
  });
  hits.forEach(function (x) {
    stats.photos += x.ph.length;
    if (r.qtyField) { var n = parseFloat(String(field_(x, r.qtyField)).replace(/[^0-9.\-]/g, '')); if (!isNaN(n)) { var u = String(r.unitField || '').charAt(0) === '=' ? r.unitField.slice(1) : (field_(x, r.unitField) || ''); qty[u] = (qty[u] || 0) + n; } }
  });
  var facets = {};
  facetNames.forEach(function (name) {
    var seen = {}; rows.forEach(function (x) { var v = String(field_(x, name)).trim(); if (v) seen[v] = (seen[v] || 0) + 1; });
    facets[name] = Object.keys(seen).sort(function (a, b) { return seen[b] - seen[a]; }).slice(0, 80);
  });
  var off = Number(q.offset || 0), lim = q.all ? hits.length : Math.min(Number(q.limit || 30), 100);
  var page = hits.slice(off, off + lim).map(function (x) { return { n: x.n, ts: x.ts, f: x.f, ph: x.ph, flag: flagged(x) }; });
  return { ok: true, reg: { id: r.id, title: r.title, titleField: r.titleField, subtitleField: r.subtitleField, keyFields: list_(r.keyFields), statusField: r.statusField, qtyField: r.qtyField, unitField: r.unitField, flagLabel: r.flagLabel, filters: facetNames, sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '' }, form: data.form || '', cols: data.cols, stats: stats, qty: qty, facets: facets, rows: page, next: off + lim < hits.length ? off + lim : null, at: data.at };
}

/** Image proxy: returns a resized image for a Drive file that belongs to a register the user may open. */
function regImage_(me, q) {
  var r = regFor_(me, q.reg), id = String(q.file || ''), size = Math.min(Math.max(Number(q.size) || 400, 100), 1600);
  if (!/^[-\w]{25,}$/.test(id)) throw new Error('Bad file.');
  var data = regData_(r), known = data.rows.some(function (x) { return x.ph.some(function (p) { return p.id === id; }); });
  if (!known) throw new Error('File not in this register.');
  var c = CacheService.getScriptCache(), key = 'img_' + id + '_' + size, hit = c.get(key);
  if (hit) return { ok: true, data: hit };
  var blob, mime = 'image/jpeg';
  try {
    var resp = UrlFetchApp.fetch('https://drive.google.com/thumbnail?sz=w' + size + '&id=' + id, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true, followRedirects: true });
    if (resp.getResponseCode() !== 200) throw new Error('thumb ' + resp.getResponseCode());
    blob = resp.getBlob(); mime = blob.getContentType() || mime;
  } catch (e) {
    blob = DriveApp.getFileById(id).getThumbnail(); if (!blob) throw new Error('No preview available.');
    mime = blob.getContentType() || mime;
  }
  var out = 'data:' + mime + ';base64,' + Utilities.base64Encode(blob.getBytes());
  if (out.length < 99000) c.put(key, out, 21600);
  return { ok: true, data: out };
}
function saveRegister_(me, r) {
  var list = registers_(), found = false;
  var clean = { id: String(r.id || '').replace(/[^a-z0-9-]/gi, '').toLowerCase(), title: r.title, sheetId: r.sheetId, tab: r.tab || 'Form Responses 1', titleField: r.titleField || '', subtitleField: r.subtitleField || '', keyFields: r.keyFields || '', statusField: r.statusField || '', filters: r.filters || '', qtyField: r.qtyField || '', unitField: r.unitField || '', flagField: r.flagField || '', flagValue: r.flagValue || '', flagHours: r.flagHours || '', flagLabel: r.flagLabel || '', tsField: r.tsField || '', hideFields: r.hideFields || '' };
  if (!clean.id || !clean.title || !clean.sheetId) return { ok: false, error: 'Id, title and sheet are required.' };
  list.forEach(function (x, k) { if (x.id === clean.id) { list[k] = clean; found = true; } }); if (!found) list.push(clean);
  writeRows_('Registers', list); CacheService.getScriptCache().remove('reg_' + clean.id + '_n'); log_(me.name, 'Saved register ' + clean.title);
  return { ok: true, registers: rows_('Registers') };
}

/** Time trigger: keeps every register warm so staff never wait for a cold sheet read. */
function warmRegisters() {
  registers_().forEach(function (r) { try { regData_(r, true); } catch (e) { console.warn('warm ' + r.id + ': ' + e); } });
}
/** Run once from the editor to install the 10-minute warm-up trigger. */
function installWarmTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'warmRegisters') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('warmRegisters').timeBased().everyMinutes(10).create();
  warmRegisters();
}

/* =====================================================================
 * FMS tracker: reads a Flow Management System sheet (rows 1-6 = header
 * block: step codes, What, Who, How, When, column names; data from row 7)
 * and returns every order with the state of each step.
 * ===================================================================== */
function fmsBuild_(r, key) {
  var ss = SpreadsheetApp.openById(r.sheetId), sh = ss.getSheetByName(r.tab || 'FMS'), form = '';
  try { var fu = ss.getFormUrl(), fm = fu && fu.match(/\/forms\/d\/([-\w]+)/); if (fm) form = 'https://docs.google.com/forms/d/' + fm[1] + '/viewform'; } catch (e) {}
  var lc = sh.getLastColumn(), head = sh.getRange(1, 1, 6, lc).getDisplayValues();
  var what = head[1], who = head[2], how = head[3], when = head[4], h6 = head[5];
  var clean = function (x) { return String(x || '').replace(/\s+/g, ' ').trim(); };
  // A step starts where "What" is filled and the column header is "Planned".
  // Every "Planned" column starts a step; its name may sit in that column or up to two columns to the left.
  var starts = [], at = {};
  for (var k = 1; k < lc; k++) if (/^planned$/i.test(clean(h6[k]))) {
    for (var b = k; b >= Math.max(1, k - 2); b--) if (clean(what[b])) { at[k] = b; break; }
    if (at[k] != null) starts.push(k);
  }
  var pick = function (arr, k) { for (var b = k; b >= at[k]; b--) if (clean(arr[b])) return { v: clean(arr[b]), i: b }; return { v: '', i: k }; };
  var first = starts.length ? starts[0] : lc;
  var steps = [{ name: clean(what[1]) || 'Order received', who: clean(who[1]), how: clean(how[1]), sla: clean(when[1]), trigger: true }];
  starts.forEach(function (k, si) {
    var end = si + 1 < starts.length ? starts[si + 1] : lc, st = -1, dl = -1;
    for (var j = k + 2; j < end; j++) { var h = clean(h6[j]).toLowerCase(); if (st < 0 && (h === 'status' || h === 'yes/no')) st = j; if (dl < 0 && h === 'time delay') dl = j; }
    var w = pick(when, k), sla = w.v; if (sla && clean(when[w.i + 1])) sla += ' ' + clean(when[w.i + 1]); else if (/^\d+(\.\d+)?$/.test(sla)) sla += ' hrs';
    steps.push({ name: pick(what, k).v, who: pick(who, k).v, how: pick(how, k).v, sla: sla, p: k, a: k + 1, s: st, d: dl });
  });
  var cols = []; for (var c0 = 0; c0 < first; c0++) cols.push(clean(h6[c0]) || ('Column ' + (c0 + 1)));
  // Only read as many rows as have an order key in column B (FMS tabs often carry formulas far below).
  var last = sh.getLastRow(), n = 0;
  if (last >= 7) { var kv = sh.getRange(7, 2, last - 6, 1).getDisplayValues(); for (var i = kv.length - 1; i >= 0; i--) if (String(kv[i][0]).trim()) { n = i + 1; break; } }
  var vals = n ? sh.getRange(7, 1, n, lc).getValues() : [], disp = n ? sh.getRange(7, 1, n, lc).getDisplayValues() : [];
  var orders = [];
  for (var row = 0; row < n; row++) {
    if (!String(disp[row][1]).trim()) continue;
    var f = {}; for (var c = 1; c < first; c++) if (String(disp[row][c]).trim()) f[cols[c]] = disp[row][c];
    var ts = tsOf_(vals[row][0]);
    var ss2 = steps.slice(1).map(function (st) {
      return [tsOf_(vals[row][st.p]), tsOf_(vals[row][st.a]), st.s >= 0 ? clean(disp[row][st.s]) : '', st.d >= 0 ? clean(disp[row][st.d]) : ''];
    });
    orders.push({ n: row + 7, ts: ts, f: f, s: ss2 });
  }
  orders.sort(function (a, b) { return b.ts - a.ts || b.n - a.n; });
  var out = { kind: 'fms', key: cols[1] || 'Key', steps: steps.map(function (x) { return { name: x.name, who: x.who, how: x.how, sla: x.sla, trigger: !!x.trigger }; }), orders: orders, rows: [], form: form, at: Date.now() };
  bigPut_(key, out, REG_TTL);
  return out;
}
