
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
  if (r.kind === 'score') return scoreBuild_(r, key);
  if (r.kind === 'attend') return attendBuild_(r, key);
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
  if (r.kind === 'score') return scoreQuery_(me, r, data, q);
  if (r.kind === 'attend') return attendQuery_(me, r, data, q);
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
  var data = regData_(r), known = (data.pids && data.pids.indexOf(id) >= 0) || (data.rows || []).some(function (x) { return x.ph.some(function (p) { return p.id === id; }); });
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

/* =====================================================================
 * Production scoreboard: operator-wise target vs actual from the
 * "Production Entry" tab, with the roster/photos/thresholds kept in the
 * scoreboard's own sheet (Settings + Operators tabs).
 * ===================================================================== */
function scoreOpts_(r) { try { return JSON.parse(r.opts || '{}'); } catch (e) { return {}; } }
function scoreRoster_(r) {
  var o = scoreOpts_(r), c = CacheService.getScriptCache(), hit = c.get('roster_' + r.id);
  if (hit) return JSON.parse(hit);
  var ss = SpreadsheetApp.openById(o.roster), out = { set: {}, ops: [] };
  var st = ss.getSheetByName('Settings'); if (st) st.getDataRange().getDisplayValues().slice(1).forEach(function (x) { if (x[0] && !/PIN/i.test(x[0])) out.set[x[0]] = x[1]; });
  var op = ss.getSheetByName('Operators');
  if (op) op.getDataRange().getDisplayValues().slice(1).forEach(function (x) {
    if (!x[0]) return;
    out.ops.push({ key: String(x[0]), name: String(x[1]).trim(), unit: String(x[2]).trim(), photo: String(x[3]).indexOf('data:image') === 0 ? 1 : 0, alias: String(x[4] || '').split(',').map(function (a) { return a.trim().toLowerCase(); }).filter(String), active: !/^n/i.test(x[5]) });
  });
  c.put('roster_' + r.id, JSON.stringify(out), 900);
  return out;
}
function scorePhoto_(r, key) {
  var c = CacheService.getScriptCache(), ck = 'oph_' + r.id + '_' + key, hit = bigGet_(ck); if (hit) return hit.d;
  var sh = SpreadsheetApp.openById(scoreOpts_(r).roster).getSheetByName('Operators'), v = sh.getDataRange().getValues(), d = '';
  for (var i = 1; i < v.length; i++) if (String(v[i][0]) === key) { d = String(v[i][3] || ''); break; }
  if (d.indexOf('data:image') !== 0) d = '';
  bigPut_(ck, { d: d }, 21600);
  return d;
}
function scoreBuild_(r, key) {
  var sh = SpreadsheetApp.openById(r.sheetId).getSheetByName(r.tab || 'Production Entry');
  var last = sh.getLastRow(), lc = Math.min(sh.getLastColumn(), 26);
  var top = sh.getRange(1, 1, Math.min(8, last), lc).getDisplayValues(), hr = 0;
  for (var i = 0; i < top.length; i++) if (String(top[i][0]).trim().toLowerCase() === 'date') { hr = i + 1; break; }
  if (!hr) throw new Error('Header row with "Date" not found in ' + r.tab);
  var head = top[hr - 1].map(function (h) { return String(h).replace(/\s+/g, ' ').trim().toLowerCase(); });
  var col = function () { for (var a = 0; a < arguments.length; a++) { var k = head.indexOf(arguments[a]); if (k >= 0) return k; } return -1; };
  var C = { d: col('date'), sh: col('shift'), u: col('unit'), fl: col('floor'), m: col('machine'), op: col('operator'), it: col('item / programme', 'item'), t: col('target (mtr)', 'target'), a: col('actual (mtr)', 'actual'), s: col('start'), e: col('end'), rh: col('run hrs'), lh: col('lost hrs'), st: col('stoppage reason'), rm: col('remark'), pr: col('process') };
  var n = last - hr, jobs = [];
  if (n > 0) {
    var v = sh.getRange(hr + 1, 1, n, lc).getValues(), dv = sh.getRange(hr + 1, 1, n, lc).getDisplayValues();
    for (var j = 0; j < n; j++) {
      var dt = v[j][C.d]; if (!(dt instanceof Date)) { var ms = tsOf_(dt); if (!ms) continue; dt = new Date(ms); }
      var g = function (k) { return k >= 0 ? String(dv[j][k]).trim() : ''; }, num = function (k) { var x = parseFloat(String(dv[j][k]).replace(/[^0-9.\-]/g, '')); return isNaN(x) ? 0 : x; };
      if (!g(C.op) && !g(C.m)) continue;
      jobs.push({ d: Utilities.formatDate(dt, TZ, 'yyyy-MM-dd'), sh: g(C.sh), u: g(C.u), fl: g(C.fl), m: g(C.m), op: g(C.op), it: g(C.it), t: num(C.t), a: num(C.a), s: g(C.s), e: g(C.e), rh: g(C.rh), lh: g(C.lh), st: g(C.st), rm: g(C.rm), pr: g(C.pr) });
    }
  }
  var out = { kind: 'score', jobs: jobs, rows: [], at: Date.now() };
  bigPut_(key, out, REG_TTL);
  return out;
}
function scoreQuery_(me, r, data, q) {
  if (q.photo) return { ok: true, photo: scorePhoto_(r, String(q.photo)) };
  var ros = scoreRoster_(r), set = ros.set, minT = Number(set.MIN_TARGET || 0);
  var unitNo = function (u) { var m = String(u || '').match(/unit\s*(\d+)/i); return m ? 'Unit ' + m[1] : String(u || '').trim(); };
  var byName = {}; ros.ops.forEach(function (o) { [o.name.toLowerCase()].concat(o.alias).forEach(function (k) { (byName[k] = byName[k] || []).push(o); }); });
  var match = function (name, unit) {
    var c = byName[String(name).toLowerCase().trim()] || []; if (!c.length) return null;
    if (c.length > 1) { var u = unitNo(unit), m = c.filter(function (o) { return unitNo(o.unit) === u; }); if (m.length) return m[0]; }
    return c[0];
  };
  var days = {}; data.jobs.forEach(function (x) { days[x.d] = 1; }); var dayList = Object.keys(days).sort();
  var from = String(q.from || ''), to = String(q.to || '');
  if (!from && !to) { from = to = dayList[dayList.length - 1] || ''; }
  var opF = String(q.op || '');
  var jobs = [], ops = {};
  data.jobs.forEach(function (x) {
    if (from && x.d < from) return; if (to && x.d > to) return; if (x.t < minT && x.a < minT) return;
    var o = match(x.op, x.u), key = o ? o.key : 'x-' + String(x.op).toLowerCase().replace(/[^a-z0-9]+/g, '-');
    if (opF && key !== opF) return;
    if (!ops[key]) ops[key] = o ? { key: key, name: o.name, unit: o.unit, photo: o.photo } : { key: key, name: x.op || 'Unknown', unit: unitNo(x.u), photo: 0, unmatched: 1 };
    var y = {}; for (var k in x) y[k] = x[k]; y.key = key; y.u = unitNo(x.u); jobs.push(y);
  });
  return { ok: true, kind: 'score', reg: { id: r.id, title: r.title, sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '' },
    from: from, to: to, latest: dayList[dayList.length - 1] || '', jobs: jobs, ops: Object.keys(ops).map(function (k) { return ops[k]; }),
    hit: Number(set.HIT_PCT || -5), watch: Number(set.WATCH_PCT || -15), stats: { total: jobs.length }, rows: [], at: data.at };
}

/* =====================================================================
 * Attendance (Haazari): read-only view of the attendance app's sheet —
 * Employees, Attendance, FaceAlerts, Holidays. Staff links are untouched.
 * ===================================================================== */
function attendBuild_(r, key) {
  var ss = SpreadsheetApp.openById(r.sheetId), pids = {};
  var tab = function (name) {
    var sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() < 2) return [];
    var v = sh.getDataRange().getValues(), d = sh.getDataRange().getDisplayValues(), h = d[0].map(function (x) { return String(x).trim(); });
    return d.slice(1).map(function (row, i) { var o = {}; h.forEach(function (k, j) { if (k) o[k] = row[j]; }); o._v = v[i + 1]; o._h = h; return o; });
  };
  var day = function (o, k) { var j = o._h.indexOf(k), x = j >= 0 ? o._v[j] : ''; return x instanceof Date ? Utilities.formatDate(x, TZ, 'yyyy-MM-dd') : String(o[k] || '').slice(0, 10); };
  var hm = function (s) { var m = String(s || '').match(/(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?/i); if (!m) return ''; var h = +m[1]; if (m[3]) { if (/pm/i.test(m[3]) && h < 12) h += 12; if (/am/i.test(m[3]) && h === 12) h = 0; } return (h < 10 ? '0' : '') + h + ':' + m[2]; };
  var pid = function (u) { var ids = driveIds_(u); if (ids[0]) pids[ids[0]] = 1; return ids[0] || ''; };
  var emps = tab('Employees').filter(function (e) { return e.EmpID; }).map(function (e) {
    return { id: e.EmpID, name: String(e.Name).trim(), active: !/^n/i.test(e.Active), shift: [e.ShiftStart, e.ShiftEnd].filter(String).join('–'), off: String(e.WeeklyOff || '').trim(), type: e.StaffType || '', face: pid(e.FacePhoto), faceOn: !!e.FaceRegisteredOn };
  });
  var att = tab('Attendance').filter(function (a) { return a.EmpID; }).map(function (a) {
    var hasOut = String(a.OutTime || '').trim() !== '' && /:\d{2}/.test(String(a.OutTime));
    return { d: day(a, 'Date'), id: a.EmpID, name: String(a.Name).trim(), st: a.Status, in: hm(a.InTime), out: hasOut ? hm(a.OutTime) : '', ip: pid(a.InPhoto), op: pid(a.OutPhoto),
      isite: a.InSite, ifence: a.InFence, idist: a.InDistanceM, imap: a.InMap, osite: a.OutSite, ofence: a.OutFence, omap: a.OutMap,
      wm: Number(a.WorkedMin) || 0, late: Number(a.LateMin) || 0, early: Number(a.EarlyExitMin) || 0, ot: Number(a.OvertimeMin) || 0, shift: a.ShiftUsed, flags: a.Flags, note: a.Note, iface: a.InFace, oface: a.OutFace };
  });
  var alerts = tab('FaceAlerts').map(function (x) { return { d: day(x, 'Date'), t: x.Time, id: x.EmpID, name: x.Name, stage: x.Stage, why: x.Reason, dist: x.Distance, p: pid(x.Photo) }; }).filter(function (x) { return x.d; });
  var hol = tab('Holidays').map(function (x) { return { d: day(x, 'Date'), why: x.Reason }; }).filter(function (x) { return x.d; });
  var out = { kind: 'attend', emps: emps, att: att, alerts: alerts, hol: hol, pids: Object.keys(pids), rows: [], at: Date.now() };
  bigPut_(key, out, REG_TTL);
  return out;
}
function attendQuery_(me, r, data, q) {
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), from = String(q.from || today), to = String(q.to || from);
  var inR = function (d) { return d >= from && d <= to; };
  return { ok: true, kind: 'attend', reg: { id: r.id, title: r.title, sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '' },
    from: from, to: to, today: today, emps: data.emps, att: data.att.filter(function (a) { return inR(a.d); }), alerts: data.alerts.filter(function (a) { return inR(a.d); }), hol: data.hol,
    stats: { total: data.att.length }, rows: [], at: data.at };
}
