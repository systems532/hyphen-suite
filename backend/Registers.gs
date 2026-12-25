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
    var ok = allowed_(me, rows_('Apps')).some(function (i) { return i.url === '#reg:' + id || String(i.url || '').indexOf('#reg:' + id + '/') === 0; });
    if (!ok) throw new Error('You do not have access to this register.');
  }
  return r;
}
function bigPut_(key, obj, ttl) {
  var s = JSON.stringify(obj), c = CacheService.getScriptCache(), parts = {}, n = Math.ceil(s.length / 30000); // 30,000 characters stay under the 100 KB cache limit, Hindi included
  for (var i = 0; i < n; i++) parts[key + '_' + i] = s.substr(i * 30000, 30000);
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
      if (r.kind === 'mis') { if (Date.now() - hit.at < 900000) return hit; } else if (r.kind === 'comply' || r.kind === 'po' || r.kind === 'cost' || r.kind === 'md' || r.kind === 'pc' || r.kind === 'flip' || r.kind === 'flow' || r.kind === 'ea') { if (Date.now() - hit.at < 180000) return hit; } else {
      var lu = 0; try { lu = DriveApp.getFileById(r.sheetId).getLastUpdated().getTime(); } catch (e) {}
      c.put('chk_' + r.id, '1', 60);
      if (lu && lu <= hit.at) return hit; }
    }
  }
  if (r.kind === 'fms') return fmsBuild_(r, key);
  if (r.kind === 'score') return scoreBuild_(r, key);
  if (r.kind === 'attend') return attendBuild_(r, key);
  if (r.kind === 'mis') return misBuild_(r, key);
  if (r.kind === 'comply') return compBuild_(r, key);
  if (r.kind === 'po') return poBuild_(r, key);
  if (r.kind === 'cost') return coBuild_(r, key);
  if (r.kind === 'md') return mdBuild_(r, key);
  if (r.kind === 'pc') return pcBuild_(r, key);
  if (r.kind === 'flip') return flipBuild_(r, key);
  if (r.kind === 'flow') return flowBuild_(r, key);
  if (r.kind === 'ea') return eaBuild_(r, key);
  if (r.kind === 'ptask') return ptBuild_(r, key);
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
  if (q.id === 'sop') return { ok: true, kind: 'sop', reg: { id: 'sop', title: 'SOP', filters: [] }, rows: [], stats: { total: 0 }, at: Date.now() };
  if (q.id === 'in-process') { var r0 = regFor_(me, q.id); return { ok: true, kind: 'forms', reg: { id: r0.id, title: r0.title }, rows: [], stats: { total: 0 }, at: Date.now() }; }
  var r = regFor_(me, q.id), data = regData_(r, !!q.fresh && !q.offset), rows = data.rows;
  if (r.kind === 'score') return scoreQuery_(me, r, data, q);
  if (r.kind === 'attend') return attendQuery_(me, r, data, q);
  if (r.kind === 'comply') return compQuery_(me, r, data);
  if (r.kind === 'po') return poQuery_(me, r, data);
  if (r.kind === 'cost') return coQuery_(me, r, data);
  if (r.kind === 'md') return mdQuery_(me, r, data);
  if (r.kind === 'pc') return pcQuery_(me, r, data);
  if (r.kind === 'flip') return flipQuery_(me, r, data);
  if (r.kind === 'flow') return flowQuery_(me, r, data);
  if (r.kind === 'ea') return eaQuery_(me, r, data);
  if (r.kind === 'ptask') return ptQuery_(me, r, data);
  if (r.kind === 'mis') return { ok: true, kind: 'mis', reg: { id: r.id, title: r.title }, srcs: data.srcs.map(function (x) { var y = JSON.parse(JSON.stringify(x)); if (me.role !== 'admin') y.url = ''; return y; }), who: data.who, ev: data.ev, today: misDay_(Date.now()), at: data.at };
  if (r.kind === 'fms') return { ok: true, kind: 'fms', reg: { id: r.id, title: r.title, titleField: r.titleField, subtitleField: r.subtitleField, keyFields: list_(r.keyFields), qtyField: r.qtyField, dueField: r.statusField, sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '' }, form: data.form || '', key: data.key, steps: data.steps, orders: data.orders, stats: { total: data.orders.length }, rows: [], at: data.at };
  var tz = TZ, today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), now = Date.now();
  var facetNames = list_(r.filters), flagH = Number(r.flagHours || 0);
  var flagged = flagFn_(r, now);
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
  // Chart data: entries per day for the selected span (default last 30 days), previous-week count, top values.
  var dayMs = 864e5, spanTo = to || now, spanFrom = from || (spanTo - 29 * dayMs);
  if (spanTo - spanFrom > 61 * dayMs) spanFrom = spanTo - 61 * dayMs;
  var daily = {}, dkeys = [];
  for (var t = spanFrom; t <= spanTo + 1; t += dayMs) { var dk = Utilities.formatDate(new Date(t), tz, 'yyyy-MM-dd'); if (!(dk in daily)) { daily[dk] = 0; dkeys.push(dk); } }
  hits.forEach(function (x) { if (x.ts >= spanFrom - dayMs && x.ts <= spanTo + dayMs) { var dk = Utilities.formatDate(new Date(x.ts), tz, 'yyyy-MM-dd'); if (dk in daily) daily[dk]++; } });
  stats.prev = rows.filter(function (x) { return x.ts > now - 14 * dayMs && x.ts <= weekAgo; }).length;
  var top = facetNames.slice(0, 2).map(function (name) {
    var seen = {}; hits.forEach(function (x) { var v = String(field_(x, name)).trim(); if (v) seen[v] = (seen[v] || 0) + 1; });
    return { name: name, items: Object.keys(seen).sort(function (a, b) { return seen[b] - seen[a]; }).slice(0, 6).map(function (k) { return [k, seen[k]]; }) };
  }).filter(function (x) { return x.items.length > 1; });
  var facets = {};
  facetNames.forEach(function (name) {
    var seen = {}; rows.forEach(function (x) { var v = String(field_(x, name)).trim(); if (v) seen[v] = (seen[v] || 0) + 1; });
    facets[name] = Object.keys(seen).sort(function (a, b) { return seen[b] - seen[a]; }).slice(0, 80);
  });
  var off = Number(q.offset || 0), lim = q.all ? hits.length : Math.min(Number(q.limit || 30), 100);
  var page = hits.slice(off, off + lim).map(function (x) { return { n: x.n, ts: x.ts, f: x.f, ph: x.ph, flag: flagged(x) }; });
  return { ok: true, reg: { id: r.id, title: r.title, titleField: r.titleField, subtitleField: r.subtitleField, keyFields: list_(r.keyFields), statusField: r.statusField, qtyField: r.qtyField, unitField: r.unitField, flagLabel: r.flagLabel, filters: facetNames, sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '' }, form: data.form || '', cols: data.cols, stats: stats, qty: qty, facets: facets, daily: dkeys.map(function (k) { return [k, daily[k]]; }), top: top, rows: page, next: off + lim < hits.length ? off + lim : null, at: data.at };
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
  try { var al = alerts_({ role: 'admin' }, true).alerts; pushTick_(al); } catch (e) { console.warn('alerts: ' + e); }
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
  // Times are read from the raw cell value: the OutTime column is formatted as a date only, so its display text has no time.
  var tm = function (o, k) { var j = o._h.indexOf(k), x = j >= 0 ? o._v[j] : ''; if (x instanceof Date) return Utilities.formatDate(x, TZ, 'HH:mm'); return hm(o[k]); };
  // Photos are stored as "drive:<fileId>|<thumbId>" by the attendance app, or as a normal Drive link.
  var pid = function (u) { var m = String(u || '').match(/^\s*drive:([-\w]{20,})/), id = m ? m[1] : (driveIds_(u)[0] || ''); if (id) pids[id] = 1; return id; };
  var emps = tab('Employees').filter(function (e) { return e.EmpID; }).map(function (e) {
    return { id: e.EmpID, name: String(e.Name).trim(), active: !/^n/i.test(e.Active), shift: [e.ShiftStart, e.ShiftEnd].filter(String).join('–'), off: String(e.WeeklyOff || '').trim(), type: e.StaffType || '', face: pid(e.FacePhoto), faceOn: !!e.FaceRegisteredOn };
  });
  var rad = {}; tab('Sites').forEach(function (x) { if (x.SiteName) rad[String(x.SiteName).trim()] = Number(x.RadiusM) || 0; });
  var by = function (site, dist) { var d = Number(dist); if (dist === '' || isNaN(d)) return ''; return Math.max(0, Math.round(d - (rad[String(site || '').trim()] || 0))); };
  var att = tab('Attendance').filter(function (a) { return a.EmpID; }).map(function (a) {
    return { d: day(a, 'Date'), id: a.EmpID, name: String(a.Name).trim(), st: a.Status, in: tm(a, 'InTime'), out: tm(a, 'OutTime'), ip: pid(a.InPhoto), op: pid(a.OutPhoto),
      isite: a.InSite, ifence: a.InFence, idist: a.InDistanceM, iby: by(a.InSite, a.InDistanceM), imap: a.InMap, osite: a.OutSite, ofence: a.OutFence, odist: a.OutDistanceM, oby: by(a.OutSite, a.OutDistanceM), omap: a.OutMap,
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


/** Flag rule of a register: "value" or a number rule like "<=3", optionally only after N hours. */
function flagFn_(r, now) {
  var flagH = Number(r.flagHours || 0), fv = String(r.flagValue || ''), fm = fv.match(/^\s*(<=|>=|<|>)\s*(-?[\d.]+)\s*$/);
  function fhit(v) { if (!fm) return norm_(v) === norm_(fv); var n = parseFloat(String(v).replace(/[^0-9.\-]/g, '')), t = Number(fm[2]); if (isNaN(n) || String(v).trim() === '') return false; return fm[1] === '<=' ? n <= t : fm[1] === '>=' ? n >= t : fm[1] === '<' ? n < t : n > t; }
  return function (x) { return !!r.flagField && fhit(field_(x, r.flagField)) && (!flagH || (now - x.ts) > flagH * 3600e3); };
}

/* =====================================================================
 * Alerts centre: one list of everything that needs attention, built from
 * the cached register data (no extra sheet reads when caches are warm).
 * sev: critical | warning | info
 * ===================================================================== */
function alerts_(me, fresh) {
  if (me.role !== 'admin') return { ok: true, alerts: [], at: Date.now() };
  var c = CacheService.getScriptCache();
  if (!fresh) { var hit = c.get('alerts'); if (hit) return JSON.parse(hit); }
  var now = Date.now(), DAY = 864e5, d0 = new Date();
  var fmt = function (t, f) { return Utilities.formatDate(new Date(t), TZ, f || 'yyyy-MM-dd'); };
  var today = fmt(now), hour = Number(fmt(now, 'H')) + Number(fmt(now, 'm')) / 60, dow = Number(fmt(now, 'u')); // 1 = Mon … 7 = Sun
  var nice = function (t) { return t ? fmt(t, 'd MMM') : '—'; };
  var daysAgo = function (t) { var n = Math.floor((now - t) / DAY); return n <= 0 ? 'today' : n === 1 ? 'yesterday' : n + ' days ago'; };
  var regs = {}; registers_().forEach(function (r) { regs[r.id] = r; });
  var out = [];
  var add = function (sev, cat, id, title, detail, reg, items) { out.push({ id: id + '_' + today, sev: sev, cat: cat, title: title, detail: detail || '', reg: reg || '', items: (items || []).slice(0, 8), at: now }); };
  var data = function (id) { return regs[id] ? regData_(regs[id], false) : null; };
  var safe = function (name, fn) { try { fn(); } catch (e) { add('info', 'System', 'err_' + name, 'Could not check ' + name, String(e && e.message || e)); } };
  var field = function (x, name) { return String(field_(x, name) || '').trim(); };

  // 1. Flag rules of form registers (QC not updated, low feedback, Busy not updated, RM form missed).
  var flagWin = { incoming: 60, 'client-feedback': 30 };
  Object.keys(regs).forEach(function (id) {
    var r = regs[id]; if (r.kind || !r.flagField || !r.flagLabel) return;
    safe(r.title, function () {
      var d = data(id), fl = flagFn_(r, now), win = (flagWin[id] || 7) * DAY;
      var hits = d.rows.filter(function (x) { return x.ts > now - win && fl(x); });
      if (!hits.length) return;
      var sev = id === 'incoming' ? 'critical' : 'warning';
      add(sev, 'Quality & compliance', 'flag_' + id, r.flagLabel + ' — ' + hits.length + (hits.length === 1 ? ' entry' : ' entries'),
        r.title + (id === 'incoming' ? ' · pending more than ' + r.flagHours + ' h' : ' · last ' + (flagWin[id] || 7) + ' days'), id,
        hits.slice(0, 8).map(function (x) { return [field(x, r.titleField) || ('Row ' + x.n), field(x, r.subtitleField), x.ts]; }));
    });
  });

  // 2. Process gaps between linked registers.
  safe('QC job cards', function () {
    var dis = data('dispatch'), qc = data('qc-jobcards'); if (!dis || !qc) return;
    var lastQc = qc.rows.length ? qc.rows[0].ts : 0;
    var after = dis.rows.filter(function (x) { return x.ts > lastQc; });
    if (after.length) add(after.length >= 3 ? 'critical' : 'warning', 'Process gaps', 'gap_qc', after.length + ' dispatches since the last QC job card',
      'Last QC job card ' + nice(lastQc) + ' (' + daysAgo(lastQc) + '). Every dispatch should have a job card.', 'qc-jobcards',
      after.slice(0, 8).map(function (x) { return [field(x, regs.dispatch.titleField), field(x, regs.dispatch.subtitleField), x.ts]; }));
  });
  safe('Raw material testing', function () {
    var inc = data('incoming'), rm = data('rm-testing'); if (!inc || !rm) return;
    var lastRm = rm.rows.length ? rm.rows[0].ts : 0;
    var after = inc.rows.filter(function (x) { return x.ts > lastRm; }), old = after.filter(function (x) { return now - x.ts > 2 * DAY; });
    if (after.length) add(old.length ? 'critical' : 'info', 'Process gaps', 'gap_rm', after.length + ' incoming lots since the last raw material test',
      'Last test ' + nice(lastRm) + ' (' + daysAgo(lastRm) + ')' + (old.length ? ' · ' + old.length + ' past the 48-hour testing limit' : ' · still within 48 hours'), 'rm-testing',
      after.slice(0, 8).map(function (x) { return [field(x, regs.incoming.titleField), field(x, regs.incoming.subtitleField), x.ts]; }));
  });

  // 3. Daily entries missing / registers gone quiet.
  safe('Production entries', function () {
    var p = data('production'); if (!p || dow === 7 || hour < 11) return;
    var n = p.rows.filter(function (x) { return fmt(x.ts) === today; }).length;
    if (!n) add('warning', 'Daily entries', 'nodaily_production', 'No production entry yet today', 'Last entry ' + nice(p.rows[0] && p.rows[0].ts) + ' · check with the shift supervisor', 'production');
  });
  var quiet = { 'qc-jobcards': 7, 'rm-testing': 4, dispatch: 7, 'accounts-checklist': 3, 'data-compliance': 3, production: 2, incoming: 7 };
  Object.keys(quiet).forEach(function (id) {
    if (!regs[id]) return;
    safe(regs[id].title, function () {
      var d = data(id), last = d.rows.length ? d.rows[0].ts : 0;
      if (last && now - last > quiet[id] * DAY) add(now - last > 30 * DAY ? 'warning' : 'info', 'Daily entries', 'quiet_' + id, regs[id].title + ': no entries for ' + Math.floor((now - last) / DAY) + ' days', 'Last entry ' + nice(last) + '. Is the form still being filled?', id);
    });
  });

  // 4. FMS: overdue steps.
  ['tender-fms', 'crm-fms'].forEach(function (id) {
    if (!regs[id]) return;
    safe(regs[id].title, function () {
      var d = data(id), late = [], steps = d.steps;
      d.orders.forEach(function (o) {
        var lastDone = -1; o.s.forEach(function (x, i) { if (x[1]) lastDone = i; });
        if (lastDone === o.s.length - 1) return; // completed
        o.s.forEach(function (x, i) { if (x[0] && !x[1] && now > x[0]) late.push({ o: o, i: i, by: now - x[0] }); });
      });
      if (!late.length) return;
      late.sort(function (a, b) { return b.by - a.by; });
      var orders = {}; late.forEach(function (x) { orders[x.o.n] = 1; });
      var worst = late[0].by;
      add(worst > 3 * DAY ? 'critical' : 'warning', 'FMS delays', 'fms_' + id, late.length + ' overdue steps in ' + Object.keys(orders).length + ' orders',
        regs[id].title + ' · oldest delay ' + Math.floor(worst / DAY) + ' days', id,
        late.slice(0, 8).map(function (x) { var st = steps[x.i + 1] || {}; return [(x.o.f[d.key] || ('Row ' + x.o.n)) + ' · ' + (field_(x.o, regs[id].titleField) || ''), (st.name || 'Step') + (st.who ? ' — ' + st.who : '') + ' · late ' + (x.by < 2 * DAY ? Math.max(1, Math.round(x.by / 3600e3)) + ' h' : Math.round(x.by / DAY) + ' days'), x.o.s[x.i][0]]; }));
    });
  });

  // 5. Attendance today.
  if (regs.attendance) safe('Attendance', function () {
    var a = data('attendance'); if (!a) return;
    var hol = a.hol.some(function (h) { return h.d === today; });
    var recs = a.att.filter(function (x) { return x.d === today; }), byId = {}; recs.forEach(function (x) { byId[x.id] = x; });
    var dowName = ['mon', 'tue', 'wed', 'thu', 'fri', 'sat', 'sun'][dow - 1];
    var due = a.emps.filter(function (e) { return e.active && !(e.off ? e.off.toLowerCase().indexOf(dowName) >= 0 : dow === 7); });
    if (!hol && due.length && hour >= 10.5) {
      var miss = due.filter(function (e) { return !byId[e.id]; });
      if (miss.length) add(miss.length >= 3 ? 'warning' : 'info', 'Attendance', 'att_miss', miss.length + (miss.length === 1 ? ' staff member has' : ' staff have') + ' not marked attendance today', 'Absent or not checked in yet', 'attendance', miss.map(function (e) { return [e.name, e.id + (e.shift ? ' · shift ' + e.shift : ''), 0]; }));
    }
    var late = recs.filter(function (x) { return x.late > 15; }).sort(function (x, y) { return y.late - x.late; });
    if (late.length) add('info', 'Attendance', 'att_late', late.length + (late.length === 1 ? ' late arrival' : ' late arrivals') + ' today', 'More than 15 minutes after shift start', 'attendance', late.map(function (x) { return [x.name, 'In ' + x.in + ' · late ' + x.late + ' min', 0]; }));
    var outF = recs.filter(function (x) { return /outside/i.test(x.ifence) || /outside/i.test(x.ofence); });
    if (outF.length) add('warning', 'Attendance', 'att_fence', outF.length + (outF.length === 1 ? ' check-in' : ' check-ins') + ' outside the geofence today', 'Selfie taken away from the allowed site', 'attendance', outF.map(function (x) { return [x.name, (x.isite || '') + (x.iby !== '' && x.iby != null ? ' · ' + x.iby + ' m outside the boundary' : x.idist ? ' · ' + x.idist + ' m from site' : ''), 0]; }));
    var face = a.alerts.filter(function (x) { return x.d === today; });
    if (face.length) add('warning', 'Attendance', 'att_face', face.length + (face.length === 1 ? ' face-check alert' : ' face-check alerts') + ' today', 'Selfie did not match the registered face', 'attendance', face.map(function (x) { return [x.name, x.stage + ' · ' + x.t, 0]; }));
  });

  // 6. Compliance Tracker: new entries and items waiting for a check.
  Object.keys(regs).forEach(function (id) { if (regs[id].kind === 'comply') safe(regs[id].title, function () { compAlerts_(add, data(id), now, id); }); });
  // 7. PO Tracker: overdue steps, deliveries due, BG expiry, new POs.
  Object.keys(regs).forEach(function (id) { if (regs[id].kind === 'po') safe(regs[id].title, function () { poAlerts_(add, data(id), now, id); }); });
  // 10. PC Daily Tracker: report due by 5 PM, old pending items.
  Object.keys(regs).forEach(function (id) { if (regs[id].kind === 'pc') safe(regs[id].title, function () { pcAlerts_(add, data(id), now, id); }); });
  Object.keys(regs).forEach(function (id) { if (regs[id].kind === 'ea') safe(regs[id].title, function () { eaAlerts_(add, data(id), now, id); }); });
  Object.keys(regs).forEach(function (id) { if (regs[id].kind === 'ptask') safe(regs[id].title, function () { ptAlerts_(add, data(id), now, id, regs[id].title); }); });
  // 9. Security: admin sign-ins from a new device.
  safe('security', function () { secAlerts_(add, now); });
  // 8. Costing: material rates not updated for a week.
  Object.keys(regs).forEach(function (id) { if (regs[id].kind === 'cost') safe(regs[id].title, function () { coAlerts_(add, data(id), now, id); }); });

  var rank = { critical: 0, warning: 1, info: 2 };
  out.sort(function (a, b) { return rank[a.sev] - rank[b.sev]; });
  var res = { ok: true, alerts: out, at: now };
  try { c.put('alerts', JSON.stringify(res), 300); } catch (e) {}
  return res;
}

/* =====================================================================
 * Weekly MIS / delegation reports (kind 'mis'). opts.sources lists the
 * sheets to read; each one becomes tasks with a planned day and a result:
 * 0 on time, 1 late, 2 pending (due, not done), 3 not done, 4 upcoming.
 * ===================================================================== */
var MON_ = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11 };
function misMs_(v) {
  if (v instanceof Date) return v.getTime();
  var s = String(v || '').trim(); if (!s) return 0;
  var m = s.match(/^(\d{1,2})[\-\s]([A-Za-z]{3})[a-z]*[\-\s](\d{2,4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (m && MON_[m[2].toLowerCase()] != null) { var y = +m[3]; if (y < 100) y += 2000; return new Date(y, MON_[m[2].toLowerCase()], +m[1], +(m[4] || 0), +(m[5] || 0)).getTime(); }
  return tsOf_(s);
}
function misDay_(ms) { return Math.floor((ms + 19800000) / 864e5); }
function misVals_(ss, name) { var sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() < 1) return []; var rg = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 40)); return { v: rg.getValues(), d: rg.getDisplayValues() }; }
function misCol_(head, names) { var h = head.map(norm_); for (var i = 0; i < names.length; i++) { var k = h.indexOf(norm_(names[i])); if (k >= 0) return k; } for (var j = 0; j < names.length; j++) for (var c = 0; c < h.length; c++) if (h[c].indexOf(norm_(names[j])) === 0) return c; return -1; }
function misBuild_(r, key) {
  var o = scoreOpts_(r), srcs = o.sources || [], who = [], wi = {}, ev = [], out = [], now = Date.now(), today = misDay_(now);
  var W = function (n) { n = String(n || '').replace(/\s*-\s*\d{6,}\s*$/, '').replace(/\s+/g, ' ').trim() || 'Unassigned'; var k = n.toLowerCase(); if (wi[k] == null) { wi[k] = who.length; who.push(n); } return wi[k]; };
  var res = function (plan, act, pend) { if (act) return act <= plan ? 0 : 1; return pend ? 2 : 4; };
  srcs.forEach(function (s, si) {
    var info = { id: s.id || ('s' + si), title: s.title, type: s.type, url: 'https://docs.google.com/spreadsheets/d/' + s.sheet + '/edit', labels: s.labels || null, dept: {}, doers: [] };
    try {
      var ss = SpreadsheetApp.openById(s.sheet);
      var add = function (w, plan, st, label, extra) { if (!plan) return; ev.push([si, w, misDay_(plan), st, String(label || '').replace(/\s+/g, ' ').trim().slice(0, 110), extra || '']); };
      if (s.type === 'checklist') {
        var t = misVals_(ss, s.tab || 'Master'), h = t.d[0] || [], c = { n: misCol_(h, ['Name']), dp: misCol_(h, ['Department']), id: misCol_(h, ['Task ID']), t: misCol_(h, ['Task']), p: misCol_(h, ['Plan']), a: misCol_(h, ['Actual']) };
        for (var i = 1; i < t.v.length; i++) {
          var row = t.v[i]; if (!String(row[c.n] || '').trim()) continue;
          var p = misMs_(row[c.p]), a = misMs_(row[c.a]); if (!p) continue;
          var w = W(row[c.n]); if (c.dp >= 0 && t.d[i][c.dp]) info.dept[w] = t.d[i][c.dp];
          var pd = misDay_(p), ad = a ? misDay_(a) : 0;
          ev.push([si, w, pd, ad ? (ad <= pd ? 0 : 1) : (pd <= today ? 2 : 4), String(t.d[i][c.t]).trim().slice(0, 110), ad ? ad - pd : (pd <= today ? today - pd : 0)]);
        }
      } else if (s.type === 'fms') {
        var sm = misVals_(ss, 'MIS Summary Sheet'), steps = [];
        for (var k = 1; k < sm.d.length; k++) if (norm_(sm.d[k - 1][0]) === 'task/system' && String(sm.d[k][0]).trim()) steps.push(String(sm.d[k][0]).trim());
        var f = misVals_(ss, 'Feeder Sheet'), fh = f.d[0] || [], pairs = [];
        for (var q = 0; q < fh.length; q++) if (norm_(fh[q]) === 'planned' && norm_(fh[q + 1]) === 'actual') pairs.push(q);
        pairs.forEach(function (pc, n) {
          var name = steps[n] || ('Step ' + (n + 1)), m2 = name.match(/^(.*?)\s*-\s*([A-Z][A-Za-z ]{1,25})$/), w = W(m2 ? m2[1] : name);
          if (m2) info.dept[w] = m2[2].trim();
          for (var i2 = 1; i2 < f.v.length; i2++) {
            var p2 = misMs_(f.v[i2][pc]); if (!p2) continue; var a2 = misMs_(f.v[i2][pc + 1]);
            ev.push([si, w, misDay_(p2), res(p2, a2, p2 <= now), 'Row ' + (i2 + 1) + ' · planned ' + f.d[i2][pc] + (a2 ? ' · done ' + f.d[i2][pc + 1] : ''), a2 ? Math.max(0, Math.round((a2 - p2) / 864e5)) : (p2 <= now ? Math.round((now - p2) / 864e5) : 0)]);
          }
        });
      } else if (s.type === 'compliance') {
        var sum = misVals_(ss, 'Summary'), doer = {};
        (sum.d || []).forEach(function (x) { var k0 = norm_(x[0]); if (/on time\?$/.test(k0) && x[1]) doer[k0.split(' ')[0]] = String(x[1]).trim(); });
        var MAP = { 'on time': 0, 'late': 1, 'pending': 2, 'not done': 3, 'not filled': 3 };
        var sec = function (tab, dateCol, finals, lab) {
          var t2 = misVals_(ss, tab); if (!t2.d || !t2.d.length) return; var h2 = t2.d[0], dc = misCol_(h2, [dateCol]);
          var lc = lab.map(function (x) { return misCol_(h2, [x]); });
          finals.forEach(function (fn) {
            var fc = misCol_(h2, [fn[0]]); if (fc < 0) return; var w = W(fn[1]); if (doer[fn[2]]) info.dept[w] = doer[fn[2]];
            for (var i3 = 1; i3 < t2.v.length; i3++) {
              var stv = MAP[norm_(t2.d[i3][fc])]; if (stv == null) continue; var p3 = misMs_(t2.v[i3][dc]); if (!p3) continue;
              ev.push([si, w, misDay_(p3), stv, lc.map(function (x) { return x >= 0 ? String(t2.d[i3][x]).trim() : ''; }).filter(String).join(' · ').slice(0, 110), '']);
            }
          });
        };
        sec('Incoming_Report', 'Invoice Date', [['FORM FINAL', 'Incoming form', 'incoming'], ['TEST FINAL', 'Raw material testing', 'testing']], ['Vendor', 'Invoice No', 'Category']);
        sec('Dispatch_Report', 'Dispatch Date', [['DISPATCH FINAL', 'Dispatch form', 'dispatch'], ['IN-PROCESS FINAL', 'In-process form', 'in-process']], ['Party', 'Invoice/Challan', 'Product']);
      } else if (s.type === 'deleg') {
        var dl = misVals_(ss, 'Doer List');
        for (var i4 = 1; i4 < (dl.d || []).length; i4++) if (String(dl.d[i4][0]).trim()) info.doers.push(W(dl.d[i4][0]));
        var mt = misVals_(ss, 'Master'), h4 = mt.d[0] || [], c4 = { n: misCol_(h4, ['Name']), t: misCol_(h4, ['Task']), f: misCol_(h4, ['First Date']), l: misCol_(h4, ['Latest Revision']), rv: misCol_(h4, ['Total Revisions']), s: misCol_(h4, ['Status']) };
        var nxt = {};
        for (var k5 = 1; k5 < mt.v.length; k5++) { var y5 = mt.d[k5]; if (!String(y5[c4.t] || '').trim()) continue; var key5 = norm_(y5[c4.n]) + '|' + norm_(y5[c4.t]); (nxt[key5] = nxt[key5] || []).push({ d: misDay_(misMs_(mt.v[k5][c4.f])), s: norm_(y5[c4.s]), f: y5[c4.f] }); }
        for (var i5 = 1; i5 < mt.v.length; i5++) {
          var x5 = mt.d[i5]; if (!String(x5[c4.t] || '').trim()) continue;
          var p5 = misMs_(mt.v[i5][c4.f]); if (!p5) continue;
          var rv = parseInt(x5[c4.rv], 10) || 0, stt = norm_(x5[c4.s]), d5 = misDay_(p5), l5 = misMs_(mt.v[i5][c4.l]);
          var shifted = /shift/.test(stt), code = /complete|done/.test(stt) ? (rv ? 1 : 0) : shifted ? 5 : (d5 <= today ? 2 : 4), note = '';
          if (shifted) {
            var later = (nxt[norm_(x5[c4.n]) + '|' + norm_(x5[c4.t])] || []).filter(function (o) { return o.d > d5; }).sort(function (p, q) { return p.d - q.d; });
            var fin = later.filter(function (o) { return /complete|done/.test(o.s); })[0];
            note = 'Moved to next week' + (later[0] ? ' (' + later[0].f + ')' : '') + (fin ? ' · completed ' + fin.f : later.length ? ' · still open' : '');
          } else note = (rv ? rv + ' revision' + (rv > 1 ? 's' : '') : '') + (l5 && misDay_(l5) !== d5 ? (rv ? ' · ' : '') + 'latest date ' + x5[c4.l] : '');
          ev.push([si, W(x5[c4.n]), d5, code, String(x5[c4.t]).trim().slice(0, 110), note]);
        }
      }
    } catch (e) { info.err = String(e.message || e); }
    out.push(info);
  });
  var data = { kind: 'mis', srcs: out, who: who, ev: ev, rows: [], at: now };
  bigPut_(key, data, REG_TTL);
  return data;
}

/* =====================================================================
 * Compliance Tracker (kind 'comply'): incoming / testing / dispatch /
 * in-process checks from the tracker sheet, with review entries saved
 * back to its manual columns. The tracker's own script keeps syncing rows.
 * ===================================================================== */
var COMP_ = {
  in: { tab: 'Incoming_Report', date: 2, extra: 20, f: { fm: 12, tr: 14, td: 15, tm: 18, rm: 20 } },
  out: { tab: 'Dispatch_Report', date: 2, extra: 17, f: { fm: 13, im: 15, rm: 17 } }
};
var COMP_X_ = ['Remark', 'Updated By', 'Updated At'];
function compForm_(id) { try { var u = SpreadsheetApp.openById(id).getFormUrl(), m = u && u.match(/\/forms\/d\/([-\w]+)/); return m ? 'https://docs.google.com/forms/d/' + m[1] + '/viewform' : ''; } catch (e) { return ''; } }
function compOpts_(sh, col, dflt) {
  try { var v = sh.getRange(2, col).getDataValidation(); if (v && v.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return v.getCriteriaValues()[0].map(String); } catch (e) {}
  return dflt;
}
function compBuild_(r, key) {
  var o = scoreOpts_(r), ss = SpreadsheetApp.openById(r.sheetId), now = Date.now();
  var rd = function (cfg) {
    var sh = ss.getSheetByName(cfg.tab), last = sh.getLastRow(), lc = Math.max(sh.getLastColumn(), cfg.extra + 2);
    if (last < 2) return { sh: sh, v: [], d: [] };
    var rg = sh.getRange(2, 1, last - 1, lc); return { sh: sh, v: rg.getValues(), d: rg.getDisplayValues() };
  };
  var day = function (x) { var t = misMs_(x); return t ? misDay_(t) : 0; };
  var I = rd(COMP_.in), D = rd(COMP_.out), inc = [], dsp = [];
  I.v.forEach(function (x, i) {
    var s = I.d[i]; if (!s[0]) return;
    inc.push({ n: i + 2, k: s[0], ft: misMs_(x[1]), d: day(x[2]), u: s[3], p: s[4], i: s[5], c: s[6], q: s[7], by: String(s[8]).replace(/@.*/, ''), fd: s[9], fa: s[10], fm: s[11], ff: s[12], tr: s[13], td: s[14], tdd: s[15], ta: s[16], tm: s[17], tf: s[18], rm: s[19] || '', ub: s[20] || '', ua: misMs_(x[21]) || 0 });
  });
  D.v.forEach(function (x, i) {
    var s = D.d[i]; if (!s[0]) return;
    dsp.push({ n: i + 2, k: s[0], ft: misMs_(x[1]), d: day(x[2]), u: s[3], p: s[4], i: s[5], c: s[6], q: s[7], v: s[8], by: s[9], fd: s[10], fa: s[11], fm: s[12], ff: s[13], im: s[14], if: s[15], rm: s[16] || '', ub: s[17] || '', ua: misMs_(x[18]) || 0 });
  });
  var set = {}, sv = misVals_(ss, 'Settings'); (sv.d || []).forEach(function (x, i) { if (x[0]) set[norm_(x[0])] = { d: x[1], v: sv.v[i][1] }; });
  var g = function (k) { for (var n in set) if (n.indexOf(k) === 0) return set[n]; return null; };
  var doers = {}, sum = misVals_(ss, 'Summary');
  (sum.d || []).forEach(function (x) { var k0 = norm_(x[0]); if (/on time\?$/.test(k0) && x[1] && !/^\d/.test(x[1])) doers[k0.split(' ')[0]] = String(x[1]).trim(); });
  var data = {
    kind: 'comply', inc: inc, dsp: dsp, doers: doers, rows: [], at: now,
    opts: { fm: compOpts_(I.sh, 12, ['On Time', 'Late']), tr: compOpts_(I.sh, 14, ['Yes', 'No']), tm: compOpts_(I.sh, 18, ['On Time', 'Late', 'Not Done', 'Not Required']), dfm: compOpts_(D.sh, 13, ['On Time', 'Late']), im: compOpts_(D.sh, 15, ['On Time', 'Late', 'Not Filled', 'Not Required']) },
    forms: { in: o.incoming ? compForm_(o.incoming) : '', out: o.dispatch ? compForm_(o.dispatch) : '' },
    set: { start: g('report start') ? g('report start').d : '', gin: g('incoming form grace') ? Number(g('incoming form grace').v) || 0 : 0, gtest: g('testing grace') ? Number(g('testing grace').v) || 0 : 0, gout: g('dispatch form grace') ? Number(g('dispatch form grace').v) || 0 : 0, sync: g('last sync') ? misMs_(g('last sync').v) : 0 }
  };
  bigPut_(key, data, REG_TTL);
  return data;
}
function compQuery_(me, r, data) {
  var out = JSON.parse(JSON.stringify(data)); delete out.rows;
  out.ok = true; out.reg = { id: r.id, title: r.title }; out.today = misDay_(Date.now());
  out.canEdit = true; out.sheetUrl = me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '';
  return out;
}
function compSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'comply') throw new Error('Not a compliance register.');
  var cfg = COMP_[q.side]; if (!cfg) throw new Error('Unknown section.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var key = 'reg_' + r.id, data = bigGet_(key) || compBuild_(r, key);
    var sh = SpreadsheetApp.openById(r.sheetId).getSheetByName(cfg.tab), n = Number(q.n) || 0;
    if (n < 2 || String(sh.getRange(n, 1).getDisplayValue()) !== String(q.k)) {
      var ks = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues(); n = 0;
      for (var i = 0; i < ks.length; i++) if (ks[i][0] === String(q.k)) { n = i + 2; break; }
      if (!n) return { ok: false, error: 'This entry was not found in the sheet any more. Please refresh.' };
    }
    var h = sh.getRange(1, cfg.extra, 1, 3).getValues()[0];
    if (h.join('') !== COMP_X_.join('')) sh.getRange(1, cfg.extra, 1, 3).setValues([COMP_X_]).setFontWeight('bold').setBackground('#d9ead3').setWrap(true);
    var f = q.f || {}, okv = { fm: q.side === 'in' ? data.opts.fm : data.opts.dfm, tr: data.opts.tr, tm: data.opts.tm, im: data.opts.im };
    Object.keys(f).forEach(function (k) {
      var col = cfg.f[k]; if (!col) return; var v = f[k] == null ? '' : String(f[k]).trim();
      if (k === 'td') { var cell = sh.getRange(n, col); if (!v) cell.clearContent(); else { var m = v.match(/^(\d{4})-(\d{2})-(\d{2})$/); if (!m) throw new Error('Test date is not valid.'); cell.setValue(new Date(+m[1], +m[2] - 1, +m[3])).setNumberFormat('dd-mmm-yy'); } return; }
      if (k === 'rm') { sh.getRange(n, col).setValue(v.slice(0, 500)); return; }
      if (v && okv[k] && okv[k].indexOf(v) < 0) throw new Error('"' + v + '" is not an allowed value.');
      sh.getRange(n, col).setValue(v);
    });
    sh.getRange(n, cfg.extra + 1, 1, 2).setValues([[me.name, new Date()]]); sh.getRange(n, cfg.extra + 2).setNumberFormat('dd-mmm-yy hh:mm');
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('alerts');
    var fresh = compBuild_(r, key);
    return compQuery_(me, r, fresh);
  } finally { lock.releaseLock(); }
}
function compAlerts_(add, data, now, regId) {
  var today = misDay_(now), DAY = 864e5, ago = function (d) { var x = today - d; return x <= 0 ? 'today' : x === 1 ? 'yesterday' : x + ' days ago'; };
  var all = data.inc.map(function (x) { return { s: 'Incoming', x: x }; }).concat(data.dsp.map(function (x) { return { s: 'Dispatch', x: x }; }));
  var fresh = all.filter(function (e) { return e.x.ft > now - DAY; }).sort(function (a, b) { return b.x.ft - a.x.ft; });
  if (fresh.length) add('info', 'Quality & compliance', 'comp_new_' + fresh[0].x.ft, fresh.length + ' new ' + (fresh.length === 1 ? 'entry' : 'entries') + ' in Compliance Tracker', 'Last 24 hours · open to review', regId, fresh.map(function (e) { return [e.x.p, e.s + ' · ' + e.x.u + ' · ' + e.x.i, e.x.ft]; }));
  var ip = data.dsp.filter(function (x) { return norm_(x.if) === 'pending' && x.d && x.d < today - 1; }).sort(function (a, b) { return a.d - b.d; });
  if (ip.length) add('warning', 'Quality & compliance', 'comp_ip', ip.length + (ip.length === 1 ? ' dispatch' : ' dispatches') + ' waiting for in-process form check', 'Compliance Tracker · mark On Time / Late / Not Filled', regId, ip.map(function (x) { return [x.p, x.i + ' · dispatched ' + ago(x.d), x.ft]; }));
  var tp = data.inc.filter(function (x) { return norm_(x.tf) === 'pending' && x.d && x.d < today - (data.set.gtest || 0); }).sort(function (a, b) { return a.d - b.d; });
  if (tp.length) add('warning', 'Quality & compliance', 'comp_test', tp.length + (tp.length === 1 ? ' lot' : ' lots') + ' waiting for test result', 'Compliance Tracker · beyond ' + (data.set.gtest || 0) + '-day testing grace', regId, tp.map(function (x) { return [x.p + ' · ' + x.c, x.i + ' · received ' + ago(x.d), x.ft]; }));
}

/* =====================================================================
 * PO Tracker (kind 'po'): customer purchase orders from receipt to
 * dispatch. Data lives in clean PO_* tabs of the register's sheet:
 * PO_List, PO_Items, PO_Stages, PO_Qty, PO_BG, PO_Log.
 * Stages follow the order-to-dispatch flow chart; planned dates are
 * worked out from the previous step, the receipt date or the due date.
 * ===================================================================== */
var PO_T_ = {
  PO_List: ['id', 'poNo', 'customer', 'poDate', 'receiptDate', 'deliveryDue', 'value', 'responsible', 'custRef', 'project', 'paymentTerms', 'inspectionAgency', 'location', 'bgRequired', 'ldClause', 'status', 'remarks', 'fileUrl', 'createdAt', 'createdBy', 'updatedAt', 'updatedBy'],
  PO_Items: ['id', 'poId', 'itemNo', 'description', 'unit', 'qty', 'rate', 'remarks'],
  PO_Stages: ['poId', 'stage', 'done', 'na', 'owner', 'remarks', 'by', 'at', 'checks'],
  PO_Qty: ['id', 'poId', 'itemId', 'type', 'date', 'qty', 'ref', 'extra', 'by', 'at', 'lot'],
  PO_BG: ['id', 'poId', 'type', 'bgNo', 'bank', 'value', 'issueDate', 'expiryDate', 'claimExpiry', 'status', 'remarks', 'by', 'at'],
  PO_Log: ['at', 'user', 'poId', 'poNo', 'action']
};
// k, label, default owner, base ('receipt' | 'due' | stage key), offset days, group
var PO_S_ = [
  ['check', 'PO checked & compared with tender / GTP', 'Jonny', 'receipt', 2, 'Order'],
  ['accept', 'PO accepted (corrections closed)', 'Jonny', 'check', 2, 'Order'],
  ['bg', 'Bank guarantee submitted', 'Rupesh', 'accept', 15, 'Order'],
  ['fg', 'Finished goods / raw material checked', 'Rajesh', 'due', -30, 'Production'],
  ['rm', 'Raw material indent placed', 'Rajesh', 'fg', 2, 'Production'],
  ['plan', 'Production planned', 'Rajesh', 'fg', 1, 'Production'],
  ['made', 'Production complete', 'Rajesh', 'due', -20, 'Production'],
  ['call', 'Inspection call raised', 'Manveer', 'due', -17, 'Inspection'],
  ['insp', 'Inspection done', 'Manveer', 'call', 10, 'Inspection'],
  ['direq', 'Dispatch instruction requested', 'Manveer', 'insp', 1, 'Dispatch'],
  ['di', 'DI received', 'Manveer', 'direq', 3, 'Dispatch'],
  ['veh', 'Vehicle booked', 'Rajesh', 'di', 2, 'Dispatch'],
  ['disp', 'Material dispatched', 'Rajesh', 'veh', 1, 'Dispatch']
];
var PO_RP_ = ['made', 'call', 'insp', 'direq', 'di', 'veh', 'disp']; // steps every lot goes through when a PO is supplied in more than one lot
var PO_CK_ = ['dl', 'ts', 'ip', 'ps']; // PO accepted checklist: drum length, tech spec attached, internal PO, part supply & part payment
/** Lots of one PO, from its round@N rows: checks = {"due":"yyyy-mm-dd","q":{itemId:qty}}. One lot (or none) = whole supply together. */
function poLots_(po, st) {
  var out = st.filter(function (x) { return x.po === po.id && /^round@\d+$/.test(x.k); }).map(function (x) { var c = x.ck || {}; return { n: +x.k.split('@')[1], d: x.d, due: poDay_(c.due), q: c.q || {}, rm: x.rm }; }).sort(function (a, b) { return a.n - b.n; });
  if (!out.some(function (l) { return l.n > 1; })) return [];
  if (out[0].n !== 1) out.unshift({ n: 1, d: 0, due: 0, q: {}, rm: '' });
  return out;
}
/** Planned quantity per lot and item {n: {itemId: qty}}; lots without a figure share what is left equally. */
function poLotQ_(items, lots) {
  var out = {}; lots.forEach(function (l) { out[l.n] = {}; });
  items.forEach(function (i) {
    var miss = [], left = i.q, dec = /^(km|kg|tons?|mt)$/i.test(i.u) ? 1000 : 1;
    lots.forEach(function (l) { var v = l.q[i.id]; if (v == null || v === '') miss.push(l.n); else { out[l.n][i.id] = +v || 0; left -= +v || 0; } });
    left = Math.max(0, left); var each = miss.length ? Math.floor(left / miss.length * dec + 1e-9) / dec : 0;
    miss.forEach(function (n, k) { out[n][i.id] = k === miss.length - 1 ? Math.round((left - each * (miss.length - 1)) * 1000) / 1000 : each; });
  });
  return out;
}
/** Default "deliver by" dates: spread evenly up to the PO delivery date. */
function poLotDue_(po, n, of) { var due = poDay_(po.deliveryDue), a = Math.max(misDay_(Date.now()), poDay_(po.receiptDate) || poDay_(po.poDate)); return !due ? '' : isoD_(n < of && due > a ? a + Math.round((due - a) * n / of) : due); }
function isoD_(d) { return d ? new Date(d * 864e5).toISOString().slice(0, 10) : ''; }
/** Stage list of one PO: the standard steps; with more than one lot, production → dispatch is repeated for every lot. */
function poExt_(po, stages, st) {
  var lots = poLots_(po, st); if (!lots.length) return stages.slice();
  var one = lots[0], prev = 'disp', out = stages.map(function (s) {
    var c = {}; for (var k in s) c[k] = s[k];
    if (one.due && s.base === 'due') { c.base = 'start'; c.start = one.due; c.cl = 1; }
    if (PO_RP_.indexOf(s.k) >= 0) { c.lot = 1; c.l = s.l + ' · lot 1'; }
    return c;
  });
  lots.slice(1).forEach(function (l) {
    PO_RP_.forEach(function (k) {
      var s = stages.filter(function (y) { return y.k === k; })[0]; if (!s) return;
      var c = { k: k + '@' + l.n, l: s.l + ' · lot ' + l.n, who: s.who, base: s.base + '@' + l.n, off: s.off, g: s.g, lot: l.n };
      if (s.base === 'due') { if (l.due) { c.base = 'start'; c.start = l.due; c.cl = 1; } else if (k === 'made') { c.base = l.d ? 'start' : prev; c.start = l.d; c.off = l.d ? 0 : 2; } else { c.base = 'made@' + l.n; c.off = 2; } }
      out.push(c);
    });
    prev = 'disp@' + l.n;
  });
  return out;
}
/** Day on which quantities of a type covered the plan (whole PO, or one lot); 0 = not yet. */
function poFull_(items, mv, t, plan, lot) {
  var last = 0, any = false, ok = items.every(function (i) { var want = plan ? plan[i.id] || 0 : i.q, got = 0; if (want > 0) any = true; mv.forEach(function (m) { if (m.t === t && m.it === i.id && (!lot || (m.lot || 1) === lot)) { got += m.q; last = Math.max(last, m.d); } }); return got >= want - 1e-6; });
  return ok && any ? last : 0;
}
/** Deliveries of one PO that are still to be dispatched: [{n, of, due, pct}] (n = 0 for a PO supplied in one lot). */
function poOpenDel_(p, data) {
  var its = data.items.filter(function (i) { return i.po === p.id; }), mv = data.qty.filter(function (q) { return q.po === p.id; }), lots = poLots_(p, data.st), done = {};
  data.st.forEach(function (x) { if (x.po === p.id && x.d) done[x.k] = 1; });
  if (poFull_(its, mv, 'sent')) return [];
  var pct = function (plan, n) { var w = 0, g = 0; its.forEach(function (i) { w += plan ? plan[i.id] || 0 : i.q; }); mv.forEach(function (m) { if (m.t === 'sent' && (!n || (m.lot || 1) === n)) g += m.q; }); return w ? Math.min(100, Math.round(g / w * 100)) : -1; };
  if (!lots.length) return [{ n: 0, of: 1, due: p.due, pct: pct(null, 0) }];
  var plan = poLotQ_(its, lots);
  return lots.filter(function (l) { return !done[l.n === 1 ? 'disp' : 'disp@' + l.n] && !poFull_(its, mv, 'sent', plan[l.n], l.n); }).map(function (l) { return { n: l.n, of: lots.length, due: l.due || p.due, pct: pct(plan[l.n], l.n) }; });
}
var PO_Q_ = ['made', 'passed', 'di', 'sent']; // quantity movements: produced, inspection passed, DI quantity, dispatched
var PO_SH_ = {};
function poSheet_(ss, name) {
  var mk = ss.getId() + '|' + name; if (PO_SH_[mk]) return PO_SH_[mk];
  var head = PO_T_[name], sh = ss.getSheetByName(name), log = /_Log$/.test(name), cc = CacheService.getScriptCache(), hk = 'hd_' + mk + '_' + head.length;
  if (!sh) { try { sh = ss.insertSheet(name); } catch (e) { SpreadsheetApp.flush(); sh = ss.getSheetByName(name); if (!sh) throw e; } }
  if (log && cc.get(hk)) { PO_SH_[mk] = sh; return sh; } // log tabs are only added to: no need to read them each time
  var all = log ? null : sh.getDataRange().getValues(), h = log ? sh.getRange(1, 1, 1, head.length).getDisplayValues()[0] : head.map(function (k, i) { return String(all[0][i] == null ? '' : all[0][i]); });
  if (h.join('|') !== head.join('|')) { sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#dbeafe'); sh.setFrozenRows(1); }
  if (log) try { cc.put(hk, '1', 21600); } catch (e) {}
  return PO_SH_[mk] = log ? sh : memSheet_(sh, all, head);
}
/** A tab read once per request: later reads come from memory, writes go to the sheet and to memory together. */
function memSheet_(raw, all, head) {
  var W = head.length, max = 0;
  var mem = all.map(function (r) { r = r.slice(0, W); while (r.length < W) r.push(''); return r; }); mem[0] = head.slice();
  var room = function (last) { if (last <= mem.length) return; if (!max) max = raw.getMaxRows(); if (last > max) { raw.insertRowsAfter(max, last - max + 50); max = last + 50; } };
  var keep = function (r, c, v) { v.forEach(function (row, i) { while (mem.length < r + i) mem.push(head.map(function () { return ''; })); row.forEach(function (x, j) { if (c - 1 + j < W) mem[r - 1 + i][c - 1 + j] = x == null ? '' : x; }); }); };
  return {
    mem: mem, raw: raw,
    getLastRow: function () { return mem.length; },
    getRange: function (r, c, h, w) {
      if (typeof r === 'string') return raw.getRange(r);
      h = h || 1; w = w || 1; if (c - 1 + w > W) return raw.getRange(r, c, h, w);
      var me = {
        getValues: function () { var o = []; for (var i = 0; i < h; i++) { var x = mem[r - 1 + i]; o.push(x ? x.slice(c - 1, c - 1 + w) : head.slice(0, w).map(function () { return ''; })); } return o; },
        getValue: function () { return me.getValues()[0][0]; },
        setValues: function (v) { room(r + h - 1); raw.getRange(r, c, h, w).setValues(v); keep(r, c, v); return me; },
        setValue: function (v) { return me.setValues([[v]]); }
      };
      return me;
    },
    appendRow: function (row) { raw.appendRow(row); keep(mem.length + 1, 1, [row]); return this; },
    deleteRow: function (n) { raw.deleteRow(n); mem.splice(n - 1, 1); max = 0; return this; }
  };
}
function poRows_(ss, name) {
  var sh = poSheet_(ss, name), head = PO_T_[name], n = sh.getLastRow() - 1; if (n < 1) return [];
  var v = sh.mem ? sh.mem.slice(1) : sh.getRange(2, 1, n, head.length).getValues(), out = [];
  v.forEach(function (r, i) {
    if (r.join('') === '') return; var o = { _r: i + 2 };
    head.forEach(function (k, j) { var x = r[j]; o[k] = x instanceof Date ? (/At$|^at$/.test(k) ? x.getTime() : misDay_(x.getTime())) : x; });
    out.push(o);
  });
  return out;
}
function poDay_(v) { if (v === '' || v == null) return 0; if (typeof v === 'number') return v; var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/); if (m) return misDay_(new Date(+m[1], +m[2] - 1, +m[3]).getTime()); var t = misMs_(v); return t ? misDay_(t) : 0; }
function poDate_(d) { if (!d) return ''; var x = new Date(d * 864e5); return new Date(x.getUTCFullYear(), x.getUTCMonth(), x.getUTCDate()); }
/** Staff Master sheet: Staff (Name, Department, Active) and PO Step Owners (Owner, Key). Cached 60 s. */
function staff_(sid) {
  if (!sid) return null;
  var c = CacheService.getScriptCache(), hit = c.get('staff_' + sid); if (hit) return JSON.parse(hit);
  var ss = SpreadsheetApp.openById(sid), out = { on: [], off: [], dept: {}, owners: {} };
  var st = ss.getSheetByName('Staff');
  if (st && st.getLastRow() > 1) {
    var v = st.getRange(1, 1, st.getLastRow(), Math.max(4, st.getLastColumn())).getDisplayValues(), h = v[0].map(norm_);
    var ni = h.indexOf('name'), di = h.indexOf('department'), ai = h.indexOf('active');
    v.slice(1).forEach(function (x) { var n = String(x[ni] || '').replace(/\s+/g, ' ').trim(); if (!n) return; var on = ai < 0 || !/^n/i.test(String(x[ai]).trim()); (on ? out.on : out.off).push(n); if (di >= 0 && x[di]) out.dept[n] = String(x[di]).trim(); });
  }
  var ow = ss.getSheetByName('PO Step Owners');
  if (ow && ow.getLastRow() > 1) ow.getRange(2, 1, ow.getLastRow() - 1, 3).getDisplayValues().forEach(function (x) { var k = String(x[2] || '').trim(), n = String(x[1] || '').replace(/\s+/g, ' ').trim(); if (k && n) out.owners[k] = n; });
  out.off = out.off.filter(function (n) { return out.on.map(norm_).indexOf(norm_(n)) < 0; });
  try { c.put('staff_' + sid, JSON.stringify(out), 60); } catch (e) {}
  return out;
}
function poBuild_(r, key, log0) {
  var o = scoreOpts_(r), ss = SpreadsheetApp.openById(r.sheetId), now = Date.now();
  var L = poRows_(ss, 'PO_List'), I = poRows_(ss, 'PO_Items'), S = poRows_(ss, 'PO_Stages'), Q = poRows_(ss, 'PO_Qty'), B = poRows_(ss, 'PO_BG');
  var lg = log0 ? null : poSheet_(ss, 'PO_Log'), ln = log0 ? 0 : lg.getLastRow() - 1, log = log0 ? log0.slice().reverse() : [];
  if (ln > 0) { var lv = lg.getRange(Math.max(2, ln - 298), 1, Math.min(ln, 299), 5).getValues(); lv.forEach(function (x) { if (x[0]) log.push([x[0] instanceof Date ? x[0].getTime() : misMs_(x[0]), String(x[1]), String(x[2]), String(x[3]), String(x[4])]); }); }
  var sm = null; try { sm = staff_(o.staff); } catch (e) {}
  var owners = (sm && sm.owners) || o.owners || {};
  var data = {
    kind: 'po', at: now, rows: [],
    stages: PO_S_.map(function (s) { return { k: s[0], l: s[1], who: owners[s[0]] || s[2], base: s[3], off: s[4], g: s[5] }; }),
    po: L.map(function (x) { return { id: String(x.id), no: String(x.poNo), cu: String(x.customer), pd: poDay_(x.poDate), rd: poDay_(x.receiptDate), due: poDay_(x.deliveryDue), val: Number(x.value) || 0, resp: String(x.responsible), ref: String(x.custRef), prj: String(x.project), pay: String(x.paymentTerms), ag: String(x.inspectionAgency), loc: String(x.location), bg: /^y/i.test(String(x.bgRequired)), ld: String(x.ldClause), st: String(x.status || 'Open'), rm: String(x.remarks), file: String(x.fileUrl), ca: Number(x.createdAt) || 0, cb: String(x.createdBy), ua: Number(x.updatedAt) || 0, ub: String(x.updatedBy) }; }),
    items: I.map(function (x) { return { id: String(x.id), po: String(x.poId), no: String(x.itemNo), d: String(x.description), u: String(x.unit || 'Mtr'), q: Number(x.qty) || 0, rate: Number(x.rate) || 0, rm: String(x.remarks) }; }),
    st: S.map(function (x) { var ck = null; try { ck = x.checks ? JSON.parse(x.checks) : null; } catch (e) {} return { po: String(x.poId), k: String(x.stage), d: poDay_(x.done), na: /^y|true/i.test(String(x.na)), who: String(x.owner), rm: String(x.remarks), by: String(x.by), at: Number(x.at) || 0, ck: ck }; }),
    qty: Q.map(function (x) { return { id: String(x.id), po: String(x.poId), it: String(x.itemId), t: String(x.type), d: poDay_(x.date), q: Number(x.qty) || 0, ref: String(x.ref), ex: String(x.extra), lot: Number(x.lot) || 0, by: String(x.by), at: Number(x.at) || 0 }; }),
    bgs: B.map(function (x) { return { id: String(x.id), po: String(x.poId), t: String(x.type), no: String(x.bgNo), bank: String(x.bank), val: Number(x.value) || 0, iss: poDay_(x.issueDate), exp: poDay_(x.expiryDate), cl: poDay_(x.claimExpiry), st: String(x.status || 'Active'), rm: String(x.remarks) }; }),
    log: log.reverse(), staff: sm ? sm.on : null, left: sm ? sm.off : [], dept: sm ? sm.dept : {}, staffUrl: o.staff ? 'https://docs.google.com/spreadsheets/d/' + o.staff + '/edit' : ''
  };
  bigPut_(key, data, REG_TTL);
  return data;
}
function poQuery_(me, r, data) {
  var out = JSON.parse(JSON.stringify(data)); delete out.rows;
  out.ok = true; out.v = 2; out.reg = { id: r.id, title: r.title }; out.today = misDay_(Date.now()); out.me = me.name;
  out.admin = me.role === 'admin'; out.sheetUrl = me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '';
  out.people = data.staff && data.staff.length ? data.staff.slice().sort() : rows_('Users').filter(function (u) { return truthy_(u.active) && u.name; }).map(function (u) { return String(u.name); }).sort();
  if (me.role !== 'admin') out.staffUrl = '';
  return out;
}
/** Planned day for each stage of one PO: {k: {p: plannedDay, d: doneDay, na: bool}} */
function poPlan_(po, stages, st, data) {
  var map = {}, out = {}, its = data ? data.items.filter(function (i) { return i.po === po.id; }) : [], mv = data ? data.qty.filter(function (q) { return q.po === po.id; }) : [], lots = poLots_(po, st), plan = lots.length ? poLotQ_(its, lots) : null, QT = { made: 'made', insp: 'passed', disp: 'sent' };
  st.forEach(function (x) { if (x.po === po.id) map[x.k] = x; });
  poExt_(po, stages, st).forEach(function (s) {
    var m = map[s.k] || {}, na = !!m.na || (s.k === 'bg' && !po.bg), base = s.base === 'receipt' ? (po.rd || po.pd) : s.base === 'due' ? po.due : s.base === 'start' ? s.start : (out[s.base] && (out[s.base].d || (out[s.base].na ? out[s.base].p : 0)));
    var pd = base ? base + s.off : 0; if (pd && (s.base === 'due' || s.cl) && (po.rd || po.pd)) pd = Math.max(pd, (po.rd || po.pd) + 1);
    var qt = QT[s.k.split('@')[0]]; // a step is also done once its full quantity is entered
    out[s.k] = { p: pd, d: m.d || (qt && its.length ? poFull_(its, mv, qt, plan && plan[s.lot], plan ? s.lot : 0) : 0), na: na, who: m.who || s.who };
  });
  lots.forEach(function (l) { var x = l.n === 1 ? '' : '@' + l.n; if (out['disp' + x] && out['disp' + x].d) PO_RP_.forEach(function (k) { var y = out[k + x]; if (y && !y.d) y.na = true; }); }); // a dispatched lot has nothing left to do
  return out;
}
function poAlerts_(add, data, now, regId) {
  var today = misDay_(now), open = data.po.filter(function (p) { return !/cancel|closed|complete|hold/i.test(p.st); });
  var late = [], soon = [], over = [];
  open.forEach(function (p) {
    var pl = poPlan_(p, data.stages, data.st, data);
    poExt_(p, data.stages, data.st).forEach(function (s) { var x = pl[s.k]; if (!x.d && !x.na && x.p && x.p < today) late.push([p.no + ' · ' + p.cu, s.l + ' · ' + x.who + ' · ' + (today - x.p) + ' d late', 0, today - x.p]); });
    poOpenDel_(p, data).forEach(function (l) { if (!l.due || l.due > today + 7) return; (l.due < today ? over : soon).push([p.no + ' · ' + p.cu + (l.n ? ' · lot ' + l.n + ' of ' + l.of : ''), (l.due < today ? 'Delivery was due ' : 'Delivery due ') + dayN_(l.due) + ' · ' + (l.pct < 0 ? 'no items' : l.pct + '% dispatched'), 0]); });
  });
  if (over.length) add('critical', 'Orders', 'po_over', over.length + (over.length === 1 ? ' PO delivery is' : ' PO deliveries are') + ' past the due date', 'PO Tracker · not fully dispatched', regId, over);
  if (late.length) { late.sort(function (a, b) { return b[3] - a[3]; }); add(late[0][3] > 3 ? 'critical' : 'warning', 'Orders', 'po_late', late.length + (late.length === 1 ? ' PO step is' : ' PO steps are') + ' overdue', 'PO Tracker · open My tasks to mark them done', regId, late.map(function (x) { return x.slice(0, 3); })); }
  if (soon.length) add('warning', 'Orders', 'po_soon', soon.length + (soon.length === 1 ? ' PO delivery is' : ' PO deliveries are') + ' due in the next 7 days', 'PO Tracker', regId, soon);
  var bg = data.bgs.filter(function (b) { return !/release|closed|return/i.test(b.st) && b.exp && b.exp <= today + 30; }).map(function (b) { var p = data.po.filter(function (x) { return x.id === b.po; })[0] || {}; return [(b.no || 'BG') + ' · ' + (p.cu || ''), (b.exp < today ? 'Expired ' : 'Expires ') + dayN_(b.exp) + ' · PO ' + (p.no || ''), 0]; });
  if (bg.length) add('warning', 'Orders', 'po_bg', bg.length + (bg.length === 1 ? ' bank guarantee expires' : ' bank guarantees expire') + ' within 30 days', 'PO Tracker · extend or get it released', regId, bg);
  var gone = (data.left || []).map(norm_), lefts = [];
  if (gone.length) open.forEach(function (p) { var pl = poPlan_(p, data.stages, data.st, data); poExt_(p, data.stages, data.st).forEach(function (s) { var x = pl[s.k]; if (!x.d && !x.na && gone.indexOf(norm_(x.who)) >= 0) lefts.push([p.no + ' · ' + p.cu, s.l + ' · ' + x.who + ' has left — reassign', 0]); }); });
  if (lefts.length) add('warning', 'Orders', 'po_left', lefts.length + (lefts.length === 1 ? ' PO step is' : ' PO steps are') + ' with staff who left', 'PO Tracker · choose a new owner (Staff Master sheet or inside the PO)', regId, lefts);
  var fresh = data.po.filter(function (p) { return p.ca > now - 864e5; });
  if (fresh.length) add('info', 'Orders', 'po_new_' + fresh[0].ca, fresh.length + ' new PO' + (fresh.length === 1 ? '' : 's') + ' added', 'PO Tracker · last 24 hours', regId, fresh.map(function (p) { return [p.no + ' · ' + p.cu, 'Delivery due ' + (p.due ? dayN_(p.due) : '—') + ' · by ' + p.cb, p.ca]; }));
}
function dayN_(d) { return Utilities.formatDate(new Date(d * 864e5), 'UTC', 'd MMM'); }
function poSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'po') throw new Error('Not a PO tracker.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(r.sheetId), key = 'reg_' + r.id, now = new Date(), op = q.op, f = q.f || {}, msg = '';
    var put = function (name, match, obj) { // update the row where match(rowObj) or append
      var sh = poSheet_(ss, name), head = PO_T_[name], hit = match ? poRows_(ss, name).filter(match)[0] : null;
      var cur = hit ? sh.getRange(hit._r, 1, 1, head.length).getValues()[0] : head.map(function () { return ''; });
      var row = head.map(function (k, i) { return obj.hasOwnProperty(k) ? obj[k] : cur[i]; });
      if (hit) sh.getRange(hit._r, 1, 1, head.length).setValues([row]); else sh.appendRow(row);
      return hit ? hit._r : sh.getLastRow();
    };
    var txt = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n || 300); };
    var dt = function (v) { var d = poDay_(v); return d ? poDate_(d) : ''; };
    var poOf = function (id) { return poRows_(ss, 'PO_List').filter(function (x) { return String(x.id) === String(id); })[0]; };
    var nid = function (v) { return /^p[0-9a-z]{7}$/.test(String(v || '')) ? String(v) : 'p' + Utilities.getUuid().replace(/-/g, '').slice(0, 7); };
    var po = q.po ? poOf(q.po) : op === 'po' && f.nid ? poOf(f.nid) : null;
    var lotsNow = function () { // lots of this PO now, and the highest lot number that already has work or quantities
      var P = { id: String(po.id) }, all = poRows_(ss, 'PO_Stages').filter(function (x) { return String(x.poId) === P.id; }), used = 0;
      var st = all.map(function (x) { var c = null; try { c = x.checks ? JSON.parse(x.checks) : null; } catch (e) {} return { po: P.id, k: String(x.stage), d: poDay_(x.done), rm: String(x.remarks), ck: c }; });
      st.forEach(function (x) { var m = x.k.split('@'); if (x.d && PO_RP_.indexOf(m[0]) >= 0) used = Math.max(used, +(m[1] || 1)); });
      poRows_(ss, 'PO_Qty').forEach(function (x) { if (String(x.poId) === P.id) used = Math.max(used, Number(x.lot) || 1); });
      return { rows: poLots_(P, st), all: all, used: used };
    };
    var lotsSet = function (list) { // save the whole lot plan of this PO
      var now0 = lotsNow(), N = list.length, sh = poSheet_(ss, 'PO_Stages'), head = PO_T_.PO_Stages, add = [];
      if (N < now0.used) throw new Error('Lot ' + now0.used + ' already has steps done or quantities entered, so it cannot be removed.');
      if (N > 1) list.forEach(function (l, i) {
        var rec = { poId: String(po.id), stage: 'round@' + (i + 1), done: dt(l.due), na: '', owner: '', remarks: txt(l.rm, 300), by: me.name, at: now, checks: JSON.stringify({ due: isoD_(poDay_(l.due)), q: l.q || {} }) }, row = head.map(function (k) { return rec[k]; });
        var hit = now0.all.filter(function (x) { return String(x.stage) === rec.stage; })[0];
        if (hit) sh.getRange(hit._r, 1, 1, head.length).setValues([row]); else add.push(row);
      });
      if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, head.length).setValues(add);
      now0.all.filter(function (x) { var m = String(x.stage).split('@'); return m[1] && (N === 1 || +m[1] > N); }).sort(function (a, b) { return b._r - a._r; }).forEach(function (x) { sh.deleteRow(x._r); });
    };
    if (op === 'lots') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var L0 = Array.isArray(f.lots) ? f.lots.slice(0, 20) : []; if (!L0.length) throw new Error('Choose the number of lots.');
      var its0 = poRows_(ss, 'PO_Items').filter(function (x) { return String(x.poId) === String(po.id); });
      L0 = L0.map(function (l, i) {
        if (L0.length > 1 && !poDay_(l.due)) throw new Error('Choose the delivery date of lot ' + (i + 1) + '.');
        var o = {}; its0.forEach(function (it) { var v = l.q && l.q[it.id]; if (v == null || v === '') return; v = Number(v); if (!(v >= 0)) throw new Error('Check the quantities of lot ' + (i + 1) + '.'); o[it.id] = v; });
        return { due: l.due, rm: l.rm, q: o };
      });
      if (L0.length > 1) its0.forEach(function (it) { var t = L0.reduce(function (a, l) { return a + (l.q[it.id] || 0); }, 0); if (t > (Number(it.qty) || 0) + 1e-6) throw new Error('"' + it.description + '": the lots add up to ' + Math.round(t * 1000) / 1000 + ' but ' + it.qty + ' ' + (it.unit || '') + ' is ordered.'); });
      lotsSet(L0);
      var ar = poRows_(ss, 'PO_Stages').filter(function (x) { return String(x.poId) === String(po.id) && String(x.stage) === 'accept' && x.checks; })[0]; // keep the acceptance checklist in step
      if (ar) { var ac = {}; try { ac = JSON.parse(ar.checks); } catch (e) {} ac.lots = L0.length; if (L0.length > 1) { ac.ps = ac.ps || { rm: '' }; ac.ps.v = 'Yes'; } put('PO_Stages', function (x) { return x._r === ar._r; }, { checks: JSON.stringify(ac) }); }
      msg = L0.length > 1 ? 'Lot plan saved · ' + L0.length + ' lots' : 'Supply in one lot';
    } else if (op === 'po') {
      if (!txt(f.no) || !txt(f.cu)) throw new Error('PO number and customer are required.');
      var dup = poRows_(ss, 'PO_List').filter(function (x) { return norm_(x.poNo) === norm_(f.no) && norm_(x.customer) === norm_(f.cu) && String(x.id) !== String(po ? po.id : ''); })[0];
      if (dup) throw new Error('PO ' + f.no + ' of ' + f.cu + ' already exists.');
      var id = po ? String(po.id) : nid(f.nid), isNew = !po;
      var rec = { id: id, poNo: txt(f.no, 80), customer: txt(f.cu, 120), poDate: dt(f.pd), receiptDate: dt(f.rd) || (isNew ? poDate_(misDay_(Date.now())) : ''), deliveryDue: dt(f.due), value: Number(f.val) || '', responsible: txt(f.resp, 80), custRef: txt(f.ref, 120), project: txt(f.prj, 160), paymentTerms: txt(f.pay, 200), inspectionAgency: txt(f.ag, 120), location: txt(f.loc, 160), bgRequired: f.bg ? 'Yes' : 'No', ldClause: txt(f.ld, 300), remarks: txt(f.rm, 500), fileUrl: txt(f.file, 400), updatedAt: now, updatedBy: me.name };
      if (isNew) { rec.status = 'Open'; rec.createdAt = now; rec.createdBy = me.name; }
      put('PO_List', isNew ? null : function (x) { return String(x.id) === id; }, rec);
      // items: replace the PO's item list with the one sent (keeps ids so quantities stay linked)
      if (Array.isArray(f.items)) {
        var sh = poSheet_(ss, 'PO_Items'), keep = {}, all = poRows_(ss, 'PO_Items');
        f.items.forEach(function (it, n) {
          if (!txt(it.d) && !Number(it.q)) return;
          var iid = it.id && all.some(function (x) { return String(x.id) === String(it.id) && String(x.poId) === id; }) ? String(it.id) : all.some(function (x) { return String(x.id) === String(it.id); }) ? nid() : nid(it.id); keep[iid] = 1;
          put('PO_Items', function (x) { return String(x.id) === iid; }, { id: iid, poId: id, itemNo: txt(it.no, 20) || String(n + 1), description: txt(it.d, 300), unit: txt(it.u, 20) || 'Mtr', qty: Number(it.q) || 0, rate: Number(it.rate) || '', remarks: txt(it.rm, 200) });
        });
        poRows_(ss, 'PO_Items').filter(function (x) { return String(x.poId) === id && !keep[String(x.id)]; }).sort(function (a, b) { return b._r - a._r; }).forEach(function (x) {
          if (poRows_(ss, 'PO_Qty').some(function (m) { return String(m.itemId) === String(x.id); })) throw new Error('Item "' + x.description + '" already has quantities entered and cannot be removed.');
          sh.deleteRow(x._r);
        });
      }
      msg = isNew ? 'Added PO' : 'Edited PO'; q.po = id; po = { id: id, poNo: rec.poNo };
    } else if (op === 'stage') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var sk = String(q.stage), skb = sk.split('@')[0], skn = sk.split('@')[1] || '';
      if (!PO_S_.some(function (s) { return s[0] === skb; })) throw new Error('Unknown step.');
      if (skn) { if (PO_RP_.indexOf(skb) < 0 || skn === '1' || !/^\d+$/.test(skn) || !poRows_(ss, 'PO_Stages').some(function (x) { return String(x.poId) === String(po.id) && String(x.stage) === 'round@' + skn; })) throw new Error('This lot no longer exists. Please refresh.'); }
      var lab = PO_S_.filter(function (s) { return s[0] === skb; })[0][1] + (skn ? ' (lot ' + skn + ')' : '');
      var obj = { poId: String(po.id), stage: sk, by: me.name, at: now };
      if (f.hasOwnProperty('done')) obj.done = dt(f.done);
      if (f.hasOwnProperty('na')) obj.na = f.na ? 'Yes' : '';
      if (f.hasOwnProperty('owner')) obj.owner = txt(f.owner, 80);
      if (f.hasOwnProperty('rm')) obj.remarks = txt(f.rm, 500);
      var wantLots = 0;
      if (f.checks && sk === 'accept') { var ck = {}; PO_CK_.forEach(function (c) { var v = f.checks[c] || {}; ck[c] = { v: /^y/i.test(v.v) ? 'Yes' : /^n/i.test(v.v) ? 'No' : '', rm: txt(v.rm, 200) }; }); if (ck.ps.v) { wantLots = ck.ps.v === 'Yes' ? Math.max(1, Math.min(20, Math.round(Number(f.checks.lots) || 1))) : 1; ck.lots = wantLots; } obj.checks = JSON.stringify(ck); }
      if (wantLots) { // number of lots chosen in the checklist
        var ls0 = lotsNow(); if (wantLots !== (ls0.rows.length || 1)) {
          var fresh = !ls0.used, nl = []; // nothing started yet: plan every lot again; otherwise keep the plan and only add / remove at the end
          for (var i1 = 1; i1 <= wantLots; i1++) { var was = !fresh && ls0.rows.filter(function (l) { return l.n === i1; })[0]; nl.push(was ? { due: isoD_(was.due), rm: was.rm, q: was.q } : { due: poLotDue_(po, i1, wantLots), rm: '', q: {} }); }
          lotsSet(nl); f.lotMsg = ' · ' + (wantLots === 1 ? 'one lot' : wantLots + ' lots');
        }
      }
      put('PO_Stages', function (x) { return String(x.poId) === String(po.id) && String(x.stage) === sk; }, obj);
      msg = (f.na ? 'Marked not needed: ' : obj.done ? 'Done: ' : f.hasOwnProperty('done') ? 'Reopened: ' : 'Updated: ') + lab + (obj.done ? ' (' + Utilities.formatDate(obj.done, TZ, 'd MMM') + ')' : '') + (f.lotMsg || '');
    } else if (op === 'round') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var srows = poRows_(ss, 'PO_Stages').filter(function (x) { return String(x.poId) === String(po.id); }), acc = srows.filter(function (x) { return String(x.stage) === 'accept'; })[0], ack = {};
      try { ack = acc && acc.checks ? JSON.parse(acc.checks) : {}; } catch (e) {}
      if (!(ack.ps && ack.ps.v === 'Yes')) throw new Error('Mark "Part supply and part payment" as Yes in PO accepted first.');
      var ln = srows.reduce(function (a, x) { var m = String(x.stage).match(/^round@(\d+)$/); return m ? Math.max(a, +m[1]) : a; }, 1) + 1;
      put('PO_Stages', null, { poId: String(po.id), stage: 'round@' + ln, done: dt(f.d) || poDate_(misDay_(Date.now())), na: '', owner: '', remarks: txt(f.rm, 300), by: me.name, at: now, checks: '' });
      msg = 'Added lot ' + ln + (f.rm ? ' · ' + txt(f.rm, 60) : '');
    } else if (op === 'roundEdit') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var en = String(f.n || ''); if (!/^\d+$/.test(en)) throw new Error('Unknown lot.');
      if (!poRows_(ss, 'PO_Stages').some(function (x) { return String(x.poId) === String(po.id) && String(x.stage) === 'round@' + en; })) throw new Error('This lot no longer exists. Please refresh.');
      put('PO_Stages', function (x) { return String(x.poId) === String(po.id) && String(x.stage) === 'round@' + en; }, { done: dt(f.d), remarks: txt(f.rm, 300), by: me.name, at: now });
      msg = 'Updated lot ' + en + (f.d ? ' · ready ' + Utilities.formatDate(dt(f.d), TZ, 'd MMM') : '');
    } else if (op === 'roundDel') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var rn = String(f.n || ''); if (!/^\d+$/.test(rn)) throw new Error('Unknown lot.');
      var rrows = poRows_(ss, 'PO_Stages').filter(function (x) { return String(x.poId) === String(po.id) && (String(x.stage) === 'round@' + rn || String(x.stage).split('@')[1] === rn); });
      if (rrows.some(function (x) { return String(x.stage).indexOf('round@') !== 0 && x.done; })) throw new Error('Lot ' + rn + ' already has steps marked done — reopen them first.');
      if (poRows_(ss, 'PO_Qty').some(function (x) { return String(x.poId) === String(po.id) && String(x.lot) === rn; })) throw new Error('Lot ' + rn + ' already has quantities entered.');
      var rsh = poSheet_(ss, 'PO_Stages'); rrows.sort(function (a, b) { return b._r - a._r; }).forEach(function (x) { rsh.deleteRow(x._r); });
      msg = 'Removed lot ' + rn;
    } else if (op === 'qty') {
      if (!po) throw new Error('PO not found. Please refresh.');
      if (PO_Q_.indexOf(f.t) < 0) throw new Error('Unknown quantity type.');
      var lots1 = lotsNow().rows, lotn = lots1.length ? Math.round(Number(f.lot)) || 1 : ''; if (lotn && !lots1.some(function (l) { return l.n === lotn; })) throw new Error('This lot no longer exists. Please refresh.');
      var its1 = poRows_(ss, 'PO_Items').filter(function (x) { return String(x.poId) === String(po.id); }), old1 = poRows_(ss, 'PO_Qty'), day1 = dt(f.d) || poDate_(misDay_(Date.now())), head1 = PO_T_.PO_Qty, said = [];
      var list1 = (Array.isArray(f.items) ? f.items : [{ it: f.it, q: f.q }]).slice(0, 100);
      var sent1 = list1.length && list1.every(function (e) { return e.id && old1.some(function (x) { return String(x.id) === String(e.id); }); }); // the same entry sent again after a lost connection
      list1 = sent1 ? [] : list1.map(function (e) { // one entry can cover several items
        var item = its1.filter(function (x) { return String(x.id) === String(e.it); })[0]; if (!item) throw new Error('Choose an item.');
        var qn = Number(e.q); if (!(qn > 0)) throw new Error('Enter a quantity above zero.');
        var sofar = old1.filter(function (x) { return String(x.itemId) === String(item.id) && x.type === f.t; }).reduce(function (a, x) { return a + (Number(x.qty) || 0); }, 0);
        if (sofar + qn > (Number(item.qty) || 0) * 1.1 && !f.force) throw new Error('"' + item.description + '": this goes above the ordered quantity (' + item.qty + '). Tick "Allow more than ordered" to save anyway.');
        said.push(qn + ' ' + (item.unit || '') + ' · ' + item.description);
        var rec = { id: nid(e.id), poId: String(po.id), itemId: String(item.id), type: f.t, date: day1, qty: qn, ref: txt(f.ref, 120), extra: txt(f.ex, 200), by: me.name, at: now, lot: lotn };
        return head1.map(function (k) { return rec[k]; });
      });
      if (!list1.length && !sent1) throw new Error('Enter a quantity above zero.');
      var qsh = poSheet_(ss, 'PO_Qty'); if (list1.length) qsh.getRange(qsh.getLastRow() + 1, 1, list1.length, head1.length).setValues(list1);
      msg = sent1 ? 'Quantity saved' : ({ made: 'Produced', passed: 'Inspection passed', di: 'DI', sent: 'Dispatched' })[f.t] + ' ' + said.slice(0, 3).join(', ') + (said.length > 3 ? ' + ' + (said.length - 3) + ' more items' : '') + (lotn ? ' · lot ' + lotn : '') + (f.ref ? ' · ' + txt(f.ref, 60) : '');
    } else if (op === 'qtyDel') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var mv = poRows_(ss, 'PO_Qty').filter(function (x) { return String(x.id) === String(f.mid) && String(x.poId) === String(po.id); })[0]; if (!mv) throw new Error('Entry not found.');
      poSheet_(ss, 'PO_Qty').deleteRow(mv._r); msg = 'Removed ' + mv.type + ' entry of ' + mv.qty;
    } else if (op === 'bg') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var bid = f.bid || nid(), had1 = f.bid && poRows_(ss, 'PO_BG').some(function (x) { return String(x.id) === String(f.bid); });
      put('PO_BG', f.bid ? function (x) { return String(x.id) === String(f.bid); } : null, { id: bid, poId: String(po.id), type: txt(f.t, 40) || 'Performance', bgNo: txt(f.no, 60), bank: txt(f.bank, 80), value: Number(f.val) || '', issueDate: dt(f.iss), expiryDate: dt(f.exp), claimExpiry: dt(f.cl), status: txt(f.st, 30) || 'Active', remarks: txt(f.rm, 300), by: me.name, at: now });
      msg = (had1 ? 'Updated' : 'Added') + ' BG ' + txt(f.no, 60);
    } else if (op === 'status') {
      if (!po) throw new Error('PO not found. Please refresh.');
      var ok = ['Open', 'On hold', 'Completed', 'Cancelled']; if (ok.indexOf(f.st) < 0) throw new Error('Unknown status.');
      if (f.st === 'Cancelled' && me.role !== 'admin') throw new Error('Only an admin can cancel a PO.');
      put('PO_List', function (x) { return String(x.id) === String(po.id); }, { status: f.st, updatedAt: now, updatedBy: me.name, remarks: f.rm ? txt(f.rm, 500) : po.remarks });
      msg = 'Status → ' + f.st + (f.rm ? ' · ' + txt(f.rm, 80) : '');
    } else throw new Error('Unknown action.');
    var line = [now, me.name, String(po ? po.id : ''), String(po ? po.poNo : ''), msg], was0 = bigGet_(key);
    poSheet_(ss, 'PO_Log').appendRow(line);
    CacheService.getScriptCache().remove('alerts');
    var res = poQuery_(me, r, poBuild_(r, key, was0 && was0.log ? [[now.getTime(), line[1], line[2], line[3], line[4]]].concat(was0.log).slice(0, 299) : null)); res.saved = q.po || ''; res.msg = msg;
    return res;
  } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}

/* =====================================================================
 * Cable Costing (kind 'cost'): material rates, products, sizes with
 * kg/km weights, saved costings and a rate history. Tabs Cost_* in the
 * register's sheet; seeded from the old costing calculator on first use.
 * Prices are worked out in the browser so changes show instantly.
 * opts: {"editors": "Name1, Name2"} lets those staff update rates.
 * ===================================================================== */
PO_T_.Cost_Rates = ['key', 'material', 'rate', 'unit', 'updatedAt', 'updatedBy'];
PO_T_.Cost_Products = ['id', 'name', 'fullName', 'materials', 'jobWork', 'overhead', 'wastage', 'packing', 'freight', 'margin', 'order', 'notes', 'active'];
PO_T_.Cost_Sizes = ['id', 'product', 'size', 'sqmm', 'strand', 'dia', 'al', 'alloy', 'steel', 'cu', 'xlpe', 'xlpeb', 'pvc', 'inner', 'armw', 'arms', 'outer', 'notes', 'order'];
PO_T_.Cost_Saved = ['id', 'title', 'customer', 'product', 'data', 'total', 'by', 'at'];
PO_T_.Cost_Log = ['at', 'user', 'type', 'key', 'old', 'new', 'note'];
var NID_ = /^[0-9a-z_-]{5,60}$/i; // id made by the page for a new record
var CO_W_ = ['al', 'alloy', 'steel', 'cu', 'xlpe', 'xlpeb', 'pvc', 'inner', 'armw', 'arms', 'outer'];
var CO_SEED_ = {"rates":[["al","Aluminium (EC rod)",375],["alloy","Aluminium alloy rod",400],["steel","Steel / GI core wire",70],["cu","Copper",1450],["xlpe","XLPE compound",160],["pvc","PVC insulation compound",120],["xlpeb","XLPE black UV (AB cable)",180],["inner","Inner sheath PVC",45],["armw","Armour — round wire",75],["arms","Armour — flat strip",75],["outer","Outer sheath PVC",60]],"prods":[["acsr","ACSR","ACSR conductor (Al + steel core)","al,steel",15,0,0,0,0,0,1,"Old app used Al Rs 360/kg for ACSR."],["aaac","AAAC","AAAC conductor (Al alloy)","alloy",15,0,0,0,0,0,2,""],["abc","AB Cable","Aerial bunched cable — Al phase + Al-alloy messenger, black XLPE","al,alloy,xlpeb",15,0,0,0,0,0,3,""],["c4","4-Core XLPE armoured","4-Core Al XLPE armoured cable, 1.1 kV","al,xlpe,inner,arms,outer",15,0,0,0,0,0,4,"Armour taken as flat strip. Change the materials if a size uses round wire."],["c35","3.5-Core XLPE armoured","3.5-Core Al XLPE armoured cable, 1.1 kV","al,xlpe,inner,arms,outer",15,0,0,0,0,0,5,"Armour taken as flat strip."],["c3h","3-Core XLPE 1.9/3.3 kV","3-Core Al XLPE armoured cable, 1.9/3.3 kV (A2XFY)","al,xlpe,inner,arms,outer",20,3,0,0,0,0,6,"From the June costing: labour 20%, overheads 3%."]],"sizes":[{"id":"acsr1","product":"acsr","size":"Weasel","sqmm":30,"strand":"6/2.59 + 1/2.59","al":87,"steel":41,"order":1},{"id":"acsr2","product":"acsr","size":"Rabbit","sqmm":50,"strand":"6/3.35 + 1/3.35","al":147,"steel":68,"order":2},{"id":"acsr3","product":"acsr","size":"Racoon","sqmm":80,"strand":"6/4.09 + 1/4.09","al":217,"steel":102,"order":3},{"id":"acsr4","product":"acsr","size":"Dog","sqmm":100,"strand":"6/4.72 + 7/1.57","al":288,"steel":106,"order":4},{"id":"acsr5","product":"acsr","size":"Wolf","sqmm":150,"strand":"30/2.59 + 7/2.59","al":436,"steel":290,"order":5},{"id":"acsr6","product":"acsr","size":"Panther","sqmm":200,"strand":"30/3.00 + 7/3.00","al":584,"steel":390,"order":6},{"id":"acsr7","product":"acsr","size":"Zebra","sqmm":420,"strand":"54/3.18 + 7/3.18","al":1185,"steel":435,"order":7},{"id":"aaac1","product":"aaac","size":"Weasel","sqmm":34,"strand":"7/2.50","alloy":94,"order":1},{"id":"aaac2","product":"aaac","size":"Rabbit","sqmm":55,"strand":"7/3.15","alloy":149.2,"order":2},{"id":"aaac3","product":"aaac","size":"Racoon","sqmm":80,"strand":"7/3.81","alloy":218.26,"order":3},{"id":"aaac4","product":"aaac","size":"Dog","sqmm":100,"strand":"7/4.26","alloy":272.86,"order":4},{"id":"aaac5","product":"aaac","size":"Dog-UP","sqmm":125,"strand":"19/2.89","alloy":342.51,"order":5},{"id":"aaac6","product":"aaac","size":"Coyote","sqmm":148,"strand":"19/3.15","alloy":406.91,"order":6},{"id":"aaac7","product":"aaac","size":"Wolf","sqmm":173,"strand":"19/3.40","alloy":474.02,"order":7},{"id":"aaac8","product":"aaac","size":"Wolf-UP","sqmm":200,"strand":"19/3.66","alloy":549.4,"order":8},{"id":"aaac9","product":"aaac","size":"Panther","sqmm":232,"strand":"19/3.94","alloy":636.63,"order":9},{"id":"c4_1","product":"c4","size":"4C x 16","sqmm":16,"strand":"7/1.72","dia":20,"al":172,"xlpe":68,"inner":70,"arms":264,"outer":160,"order":1},{"id":"c4_2","product":"c4","size":"4C x 25","sqmm":25,"strand":"7/2.16","dia":23,"al":270,"xlpe":80,"inner":80,"arms":308,"outer":200,"order":2},{"id":"c4_3","product":"c4","size":"4C x 35","sqmm":35,"strand":"7/2.54","dia":26,"al":380,"xlpe":100,"inner":90,"arms":352,"outer":250,"order":3},{"id":"c4_4","product":"c4","size":"4C x 50","sqmm":50,"strand":"7/3.05","dia":29,"al":540,"xlpe":140,"inner":120,"arms":396,"outer":300,"order":4},{"id":"c4_5","product":"c4","size":"4C x 70","sqmm":70,"strand":"19/2.18","dia":33,"al":760,"xlpe":180,"inner":140,"arms":440,"outer":350,"order":5},{"id":"c4_6","product":"c4","size":"4C x 95","sqmm":95,"strand":"19/2.54","dia":34,"al":1020,"xlpe":240,"inner":165,"arms":484,"outer":400,"order":6},{"id":"c4_7","product":"c4","size":"4C x 120","sqmm":120,"strand":"19/2.85","dia":41,"al":1296,"xlpe":280,"inner":180,"arms":528,"outer":450,"order":7},{"id":"c4_8","product":"c4","size":"4C x 150","sqmm":150,"strand":"19/3.18","dia":47,"al":1624,"xlpe":320,"inner":200,"arms":572,"outer":500,"order":8},{"id":"c4_9","product":"c4","size":"4C x 185","sqmm":185,"strand":"37/2.54","dia":52,"al":2000,"xlpe":360,"inner":220,"arms":616,"outer":600,"order":9},{"id":"c4_10","product":"c4","size":"4C x 240","sqmm":240,"strand":"37/2.85","dia":58,"al":2594,"xlpe":440,"inner":250,"arms":748,"outer":750,"order":10},{"id":"c4_11","product":"c4","size":"4C x 300","sqmm":300,"strand":"37/3.21","dia":66,"al":3243,"xlpe":600,"inner":275,"arms":836,"outer":850,"order":11},{"id":"c4_12","product":"c4","size":"4C x 400","sqmm":400,"strand":"61/2.89","dia":75,"al":4324,"xlpe":720,"inner":300,"arms":968,"outer":950,"order":12},{"id":"c35_1","product":"c35","size":"3.5C x 25","sqmm":25,"strand":"25: 7/2.16 + 16: 7/1.72","dia":22,"al":236,"xlpe":75,"inner":75,"arms":286,"outer":200,"notes":"Al weight looks ~4% low (3x25 + 16 sq mm ≈ 246 kg/km). Please check.","order":1},{"id":"c35_2","product":"c35","size":"3.5C x 35","sqmm":35,"strand":"35: 7/2.54 + 16: 7/1.72","dia":25,"al":331,"xlpe":90,"inner":85,"arms":308,"outer":250,"notes":"","order":2},{"id":"c35_3","product":"c35","size":"3.5C x 50","sqmm":50,"strand":"50: 7/3.05 + 25: 7/2.16","dia":28,"al":473,"xlpe":120,"inner":110,"arms":352,"outer":300,"notes":"","order":3},{"id":"c35_4","product":"c35","size":"3.5C x 70","sqmm":70,"strand":"70: 19/2.18 + 35: 7/2.54","dia":32,"al":662,"xlpe":160,"inner":130,"arms":396,"outer":350,"notes":"","order":4},{"id":"c35_5","product":"c35","size":"3.5C x 95","sqmm":95,"strand":"95: 19/2.54 + 50: 7/3.05","dia":35,"al":898,"xlpe":210,"inner":150,"arms":462,"outer":400,"notes":"","order":5},{"id":"c35_6","product":"c35","size":"3.5C x 120","sqmm":120,"strand":"120: 19/2.85 + 70: 19/2.18","dia":39,"al":1135,"xlpe":250,"inner":180,"arms":528,"outer":450,"notes":"","order":6},{"id":"c35_7","product":"c35","size":"3.5C x 150","sqmm":150,"strand":"150: 19/3.18 + 70: 19/2.18","dia":44,"al":1419,"xlpe":280,"inner":200,"arms":572,"outer":500,"notes":"","order":7},{"id":"c35_8","product":"c35","size":"3.5C x 185","sqmm":185,"strand":"185: 37/2.54 + 95: 19/2.54","dia":49,"al":1750,"xlpe":320,"inner":220,"arms":616,"outer":600,"notes":"","order":8},{"id":"c35_9","product":"c35","size":"3.5C x 240","sqmm":240,"strand":"240: 37/2.85 + 120: 19/2.85","dia":54,"al":2270,"xlpe":400,"inner":250,"arms":748,"outer":750,"notes":"","order":9},{"id":"c35_10","product":"c35","size":"3.5C x 300","sqmm":300,"strand":"300: 37/3.22 + 150: 19/3.18","dia":64,"al":2838,"xlpe":550,"inner":275,"arms":836,"outer":850,"notes":"","order":10},{"id":"c35_11","product":"c35","size":"3.5C x 400","sqmm":400,"strand":"400: 61/2.89 + 185: 37/2.54","dia":72,"al":3784,"xlpe":660,"inner":300,"arms":968,"outer":950,"notes":"","order":11},{"id":"c3h_1","product":"c3h","size":"3C x 300","sqmm":300,"strand":"","al":2395,"xlpe":445,"inner":195,"arms":965,"outer":738,"order":1},{"id":"abc_1","product":"abc","size":"3C x 16 + 25","sqmm":16,"strand":"7/1.70 + 7/2.14","al":129,"alloy":67,"xlpeb":66,"order":1},{"id":"abc_2","product":"abc","size":"3C x 25 + 25","sqmm":25,"strand":"7/2.14 + 7/2.14","al":201,"alloy":67,"xlpeb":90,"order":2},{"id":"abc_3","product":"abc","size":"3C x 35 + 16 + 25","sqmm":35,"strand":"7/2.52 + 7/1.70 + 7/2.14","al":328,"alloy":67,"xlpeb":130,"order":3},{"id":"abc_4","product":"abc","size":"3C x 50 + 16 + 35","sqmm":50,"strand":"7/3.00 + 7/1.70 + 7/2.52","al":448,"alloy":95,"xlpeb":175,"order":4},{"id":"abc_5","product":"abc","size":"3C x 70 + 16 + 50","sqmm":70,"strand":"19/2.15 + 7/1.70 + 7/3.00","al":613,"alloy":135,"xlpeb":205,"order":5},{"id":"abc_6","product":"abc","size":"3C x 95 + 16 + 70","sqmm":95,"strand":"19/2.52 + 7/1.70 + 7/3.57","al":814,"alloy":190,"xlpeb":235,"order":6},{"id":"abc_7","product":"abc","size":"3C x 120 + 16 + 70","sqmm":120,"strand":"19/2.82 + 7/1.70 + 7/3.57","al":1018,"alloy":190,"xlpeb":265,"order":7},{"id":"abc_8","product":"abc","size":"3C x 120 + 16 + 95","sqmm":120,"strand":"19/2.82 + 7/1.70 + 7/4.15","al":1018,"alloy":257,"xlpeb":265,"order":8},{"id":"abc_9","product":"abc","size":"3C x 150 + 16 + 95","sqmm":150,"strand":"19/3.17 + 7/1.70 + 7/4.15","al":1261,"alloy":257,"xlpeb":295,"order":9},{"id":"abc_10","product":"abc","size":"3C x 150 + 16 + 120","sqmm":150,"strand":"19/3.17 + 7/1.70 + 19/2.82","al":1261,"alloy":330,"xlpeb":295,"order":10}]};
function coSeed_(ss) {
  var put = function (name, rows) { if (!rows.length) return; var sh = poSheet_(ss, name), head = PO_T_[name]; sh.getRange(sh.getLastRow() + 1, 1, rows.length, head.length).setValues(rows.map(function (r) { return head.map(function (k, i) { return Array.isArray(r) ? (r[i] == null ? '' : r[i]) : (r[k] == null ? '' : r[k]); }); })); };
  var now = new Date();
  if (!poRows_(ss, 'Cost_Rates').length) put('Cost_Rates', CO_SEED_.rates.map(function (r) { return [r[0], r[1], r[2], 'Rs/kg', now, 'Setup']; }));
  if (!poRows_(ss, 'Cost_Products').length) {
    put('Cost_Products', CO_SEED_.prods.map(function (p) { return p.concat(['Yes']); }));
    if (!poRows_(ss, 'Cost_Sizes').length) put('Cost_Sizes', CO_SEED_.sizes);
  }
  SpreadsheetApp.flush();
}
function coNum_(v) { var n = parseFloat(String(v == null ? '' : v).replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n; }
function coBuild_(r, key) {
  var ss = SpreadsheetApp.openById(r.sheetId);
  ['Cost_Rates', 'Cost_Products', 'Cost_Sizes', 'Cost_Saved', 'Cost_Log'].forEach(function (n) { poSheet_(ss, n); });
  if (!poRows_(ss, 'Cost_Rates').length || !poRows_(ss, 'Cost_Products').length) coSeed_(ss);
  var lg = poSheet_(ss, 'Cost_Log'), ln = lg.getLastRow() - 1, log = [];
  if (ln > 0) lg.getRange(Math.max(2, ln - 498), 1, Math.min(ln, 499), 7).getValues().forEach(function (x) { if (x[0]) log.push([x[0] instanceof Date ? x[0].getTime() : misMs_(x[0]), String(x[1]), String(x[2]), String(x[3]), x[4] === '' ? '' : String(x[4]), x[5] === '' ? '' : String(x[5]), String(x[6])]); });
  var data = {
    kind: 'cost', at: Date.now(), rows: [],
    rates: poRows_(ss, 'Cost_Rates').filter(function (x) { return x.key; }).map(function (x) { return { k: String(x.key).trim(), l: String(x.material || x.key), v: coNum_(x.rate), u: String(x.unit || 'Rs/kg'), at: Number(x.updatedAt) || 0, by: String(x.updatedBy) }; }),
    prods: poRows_(ss, 'Cost_Products').filter(function (x) { return x.id && !/^n/i.test(String(x.active)); }).map(function (x) { return { id: String(x.id).trim(), n: String(x.name), fn: String(x.fullName || x.name), m: String(x.materials).split(/[,|]/).map(function (s) { return s.trim(); }).filter(String), jw: coNum_(x.jobWork), oh: coNum_(x.overhead), ws: coNum_(x.wastage), pk: coNum_(x.packing), fr: coNum_(x.freight), mg: coNum_(x.margin), o: coNum_(x.order), nt: String(x.notes) }; }).sort(function (a, b) { return a.o - b.o; }),
    sizes: poRows_(ss, 'Cost_Sizes').filter(function (x) { return x.id && x.product; }).map(function (x) { var w = {}; CO_W_.forEach(function (k) { var n = coNum_(x[k]); if (n) w[k] = n; }); return { id: String(x.id).trim(), p: String(x.product).trim(), n: String(x.size), q: coNum_(x.sqmm), s: String(x.strand), d: coNum_(x.dia), w: w, nt: String(x.notes), o: coNum_(x.order) }; }).sort(function (a, b) { return a.o - b.o || a.q - b.q; }),
    saved: poRows_(ss, 'Cost_Saved').filter(function (x) { return x.id; }).map(function (x) { var d = {}; try { d = JSON.parse(x.data); } catch (e) {} return { id: String(x.id), t: String(x.title), cu: String(x.customer), p: String(x.product), d: d, tot: coNum_(x.total), by: String(x.by), at: Number(x.at) || 0 }; }).sort(function (a, b) { return b.at - a.at; }),
    log: log.reverse()
  };
  bigPut_(key, data, REG_TTL);
  return data;
}
function coCan_(me, r) {
  if (me.role === 'admin') return true;
  var o = scoreOpts_(r), ed = String(o.editors || '').split(',').map(norm_).filter(String);
  return ed.indexOf(norm_(me.name)) >= 0 || ed.indexOf(norm_(me.email)) >= 0;
}
function coQuery_(me, r, data) {
  var out = JSON.parse(JSON.stringify(data)); delete out.rows;
  out.ok = true; out.reg = { id: r.id, title: r.title }; out.me = me.name; out.admin = me.role === 'admin'; out.canRate = coCan_(me, r);
  out.sheetUrl = me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '';
  if (me.role !== 'admin') out.saved = out.saved.filter(function (s) { return norm_(s.by) === norm_(me.name); });
  return out;
}
function coSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'cost') throw new Error('Not a costing app.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(r.sheetId), key = 'reg_' + r.id, now = new Date(), op = q.op, f = q.f || {}, msg = '', logs = [];
    var txt = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n || 200); };
    var put = function (name, match, obj) {
      var sh = poSheet_(ss, name), head = PO_T_[name], hit = match ? poRows_(ss, name).filter(match)[0] : null;
      var cur = hit ? sh.getRange(hit._r, 1, 1, head.length).getValues()[0] : head.map(function () { return ''; });
      var row = head.map(function (k, i) { return obj.hasOwnProperty(k) ? obj[k] : cur[i]; });
      if (hit) sh.getRange(hit._r, 1, 1, head.length).setValues([row]); else sh.appendRow(row);
      return hit;
    };
    var admin = function () { if (me.role !== 'admin') throw new Error('Only an admin can change products and sizes.'); };
    if (op === 'rates') {
      if (!coCan_(me, r)) throw new Error('You can work out prices but not change the saved rates. Ask an admin.');
      var cur = poRows_(ss, 'Cost_Rates'), n = 0, ch = [];
      Object.keys(f.rates || {}).forEach(function (k) {
        var v = Number(f.rates[k]); if (!(v >= 0) || v > 1e6) throw new Error('Check the rate for ' + k + '.');
        var x = cur.filter(function (y) { return String(y.key) === k; })[0]; if (!x) throw new Error('Unknown material ' + k + '.');
        if (coNum_(x.rate) === v) return;
        put('Cost_Rates', function (y) { return String(y.key) === k; }, { rate: v, updatedAt: now, updatedBy: me.name });
        logs.push([now, me.name, 'rate', k, coNum_(x.rate), v, txt(f.note, 200)]); ch.push(String(x.material || k) + ' ' + coNum_(x.rate) + ' → ' + v); n++;
      });
      if (!n) throw new Error('No rate was changed.');
      msg = 'Rates updated: ' + ch.join(', ');
    } else if (op === 'mat') {
      admin(); var mk = txt(f.k, 20).toLowerCase(), cr = poRows_(ss, 'Cost_Rates').filter(function (y) { return String(y.key) === mk; })[0];
      if (!cr) throw new Error('Unknown material.');
      put('Cost_Rates', function (y) { return String(y.key) === mk; }, { material: txt(f.l, 60) || cr.material });
      msg = 'Renamed material ' + mk; logs.push([now, me.name, 'material', mk, String(cr.material), txt(f.l, 60), '']);
    } else if (op === 'prod') {
      admin(); if (!txt(f.n)) throw new Error('Enter a product name.');
      var mats = (f.m || []).filter(function (k) { return CO_W_.indexOf(k) >= 0; }); if (!mats.length) throw new Error('Pick at least one material.');
      var pid = txt(f.id, 40) || (NID_.test(f.nid) ? String(f.nid) : 'p' + Utilities.getUuid().slice(0, 6)), had = poRows_(ss, 'Cost_Products').filter(function (y) { return String(y.id) === pid; })[0];
      var po = { id: pid, name: txt(f.n, 60), fullName: txt(f.fn, 160) || txt(f.n, 60), materials: mats.join(','), jobWork: Number(f.jw) || 0, overhead: Number(f.oh) || 0, wastage: Number(f.ws) || 0, packing: Number(f.pk) || 0, freight: Number(f.fr) || 0, margin: Number(f.mg) || 0, notes: txt(f.nt, 300), active: 'Yes' };
      if (!had) po.order = poRows_(ss, 'Cost_Products').length + 1;
      put('Cost_Products', had ? function (y) { return String(y.id) === pid; } : null, po);
      msg = (had ? 'Updated product ' : 'Added product ') + po.name; logs.push([now, me.name, 'product', pid, '', '', msg]); q.saved = pid;
    } else if (op === 'prodDel') {
      admin(); var pr = poRows_(ss, 'Cost_Products').filter(function (y) { return String(y.id) === String(f.id); })[0]; if (!pr) throw new Error('Product not found.');
      put('Cost_Products', function (y) { return String(y.id) === String(f.id); }, { active: 'No' });
      msg = 'Removed product ' + pr.name; logs.push([now, me.name, 'product', String(f.id), '', '', msg]);
    } else if (op === 'size') {
      admin(); if (!txt(f.n)) throw new Error('Enter the size name.');
      var prd = poRows_(ss, 'Cost_Products').filter(function (y) { return String(y.id) === String(f.p); })[0]; if (!prd) throw new Error('Choose the product.');
      var all = poRows_(ss, 'Cost_Sizes'), sid = txt(f.id || f.nid, 60), old = sid ? all.filter(function (y) { return String(y.id) === sid; })[0] : null;
      if (all.some(function (y) { return String(y.product) === String(f.p) && norm_(y.size) === norm_(f.n) && String(y.id) !== sid; })) throw new Error(txt(f.n) + ' already exists in this product.');
      if (!old) sid = !f.id && NID_.test(f.nid) ? String(f.nid) : String(f.p) + '_' + Utilities.getUuid().slice(0, 6);
      var so = { id: sid, product: String(f.p), size: txt(f.n, 60), sqmm: Number(f.q) || '', strand: txt(f.s, 80), dia: Number(f.d) || '', notes: txt(f.nt, 300) };
      var ch2 = [];
      CO_W_.forEach(function (k) { if (f.w && f.w.hasOwnProperty(k)) { var v = Number(f.w[k]) || ''; if (old && coNum_(old[k]) !== coNum_(v)) ch2.push(k + ' ' + coNum_(old[k]) + ' → ' + coNum_(v)); so[k] = v; } });
      if (!old) so.order = all.filter(function (y) { return String(y.product) === String(f.p); }).length + 1;
      put('Cost_Sizes', old ? function (y) { return String(y.id) === sid; } : null, so);
      msg = (old ? 'Updated ' : 'Added ') + so.size + ' (' + prd.name + ')' + (ch2.length ? ': ' + ch2.join(', ') + ' kg/km' : '');
      logs.push([now, me.name, 'size', sid, '', '', msg]); q.saved = sid;
    } else if (op === 'sizeDel') {
      admin(); var sz = poRows_(ss, 'Cost_Sizes').filter(function (y) { return String(y.id) === String(f.id); })[0]; if (!sz) throw new Error('Size not found.');
      poSheet_(ss, 'Cost_Sizes').deleteRow(sz._r); msg = 'Deleted size ' + sz.size; logs.push([now, me.name, 'size', String(f.id), '', '', msg]);
    } else if (op === 'save') {
      if (!txt(f.t)) throw new Error('Give the costing a name.');
      var d = f.d || {}, js = JSON.stringify(d); if (js.length > 45000) throw new Error('Too many sizes to save in one costing.');
      var cid = txt(f.cid || f.nid, 20), mine = cid ? poRows_(ss, 'Cost_Saved').filter(function (y) { return String(y.id) === cid; })[0] : null;
      if (mine && me.role !== 'admin' && norm_(mine.by) !== norm_(me.name)) throw new Error('You can only change your own costings.');
      if (!mine) cid = !f.cid && NID_.test(f.nid) ? String(f.nid) : Utilities.getUuid().slice(0, 8);
      put('Cost_Saved', mine ? function (y) { return String(y.id) === cid; } : null, { id: cid, title: txt(f.t, 120), customer: txt(f.cu, 120), product: txt(f.p, 40), data: js, total: Number(f.tot) || 0, by: mine ? mine.by : me.name, at: now });
      msg = 'Saved costing "' + txt(f.t, 120) + '"'; logs.push([now, me.name, 'saved', cid, '', '', msg]); q.saved = cid;
    } else if (op === 'saveDel') {
      var sv = poRows_(ss, 'Cost_Saved').filter(function (y) { return String(y.id) === String(f.cid); })[0]; if (!sv) throw new Error('Costing not found.');
      if (me.role !== 'admin' && norm_(sv.by) !== norm_(me.name)) throw new Error('You can only delete your own costings.');
      poSheet_(ss, 'Cost_Saved').deleteRow(sv._r); msg = 'Deleted costing "' + sv.title + '"'; logs.push([now, me.name, 'saved', String(f.cid), '', '', msg]);
    } else throw new Error('Unknown action.');
    if (logs.length) { var lsh = poSheet_(ss, 'Cost_Log'); lsh.getRange(lsh.getLastRow() + 1, 1, logs.length, 7).setValues(logs); }
    SpreadsheetApp.flush();
    var res = coQuery_(me, r, coBuild_(r, key)); res.savedId = q.saved || ''; res.msg = msg;
    return res;
  } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}
function coAlerts_(add, data, now, regId) {
  var last = data.rates.reduce(function (a, x) { return Math.max(a, x.at || 0); }, 0), days = last ? Math.floor((now - last) / 864e5) : 99;
  if (days >= 7) add('info', 'Costing', 'co_rates', 'Costing rates not updated for ' + days + ' days', 'Cable Costing · update today\'s aluminium, copper and compound rates', regId, data.rates.slice(0, 6).map(function (x) { return [x.l, 'Rs ' + x.v + '/kg', x.at]; }));
}

/* =====================================================================
 * MD Dashboard (kind 'md'): one screen over the other registers. Reads
 * only their cached data, so it is quick and adds no sheet reads.
 * Day numbers are IST days (misDay_). Rows are compact arrays.
 * ===================================================================== */
function mdDayOf_(s) {
  var m = String(s || '').match(/^\s*(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})/); if (!m) return 0;
  var y = +m[3]; if (y < 100) y += 2000; return misDay_(new Date(y, +m[2] - 1, +m[1], 12).getTime());
}
function mdBuild_(r, key) {
  var now = Date.now(), today = misDay_(now), from = today - 70, regs = {}, out = { kind: 'md', at: now, today: today, rows: [], err: {} };
  registers_().forEach(function (x) { regs[x.id] = x; });
  var get = function (id) { return regs[id] && ['md', 'pc', 'flip', 'flow'].indexOf(regs[id].kind) < 0 ? regData_(regs[id], false) : null; };
  var num = function (v) { var n = parseFloat(String(v == null ? '' : v).replace(/,/g, '').replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n; };
  var safe = function (n, fn) { try { fn(); } catch (e) { out.err[n] = String(e && e.message || e); } };
  var dk = function (s, ts) { var d = mdDayOf_(s); if (!d || d > today + 1 || d < today - 400) d = ts ? misDay_(ts) : 0; return d; };
  var dict = function () { var a = [], m = {}; return { a: a, i: function (v) { v = String(v || '').replace(/\s+/g, ' ').trim() || '—'; var k = v.toLowerCase(); if (m[k] == null) { m[k] = a.length; a.push(v); } return m[k]; } }; };
  var f = function (x, n) { return String(field_(x, n) || '').trim(); };

  safe('production', function () {
    var p = get('production'); if (!p) return; var U = dict(), S = dict(), M = dict(), O = dict(), agg = {};
    p.rows.forEach(function (x) {
      var d = dk(f(x, 'Date'), x.ts); if (d < from) return;
      var k = [d, U.i(f(x, 'Unit')), S.i(f(x, 'Process stage')), M.i(f(x, 'Machine Name')), O.i(f(x, 'Operator Name'))].join('|');
      var a = agg[k] || (agg[k] = [0, 0, 0]); a[0] += num(f(x, 'Observer Quantity (Meters)')); a[1] += num(f(x, 'Production Target (Meters)')); a[2]++;
    });
    out.prod = { u: U.a, s: S.a, m: M.a, o: O.a, last: p.rows.length ? p.rows[0].ts : 0, r: Object.keys(agg).map(function (k) { var a = agg[k]; return k.split('|').map(Number).concat([Math.round(a[0]), Math.round(a[1]), a[2]]); }) };
  });
  safe('dispatch', function () {
    var p = get('dispatch'); if (!p) return; var P = dict(), U = dict();
    out.disp = { p: P.a, u: U.a, last: p.rows.length ? p.rows[0].ts : 0, r: p.rows.map(function (x) { var d = dk(f(x, 'Dispatch Date'), x.ts); return d < from ? null : [d, P.i(f(x, 'Party Name')), U.i(f(x, 'Unit')), f(x, 'Product Description').slice(0, 90), f(x, 'No. of Drums / Coils /mtr.').slice(0, 30), f(x, 'Invoice No /Challan No.').slice(0, 30)]; }).filter(Boolean) };
  });
  safe('incoming', function () {
    var p = get('incoming'); if (!p) return; var V = dict(), C = dict(), T = dict(), U = dict();
    out.inc = { v: V.a, c: C.a, t: T.a, u: U.a, last: p.rows.length ? p.rows[0].ts : 0, r: p.rows.map(function (x) {
      var d = dk(f(x, 'Entry Date'), x.ts); if (d < from) return null; var v = f(x, 'Vendor Name'); if (/^other/i.test(v)) v = f(x, 'Enter New Vendor Name (if select Other new vendor)') || v;
      return [d, V.i(v), C.i(f(x, 'Item Category')), num(f(x, 'Quantity')), T.i(f(x, 'Unit Type')), U.i(f(x, 'Unit')), /^(yes|issue)/i.test(f(x, 'Any Quality Issue?')) ? 1 : 0, x.ts];
    }).filter(Boolean) };
  });
  safe('rm-testing', function () { var p = get('rm-testing'); if (!p) return; out.rm = { last: p.rows.length ? p.rows[0].ts : 0, r: p.rows.filter(function (x) { return x.ts && misDay_(x.ts) >= from; }).map(function (x) { return [misDay_(x.ts), x.ts]; }) }; });
  safe('qc-jobcards', function () { var p = get('qc-jobcards'); if (!p) return; out.qc = { last: p.rows.length ? p.rows[0].ts : 0, r: p.rows.filter(function (x) { return x.ts && misDay_(x.ts) >= from; }).map(function (x) { return misDay_(x.ts); }) }; });
  safe('quotations', function () {
    var p = get('quotations'); if (!p) return;
    out.quo = p.rows.map(function (x) { var d = poDay_(f(x, 'Date')) || (x.ts ? misDay_(x.ts) : 0); return d < from ? null : [d, f(x, 'Customer').split(/\s{2,}|,/)[0].slice(0, 50), num(f(x, 'Total (Incl. GST)')), f(x, 'Status')]; }).filter(Boolean);
  });
  safe('pi-register', function () {
    var p = get('pi-register'); if (!p) return;
    out.pi = p.rows.map(function (x) { var d = poDay_(f(x, 'Date')) || (x.ts ? misDay_(x.ts) : 0); return d < from ? null : [d, f(x, 'Customer').slice(0, 50), num(f(x, 'Total')), num(f(x, 'Advance')), num(f(x, 'Balance')), f(x, 'Status')]; }).filter(Boolean);
  });
  safe('tender-orders', function () {
    var p = get('tender-orders'); if (!p) return;
    out.tnd = p.rows.map(function (x) { var d = dk(f(x, 'P.O. Date'), x.ts); return d < today - 400 ? null : [d, f(x, 'Client / DISCOM Name').slice(0, 50), num(f(x, 'P.O. Value ₹')), dk(f(x, 'Delivery Due Date'), 0), f(x, 'PO Number').slice(0, 40), f(x, 'Size').slice(0, 70)]; }).filter(Boolean);
  });
  ['tender-fms', 'crm-fms'].forEach(function (id) {
    safe(id, function () {
      var d = get(id); if (!d) return; var open = 0, late = 0, lateOrders = 0, done = 0;
      d.orders.forEach(function (o) {
        var last = o.s.length - 1; if (last < 0) return; if (o.s[last][1]) { if (o.ts && misDay_(o.ts) >= from) done++; return; } open++;
        var n = o.s.filter(function (x) { return x[0] && !x[1] && now > x[0]; }).length; late += n; if (n) lateOrders++;
      });
      out[id === 'tender-fms' ? 'tfms' : 'cfms'] = { open: open, late: late, lateOrders: lateOrders, done: done };
    });
  });
  safe('po-tracker', function () {
    var id = Object.keys(regs).filter(function (k) { return regs[k].kind === 'po'; })[0]; if (!id) return; var d = get(id);
    out.po = { reg: id, r: d.po.filter(function (p) { return !/cancel|closed|complete|hold/i.test(p.st); }).map(function (p) {
      var pl = poPlan_(p, d.stages, d.st, d), ord = 0, sent = 0, nx = null, od = poOpenDel_(p, d).filter(function (l) { return l.n; }).sort(function (a, b) { return a.due - b.due; })[0];
      d.items.forEach(function (i) { if (i.po === p.id) ord += i.q; }); d.qty.forEach(function (q) { if (q.po === p.id && q.t === 'sent') sent += q.q; });
      poExt_(p, d.stages, d.st).forEach(function (s) { var x = pl[s.k]; if (!nx && !x.d && !x.na) nx = [s.l, x.who, x.p]; });
      return [p.no, p.cu, od ? od.due : p.due, p.val, ord ? Math.round(sent / ord * 100) : 0, nx ? nx[0] : 'All steps done', nx ? nx[1] : '', nx ? nx[2] : 0];
    }) };
  });
  safe('attendance', function () {
    var a = get('attendance'); if (!a) return; var td = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), dow = Number(Utilities.formatDate(new Date(), TZ, 'u'));
    var dn = ['mon', 'tue', 'wed', 'thu', 'fri', 'sat', 'sun'][dow - 1], recs = a.att.filter(function (x) { return x.d === td; });
    var due = a.emps.filter(function (e) { return e.active && !(e.off ? e.off.toLowerCase().indexOf(dn) >= 0 : dow === 7); });
    out.att = { due: due.length, present: recs.length, late: recs.filter(function (x) { return x.late > 15; }).length, hol: a.hol.some(function (h) { return h.d === td; }) };
  });
  safe('weekly-mis', function () {
    var m = get('weekly-mis'); if (!m) return;
    var ok = {}; (m.srcs || []).forEach(function (x, i) { if (x.type === 'checklist' || x.type === 'deleg') ok[i] = 1; });
    out.team = { w: m.who, r: m.ev.filter(function (e) { return ok[e[0]] && e[2] >= today - 35 && e[2] <= today && e[3] <= 3; }).map(function (e) { return [e[1], e[2], e[3]]; }) };
  });
  safe('ea', function () {
    var id = Object.keys(regs).filter(function (k) { return regs[k].kind === 'ea'; })[0]; if (!id) return; var d = get(id); if (!d) return;
    var wk = function (x) { return Math.floor((x - d.wk0) / 7); }, cw = wk(today), W = {}, P = {}, open = 0, late = 0;
    d.tasks.forEach(function (t) {
      if (t.s === 'X' || !t.f) return; var w = wk(t.f); if (t.s === 'P') { open++; if (t.l < today) late++; }
      if (w < cw - 9 || w > cw) return;
      var k = t.s === 'C' ? (t.rv ? 2 : 1) : t.s === 'W' ? 3 : (t.l < today ? 3 : 4), a = W[w] || (W[w] = [w, 0, 0, 0, 0, 0]); a[1]++; a[k + 1]++;
      if (w === cw) { var nm = t.n.split(' - ')[0], b = P[nm] || (P[nm] = [nm, 0, 0, 0, 0, 0]); b[1]++; b[k + 1]++; }
    });
    var wks = []; for (var i = cw - 9; i <= cw; i++) wks.push(W[i] || [i, 0, 0, 0, 0, 0]);
    out.ea = { reg: id, wk0: d.wk0, cw: cw, wks: wks, ppl: Object.keys(P).map(function (k) { return P[k]; }), open: open, late: late };
  });
  safe('alerts', function () {
    out.al = (alerts_({ role: 'admin' }, false).alerts || []).filter(function (a) { return a.sev !== 'info' && a.cat !== 'System'; }).slice(0, 12).map(function (a) { return [a.sev, a.cat, a.title, a.detail, a.reg]; });
  });
  bigPut_(key, out, REG_TTL);
  return out;
}
function mdQuery_(me, r, data) {
  if (me.role !== 'admin') throw new Error('The MD Dashboard is for admins only.');
  var o = JSON.parse(JSON.stringify(data)); delete o.rows; o.ok = true; o.kind = 'md'; o.reg = { id: r.id, title: r.title };
  return o;
}

/* =====================================================================
 * PC Daily Tracker (kind 'pc'): the Process Coordinator's day — fixed
 * duties with live hints from the other registers, pending items (bill
 * not received, short quantity...) kept open until resolved, and a daily
 * report submitted by 5 PM. Data: PC_Tasks, PC_Daily, PC_Reports,
 * PC_Issues, PC_Log in the tracker's own sheet.
 * ===================================================================== */
PO_T_.PC_Tasks = ['id', 'title', 'group', 'detail', 'deadline', 'order', 'active'];
PO_T_.PC_Daily = ['date', 'task', 'status', 'count', 'people', 'remark', 'by', 'at'];
PO_T_.PC_Reports = ['date', 'submittedAt', 'by', 'late', 'note', 'updatedAt', 'snap'];
PO_T_.PC_Issues = ['id', 'opened', 'group', 'type', 'party', 'ref', 'material', 'detail', 'owner', 'status', 'closed', 'closedBy', 'closeNote', 'by', 'at'];
PO_T_.PC_Log = ['at', 'user', 'action', 'detail'];
var PC_SEED_ = [
  ['checklist', 'Check the checklist and remind pending tasks', 'checklist', 'See whose checklist tasks are past the planned time, call or message them, and confirm the ones that are done.', 'Daily'],
  ['crm', 'Check CRM FMS and remind pending steps', 'crm', 'Every overdue step in the CRM FMS: message the doer first, call if it is still not done.', 'Daily'],
  ['tender', 'Check Tender FMS and remind pending steps', 'tender', 'Every overdue step in the Tender Order FMS: message the doer first, call if it is still not done.', 'Daily'],
  ['incoming', 'Check the incoming group', 'incoming', 'Invoice vs quantity, counting, weight, unloading photos/video, vehicle number photo, checklist. Anything missing goes to Pending items.', 'As material arrives'],
  ['dispatch', 'Check the dispatch group', 'dispatch', 'Loading photo, material photo, material matches the bill, invoice generated.', 'Every dispatch'],
  ['inprocess', 'Check the in-process group', 'inprocess', 'All testing sheets / job cards posted for the day.', 'By evening'],
  ['rmtest', 'Check the raw material testing group', 'rmtest', 'Every incoming raw material lot tested by the next day (D+1), result written.', 'D+1'],
  ['production', 'Check the production record is updated', 'production', 'Yesterday\'s production record posted and entered.', 'By 11:00 AM'],
  ['accounts', 'Check the accounts group checklist', 'accounts', 'Evening accounts checklist posted; Busy updated.', 'Next day'],
  ['other', 'Other work done today', 'other', 'Anything else you did today.', '']
];
var PC_DUE_H_ = 17; // report due by 5 PM IST
function pcSeed_(ss) { var sh = poSheet_(ss, 'PC_Tasks'); PC_SEED_.forEach(function (t, i) { sh.appendRow([t[0], t[1], t[2], t[3], t[4], i + 1, 'Yes']); }); }
function pcBuild_(r, key) {
  var ss = SpreadsheetApp.openById(r.sheetId), now = Date.now();
  ['PC_Tasks', 'PC_Daily', 'PC_Reports', 'PC_Issues', 'PC_Log'].forEach(function (n) { poSheet_(ss, n); });
  if (!poRows_(ss, 'PC_Tasks').length) pcSeed_(ss);
  var s = function (v, n) { return String(v == null ? '' : v).slice(0, n || 500); };
  var data = {
    kind: 'pc', at: now, rows: [],
    tasks: poRows_(ss, 'PC_Tasks').filter(function (x) { return x.id && !/^n/i.test(String(x.active)); }).map(function (x) { return { id: String(x.id), t: s(x.title, 120), g: String(x.group || 'other'), d: s(x.detail, 300), dl: s(x.deadline, 40), o: Number(x.order) || 0 }; }).sort(function (a, b) { return a.o - b.o; }),
    daily: poRows_(ss, 'PC_Daily').filter(function (x) { return x.date && x.task; }).map(function (x) { return [Number(x.date), String(x.task), s(x.status, 20), Number(x.count) || 0, s(x.people, 200), s(x.remark, 600), s(x.by, 60), Number(x.at) || 0]; }),
    reports: poRows_(ss, 'PC_Reports').filter(function (x) { return x.date; }).map(function (x) { var sn = null; try { sn = JSON.parse(x.snap || 'null'); } catch (e) {} return { d: Number(x.date), at: Number(x.submittedAt) || 0, by: s(x.by, 60), late: /^y|true/i.test(String(x.late)), note: s(x.note, 800), up: Number(x.updatedAt) || 0, snap: sn }; }),
    issues: poRows_(ss, 'PC_Issues').filter(function (x) { return x.id; }).map(function (x) { return { id: String(x.id), o: Number(x.opened) || 0, g: s(x.group, 20), t: s(x.type, 80), p: s(x.party, 120), ref: s(x.ref, 80), m: s(x.material, 120), d: s(x.detail, 600), w: s(x.owner, 60), st: /^res|clos|done/i.test(String(x.status)) ? 'Resolved' : 'Open', c: Number(x.closed) || 0, cb: s(x.closedBy, 60), cn: s(x.closeNote, 400), by: s(x.by, 60), at: Number(x.at) || 0 }; })
  };
  bigPut_(key, data, REG_TTL);
  return data;
}
/** Live hints for each duty, read from the other registers' cached data. Cached 2 min. */
function pcHints_() {
  var c = CacheService.getScriptCache(), hit = c.get('pc_hints'); if (hit) return JSON.parse(hit);
  var now = Date.now(), today = misDay_(now), regs = {}, out = { at: now, err: {} };
  registers_().forEach(function (x) { regs[x.id] = x; });
  var get = function (id) { return regs[id] && ['md', 'pc', 'flip', 'flow'].indexOf(regs[id].kind) < 0 ? regData_(regs[id], false) : null; };
  var f = function (x, n) { return String(field_(x, n) || '').trim(); };
  var safe = function (n, fn) { try { fn(); } catch (e) { out.err[n] = String(e && e.message || e); } };
  var dk = function (s, ts) { var d = mdDayOf_(s); if (!d || d > today + 1 || d < today - 400) d = ts ? misDay_(ts) : 0; return d; };
  var key = function (s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '').replace(/^0+/, ''); };
  var hasPh = function (x, re) { return x.ph.some(function (p) { return re.test(p.g); }); };
  safe('checklist', function () {
    var m = get('weekly-mis'); if (!m) return; var ok = {}; (m.srcs || []).forEach(function (x, i) { if (x.type === 'checklist') ok[i] = 1; });
    var items = m.ev.filter(function (e) { return ok[e[0]] && e[3] === 2 && e[2] <= today && e[2] >= today - 30; }).map(function (e) { return [m.who[e[1]], e[4], today - e[2]]; }).sort(function (a, b) { return b[2] - a[2]; });
    out.checklist = { n: items.length, items: items.slice(0, 40) };
  });
  [['crm', 'crm-fms'], ['tender', 'tender-fms']].forEach(function (p) {
    safe(p[0], function () {
      var d = get(p[1]); if (!d) return; var items = [];
      d.orders.forEach(function (o) {
        var last = o.s.length - 1; if (last < 0 || o.s[last][1]) return;
        o.s.forEach(function (x, i) { if (x[0] && !x[1] && now > x[0]) { var st = d.steps[i + 1] || {}; items.push([String(o.f[d.key] || ('Row ' + o.n)) + (field_(o, regs[p[1]].titleField) ? ' · ' + field_(o, regs[p[1]].titleField) : ''), st.name || 'Step', st.who || '', Math.floor((now - x[0]) / 864e5)]); } });
      });
      items.sort(function (a, b) { return b[3] - a[3]; }); out[p[0]] = { n: items.length, items: items.slice(0, 40) };
    });
  });
  safe('incoming', function () {
    var p = get('incoming'); if (!p) return; var items = [];
    p.rows.forEach(function (x) {
      var d = dk(f(x, 'Entry Date'), x.ts); if (d < today - 2) return; var fl = [];
      if (!hasPh(x, /bill|invoice/i)) fl.push('Bill photo missing');
      if (!hasPh(x, /truck|weigh|unload/i)) fl.push('Truck / weighment / unloading photos missing');
      if (!f(x, 'Invoice Number')) fl.push('Invoice number blank');
      if (/^(yes|issue)/i.test(f(x, 'Any Quality Issue?'))) fl.push('Quality issue reported');
      var v = f(x, 'Vendor Name'); if (/^other/i.test(v)) v = f(x, 'Enter New Vendor Name (if select Other new vendor)') || v;
      items.push([d, v, f(x, 'Item Category'), (f(x, 'Quantity') + ' ' + f(x, 'Unit Type')).trim(), f(x, 'Invoice Number'), fl, f(x, 'Unit')]);
    });
    out.incoming = { today: items.filter(function (x) { return x[0] === today; }).length, n: items.filter(function (x) { return x[5].length; }).length, items: items.slice(0, 40) };
  });
  safe('rmtest', function () {
    var inc = get('incoming'), rm = get('rm-testing'); if (!inc || !rm) return; var tested = {};
    rm.rows.forEach(function (x) { var k = key(f(x, 'Invoice/Challan No.')); if (k) tested[k] = 1; });
    var items = [];
    inc.rows.forEach(function (x) {
      var d = dk(f(x, 'Entry Date'), x.ts), cat = f(x, 'Item Category'); if (d < today - 6 || d > today) return;
      if (!/pvc|xlpe|\bld\b|ld |compound|st ?-?2|black/i.test(cat) || /wire|rod|drum|button|gi\b|copper|alu/i.test(cat)) return;
      if (tested[key(f(x, 'Invoice Number'))]) return;
      var v = f(x, 'Vendor Name'); if (/^other/i.test(v)) v = f(x, 'Enter New Vendor Name (if select Other new vendor)') || v;
      items.push([d, v, cat, f(x, 'Invoice Number'), today - d]);
    });
    out.rmtest = { n: items.filter(function (x) { return x[4] >= 1; }).length, items: items };
  });
  safe('dispatch', function () {
    var p = get('dispatch'); if (!p) return; var items = [];
    p.rows.forEach(function (x) {
      var d = dk(f(x, 'Dispatch Date'), x.ts); if (d < today - 2) return; var party = f(x, 'Party Name'); if (/^h\s*-?\s*1210$/i.test(party.replace(/\s/g, ''))) return; var fl = [];
      if (!hasPh(x, /loading/i)) fl.push('Loading photo missing');
      if (!hasPh(x, /bill|slip/i)) fl.push('Bill / slip photo missing');
      if (!f(x, 'Invoice No /Challan No.')) fl.push('Invoice / challan number blank');
      items.push([d, party, f(x, 'Product Description').slice(0, 80), f(x, 'Invoice No /Challan No.'), fl]);
    });
    out.dispatch = { today: items.filter(function (x) { return x[0] === today; }).length, n: items.filter(function (x) { return x[4].length; }).length, items: items.slice(0, 40) };
  });
  safe('inprocess', function () {
    var dis = get('dispatch'), qc = get('qc-jobcards'); if (!dis || !qc) return; var have = {};
    qc.rows.forEach(function (x) { var k = key(f(x, 'Our Sales Invoice No. (if already generated)')); if (k) have[k] = 1; });
    var items = [];
    dis.rows.forEach(function (x) {
      var d = dk(f(x, 'Dispatch Date'), x.ts), party = f(x, 'Party Name'), prod = f(x, 'Product Description'), inv = f(x, 'Invoice No /Challan No.');
      if (d < today - 6 || /^h\s*-?\s*1210$/i.test(party.replace(/\s/g, '')) || /scrap|sample|compound|strip|wire\b|gross/i.test(prod) || /sample/i.test(party) || !/^\d/.test(inv)) return;
      if (have[key(inv)]) return; items.push([d, party, prod.slice(0, 80), inv, today - d]);
    });
    out.inprocess = { n: items.length, items: items, last: qc.rows.length ? qc.rows[0].ts : 0 };
  });
  safe('production', function () {
    var p = get('production'); if (!p) return; var by = {};
    p.rows.forEach(function (x) { var d = dk(f(x, 'Date'), x.ts); if (d >= today - 7) { var o = by[d] || (by[d] = { n: 0, m: 0, u: {} }); o.n++; o.m += Number(String(f(x, 'Observer Quantity (Meters)')).replace(/[^0-9.]/g, '')) || 0; o.u[f(x, 'Unit') || '—'] = 1; } });
    var yd = today - 1; while (yd > today - 4 && !by[yd] && new Date(yd * 864e5).getUTCDay() === 0) yd--;
    out.production = { yday: yd, n: (by[yd] || {}).n || 0, m: Math.round((by[yd] || {}).m || 0), units: Object.keys((by[yd] || {}).u || {}), todayN: (by[today] || {}).n || 0, last: p.rows.length ? p.rows[0].ts : 0 };
  });
  safe('accounts', function () {
    var p = get('accounts-checklist'); if (!p) return; var r0 = p.rows.filter(function (x) { return x.ts && misDay_(x.ts) >= today - 1; });
    var busy = p.rows.filter(function (x) { return x.ts > now - 7 * 864e5 && /^no/i.test(f(x, 'Sales Invoices Updated in Busy?')); }).length;
    out.accounts = { n: r0.length, last: p.rows.length ? p.rows[0].ts : 0, busyNo: busy, by: r0.length ? f(r0[0], 'Form Submited By') : '' };
  });
  try { c.put('pc_hints', JSON.stringify(out), 120); } catch (e) {}
  return out;
}
function pcQuery_(me, r, data) {
  var o = JSON.parse(JSON.stringify(data)); delete o.rows;
  o.ok = true; o.kind = 'pc'; o.reg = { id: r.id, title: r.title }; o.today = misDay_(Date.now()); o.me = me.name; o.admin = me.role === 'admin';
  o.sheetUrl = me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '';
  o.hints = pcHints_(); o.dueH = PC_DUE_H_;
  o.people = rows_('Users').filter(function (u) { return truthy_(u.active) && u.name; }).map(function (u) { return String(u.name); });
  try { var sm = staff_((scoreOpts_(registers_().filter(function (x) { return x.kind === 'po'; })[0] || {})).staff); if (sm && sm.on && sm.on.length) o.people = sm.on.slice(); } catch (e) {}
  o.people.sort();
  return o;
}
function pcSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'pc') throw new Error('Not the PC tracker.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(r.sheetId), key = 'reg_' + r.id, now = new Date(), today = misDay_(now.getTime()), op = q.op, f = q.f || {}, msg = '', res = { ok: true };
    var txt = function (v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008]/g, '').trim().slice(0, n || 200); };
    var put = function (name, match, obj) {
      var sh = poSheet_(ss, name), head = PO_T_[name], hit = match ? poRows_(ss, name).filter(match)[0] : null;
      var cur = hit ? sh.getRange(hit._r, 1, 1, head.length).getValues()[0] : head.map(function () { return ''; });
      var row = head.map(function (k, i) { return obj.hasOwnProperty(k) && obj[k] !== undefined ? obj[k] : cur[i]; });
      if (hit) sh.getRange(hit._r, 1, 1, head.length).setValues([row]); else sh.appendRow(row);
      return hit;
    };
    var day = Number(f.d) || today, admin = me.role === 'admin';
    var dayOk = function () { if (day > today) throw new Error('That date is in the future.'); if (!admin && day < today - 3) throw new Error('Only the last 3 days can be changed. Ask an admin for older dates.'); };
    if (op === 'day') {
      dayOk(); var tk = txt(f.t, 40); if (!tk) throw new Error('Choose a task.');
      var stv = ['Done', 'Issue', 'Not done', 'N/A', ''].indexOf(txt(f.s, 20)) >= 0 ? txt(f.s, 20) : 'Done';
      put('PC_Daily', function (y) { return Number(y.date) === day && String(y.task) === tk; }, { date: poDate_(day), task: tk, status: stv, count: Math.max(0, Math.min(999, Number(f.n) || 0)), people: txt(f.p, 200), remark: txt(f.r, 600), by: me.name, at: now });
      msg = 'Saved';
    } else if (op === 'submit') {
      dayOk(); var ex = poRows_(ss, 'PC_Reports').filter(function (y) { return Number(y.date) === day; })[0];
      var dueAt = new Date(day * 864e5 + (PC_DUE_H_ - 5.5) * 3600e3).getTime();
      var first = ex && ex.submittedAt ? Number(ex.submittedAt) : now.getTime();
      var snap = ''; try { var h = pcHints_(); var hp = h.production, ha = h.accounts; snap = JSON.stringify({ c: { checklist: (h.checklist || {}).n, crm: (h.crm || {}).n, tender: (h.tender || {}).n, incoming: (h.incoming || {}).n, dispatch: (h.dispatch || {}).n, inprocess: (h.inprocess || {}).n, rmtest: (h.rmtest || {}).n, production: hp ? (hp.n ? 0 : 1) : null, accounts: ha ? (ha.n ? 0 : 1) + (ha.busyNo ? 1 : 0) : null } }).slice(0, 40000); } catch (e) {}
      put('PC_Reports', function (y) { return Number(y.date) === day; }, { date: poDate_(day), submittedAt: new Date(first), by: (ex && ex.by) || me.name, late: first > dueAt ? 'Yes' : 'No', note: txt(f.note, 800), updatedAt: now, snap: ex && ex.snap ? ex.snap : snap });
      msg = ex ? 'Report updated' : (now.getTime() > dueAt ? 'Report submitted (after 5 PM)' : 'Report submitted on time');
      try { CacheService.getScriptCache().remove('alerts'); } catch (e) {}
    } else if (op === 'issue') {
      var id = txt(f.id, 40), isNew = !id; if (isNew) id = 'i' + now.getTime().toString(36);
      if (!txt(f.t, 80)) throw new Error('Choose what is pending.');
      put('PC_Issues', isNew ? null : function (y) { return String(y.id) === id; }, { id: id, opened: poDate_(Number(f.o) || today), group: txt(f.g, 20) || 'other', type: txt(f.t, 80), party: txt(f.p, 120), ref: txt(f.ref, 80), material: txt(f.m, 120), detail: txt(f.dt, 600), owner: txt(f.w, 60), status: isNew ? 'Open' : undefined, by: isNew ? me.name : undefined, at: now });
      res.issueId = id; msg = isNew ? 'Added to pending items' : 'Pending item updated';
    } else if (op === 'close' || op === 'reopen') {
      var iid = txt(f.id, 40), hit0 = poRows_(ss, 'PC_Issues').filter(function (y) { return String(y.id) === iid; })[0]; if (!hit0) throw new Error('Item not found.');
      if (op === 'close') put('PC_Issues', function (y) { return String(y.id) === iid; }, { status: 'Resolved', closed: poDate_(Number(f.c) || today), closedBy: me.name, closeNote: txt(f.cn, 400), at: now });
      else put('PC_Issues', function (y) { return String(y.id) === iid; }, { status: 'Open', closed: '', closedBy: '', closeNote: '', at: now });
      msg = op === 'close' ? 'Marked as received / resolved' : 'Opened again';
    } else if (op === 'task') {
      if (!admin) throw new Error('Only an admin can change the task list.');
      var tid = txt(f.id, 40) || ('t' + now.getTime().toString(36)); if (!txt(f.t, 120)) throw new Error('Task name is required.');
      put('PC_Tasks', function (y) { return String(y.id) === tid; }, { id: tid, title: txt(f.t, 120), group: txt(f.g, 20) || 'other', detail: txt(f.dt, 300), deadline: txt(f.dl, 40), order: Number(f.o) || 50, active: f.off ? 'No' : 'Yes' });
      msg = f.off ? 'Task removed from the list' : 'Task saved';
    } else throw new Error('Unknown action.');
    try { poSheet_(ss, 'PC_Log').appendRow([now, me.name, op, txt(JSON.stringify(f), 300)]); } catch (e) {}
    CacheService.getScriptCache().remove(key + '_n');
    var data = pcBuild_(r, key), out = pcQuery_(me, r, data); out.msg = msg; out.issueId = res.issueId; return out;
  } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}
function pcAlerts_(add, data, now, regId) {
  var today = misDay_(now), dow = new Date(today * 864e5).getUTCDay(), hr = Number(Utilities.formatDate(new Date(now), TZ, 'H')) + Number(Utilities.formatDate(new Date(now), TZ, 'm')) / 60;
  var rep = {}; data.reports.forEach(function (x) { rep[x.d] = x; });
  if (dow !== 0 && hr >= PC_DUE_H_ + 0.25 && !rep[today]) add('warning', 'PC report', 'pc_due', 'PC report not submitted yet today', 'Due by 5:00 PM · PC Daily Tracker', regId);
  var yd = today - 1; if (new Date(yd * 864e5).getUTCDay() === 0) yd--; if (!rep[yd] && data.reports.length) add('info', 'PC report', 'pc_miss_' + yd, 'No PC report for ' + dayN_(yd), 'PC Daily Tracker', regId);
  var old = data.issues.filter(function (x) { return x.st === 'Open' && x.o && today - x.o >= 3; }).sort(function (a, b) { return a.o - b.o; });
  if (old.length) add(old.some(function (x) { return today - x.o >= 7; }) ? 'warning' : 'info', 'PC report', 'pc_open', old.length + ' pending item' + (old.length === 1 ? '' : 's') + ' open for 3+ days', 'Bills not received, short quantity etc. · PC Daily Tracker', regId, old.slice(0, 8).map(function (x) { return [x.t + (x.p ? ' · ' + x.p : ''), (x.ref ? x.ref + ' · ' : '') + 'open ' + (today - x.o) + ' days', 0]; }));
}


/* =====================================================================
 * Flip books: every PDF / Word / Google Doc in a Drive folder becomes a
 * page-turning book in the Suite (HR policies). Register row: kind "flip",
 * sheetId = Drive folder id, opts = {"titles": {"<fileId>": "Nice title"}, "order": [ids], "hide": [ids]}.
 * Files are served only to signed-in users who may open the register.
 * ===================================================================== */
function flipType_(m) {
  if (m === MimeType.PDF) return 'pdf';
  if (m === MimeType.GOOGLE_DOCS) return 'gdoc';
  if (m === MimeType.GOOGLE_SLIDES) return 'gslides';
  if (/wordprocessingml|msword/.test(m)) return 'docx';
  return '';
}
function flipTitle_(base) {
  var t = String(base || '').replace(/[_]+/g, ' ').replace(/\s+/g, ' ').trim();
  t = t.replace(/\bAttendace\b/i, 'Attendance').replace(/^HCPL\s+/i, '');
  return t.replace(/\b([a-z])/g, function (m) { return m.toUpperCase(); });
}
function flipBuild_(r, key) {
  var o = scoreOpts_(r), titles = o.titles || {}, hide = o.hide || [];
  var it = DriveApp.getFolderById(r.sheetId).getFiles(), all = [];
  while (it.hasNext()) {
    var f = it.next(), t = flipType_(f.getMimeType());
    if (!t || hide.indexOf(f.getId()) >= 0) continue;
    var nm = f.getName();
    all.push({ id: f.getId(), file: nm, base: nm.replace(/\.[a-z0-9]{2,5}$/i, '').trim(), t: t, mod: f.getLastUpdated().getTime(), size: f.getSize() });
  }
  // One book per name: prefer the PDF, else the newest copy.
  var by = {};
  all.forEach(function (x) {
    var k = x.base.toLowerCase().replace(/[^a-z0-9]+/g, ''), y = by[k];
    if (!y || (x.t === 'pdf' && y.t !== 'pdf') || (x.t === y.t && x.mod > y.mod)) by[k] = x;
  });
  var order = o.order || [];
  var books = Object.keys(by).map(function (k) { var x = by[k]; return { id: x.id, title: titles[x.id] || flipTitle_(x.base), file: x.file, base: x.base, t: x.t, mod: x.mod, size: x.size }; });
  books.sort(function (a, b) { var ia = order.indexOf(a.id), ib = order.indexOf(b.id); if (ia < 0) ia = 99; if (ib < 0) ib = 99; return ia - ib || a.title.localeCompare(b.title); });
  var data = { kind: 'flip', books: books, at: Date.now() };
  bigPut_(key, data);
  return data;
}
function flipQuery_(me, r, data) {
  var books = (data.books || []).map(function (b) { return { id: b.id, title: b.title, file: b.file, t: b.t, mod: b.mod, size: b.size }; });
  return { ok: true, kind: 'flip', reg: { id: r.id, title: r.title, folderUrl: me.role === 'admin' ? 'https://drive.google.com/drive/folders/' + r.sheetId : '' }, books: books, at: data.at };
}
function flipCacheFolder_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('flip_cache_folder');
  if (id) { try { var f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  var nf = DriveApp.createFolder('Hyphen Suite - flip book cache (do not share)');
  p.setProperty('flip_cache_folder', nf.getId());
  return nf;
}
/** Word files are converted once through Google Docs; the PDF is kept until the Word file changes. */
function flipBlob_(b) {
  var f = DriveApp.getFileById(b.id);
  if (b.t === 'pdf') return f.getBlob();
  if (b.t === 'gdoc' || b.t === 'gslides') return f.getAs(MimeType.PDF);
  var props = PropertiesService.getScriptProperties(), pk = 'flip_' + b.id, saved = props.getProperty(pk);
  if (saved) {
    var s = JSON.parse(saved);
    if (s.mod === b.mod) { try { return DriveApp.getFileById(s.pdf).getBlob(); } catch (e) {} }
    try { DriveApp.getFileById(s.pdf).setTrashed(true); } catch (e) {}
  }
  var folder = flipCacheFolder_(), tok = ScriptApp.getOAuthToken();
  var resp = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + b.id + '/copy?supportsAllDrives=true', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + tok },
    payload: JSON.stringify({ name: 'tmp ' + b.file, mimeType: 'application/vnd.google-apps.document', parents: [folder.getId()] })
  });
  if (resp.getResponseCode() !== 200) throw new Error('Could not convert ' + b.file + ' (' + resp.getResponseCode() + ').');
  var gid = JSON.parse(resp.getContentText()).id, pdf;
  try { pdf = DriveApp.getFileById(gid).getAs(MimeType.PDF); } finally { try { DriveApp.getFileById(gid).setTrashed(true); } catch (e) {} }
  var out = folder.createFile(pdf.setName((b.base || 'policy') + '.pdf'));
  props.setProperty(pk, JSON.stringify({ mod: b.mod, pdf: out.getId() }));
  return out.getBlob();
}
function flipPdf_(me, q) {
  var r = regFor_(me, q.id);
  if (r.kind !== 'flip') throw new Error('Not a book shelf.');
  var find = function (d) { return (d.books || []).filter(function (x) { return x.id === q.file; })[0]; };
  var b = find(regData_(r)) || find(regData_(r, true));
  if (!b) throw new Error('This policy is no longer in the folder.');
  return { ok: true, id: b.id, mod: b.mod, data: Utilities.base64Encode(flipBlob_(b).getBytes()) };
}


/* =====================================================================
 * Flow charts: process flow charts drawn and edited inside the Suite.
 * Register row: kind "flow", sheetId = sheet that stores the charts,
 * opts = {"editors": ["email", ...]} (admins can always edit).
 * ===================================================================== */
PO_T_.Flow_Charts = ['id', 'title', 'subtitle', 'dept', 'data', 'order', 'active', 'ver', 'updatedAt', 'updatedBy'];
PO_T_.Flow_Log = ['at', 'user', 'chart', 'action'];
var FLOW_SEED_ = [["f_tender", {"title": "Order to Delivery Workflow", "sub": "Tender orders · from PO receipt to delivery", "dept": "Tender", "nodes": [{"id": "n1", "t": "start", "x": 420, "y": 0, "w": 360, "title": "Order received / P.O. receipt", "c": "green", "who": "Jonny", "when": "As and when PO is received"}, {"id": "n2", "t": "decision", "x": 420, "y": 150, "w": 360, "title": "Order acceptable?", "c": "orange"}, {"id": "n3", "t": "step", "x": 420, "y": 260, "w": 360, "title": "PO physical checking & comparison", "c": "blue", "who": "Jonny along with Manveer", "how": "Compare with submitted bill, GTP, tender and NIT T&C", "when": "Within 48 hr of receipt of PO"}, {"id": "n4", "t": "decision", "x": 420, "y": 440, "w": 360, "title": "Any correction required?", "c": "orange"}, {"id": "n5", "t": "step", "x": 20, "y": 40, "w": 320, "title": "Send back for corrections", "c": "blue", "who": "Jonny", "how": "Email / phone communication with department & agent", "when": "Within 24 hr of PO physical checking and comparing"}, {"id": "n6", "t": "decision", "x": 420, "y": 560, "w": 360, "title": "BG required as per PO T&C?", "c": "orange"}, {"id": "n7", "t": "step", "x": 900, "y": 520, "w": 340, "title": "Make BG from ICICI Bank", "c": "purple", "who": "Rupesh", "how": "Online ICICI Bank portal + physical BG collection", "when": "Within 15 days of PO acceptance"}, {"id": "n8", "t": "step", "x": 420, "y": 680, "w": 360, "title": "Check finished goods availability for PO", "c": "blue", "who": "Rajesh", "how": "Stock register + physical checking", "when": "At least 30 days before PO qty and last delivery due date"}, {"id": "n9", "t": "decision", "x": 420, "y": 860, "w": 360, "title": "Finished goods available?", "c": "orange"}, {"id": "n12", "t": "step", "x": 420, "y": 980, "w": 360, "title": "Place inspection call", "c": "blue", "who": "Manveer", "how": "Email", "when": "8–10 days before estimated material readiness, as per production planning & inspector availability"}, {"id": "n10", "t": "step", "x": 900, "y": 960, "w": 340, "title": "Send indent for balance raw material purchase", "c": "purple", "who": "Rajesh", "how": "WhatsApp / phone", "when": "Within 48 hrs of checking raw material availability"}, {"id": "n11", "t": "step", "x": 900, "y": 1140, "w": 340, "title": "Production planning to production department", "c": "purple", "who": "Rajesh, with discussion with Manveer", "how": "WhatsApp / physical", "when": "Within 24 hrs of checking raw material availability"}, {"id": "n13", "t": "step", "x": 420, "y": 1160, "w": 360, "title": "Inspection actual done", "c": "blue", "who": "Manveer", "how": "Physical", "when": "Max 10 days after raising inspection call"}, {"id": "n14", "t": "step", "x": 420, "y": 1320, "w": 360, "title": "Request dispatch instruction", "c": "blue", "who": "Manveer", "how": "Email", "when": "Within 24 hr of successful inspection"}, {"id": "n15", "t": "step", "x": 420, "y": 1480, "w": 360, "title": "Actual DI received", "c": "blue", "who": "Manveer (email communication with dept. / liaisoner)", "how": "Email / WhatsApp", "when": "Within 72 hr after DI request letter"}, {"id": "n16", "t": "step", "x": 420, "y": 1660, "w": 360, "title": "Book vehicle", "c": "blue", "who": "Rajesh", "how": "Phone / WhatsApp", "when": "Within 48 hrs after DI received"}, {"id": "n17", "t": "step", "x": 420, "y": 1820, "w": 360, "title": "Dispatch material", "c": "blue", "who": "Omprakash", "how": "As per packing list, with help of Manveer", "when": "Within 24 hrs of arrival of vehicle"}, {"id": "n18", "t": "step", "x": 420, "y": 1980, "w": 360, "title": "Make invoice", "c": "blue", "who": "Rupesh", "how": "Busy software", "when": "Within 2–3 hr of arrival of vehicle"}, {"id": "n19", "t": "step", "x": 420, "y": 2140, "w": 360, "title": "Confirm delivery", "c": "blue", "who": "Anu", "how": "Phone / WhatsApp", "when": "Within 7 days of dispatch of material"}, {"id": "n20", "t": "end", "x": 420, "y": 2300, "w": 360, "title": "Order dispatch & delivery completed", "c": "green"}, {"id": "n21", "t": "note", "x": 900, "y": 1380, "w": 340, "title": "Note", "c": "blue", "what": "When you finish your work, please inform the person in the next step right away. This helps them start their work without waiting. Thank you!"}], "edges": [{"id": "n1-n2", "from": "n1", "to": "n2"}, {"id": "n2-n3", "from": "n2", "to": "n3", "label": "Yes", "k": "yes"}, {"id": "n3-n4", "from": "n3", "to": "n4"}, {"id": "n4-n5", "from": "n4", "to": "n5", "label": "Yes", "fs": "l", "ts": "b", "k": "yes"}, {"id": "n5-n1", "from": "n5", "to": "n1", "fs": "t", "ts": "l", "k": "loop"}, {"id": "n4-n6", "from": "n4", "to": "n6", "label": "No", "k": "no"}, {"id": "n6-n7", "from": "n6", "to": "n7", "label": "Yes", "k": "yes"}, {"id": "n6-n8", "from": "n6", "to": "n8", "label": "No", "k": "no"}, {"id": "n7-n8", "from": "n7", "to": "n8", "fs": "b", "ts": "r"}, {"id": "n8-n9", "from": "n8", "to": "n9"}, {"id": "n9-n12", "from": "n9", "to": "n12", "label": "Yes", "k": "yes"}, {"id": "n9-n10", "from": "n9", "to": "n10", "label": "No / partly", "fs": "r", "ts": "t", "k": "no"}, {"id": "n10-n11", "from": "n10", "to": "n11"}, {"id": "n11-n12", "from": "n11", "to": "n12", "fs": "l", "ts": "r", "k": "loop"}, {"id": "n12-n13", "from": "n12", "to": "n13"}, {"id": "n13-n14", "from": "n13", "to": "n14"}, {"id": "n14-n15", "from": "n14", "to": "n15"}, {"id": "n15-n16", "from": "n15", "to": "n16"}, {"id": "n16-n17", "from": "n16", "to": "n17"}, {"id": "n17-n18", "from": "n17", "to": "n18"}, {"id": "n18-n19", "from": "n18", "to": "n19"}, {"id": "n19-n20", "from": "n19", "to": "n20"}]}], ["f_crm", {"title": "Dispatch to Collection — Process Flow", "sub": "CRM process · from dispatch to full payment", "dept": "CRM", "nodes": [{"id": "c1", "t": "step", "x": 300, "y": 0, "w": 500, "title": "Material dispatched to client", "c": "green", "who": "Dispatch team", "how": "Physical delivery + bill handover", "when": "Whenever needed", "what": "Dispatched with bill / challan. Bill no., date, client name and phone noted.", "note": "CRM fills the Google Form the same day of dispatch: https://forms.gle/2zWfwLAjXHFihXfe7", "no": "Step 1"}, {"id": "c2", "t": "step", "x": 300, "y": 220, "w": 500, "title": "Share dispatch information with client", "c": "purple", "who": "CRM", "how": "Call / WhatsApp / email to client", "when": "Within 24 hours of dispatch", "what": "Inform client: bill / challan no., material details, LR copy, ETA", "no": "Step 2"}, {"id": "c3", "t": "step", "x": 300, "y": 400, "w": 500, "title": "Delivery confirmation (within Delhi)", "c": "blue", "who": "CRM", "how": "Call / WhatsApp / email to client", "when": "Within 24 hours of dispatch", "what": "Confirm the Delhi client received the material. Record planned / actual / status.", "no": "Step 3"}, {"id": "c4", "t": "step", "x": 300, "y": 580, "w": 500, "title": "Delivery confirmation (outside Delhi)", "c": "blue", "who": "CRM", "how": "Call / WhatsApp / email to client", "when": "Within 96 hours of dispatch", "what": "Confirm the outstation client received the material. Record planned / actual / status.", "no": "Step 4"}, {"id": "c5", "t": "step", "x": 300, "y": 760, "w": 500, "title": "Confirm spec compliance & feedback", "c": "orange", "who": "CRM", "how": "Call / WhatsApp / email + feedback form", "when": "Within 72 hours of delivery confirmation", "what": "Confirm material matches spec. Collect quality feedback.", "no": "Step 5"}, {"id": "c6", "t": "step", "x": 300, "y": 940, "w": 500, "title": "Payment reminder & follow-up", "c": "red", "who": "CRM", "how": "Call / WhatsApp / email", "when": "2 days before payment due date", "what": "Remind customer of payment due. Track due days / planned / actual / status.", "note": "Confirm payment due date from Rahul Sir / Rajesh Sir", "no": "Step 6"}, {"id": "c7", "t": "decision", "x": 300, "y": 1150, "w": 500, "title": "Part or full payment received?", "c": "orange"}, {"id": "c8", "t": "step", "x": 300, "y": 1270, "w": 500, "title": "Part / full payment received", "c": "green", "who": "CRM", "how": "Call / WhatsApp / email + update account ledger", "when": "On receipt of payment", "what": "Record payment. If part payment, set a new due date and follow up again.", "no": "Step 7"}, {"id": "c9", "t": "step", "x": 300, "y": 1450, "w": 500, "title": "Full payment received — process complete", "c": "green", "who": "CRM", "how": "Call / WhatsApp / email + update account ledger", "when": "On receipt of full & final payment", "what": "Confirm complete payment. Close the order in records.", "no": "Step 8"}, {"id": "c10", "t": "end", "x": 300, "y": 1630, "w": 500, "title": "Process complete", "c": "teal", "what": "Full payment collected"}], "edges": [{"id": "c1-c2", "from": "c1", "to": "c2"}, {"id": "c2-c3", "from": "c2", "to": "c3"}, {"id": "c3-c4", "from": "c3", "to": "c4"}, {"id": "c4-c5", "from": "c4", "to": "c5"}, {"id": "c5-c6", "from": "c5", "to": "c6"}, {"id": "c6-c7", "from": "c6", "to": "c7"}, {"id": "c7-c6", "from": "c7", "to": "c6", "label": "Part payment", "fs": "l", "ts": "l", "k": "loop"}, {"id": "c7-c8", "from": "c7", "to": "c8", "label": "Full payment", "k": "yes"}, {"id": "c8-c9", "from": "c8", "to": "c9"}, {"id": "c9-c10", "from": "c9", "to": "c10"}]}]];
function flowCanEdit_(me, r) {
  if (me.role === 'admin') return true;
  var ed = (scoreOpts_(r).editors || []).map(function (x) { return String(x).toLowerCase().trim(); });
  return ed.indexOf(String(me.email || '').toLowerCase()) >= 0;
}
function flowBuild_(r, key) {
  var ss = SpreadsheetApp.openById(r.sheetId), now = Date.now();
  poSheet_(ss, 'Flow_Log');
  var rows = poRows_(ss, 'Flow_Charts');
  if (!rows.length) {
    var sh = poSheet_(ss, 'Flow_Charts');
    FLOW_SEED_.forEach(function (s, i) { sh.appendRow([s[0], s[1].title, s[1].sub || '', s[1].dept || '', JSON.stringify({ nodes: s[1].nodes, edges: s[1].edges }), i + 1, 'Yes', 1, new Date(), 'Hyphen Suite']); });
    rows = poRows_(ss, 'Flow_Charts');
  }
  var charts = rows.filter(function (x) { return x.id && !/^n/i.test(String(x.active)); }).map(function (x) {
    var d = { nodes: [], edges: [] }; try { d = JSON.parse(x.data || '{}'); } catch (e) {}
    return { id: String(x.id), title: String(x.title || 'Untitled'), sub: String(x.subtitle || ''), dept: String(x.dept || ''), o: Number(x.order) || 99, ver: Number(x.ver) || 1, at: Number(x.updatedAt) || 0, by: String(x.updatedBy || ''), nodes: d.nodes || [], edges: d.edges || [] };
  }).sort(function (a, b) { return a.o - b.o || a.title.localeCompare(b.title); });
  var data = { kind: 'flow', at: now, rows: [], charts: charts };
  bigPut_(key, data, REG_TTL);
  return data;
}
function flowQuery_(me, r, data) {
  return { ok: true, kind: 'flow', reg: { id: r.id, title: r.title }, charts: data.charts, canEdit: flowCanEdit_(me, r), admin: me.role === 'admin', sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '', at: data.at };
}
/** Clean a chart sent by the browser: only known fields, bounded sizes. */
function flowClean_(d) {
  var s = function (v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008]/g, '').slice(0, n); };
  var num = function (v, lo, hi) { v = Math.round(Number(v) || 0); return Math.max(lo, Math.min(hi, v)); };
  var T = ['start', 'step', 'decision', 'end', 'note'], C = ['blue', 'green', 'purple', 'orange', 'red', 'teal', 'gray', 'amber', 'pink', 'navy'];
  var nodes = (d.nodes || []).slice(0, 300).map(function (n) {
    var o = { id: s(n.id, 24).replace(/[^\w-]/g, '') || ('n' + Math.random().toString(36).slice(2, 8)), t: T.indexOf(n.t) >= 0 ? n.t : 'step', x: num(n.x, -5000, 20000), y: num(n.y, -5000, 40000), w: num(n.w || 340, 120, 900), title: s(n.title, 200), c: C.indexOf(n.c) >= 0 ? n.c : 'blue' };
    ['no', 'what', 'who', 'how', 'when', 'note'].forEach(function (k) { if (n[k]) o[k] = s(n[k], k === 'no' ? 30 : 1200); });
    return o;
  });
  var ids = {}; nodes.forEach(function (n) { ids[n.id] = 1; });
  var S4 = ['', 't', 'r', 'b', 'l'], K = ['', 'yes', 'no', 'loop'];
  var edges = (d.edges || []).slice(0, 600).filter(function (e) { return ids[e.from] && ids[e.to]; }).map(function (e) {
    var o = { id: s(e.id, 60) || (e.from + '-' + e.to), from: e.from, to: e.to };
    if (e.label) o.label = s(e.label, 60);
    if (S4.indexOf(e.fs) > 0) o.fs = e.fs; if (S4.indexOf(e.ts) > 0) o.ts = e.ts; if (K.indexOf(e.k) > 0) o.k = e.k;
    return o;
  });
  return { nodes: nodes, edges: edges };
}
function flowSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'flow') throw new Error('Not the flow chart app.');
  if (!flowCanEdit_(me, r)) throw new Error('You can view flow charts but not change them. Ask an admin for edit access.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(r.sheetId), sh = poSheet_(ss, 'Flow_Charts'), head = PO_T_.Flow_Charts, now = new Date(), f = q.f || {}, op = q.op, res = { ok: true };
    var s = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n); };
    var rows = poRows_(ss, 'Flow_Charts'), nid = !f.id && NID_.test(f.nid) ? String(f.nid) : '', id = s(f.id || nid, 40), hit = id ? rows.filter(function (x) { return String(x.id) === id; })[0] : null;
    if (op === 'save') {
      var title = s(f.title, 120); if (!title) throw new Error('Give the flow chart a name.');
      var data = JSON.stringify(flowClean_(f.data || {}));
      if (data.length > 45000) throw new Error('This flow chart is too big to save. Split it into two charts.');
      if (hit && String(hit.data) === data && String(hit.title) === title && String(hit.updatedBy) === me.name && (nid || Number(hit.ver) === Number(f.ver) + 1)) { // the same save sent twice
        res.ver = Number(hit.ver); res.msg = 'Flow chart saved';
      } else if (hit) {
        if (Number(f.ver) && Number(hit.ver) && Number(f.ver) !== Number(hit.ver)) throw new Error('Someone else changed this flow chart (' + (hit.updatedBy || '') + '). Close it, open it again and redo your change.');
        var ver = (Number(hit.ver) || 1) + 1;
        sh.getRange(hit._r, 1, 1, head.length).setValues([[id, title, s(f.sub, 200), s(f.dept, 60), data, hit.order || rows.length + 1, 'Yes', ver, now, me.name]]);
        res.ver = ver; res.msg = 'Flow chart saved';
      } else {
        id = nid || 'f' + now.getTime().toString(36);
        var mx = rows.reduce(function (a, x) { return Math.max(a, Number(x.order) || 0); }, 0);
        sh.appendRow([id, title, s(f.sub, 200), s(f.dept, 60), data, mx + 1, 'Yes', 1, now, me.name]);
        res.ver = 1; res.msg = 'Flow chart created';
      }
      res.chartId = id;
    } else if (op === 'delete') {
      if (me.role !== 'admin') throw new Error('Only an admin can delete a flow chart.');
      if (!hit) throw new Error('Flow chart not found.');
      sh.getRange(hit._r, head.indexOf('active') + 1).setValue('No'); res.msg = 'Flow chart deleted';
    } else throw new Error('Unknown action.');
    poSheet_(ss, 'Flow_Log').appendRow([now, me.name, id, op + ' ' + s(f.title || (hit && hit.title), 120)]);
    var data2 = flowBuild_(r, 'reg_' + r.id);
    res.charts = data2.charts; res.at = data2.at;
    return res;
  } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}


/* =====================================================================
 * EA Desk (kind 'ea'): the EA delegation system inside the Suite. Works
 * on the same "Delegation Sheet" as the old web app (Master / Doer List),
 * so both keep working. Extra details (priority, note, done time) live in
 * an EA_Extra tab. Revision rules match the old app: at most 2 date
 * changes inside the same week; a 3rd change or a move to another week
 * marks the task "Week Shifted" and opens a fresh copy on the new date.
 * Weeks run Sunday to Saturday from the first date in "Week List".
 * ===================================================================== */
PO_T_.EA_Extra = ['id', 'priority', 'note', 'by', 'createdAt', 'doneAt', 'doneBy', 'remark', 'updatedAt', 'updatedBy'];
PO_T_.EA_Log = ['at', 'user', 'task', 'action'];
var EA_M_ = ['Task ID', 'Name', 'Task', 'First Date', 'Revision 1', 'Revision 2', 'Latest Revision', 'Total Revisions', 'Status'];
function eaDay_(v) { var ms = misMs_(v); return ms ? misDay_(ms) : 0; }
function eaWk0_(ss) {
  try { var w = ss.getSheetByName('Week List'); if (w) { var d = eaDay_(w.getRange(2, 2).getValue()); if (d) return d; } } catch (e) {}
  var t = misDay_(Date.now()); return t - new Date(t * 864e5).getUTCDay();
}
function eaWeekOf_(d, wk0) { return Math.floor((d - wk0) / 7); }
function eaBuild_(r, key) {
  var ss = SpreadsheetApp.openById(r.sheetId), now = Date.now();
  var mt = misVals_(ss, 'Master'); if (!mt.v) throw new Error('The Master tab is missing in the delegation sheet.');
  var h = mt.d[0], c = {}; EA_M_.forEach(function (k) { c[k] = misCol_(h, [k]); });
  var ex = {}; poRows_(ss, 'EA_Extra').forEach(function (x) { if (x.id) ex[String(x.id)] = x; });
  poSheet_(ss, 'EA_Log');
  var s = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n || 400); };
  var tasks = [];
  for (var i = 1; i < mt.v.length; i++) {
    var v = mt.v[i], dsp = mt.d[i], id = s(dsp[c['Task ID']], 30), tk = s(dsp[c['Task']], 600);
    if (!id || !tk) continue;
    var st = norm_(dsp[c['Status']]), x = ex[id] || {};
    tasks.push({ id: id, n: s(dsp[c['Name']], 80), t: tk, f: eaDay_(v[c['First Date']]), r1: c['Revision 1'] >= 0 ? eaDay_(v[c['Revision 1']]) : 0, r2: c['Revision 2'] >= 0 ? eaDay_(v[c['Revision 2']]) : 0, l: eaDay_(v[c['Latest Revision']]) || eaDay_(v[c['First Date']]), rv: parseInt(dsp[c['Total Revisions']], 10) || 0,
      s: /complete|done/.test(st) ? 'C' : /shift/.test(st) ? 'W' : /cancel/.test(st) ? 'X' : 'P', pr: s(x.priority, 10), no: s(x.note, 600), by: s(x.by, 60), ca: Number(x.createdAt) || 0, da: Number(x.doneAt) || 0, db: s(x.doneBy, 60), rm: s(x.remark, 300) });
  }
  var dl = misVals_(ss, 'Doer List'), doers = [];
  for (var k = 1; k < (dl.d || []).length; k++) { var nm = s(dl.d[k][0], 60); if (!nm) continue; var num = s(dl.d[k][1], 20); doers.push({ name: nm, num: num, email: s(dl.d[k][2], 80), key: s(dl.d[k][3], 90) || (nm + (num ? ' - ' + num : '')) }); }
  var data = { kind: 'ea', at: now, rows: [], tasks: tasks, doers: doers, wk0: eaWk0_(ss) };
  bigPut_(key, data, REG_TTL);
  return data;
}
function eaQuery_(me, r, data) {
  return { ok: true, kind: 'ea', reg: { id: r.id, title: r.title }, tasks: data.tasks, doers: data.doers, wk0: data.wk0, today: misDay_(Date.now()), me: me.name, admin: me.role === 'admin', sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '', at: data.at };
}
function eaSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'ea') throw new Error('Not the EA Desk.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(r.sheetId), sh = ss.getSheetByName('Master'), now = new Date(), today = misDay_(now.getTime()), f = q.f || {}, op = q.op, admin = me.role === 'admin', msg = '';
    var txt = function (v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008]/g, '').trim().slice(0, n || 300); };
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0], c = {};
    EA_M_.forEach(function (k) { c[k] = misCol_(head, [k]); if (c[k] < 0) throw new Error('Column "' + k + '" is missing in Master.'); });
    var W = head.length, wk0 = eaWk0_(ss);
    var newRow = function (id, name, task, day) { var row = head.map(function () { return ''; }); row[c['Task ID']] = id; row[c['Name']] = name; row[c['Task']] = task; row[c['First Date']] = poDate_(day); row[c['Latest Revision']] = poDate_(day); row[c['Total Revisions']] = 0; row[c['Status']] = 'Pending'; return row; };
    var find = function (id) { var ids = sh.getRange(2, c['Task ID'] + 1, Math.max(1, sh.getLastRow() - 1), 1).getDisplayValues(); for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === id) return i + 2; return 0; };
    var extra = function (id, obj) {
      var xs = poSheet_(ss, 'EA_Extra'), hd = PO_T_.EA_Extra, hit = poRows_(ss, 'EA_Extra').filter(function (y) { return String(y.id) === id; })[0];
      var cur = hit ? xs.getRange(hit._r, 1, 1, hd.length).getValues()[0] : hd.map(function () { return ''; });
      obj.id = id; obj.updatedAt = now; obj.updatedBy = me.name;
      var row = hd.map(function (k, i) { return obj.hasOwnProperty(k) && obj[k] !== undefined ? obj[k] : cur[i]; });
      if (hit) xs.getRange(hit._r, 1, 1, hd.length).setValues([row]); else xs.appendRow(row);
      return hit;
    };
    var log = function (id, a) { poSheet_(ss, 'EA_Log').appendRow([now, me.name, id, a]); };
    var mkId = function () { var a = 'abcdefghijklmnopqrstuvwxyz0123456789', o = ''; for (var i = 0; i < 7; i++) o += a.charAt(Math.floor(Math.random() * a.length)); return o; };
    var dayOf = function (v) { var n = Number(v); if (n > 10000 && n < 100000) return n; return poDay_(v); };
    var res = { ok: true };
    if (op === 'add') {
      var who = txt(f.doer, 90), list = (Array.isArray(f.tasks) ? f.tasks : String(f.tasks || '').split(/\n/)).map(function (x) { return txt(x, 600); }).filter(Boolean).slice(0, 25);
      var day = dayOf(f.d) || today;
      if (!who) throw new Error('Choose who will do the task.'); if (!list.length) throw new Error('Write the task.');
      if (day < today - 1) throw new Error('The date is in the past.');
      var ids = [];
      list.forEach(function (t) { var id = mkId(); ids.push(id); sh.appendRow(newRow(id, who, t, day)); extra(id, { priority: txt(f.pr, 10), note: txt(f.note, 600), by: me.name, createdAt: now }); log(id, 'Delegated to ' + who + ': ' + t.slice(0, 80)); });
      res.ids = ids; msg = list.length > 1 ? list.length + ' tasks delegated' : 'Task delegated';
    } else {
      var id0 = txt(f.id, 30), rowN = id0 ? find(id0) : 0;
      if (op !== 'doer' && !rowN) throw new Error('Task not found. Refresh and try again.');
      var rowV = rowN ? sh.getRange(rowN, 1, 1, W).getValues()[0] : null, st = rowV ? norm_(rowV[c['Status']]) : '';
      if (op === 'done') {
        if (/complete/.test(st)) throw new Error('Already marked done.');
        sh.getRange(rowN, c['Status'] + 1).setValue('Completed');
        extra(id0, { doneAt: now, doneBy: me.name, remark: txt(f.rm, 300) }); log(id0, 'Done'); msg = 'Marked done';
      } else if (op === 'undo') {
        if (!/complete/.test(st)) throw new Error('This task is not done.');
        sh.getRange(rowN, c['Status'] + 1).setValue('Pending'); extra(id0, { doneAt: '', doneBy: '' }); log(id0, 'Reopened'); msg = 'Task reopened';
      } else if (op === 'revise') {
        if (/complete|shift|cancel/.test(st)) throw new Error('Only open tasks can get a new date.');
        var nd = dayOf(f.d); if (!nd) throw new Error('Choose the new date.'); if (nd < today) throw new Error('The new date cannot be in the past.');
        var rv = parseInt(rowV[c['Total Revisions']], 10) || 0, fd = eaDay_(rowV[c['First Date']]);
        if (rv >= 2 || eaWeekOf_(nd, wk0) !== eaWeekOf_(fd, wk0)) {
          if (rv < 2) sh.getRange(rowN, c['Total Revisions'] + 1).setValue(2);
          sh.getRange(rowN, c['Status'] + 1).setValue('Week Shifted');
          var nid = mkId(); sh.appendRow(newRow(nid, rowV[c['Name']], rowV[c['Task']], nd));
          var old = poRows_(ss, 'EA_Extra').filter(function (y) { return String(y.id) === id0; })[0] || {};
          extra(nid, { priority: old.priority || '', note: old.note || '', by: old.by || me.name, createdAt: now, remark: 'Carried from ' + id0 + (txt(f.rm, 200) ? ' · ' + txt(f.rm, 200) : '') });
          log(id0, 'Week shifted to ' + dayN_(nd) + ' as ' + nid); res.newId = nid; msg = 'Moved to ' + dayN_(nd) + ' (week shifted)';
        } else {
          sh.getRange(rowN, (rv === 0 ? c['Revision 1'] : c['Revision 2']) + 1).setValue(poDate_(nd));
          sh.getRange(rowN, c['Latest Revision'] + 1).setValue(poDate_(nd));
          sh.getRange(rowN, c['Total Revisions'] + 1).setValue(rv + 1);
          if (txt(f.rm, 200)) extra(id0, { remark: txt(f.rm, 300) });
          log(id0, 'Revised to ' + dayN_(nd)); msg = 'New date ' + dayN_(nd) + ' (revision ' + (rv + 1) + ' of 2)';
        }
      } else if (op === 'edit') {
        if (/complete|shift/.test(st) && !admin) throw new Error('Only an admin can change a closed task.');
        if (txt(f.t, 600)) sh.getRange(rowN, c['Task'] + 1).setValue(txt(f.t, 600));
        if (txt(f.doer, 90)) sh.getRange(rowN, c['Name'] + 1).setValue(txt(f.doer, 90));
        extra(id0, { priority: txt(f.pr, 10), note: txt(f.note, 600) }); log(id0, 'Edited'); msg = 'Task updated';
      } else if (op === 'cancel') {
        if (!admin) throw new Error('Only an admin can cancel a task.');
        sh.getRange(rowN, c['Status'] + 1).setValue('Cancelled'); extra(id0, { remark: txt(f.rm, 300) || 'Cancelled' }); log(id0, 'Cancelled'); msg = 'Task cancelled';
      } else if (op === 'doer') {
        var dsh = ss.getSheetByName('Doer List'); if (!dsh) throw new Error('The Doer List tab is missing.');
        var nm = txt(f.name, 60), num = txt(f.num, 20).replace(/[^\d+]/g, ''), em = txt(f.email, 80), was = txt(f.was, 60);
        if (!nm) throw new Error('Write the name.');
        var dv = dsh.getRange(1, 1, Math.max(1, dsh.getLastRow()), 4).getDisplayValues(), at = 0;
        for (var i2 = 1; i2 < dv.length; i2++) if (norm_(dv[i2][0]) === norm_(was || nm)) { at = i2 + 1; break; }
        if (!at) { at = 0; for (var i3 = 1; i3 < dv.length; i3++) if (!String(dv[i3][0]).trim()) { at = i3 + 1; break; } if (!at) at = dv.length + 1; }
        dsh.getRange(at, 1, 1, 4).setValues([[nm, num, em, nm + (num ? ' - ' + num : '')]]);
        log('', 'Doer saved: ' + nm); msg = 'Doer saved';
      } else throw new Error('Unknown action.');
    }
    try { CacheService.getScriptCache().remove('alerts'); } catch (e) {}
    var data = eaBuild_(r, 'reg_' + r.id), out = eaQuery_(me, r, data);
    out.msg = msg; Object.keys(res).forEach(function (k) { out[k] = res[k]; });
    if (op === 'add') pushTask_(me, who, (data.doers.filter(function (x) { return x.key === who || norm_(x.name) === norm_(String(who).split(' - ')[0]); })[0] || {}).email, list, r.id);
    return out;
  } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}
function eaAlerts_(add, data, now, regId) {
  var today = misDay_(now), open = data.tasks.filter(function (t) { return t.s === 'P'; });
  var late = open.filter(function (t) { return t.l && t.l < today; }).sort(function (a, b) { return a.l - b.l; });
  if (late.length) add(late.some(function (t) { return today - t.l >= 3; }) ? 'warning' : 'info', 'EA delegation', 'ea_late', late.length + ' delegated task' + (late.length === 1 ? '' : 's') + ' overdue', 'Follow up in EA Desk', regId, late.slice(0, 8).map(function (t) { return t.n.split(' - ')[0] + ': ' + t.t.slice(0, 60) + ' (' + dayN_(t.l) + ')'; }));
}


/* =====================================================================
 * Personal Tasks (kind 'ptask'): the EA's recurring personal checklist
 * (insurance, EMI, service due...) read straight from the "Personal Task"
 * checklist sheet. Done / undo write Status + Actual in its Master tab,
 * so the sheet and the Suite always show the same thing. New tasks are
 * added to Task List and expanded into Master rows (same as the sheet's
 * own Submit button: monthly 2 years ahead, yearly 5 years ahead).
 * ===================================================================== */
PO_T_.Suite_Log = ['at', 'user', 'task', 'action'];
var PT_H_ = { n: ['Name'], em: ['Email of Person Accountable'], dp: ['Department'], id: ['Task ID'], f: ['Freq'], t: ['Task'], p: ['Planned', 'Plan', 'Planned Date'], a: ['Actual'], s: ['Status'], e2: ['Email'] };
function ptCols_(h) { var c = {}; Object.keys(PT_H_).forEach(function (k) { c[k] = misCol_(h, PT_H_[k]); }); ['n', 'id', 't', 'p', 'a', 's'].forEach(function (k) { if (c[k] < 0) throw new Error('Column "' + PT_H_[k][0] + '" is missing in Master.'); }); return c; }
/** Row from which the Actual column is filled by the sheet's own formula (looked up in the Consolidated tab). 0 = Actual is typed by hand. */
function ptAuto_(ss, sh, c, last) {
  if (last < 2 || !ss.getSheetByName('Consolidated')) return 0;
  var f = sh.getRange(2, c.a + 1, last - 1, 1).getFormulas();
  for (var i = 0; i < f.length; i++) if (/arrayformula/i.test(f[i][0]) && /consolidated/i.test(f[i][0])) return i + 2;
  return 0;
}
function ptBuild_(r, key) {
  var now = Date.now(), ss = SpreadsheetApp.openById(r.sheetId), sh = ss.getSheetByName('Master');
  if (!sh || sh.getLastRow() < 1) throw new Error('The Master tab is missing in the checklist sheet.');
  // Only the columns in use, read once (the tab is 112 columns wide).
  var c = ptCols_(sh.getRange(1, 1, 1, Math.min(sh.getLastColumn(), 40)).getDisplayValues()[0]), W = 0;
  Object.keys(c).forEach(function (k) { if (c[k] + 1 > W) W = c[k] + 1; });
  var vals = sh.getRange(1, 1, sh.getLastRow(), W).getValues(), s = function (v, n) { return String(v == null ? '' : v).trim().slice(0, n || 300); }, tasks = [];
  for (var i = 1; i < vals.length; i++) {
    var v = vals[i], t = s(v[c.t], 300); if (!t) continue;
    var p = eaDay_(v[c.p]); if (!p) continue;
    var a = eaDay_(v[c.a]);
    // Done = marked Done, or an Actual date is there (that is how the checklist form records it).
    tasks.push({ id: s(v[c.id], 20), n: s(v[c.n], 60), dp: c.dp >= 0 ? s(v[c.dp], 40) : '', f: c.f >= 0 ? s(v[c.f], 4).toUpperCase() : '', t: t.replace(/\s+/g, ' '), p: p, a: a, s: a || /done|yes|complete/i.test(s(v[c.s], 20)) ? 1 : 0 });
  }
  var dsh = ss.getSheetByName('Doer List'), dn = dsh ? dsh.getLastRow() : 0, doers = [];
  if (dn > 1) dsh.getRange(2, 1, dn - 1, 3).getDisplayValues().forEach(function (d) { var nm = s(d[0], 60); if (nm) doers.push({ name: nm, dept: s(d[1], 40), email: s(d[2], 80) }); });
  var data = { kind: 'ptask', v: 2, at: now, rows: [], tasks: tasks, doers: doers };
  bigPut_(key, data, REG_TTL);
  return data;
}
function ptQuery_(me, r, data) {
  return { ok: true, kind: 'ptask', v: 2, reg: { id: r.id, title: r.title }, tasks: data.tasks, doers: data.doers, today: misDay_(Date.now()), me: me.name, admin: me.role === 'admin', sheetUrl: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + r.sheetId + '/edit' : '', at: data.at };
}
function ptSave_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'ptask') throw new Error('Not the personal task list.');
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(r.sheetId), sh = ss.getSheetByName('Master'), f = q.f || {}, op = q.op, today = misDay_(Date.now()), msg = '';
    var W = sh.getLastColumn(), head = sh.getRange(1, 1, 1, W).getDisplayValues()[0], c = ptCols_(head);
    var txt = function (v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u0008]/g, '').trim().slice(0, n || 300); };
    var last = sh.getLastRow(), ids = last > 1 ? sh.getRange(2, c.id + 1, last - 1, 1).getDisplayValues() : [];
    var findRow = function (id) { for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === id) return i + 2; return 0; };
    var logSh = poSheet_(ss, 'Suite_Log'), log = function (id, a) { logSh.appendRow([new Date(), me.name, id, a]); };
    if (op === 'done' || op === 'undo') {
      // Where Actual comes from a formula, never type into it: record the task in Consolidated, like the form does.
      var auto = ptAuto_(ss, sh, c, last), con = auto ? ss.getSheetByName('Consolidated') : null;
      var list = (Array.isArray(f.ids) ? f.ids : [f.id]).map(function (x) { return txt(x, 20); }).filter(Boolean).slice(0, 50), n = 0;
      if (!list.length) throw new Error('No task chosen.');
      list.forEach(function (id) {
        var row = findRow(id); if (!row) return;
        if (auto && row >= auto) {
          var cn = con.getLastRow(), cid = cn > 1 ? con.getRange(2, 1, cn - 1, 1).getDisplayValues() : [], at = [];
          cid.forEach(function (y, i) { if (String(y[0]).trim() === id) at.push(i + 2); });
          if (op === 'done') { if (!at.length) con.appendRow([/^\d+$/.test(id) ? Number(id) : id, new Date()]); }
          else { for (var z = at.length - 1; z >= 0; z--) con.deleteRow(at[z]); if (sh.getRange(row, c.s + 1).getValue() !== '') sh.getRange(row, c.s + 1).clearContent(); }
        }
        else if (op === 'done') { sh.getRange(row, c.a + 1).setValue(poDate_(today)); sh.getRange(row, c.s + 1).setValue('Done'); }
        else { sh.getRange(row, c.a + 1).clearContent(); sh.getRange(row, c.s + 1).clearContent(); }
        log(id, op === 'done' ? 'Done' : 'Reopened'); n++;
      });
      if (!n) throw new Error('Task not found. Refresh and try again.');
      msg = op === 'done' ? (n > 1 ? n + ' tasks marked done' : 'Marked done') : 'Task reopened';
    } else if (op === 'add') {
      var task = txt(f.t, 300), who = txt(f.doer, 60), fq = txt(f.freq, 2).toUpperCase(), d0 = Number(f.d) || 0;
      if (!task) throw new Error('Write the task.'); if (!who) throw new Error('Choose who does it.');
      if (['O', 'W', 'M', 'Y'].indexOf(fq) < 0) throw new Error('Choose how often.');
      if (!d0 || d0 < today - 1) throw new Error('Choose the first date (today or later).');
      var dl = misVals_(ss, 'Doer List'), dept = '', em = '';
      for (var k = 1; k < (dl.d || []).length; k++) if (norm_(dl.d[k][0]) === norm_(who)) { dept = txt(dl.d[k][1], 40); em = txt(dl.d[k][2], 80); break; }
      var dates = [], base = new Date(d0 * 864e5);
      var count = fq === 'O' ? 1 : fq === 'W' ? 52 : fq === 'M' ? 24 : 5;
      for (var j = 0; j < count; j++) {
        var x = new Date(base.getTime());
        if (fq === 'W') x.setUTCDate(x.getUTCDate() + 7 * j);
        else if (fq === 'M') { var dm = base.getUTCDate(); x.setUTCDate(1); x.setUTCMonth(base.getUTCMonth() + j); var mx = new Date(Date.UTC(x.getUTCFullYear(), x.getUTCMonth() + 1, 0)).getUTCDate(); x.setUTCDate(Math.min(dm, mx)); }
        else if (fq === 'Y') { x.setUTCFullYear(base.getUTCFullYear() + j); }
        dates.push(Math.floor(x.getTime() / 864e5));
      }
      var maxId = 0; ids.forEach(function (y) { var v = parseInt(y[0], 10); if (v > maxId) maxId = v; });
      var rows = dates.map(function (dd, j) { var row = head.map(function () { return ''; }); row[c.n] = who; if (c.em >= 0) row[c.em] = em; if (c.dp >= 0) row[c.dp] = dept; row[c.id] = maxId + 1 + j; if (c.f >= 0) row[c.f] = fq === 'O' ? 'O' : fq; row[c.t] = task; row[c.p] = poDate_(dd); return row; });
      // First free row = after the last Task ID (formula columns run further down). Formula columns are left alone.
      var end = 1; ids.forEach(function (y, i) { if (String(y[0]).trim()) end = i + 2; });
      var N = Math.max(c.n, c.em, c.dp, c.id, c.f, c.t, c.p) + 1, need = end + rows.length - sh.getMaxRows(); if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need);
      sh.getRange(end + 1, 1, rows.length, N).setValues(rows.map(function (x) { return x.slice(0, N); }));
      if (c.e2 >= N && !sh.getRange(1, c.e2 + 1).getFormula()) sh.getRange(end + 1, c.e2 + 1, rows.length, 1).setValues(rows.map(function () { return [em]; }));
      try { var tl = ss.getSheetByName('Task List'); if (tl) tl.appendRow([task, who, dept, fq, poDate_(d0), 'Sent']); } catch (e) {}
      log(String(maxId + 1), 'Added (' + fq + ', ' + rows.length + ' dates): ' + task.slice(0, 80));
      msg = rows.length > 1 ? 'Task added · ' + rows.length + ' dates planned' : 'Task added';
    } else if (op === 'move') {
      var id2 = txt(f.id, 20), row2 = findRow(id2), nd = Number(f.d) || 0; if (!row2) throw new Error('Task not found. Refresh and try again.');
      if (!nd || nd < today) throw new Error('The new date cannot be in the past.');
      sh.getRange(row2, c.p + 1).setValue(poDate_(nd)); log(id2, 'Moved to ' + dayN_(nd)); msg = 'Moved to ' + dayN_(nd);
    } else if (op === 'stop') {
      if (me.role !== 'admin') throw new Error('Only an admin can stop a task.');
      var tk = norm_(f.t), who2 = norm_(f.doer), vals = last > 1 ? sh.getRange(2, 1, last - 1, W).getValues() : [], del = [];
      vals.forEach(function (v, i) { if (norm_(v[c.t]) === tk && norm_(v[c.n]) === who2 && !/done/i.test(String(v[c.s])) && !v[c.a] && eaDay_(v[c.p]) > today) del.push(i + 2); });
      for (var z = del.length - 1; z >= 0; z--) sh.deleteRow(del[z]);
      log('', 'Stopped "' + String(f.t).slice(0, 80) + '" · removed ' + del.length + ' future dates'); msg = del.length + ' future date' + (del.length === 1 ? '' : 's') + ' removed';
    } else throw new Error('Unknown action.');
    try { CacheService.getScriptCache().remove('alerts'); } catch (e) {}
    SpreadsheetApp.flush();
    var out = ptQuery_(me, r, ptBuild_(r, 'reg_' + r.id)); out.msg = msg; if (op === 'add') pushTask_(me, who, em, [task], r.id); return out;
  } finally { lock.releaseLock(); }
}
function ptAlerts_(add, data, now, regId, title) {
  var today = misDay_(now), late = data.tasks.filter(function (t) { return !t.s && t.p < today; }).sort(function (a, b) { return a.p - b.p; });
  var due = data.tasks.filter(function (t) { return !t.s && t.p === today; });
  if (late.length) { var who = {}; late.forEach(function (t) { who[t.n] = (who[t.n] || 0) + 1; }); var many = Object.keys(who).length > 1; add(late.some(function (t) { return today - t.p >= 3; }) ? 'warning' : 'info', title || 'Checklist', regId + '_late', late.length + ' task' + (late.length === 1 ? '' : 's') + ' overdue · ' + (title || 'checklist'), many ? Object.keys(who).sort(function (a, b) { return who[b] - who[a]; }).map(function (k) { return k + ' ' + who[k]; }).join(' · ') : (due.length ? due.length + ' more due today' : 'Mark them done in the Suite'), regId, late.slice(0, 8).map(function (t) { return (many ? t.n + ': ' : '') + t.t.slice(0, 60) + ' (' + dayN_(t.p) + ')'; })); }
}


/* =====================================================================
 * MD Day Summary: everything that happened on one date, from every
 * register, plus an optional short AI write-up (Google Gemini, free key
 * kept only in Script Properties — never sent to the browser).
 * ===================================================================== */
var MD_AI_MODELS_ = ['gemini-flash-latest', 'gemini-2.5-flash', 'gemini-2.0-flash'];
function mdDayFacts_(d) {
  var now = Date.now(), today = misDay_(now), regs = {}, F = { d: d, today: today, err: {} };
  registers_().forEach(function (x) { regs[x.id] = x; });
  var get = function (id) { return regs[id] && ['md', 'flip', 'flow', 'pc'].indexOf(regs[id].kind) < 0 ? regData_(regs[id], false) : null; };
  var ofKind = function (k) { return Object.keys(regs).filter(function (id) { return regs[id].kind === k; }); };
  var num = function (v) { var n = parseFloat(String(v == null ? '' : v).replace(/,/g, '').replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n; };
  var safe = function (n, fn) { try { fn(); } catch (e) { F.err[n] = String(e && e.message || e).slice(0, 200); } };
  var f = function (x, n) { return String(field_(x, n) || '').trim(); };
  var dk = function (s, ts) { var x = mdDayOf_(s); if (!x || x > today + 1 || x < today - 800) x = ts ? misDay_(ts) : 0; return x; };
  var top = function (o, n) { return Object.keys(o).map(function (k) { return [k, Math.round(o[k])]; }).sort(function (a, b) { return b[1] - a[1]; }).slice(0, n || 8); };
  var iso = Utilities.formatDate(new Date(d * 864e5), 'UTC', 'yyyy-MM-dd');

  safe('production', function () {
    var p = get('production'); if (!p) return; var m = 0, t = 0, n = 0, pm = 0, U = {}, S = {}, M = {}, O = {}, days = {};
    p.rows.forEach(function (x) {
      var dd = dk(f(x, 'Date'), x.ts), q = num(f(x, 'Observer Quantity (Meters)'));
      if (dd < d && dd >= d - 14) days[dd] = (days[dd] || 0) + q;
      if (dd !== d) return;
      m += q; t += num(f(x, 'Production Target (Meters)')); n++;
      var u = f(x, 'Unit') || '—', s = f(x, 'Process stage') || '—', mc = f(x, 'Machine Name') || '—', op = f(x, 'Operator Name') || '—';
      U[u] = (U[u] || 0) + q; S[s] = (S[s] || 0) + q; M[mc] = (M[mc] || 0) + q; O[op] = (O[op] || 0) + q;
    });
    var prev = Object.keys(days).map(Number).sort(function (a, b) { return b - a; })[0];
    var vals = Object.keys(days).map(function (k) { return days[k]; }).filter(function (v) { return v > 0; });
    F.prod = { m: Math.round(m), t: Math.round(t), n: n, units: top(U, 6), stages: top(S, 10), machines: top(M, 10), ops: top(O, 6),
      prevDay: prev || 0, prevM: prev ? Math.round(days[prev]) : 0, avg14: vals.length ? Math.round(vals.reduce(function (a, b) { return a + b; }, 0) / vals.length) : 0 };
  });
  safe('dispatch', function () {
    var p = get('dispatch'); if (!p) return;
    F.disp = p.rows.filter(function (x) { return dk(f(x, 'Dispatch Date'), x.ts) === d; }).slice(0, 60).map(function (x) {
      return { party: f(x, 'Party Name').slice(0, 60), item: f(x, 'Product Description').slice(0, 90), qty: f(x, 'No. of Drums / Coils /mtr.').slice(0, 30), inv: f(x, 'Invoice No /Challan No.').slice(0, 30), unit: f(x, 'Unit').slice(0, 30) };
    });
  });
  safe('incoming', function () {
    var p = get('incoming'); if (!p) return;
    F.inc = p.rows.filter(function (x) { return dk(f(x, 'Entry Date'), x.ts) === d; }).slice(0, 60).map(function (x) {
      var v = f(x, 'Vendor Name'); if (/^other/i.test(v)) v = f(x, 'Enter New Vendor Name (if select Other new vendor)') || v;
      return { vendor: v.slice(0, 60), cat: f(x, 'Item Category').slice(0, 40), qty: num(f(x, 'Quantity')), ut: f(x, 'Unit Type').slice(0, 12), unit: f(x, 'Unit').slice(0, 30), issue: /^(yes|issue)/i.test(f(x, 'Any Quality Issue?')) ? 1 : 0 };
    });
  });
  safe('testing', function () {
    var a = get('rm-testing'), b = get('qc-jobcards');
    F.test = { rm: a ? a.rows.filter(function (x) { return x.ts && misDay_(x.ts) === d; }).length : 0, qc: b ? b.rows.filter(function (x) { return x.ts && misDay_(x.ts) === d; }).length : 0 };
  });
  safe('sales', function () {
    var q = get('quotations'), pi = get('pi-register'), tn = get('tender-orders'), S = { quo: [], pi: [], tnd: [] };
    if (q) S.quo = q.rows.filter(function (x) { return (poDay_(f(x, 'Date')) || (x.ts ? misDay_(x.ts) : 0)) === d; }).slice(0, 30).map(function (x) { return { cu: f(x, 'Customer').split(/\s{2,}|,/)[0].slice(0, 50), val: num(f(x, 'Total (Incl. GST)')), st: f(x, 'Status').slice(0, 30) }; });
    if (pi) S.pi = pi.rows.filter(function (x) { return (poDay_(f(x, 'Date')) || (x.ts ? misDay_(x.ts) : 0)) === d; }).slice(0, 30).map(function (x) { return { cu: f(x, 'Customer').slice(0, 50), val: num(f(x, 'Total')), adv: num(f(x, 'Advance')), st: f(x, 'Status').slice(0, 30) }; });
    if (tn) S.tnd = tn.rows.filter(function (x) { return dk(f(x, 'P.O. Date'), x.ts) === d; }).slice(0, 30).map(function (x) { return { cl: f(x, 'Client / DISCOM Name').slice(0, 50), val: num(f(x, 'P.O. Value ₹')), po: f(x, 'PO Number').slice(0, 40), size: f(x, 'Size').slice(0, 70) }; });
    F.sales = S;
  });
  ['tender-fms', 'crm-fms'].forEach(function (id) {
    safe(id, function () {
      var x = get(id); if (!x || !x.orders) return; var done = 0, due = 0, missed = 0, open = 0, late = 0;
      x.orders.forEach(function (o) {
        o.s.forEach(function (s) { if (s[1] && misDay_(s[1]) === d) done++; if (s[0] && misDay_(s[0]) === d) { due++; if (!s[1] && d < today || (s[1] && misDay_(s[1]) > d)) missed++; } });
        var last = o.s.length - 1; if (last >= 0 && !o.s[last][1]) { open++; if (o.s.some(function (s) { return s[0] && !s[1] && now > s[0]; })) late++; }
      });
      F[id === 'tender-fms' ? 'tfms' : 'cfms'] = { done: done, due: due, missed: missed, open: open, lateOrders: late };
    });
  });
  safe('ea', function () {
    var id = ofKind('ea')[0]; if (!id) return; var x = get(id); if (!x) return; var nm = function (t) { return String(t.n).split(' - ')[0]; };
    var given = x.tasks.filter(function (t) { return t.s !== 'X' && (t.ca ? misDay_(t.ca) === d : t.f === d); });
    var done = x.tasks.filter(function (t) { return t.s === 'C' && t.da && misDay_(t.da) === d; });
    var dueOpen = x.tasks.filter(function (t) { return t.s === 'P' && t.l === d; });
    F.ea = { given: given.slice(0, 25).map(function (t) { return [nm(t), t.t.slice(0, 90)]; }), nGiven: given.length, done: done.slice(0, 25).map(function (t) { return [nm(t), t.t.slice(0, 90), t.rv]; }), nDone: done.length,
      due: dueOpen.slice(0, 25).map(function (t) { return [nm(t), t.t.slice(0, 90)]; }), nDue: dueOpen.length, overdueNow: x.tasks.filter(function (t) { return t.s === 'P' && t.l < today; }).length };
  });
  safe('checklists', function () {
    F.lists = ofKind('ptask').map(function (id) {
      var x = get(id); if (!x) return null; var P = {};
      x.tasks.forEach(function (t) {
        if (t.p !== d && t.a !== d) return; var o = P[t.n] || (P[t.n] = { planned: 0, onTime: 0, late: 0, notDone: 0, other: 0, miss: [] });
        if (t.p === d) { o.planned++; if (t.s && t.a && t.a <= d) o.onTime++; else if (t.s) o.late++; else { o.notDone++; if (o.miss.length < 6) o.miss.push(t.t.slice(0, 70)); } }
        else if (t.s && t.a === d) o.other++;
      });
      return { title: regs[id].title, reg: id, people: Object.keys(P).map(function (k) { var o = P[k]; o.name = k; return o; }) };
    }).filter(function (x) { return x && x.people.length; });
  });
  safe('attendance', function () {
    var a = get('attendance'); if (!a) return;
    var dow = new Date(d * 864e5).getUTCDay(), dn = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'][dow];
    var recs = a.att.filter(function (x) { return x.d === iso; }), here = {}; recs.forEach(function (x) { here[x.id] = 1; });
    var due = a.emps.filter(function (e) { return e.active && !(e.off ? e.off.toLowerCase().indexOf(dn) >= 0 : dow === 0); });
    var hol = a.hol.filter(function (h) { return h.d === iso; })[0];
    F.att = { hol: hol ? (hol.why || 'Holiday') : '', due: due.length, present: recs.length, late: recs.filter(function (x) { return x.late > 15; }).map(function (x) { return [x.name, x.late]; }).slice(0, 20),
      absent: hol ? [] : due.filter(function (e) { return !here[e.id]; }).map(function (e) { return e.name; }).slice(0, 40), ot: recs.filter(function (x) { return x.ot >= 30; }).map(function (x) { return [x.name, x.ot]; }).slice(0, 12) };
  });
  safe('po', function () {
    var id = ofKind('po')[0]; if (!id) return; var x = get(id); if (!x) return;
    F.po = []; x.po.forEach(function (p) { if (/cancel|closed|complete/i.test(p.st)) return; var ls = poLots_(p, x.st).filter(function (l) { return (l.due || p.due) === d; }); if (ls.length) ls.forEach(function (l) { F.po.push({ no: p.no + ' (lot ' + l.n + ')', cu: p.cu, st: p.st }); }); else if (p.due === d && !poLots_(p, x.st).length) F.po.push({ no: p.no, cu: p.cu, st: p.st }); }); F.po = F.po.slice(0, 20);
  });
  return F;
}
function mdAiKey_() { return PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') || ''; }
function mdAiCall_(key, prompt, json) {
  var props = PropertiesService.getScriptProperties(), pref = props.getProperty('GEMINI_MODEL'), models = pref ? [pref].concat(MD_AI_MODELS_.filter(function (m) { return m !== pref; })) : MD_AI_MODELS_, last = '';
  for (var i = 0; i < models.length; i++) {
    var body = { contents: [{ role: 'user', parts: [{ text: prompt }] }], generationConfig: { temperature: 0.3, maxOutputTokens: 1400 } };
    if (json) body.generationConfig.responseMimeType = 'application/json';
    var resp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
    var code = resp.getResponseCode(), txt = resp.getContentText();
    if (code === 200) {
      var j = JSON.parse(txt), c = j.candidates && j.candidates[0], out = c && c.content && c.content.parts ? c.content.parts.map(function (p) { return p.text || ''; }).join('') : '';
      if (out) { if (pref !== models[i]) props.setProperty('GEMINI_MODEL', models[i]); return out; }
      last = 'Empty answer from Gemini'; continue;
    }
    var msg = ''; try { msg = JSON.parse(txt).error.message; } catch (e) { msg = txt.slice(0, 160); }
    if (code === 404 || /not found|not supported/i.test(msg)) { last = msg; continue; }
    if (code === 400 && /API key/i.test(msg)) throw new Error('The Gemini key is not valid. Paste a new key.');
    if (code === 429) throw new Error('Gemini free limit reached for now. Try again in a few minutes.');
    throw new Error('Gemini: ' + msg.slice(0, 160));
  }
  throw new Error('Gemini: ' + (last || 'no model available').slice(0, 160));
}
function mdAiSummary_(F, lang, fresh) {
  var key = mdAiKey_(); if (!key) return null;
  var slim = JSON.parse(JSON.stringify(F)); delete slim.err;
  var hash = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(slim) + lang)).slice(0, 22), ck = 'mdai_' + hash, c = CacheService.getScriptCache();
  if (!fresh) { var hit = c.get(ck); if (hit) return JSON.parse(hit); }
  var dateTxt = Utilities.formatDate(new Date(F.d * 864e5), 'UTC', 'EEEE, d MMMM yyyy');
  var prompt = 'You are the executive assistant of the Managing Director of Hyphen Cables Pvt. Ltd., an LT power cable manufacturer in India (units, machines, raw material like copper/aluminium/PVC, dispatch to clients, government tenders, CRM orders).\n' +
    'Write a quick summary of ' + dateTxt + (F.d === F.today ? ' (today, so the day may not be over yet)' : '') + ' for the MD, using ONLY the JSON data below. Never invent numbers, names or events. If a section has no data, do not mention it, unless its absence is itself a concern (for example no production entry on a working day).\n' +
    'Quantities: production in metres; money in Indian rupees (write like Rs 4.2 lakh / Rs 1.3 crore).\n' +
    (lang === 'hi' ? 'Write in simple Hinglish (Hindi in Roman script mixed with common English business words), like a WhatsApp message to the boss. Do not add "ji" after staff names.\n' : 'Write in simple, plain business English.\n') +
    'Return JSON only: {"headline": one sentence, max 20 words, the most important thing of the day; "highlights": 3 to 6 short bullet strings with numbers; "concerns": 0 to 5 short bullet strings about problems, delays, missed tasks, quality issues, absent staff; "actions": 0 to 4 short follow-ups the MD could ask for tomorrow; "score": a whole number 1-10 for how the day went overall}.\n' +
    'Data:\n' + JSON.stringify(slim);
  var txt = mdAiCall_(key, prompt, true), out;
  try { out = JSON.parse(txt.replace(/^```(json)?|```$/g, '').trim()); } catch (e) { out = { headline: '', highlights: [txt.slice(0, 600)], concerns: [], actions: [] }; }
  ['highlights', 'concerns', 'actions'].forEach(function (k) { out[k] = (Array.isArray(out[k]) ? out[k] : []).map(function (s) { return String(s).slice(0, 300); }).slice(0, 7); });
  out.headline = String(out.headline || '').slice(0, 240); out.score = Math.max(0, Math.min(10, parseInt(out.score, 10) || 0)); out.at = Date.now(); out.lang = lang;
  c.put(ck, JSON.stringify(out), 21600);
  return out;
}
function mdDay_(me, q) {
  var r = regFor_(me, q.id); if (r.kind !== 'md') throw new Error('Not the MD Dashboard.');
  var today = misDay_(Date.now()), d = parseInt(q.d, 10) || today;
  if (d > today) d = today; if (d < today - 730) throw new Error('Choose a date in the last 2 years.');
  var F = mdDayFacts_(d), out = { ok: true, d: d, today: today, facts: F, aiOn: !!mdAiKey_(), admin: me.role === 'admin', ai: null, aiErr: '' };
  if (q.ai !== false && out.aiOn) { try { out.ai = mdAiSummary_(F, q.lang === 'hi' ? 'hi' : 'en', !!q.fresh); } catch (e) { out.aiErr = String(e.message || e); } }
  return out;
}
function mdAiKeySave_(me, q) {
  if (me.role !== 'admin') throw new Error('Only an admin can connect Gemini.');
  var props = PropertiesService.getScriptProperties();
  if (q.remove) { props.deleteProperty('GEMINI_KEY'); props.deleteProperty('GEMINI_MODEL'); log_(me.name, 'Removed Gemini key'); return { ok: true, aiOn: false, msg: 'Gemini disconnected' }; }
  var key = String(q.key || '').trim();
  if (!/^[A-Za-z0-9_\-]{30,60}$/.test(key)) throw new Error('That does not look like a Gemini API key. It usually starts with "AIza".');
  mdAiCall_(key, 'Reply with the single word OK.', false);
  props.setProperty('GEMINI_KEY', key); log_(me.name, 'Connected Gemini key');
  return { ok: true, aiOn: true, msg: 'Gemini connected' };
}
/* =====================================================================
 * Checklists (Dispatch, Unloading, Maintenance): points live in the "Checklists" tab,
 * filled copies are saved in the "Checklist Records" sheet, one tab per checklist.
 * ===================================================================== */
function ckDef_(me, key) {
  var r = regFor_(me, 'checklists');
  if (me.role !== 'admin' && !allowed_(me, rows_('Apps')).some(function (i) { return i.url === '#reg:checklists/' + key; })) throw new Error('You do not have access to this checklist.');
  var x = regData_(r).rows.filter(function (y) { return y.f.Key === key; })[0];
  if (!x) throw new Error('Checklist not found.');
  var ln = function (s) { return String(s || '').split('\n').map(function (t) { return t.trim(); }).filter(String); };
  var o = scoreOpts_(r); if (!o.records) { flush_('Registers'); o = scoreOpts_(regFor_(me, 'checklists')); }
  if (!o.records) throw new Error('The records sheet is not set up yet.');
  return {
    name: x.f.Name, records: o.records, ans: ln(x.f.Answers), sign: ln(x.f['Sign-off']),
    fields: ln(x.f.Fields).map(function (t) { var p = t.split('|'); return { l: p[0].trim(), k: (p[1] || '').trim() }; }),
    q: ln(x.f.Items).filter(function (t) { return t.charAt(0) !== '#'; }).map(function (t) { return t.split('::')[0].trim(); })
  };
}
function ckSave_(me, q) {
  var key = String(q.key || ''), id = String(q.rid || ''), c = ckDef_(me, key), d = q.d || {}, f = d.f || {}, a = d.a || {}, m = d.r || {};
  if (!/^[\w-]{8,40}$/.test(id)) throw new Error('Bad record.');
  var s = function (v, n) { v = String(v == null ? '' : v).trim().slice(0, n || 200); return v.charAt(0) === '=' ? "'" + v : v; };
  var out = { f: {}, a: {}, r: {}, q: c.q }, row = {}, bad = 0;
  c.fields.forEach(function (x) {
    var v = s(f[x.l]); if (!v) return; out.f[x.l] = v;
    var dm = x.k === 'date' && v.match(/^(\d{4})-(\d\d)-(\d\d)$/); row[x.l] = dm ? dm[3] + '/' + dm[2] + '/' + dm[1] : v;
  });
  c.q.forEach(function (t, i) {
    var v = String(a[i + 1] || ''), r = s(m[i + 1], 300);
    if (c.ans.indexOf(v) < 0) throw new Error('Point ' + (i + 1) + ' is not answered.');
    if (/^(no|not ok)$/i.test(v)) bad++;
    out.a[i + 1] = v; if (r) out.r[i + 1] = r; row[t] = v + (r ? ' - ' + r : '');
  });
  out.f.Remarks = row.Remarks = s(f.Remarks, 1000);
  c.sign.forEach(function (t) { var v = s(f[t]); if (v) out.f[t] = row[t] = v; });
  var now = new Date(); row['Saved on'] = Utilities.formatDate(now, TZ, 'dd/MM/yyyy HH:mm'); row['Saved by'] = me.name;
  row['Points checked'] = String(c.q.length); row.Problems = String(bad); row['Record ID'] = id; row.Data = JSON.stringify(out);
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(c.records), sh = ss.getSheetByName(c.name) || ss.insertSheet(c.name);
    var want = ['Saved on', 'Saved by'].concat(c.fields.map(function (x) { return x.l; }), ['Points checked', 'Problems'], c.q, ['Remarks'], c.sign, ['Record ID', 'Data']);
    var last = sh.getLastRow(), head = last ? sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0] : [], add = want.filter(function (h) { return head.indexOf(h) < 0; });
    if (add.length) {
      var at = head.length; head = head.concat(add);
      if (head.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
      sh.getRange(1, at + 1, 1, add.length).setValues([add]).setFontWeight('bold').setBackground('#dbeafe').setWrap(true).setVerticalAlignment('top');
      if (!at) { sh.setFrozenRows(1); sh.setFrozenColumns(2); sh.hideColumns(head.indexOf('Record ID') + 1); sh.hideColumns(head.indexOf('Data') + 1); }
    }
    var idc = head.indexOf('Record ID') + 1; last = Math.max(sh.getLastRow(), 1);
    // The same record sent twice (slow network) is kept once.
    var dup = last > 1 && sh.getRange(2, idc, last - 1, 1).getDisplayValues().some(function (y) { return y[0] === id; });
    if (!dup) {
      if (last + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
      sh.getRange(last + 1, 1, 1, head.length).setNumberFormat('@').setValues([head.map(function (h) { return row[h] == null ? '' : row[h]; })]);
    }
  } finally { lock.releaseLock(); }
  return { ok: true, at: now.getTime(), by: me.name };
}
function ckLog_(me, q) {
  var c = ckDef_(me, String(q.key || '')), ss = SpreadsheetApp.openById(c.records), sh = ss.getSheetByName(c.name), last = sh ? sh.getLastRow() : 0, list = [];
  if (last > 1) {
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0], from = Math.max(2, last - 99), v = sh.getRange(from, 1, last - from + 1, head.length).getDisplayValues(), k = function (h) { return head.indexOf(h); };
    v.reverse().forEach(function (y) { var d; try { d = JSON.parse(y[k('Data')]); } catch (e) { return; } list.push({ at: tsOf_(y[k('Saved on')]), by: y[k('Saved by')], bad: Number(y[k('Problems')]) || 0, d: d }); });
  }
  return { ok: true, list: list, total: Math.max(0, last - 1), url: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + c.records + '/edit' + (sh ? '#gid=' + sh.getSheetId() : '') : '' };
}

/* =====================================================================
 * In-Process formats: production cards and planning sheets.
 * One tab per format in the records sheet; a saved card can be opened again and added to.
 * ===================================================================== */
var IP_ = { outer: 'Outer Sheath Card', stranding: 'Stranding Card', insulation: 'Insulation Card', laying: 'Laying Card', armouring: 'Armouring Card', master: 'Master Card', label: 'Drum Label', tag: 'Cable Label (Colour)', daily: 'Daily Scheduling', weekly: 'Weekly Scheduling', ontime: 'On Time Delivery' };
function ipDef_(me, key) {
  if (!IP_.hasOwnProperty(key)) throw new Error('Format not found.');
  var r = regFor_(me, 'in-process');
  if (me.role !== 'admin' && !allowed_(me, rows_('Apps')).some(function (i) { return i.url === '#reg:in-process/' + key; })) throw new Error('You do not have access to this format.');
  if (!r.sheetId) throw new Error('The records sheet is not set up yet.');
  return { name: IP_[key], records: r.sheetId };
}
function ipSave_(me, q) {
  var c = ipDef_(me, String(q.key || '')), id = String(q.rid || ''), rev = Math.max(0, Number(q.rev) || 0), d = q.d || {}, rows = Math.max(0, Math.min(500, Number(q.rows) || 0));
  if (!/^ip[\w-]{8,40}$/.test(id)) throw new Error('Bad record.');
  var data = JSON.stringify({ f: d.f && typeof d.f === 'object' ? d.f : {}, t: d.t && typeof d.t === 'object' ? d.t : {} });
  if (data.length > 45000) throw new Error('This format has too much text to save.');
  var own = ['Saved on', 'Saved by', 'Last changed', 'Changed by', 'Rows filled', 'Record ID', 'Version', 'Data'], val = {}, labels = [];
  (Array.isArray(q.cols) ? q.cols : []).slice(0, 50).forEach(function (x) { var l = String(x && x[0] || '').trim().slice(0, 80); if (!l || own.indexOf(l) >= 0 || labels.indexOf(l) >= 0) return; labels.push(l); var v = String(x[1] == null ? '' : x[1]).trim().slice(0, 9000); val[l] = v.charAt(0) === '=' ? "'" + v : v; });
  var now = new Date(), stamp = Utilities.formatDate(now, TZ, 'dd/MM/yyyy HH:mm'), out = rev + 1;
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var ss = SpreadsheetApp.openById(c.records), sh = ss.getSheetByName(c.name) || ss.insertSheet(c.name);
    var want = own.slice(0, 4).concat(labels, own.slice(4)), last = sh.getLastRow(), head = last ? sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0] : [], add = want.filter(function (h) { return head.indexOf(h) < 0; });
    if (add.length) {
      var at = head.length; head = head.concat(add);
      if (head.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
      sh.getRange(1, at + 1, 1, add.length).setValues([add]).setFontWeight('bold').setBackground('#dbeafe').setWrap(true).setVerticalAlignment('top');
      if (!at) { sh.setFrozenRows(1); sh.setFrozenColumns(2); ['Record ID', 'Version', 'Data'].forEach(function (h) { sh.hideColumns(head.indexOf(h) + 1); }); }
    }
    last = Math.max(sh.getLastRow(), 1); var k = function (h) { return head.indexOf(h); }, hit = 0;
    if (last > 1) { var ids = sh.getRange(2, k('Record ID') + 1, last - 1, 1).getDisplayValues(); for (var i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) { hit = i + 2; break; } }
    var cur = hit ? sh.getRange(hit, 1, 1, head.length).getDisplayValues()[0] : head.map(function () { return ''; });
    if (hit) {
      var have = Number(cur[k('Version')]) || 1;
      if (have === out && cur[k('Data')] === data) return { ok: true, at: now.getTime(), by: me.name, rev: have }; // the same save sent twice
      if (have !== rev) throw new Error((cur[k('Changed by')] || 'Someone') + ' has added to this card after you opened it. Open it again from Past records and add your entries there.');
    } else out = 1;
    var row = { 'Saved on': hit ? cur[k('Saved on')] : stamp, 'Saved by': hit ? cur[k('Saved by')] : me.name, 'Last changed': stamp, 'Changed by': me.name, 'Rows filled': String(rows), 'Record ID': id, 'Version': String(out), 'Data': data };
    labels.forEach(function (l) { row[l] = val[l]; });
    var to = hit || last + 1; if (to > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
    sh.getRange(to, 1, 1, head.length).setNumberFormat('@').setValues([head.map(function (h, i) { return row[h] == null ? cur[i] : row[h]; })]);
  } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
  return { ok: true, at: now.getTime(), by: me.name, rev: out };
}
function ipLog_(me, q) {
  var c = ipDef_(me, String(q.key || '')), ss = SpreadsheetApp.openById(c.records), sh = ss.getSheetByName(c.name), last = sh ? sh.getLastRow() : 0, list = [];
  if (last > 1) {
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0], from = Math.max(2, last - 99), v = sh.getRange(from, 1, last - from + 1, head.length).getDisplayValues(), k = function (h) { return head.indexOf(h); };
    v.forEach(function (y) { var d; try { d = JSON.parse(y[k('Data')]); } catch (e) { return; } list.push({ id: y[k('Record ID')], rev: Number(y[k('Version')]) || 1, at: tsOf_(y[k('Last changed')]), by: y[k('Changed by')], d: { f: d.f || {}, t: d.t || {} } }); });
    list.reverse(); list.sort(function (a, b) { return b.at - a.at; });
  }
  return { ok: true, list: list, total: Math.max(0, last - 1), url: me.role === 'admin' ? 'https://docs.google.com/spreadsheets/d/' + c.records + '/edit' + (sh ? '#gid=' + sh.getSheetId() : '') : '' };
}

/* ---------------- SOP reader ----------------
   Reads the original Word file (or Google Doc) of an SOP card and sends its XML to the page, which draws it.
   Nothing is copied: a change in the original shows on the next open. Pictures are sent one by one. */
var SOP_FOLDER_ = 'card_eb52bc43418f4817b54926697712be91', SOP_DOCX_ = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
var SOP_LINKS_ = { // the QR codes printed in a file, as buttons
  '1yuRNFWNcdDg4Wv6BIEDUSb_5T9Bf8TET': [
    { k: 'yt', t: 'Watch video 1', u: 'https://www.youtube.com/watch?v=eabGj_CARrM' },
    { k: 'yt', t: 'Watch video 2', u: 'https://youtu.be/Il7G2s4ZMTQ' },
    { k: 'ppt', t: 'Open the PPT', u: 'https://drive.google.com/file/d/1GaeZYFHk67QH7lBls9NxfLovvafu6x7q/view' }]
};
function sopFile_(me, id) {
  var all = rows_('Apps'), by = {}; all.forEach(function (x) { by[x.id] = x; });
  var c = allowed_(me, all).filter(function (x) { return x.id === id && x.type !== 'folder'; })[0];
  if (!c) throw new Error('You do not have access to this SOP.');
  var p = by[c.parent], n = 0, ok = false;
  while (p && n++ < 9) { if (p.id === SOP_FOLDER_) { ok = true; break; } p = by[p.parent]; }
  var m = String(c.url || '').match(/^https:\/\/(?:docs|drive)\.google\.com\/(?:document|file)\/d\/([\w-]{20,})/);
  if (!ok || !m) throw new Error('This card is not an SOP file.');
  try { return DriveApp.getFileById(m[1]); } catch (e) { throw new Error('The original file was not found in Drive.'); }
}
function sopZip_(f) {
  var t = f.getMimeType(), b;
  if (t === SOP_DOCX_) b = f.getBlob();
  else if (t === MimeType.GOOGLE_DOCS) {
    var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + f.getId() + '/export?mimeType=' + encodeURIComponent(SOP_DOCX_), { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) throw new Error('This file could not be read here. Please open the original file.');
    b = r.getBlob();
  } else throw new Error('This file can only be seen in the original. Please open the original file.');
  return Utilities.unzip(b.setContentType('application/zip'));
}
function sopDoc_(me, q) {
  var f = sopFile_(me, q.card), mod = f.getLastUpdated().getTime(), id = f.getId(), key = 'sop1_' + id + '_' + mod;
  if (Number(q.mod) === mod) return { ok: true, same: true };
  var d = bigGet_(key);
  if (!d) {
    d = { x: '', n: '', r: {} };
    sopZip_(f).forEach(function (b) {
      var n = b.getName();
      if (n === 'word/document.xml') d.x = sopSlim_(b.getDataAsString('UTF-8'));
      else if (n === 'word/numbering.xml') d.n = sopSlim_(b.getDataAsString('UTF-8'));
      else if (n === 'word/_rels/document.xml.rels') (b.getDataAsString('UTF-8').match(/<Relationship\s[^>]*>/g) || []).forEach(function (t) {
        var g = function (k) { return (t.match(new RegExp('\\s' + k + '="([^"]*)"')) || [])[1] || ''; }, y = g('Type');
        if (/\/(image|hyperlink)$/.test(y)) d.r[g('Id')] = g('Target').replace(/&amp;/g, '&');
      });
    });
    if (!d.x) throw new Error('This file could not be read here. Please open the original file.');
    bigPut_(key, d, 21600);
  }
  return { ok: true, mod: mod, x: d.x, n: d.n, r: d.r, links: SOP_LINKS_[id] || [] };
}
// Removes the parts of Word's XML that the page never uses, to keep the answer small.
function sopSlim_(s) {
  return s.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g, '').replace(/<w:(tblBorders|tcBorders|tblCellMar|tcMar|sectPr)\b(?:[^>]*\/>|[\s\S]*?<\/w:\1>)/g, '')
    .replace(/<w:(?:rFonts|lang|szCs|bCs|iCs|ind|noProof|proofErr|bookmarkStart|bookmarkEnd|lastRenderedPageBreak|kern|tblLook|tcW|tblW|vAlign|trHeight|cantSplit|contextualSpacing|keepNext|keepLines|widowControl|snapToGrid|tblInd|tblLayout|cs|nsid|tmpl|multiLevelType|lvlJc|lvlText)\b[^>]*\/>/g, '')
    .replace(/\s(?:w:rsid\w*|w14:\w+|w15:\w+|wp14:\w+|w16\w*:\w+)="[^"]*"/g, '').replace(/<w:rPr>\s*<\/w:rPr>/g, '');
}
function sopImg_(me, q) {
  var n = String(q.name || ''); if (!/^media\/[\w.-]+\.(png|jpe?g|gif|webp)$/i.test(n)) throw new Error('Picture not found.');
  var f = sopFile_(me, q.card), b = sopZip_(f).filter(function (x) { return x.getName() === 'word/' + n; })[0];
  if (!b) throw new Error('Picture not found.');
  var e = n.split('.').pop().toLowerCase();
  return { ok: true, mime: 'image/' + (e === 'jpg' ? 'jpeg' : e), data: Utilities.base64Encode(b.getBytes()) };
}

/* ---------------- Phone notifications (Web Push) ----------------
   Each phone that presses "Turn on" is kept in Script Properties (push_<id>). To alert someone, the message is
   put in that phone's queue (pq_<id>) and the phone's own push service is asked to wake the Suite, which then
   collects the message from here. So the text never passes through anyone else. The signing key is made here
   on first use and never leaves this project. */
var PUSH_OK_ = /^https:\/\/(fcm\.googleapis\.com|updates\.push\.services\.mozilla\.com|web\.push\.apple\.com|[\w-]+\.notify\.windows\.com)\//;
var EC_ = { p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'), n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'), x: BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), y: BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5') };
function ecMod_(a, m) { var r = a % m; return r < BigInt(0) ? r + m : r; }
function ecInv_(a, m) { var z = BigInt(0), r0 = m, r1 = ecMod_(a, m), t0 = z, t1 = BigInt(1); while (r1 !== z) { var q = r0 / r1, r = r0 - q * r1, t = t0 - q * t1; r0 = r1; r1 = r; t0 = t1; t1 = t; } return ecMod_(t0, m); }
function ecMul_(k) { // k * G, in Jacobian coordinates
  var p = EC_.p, B = BigInt, z0 = B(0), X = z0, Y = B(1), Z = z0, m = function (a) { return ecMod_(a, p); };
  k.toString(2).split('').forEach(function (bit) {
    if (Z !== z0) { var d = m(Z * Z), g = m(Y * Y), b = m(X * g), a = m(B(3) * (X - d) * (X + d)), x3 = m(a * a - B(8) * b); Z = m((Y + Z) * (Y + Z) - g - d); Y = m(a * (B(4) * b - x3) - B(8) * g * g); X = x3; }
    if (bit !== '1') return;
    if (Z === z0) { X = EC_.x; Y = EC_.y; Z = B(1); return; }
    var zz = m(Z * Z), u = m(EC_.x * zz), s = m(EC_.y * Z * zz), h = m(u - X), r = m(s - Y), hh = m(h * h), v = m(X * hh), h3 = m(h * hh), x = m(r * r - h3 - B(2) * v);
    Y = m(r * (v - x) - Y * h3); X = x; Z = m(Z * h);
  });
  var i = ecInv_(Z, p), i2 = m(i * i); return [m(X * i2), m(Y * i2 * i)];
}
function pushHex_(bytes) { return bytes.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join(''); }
function pushSha_(s) { return pushHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function pushB64_(hex) { var a = []; for (var i = 0; i < hex.length; i += 2) { var b = parseInt(hex.substr(i, 2), 16); a.push(b > 127 ? b - 256 : b); } return Utilities.base64EncodeWebSafe(a).replace(/=+$/, ''); }
function pushRand_() { var s = ''; for (var i = 0; i < 4; i++) s += Utilities.getUuid(); return ecMod_(BigInt('0x' + pushSha_(s) + pushSha_(s + 'b').slice(0, 16)), EC_.n - BigInt(1)) + BigInt(1); }
function pushPad_(n) { return ('0'.repeat(64) + n.toString(16)).slice(-64); }
function pushKeys_() {
  var props = PropertiesService.getScriptProperties(), k = props.getProperty('push_vapid');
  if (!k) {
    var lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { k = props.getProperty('push_vapid'); if (!k) { var d = pushRand_(), q = ecMul_(d); k = JSON.stringify({ d: pushPad_(d), pub: pushB64_('04' + pushPad_(q[0]) + pushPad_(q[1])) }); props.setProperty('push_vapid', k); } } finally { lock.releaseLock(); }
  }
  return JSON.parse(k);
}
function pushSign_(msg, dHex) {
  var n = EC_.n, z = BigInt('0x' + pushSha_(msg)), d = BigInt('0x' + dHex), r = BigInt(0), s = r;
  while (r === BigInt(0) || s === BigInt(0)) { var k = pushRand_(); r = ecMod_(ecMul_(k)[0], n); s = ecMod_(ecInv_(k, n) * (z + r * d), n); }
  return pushB64_(pushPad_(r) + pushPad_(s));
}
function pushAuth_(ep) {
  var aud = ep.match(/^https:\/\/[^\/]+/)[0], K = pushKeys_(), c = CacheService.getScriptCache(), ck = 'vapid_' + aud, t = c.get(ck);
  if (!t) {
    var e = function (o) { return Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, ''); };
    var h = e({ typ: 'JWT', alg: 'ES256' }) + '.' + e({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'mailto:systems@hyphencables.com' });
    t = h + '.' + pushSign_(h, K.d); c.put(ck, t, 21600);
  }
  return 'vapid t=' + t + ', k=' + K.pub;
}
function pushId_(ep) { return pushSha_(String(ep)).slice(0, 24); }
function pushStaff_() { return PropertiesService.getScriptProperties().getProperty('pushcfg_staff') === '1'; }
function pushMay_(me) { return me.role === 'admin' || pushStaff_(); }
function pushSubs_() {
  var all = PropertiesService.getScriptProperties().getProperties(), out = [];
  Object.keys(all).forEach(function (k) { if (/^push_[0-9a-f]{24}$/.test(k)) try { var s = JSON.parse(all[k]); s.id = k.slice(5); out.push(s); } catch (e) {} });
  return out;
}
function pushDrop_(id) { var p = PropertiesService.getScriptProperties(); p.deleteProperty('push_' + id); p.deleteProperty('pq_' + id); }
function pushApi_(me, q) {
  var a = q.action, props = PropertiesService.getScriptProperties(), ep = String(q.ep || '');
  if (a === 'pushOff') { if (ep) pushDrop_(pushId_(ep)); return { ok: true }; }
  if (!pushMay_(me)) throw new Error('Notifications are not switched on for staff yet.');
  if (a === 'pushOn') {
    if (!PUSH_OK_.test(ep) || ep.length > 1000) throw new Error('This browser is not supported for notifications.');
    var mine = pushSubs_().filter(function (s) { return s.uid === me.id; }).sort(function (x, y) { return x.at - y.at; });
    while (mine.length > 9) pushDrop_(mine.shift().id);
    props.setProperty('push_' + pushId_(ep), JSON.stringify({ uid: me.id, ep: ep, ua: String(q.ua || '').slice(0, 60), at: Date.now(), tk: pushSha_(q.token).slice(0, 16) }));
  } else if (a === 'pushTest') {
    var n = pushTo_([me.id], [{ t: 'Hyphen Suite', b: 'Test theek hai. Ab alert is phone par aayenge.', u: './', g: 'test' }], q.ep ? pushId_(ep) : '');
    if (!n) throw new Error('The test could not be sent. Turn notifications off and on again.');
    return { ok: true, n: n };
  } else if (a === 'pushStaff') {
    if (me.role !== 'admin') throw new Error('Not allowed');
    props.setProperty('pushcfg_staff', q.on ? '1' : '0'); log_(me.name, 'Phone notifications for staff ' + (q.on ? 'on' : 'off'));
  }
  return { ok: true, key: pushKeys_().pub, staff: pushStaff_(), devs: pushSubs_().filter(function (s) { return s.uid === me.id; }).map(function (s) { return { id: s.id, ua: s.ua, at: s.at }; }), here: ep ? !!props.getProperty('push_' + pushId_(ep)) : false };
}
// Called by the phone itself when it is woken. Its push address is long, random and known only to it and to us.
function pushPull_(q) {
  var ep = String(q.ep || ''), id = pushId_(ep), props = PropertiesService.getScriptProperties();
  if (!PUSH_OK_.test(ep) || !props.getProperty('push_' + id)) return { ok: true, list: [] };
  var l = []; try { l = JSON.parse(props.getProperty('pq_' + id) || '[]'); } catch (e) {}
  props.deleteProperty('pq_' + id);
  return { ok: true, list: l.filter(function (m) { return m.at > Date.now() - 864e5; }) };
}
// Sends messages [{t: title, b: text, u: page to open, g: group}] to every phone of these users. Returns how many phones were reached.
function pushTo_(uids, msgs, only) {
  if (!msgs.length) return 0;
  var act = {}; rows_('Users').forEach(function (u) { if (truthy_(u.active) && pushMay_(u)) act[u.id] = 1; });
  var subs = pushSubs_().filter(function (s) { return uids.indexOf(s.uid) >= 0 && act[s.uid] && (!only || s.id === only); });
  if (!subs.length) return 0;
  var props = PropertiesService.getScriptProperties(), now = Date.now();
  subs.forEach(function (s) {
    var l = []; try { l = JSON.parse(props.getProperty('pq_' + s.id) || '[]'); } catch (e) {}
    msgs.forEach(function (m) { l = l.filter(function (x) { return x.g !== m.g; }); l.push({ t: String(m.t).slice(0, 120), b: String(m.b || '').slice(0, 500), u: m.u || './', g: m.g || 'hs', at: now }); });
    props.setProperty('pq_' + s.id, JSON.stringify(l.slice(-6)));
  });
  var rs = UrlFetchApp.fetchAll(subs.map(function (s) { return { url: s.ep, method: 'post', payload: '', headers: { TTL: '86400', Urgency: 'high', Authorization: pushAuth_(s.ep) }, muteHttpExceptions: true }; })), n = 0;
  rs.forEach(function (r, i) { var c = r.getResponseCode(); if (c >= 200 && c < 300) n++; else if (c === 404 || c === 410) pushDrop_(subs[i].id); else console.warn('push ' + c + ' ' + String(r.getContentText()).slice(0, 200)); });
  return n;
}
// The task lists use a name or an email for each person; only an exact match counts.
function pushUser_(name, email) {
  var nm = norm_(String(name || '').split(' - ')[0]), em = String(email || '').trim().toLowerCase();
  return rows_('Users').filter(function (u) { return truthy_(u.active) && (em && String(u.email).trim().toLowerCase() === em || nm && norm_(u.name) === nm); })[0] || null;
}
function pushMine_(today) { // user id -> open tasks due today or late
  var out = {};
  registers_().forEach(function (r) {
    if (r.kind !== 'ea' && r.kind !== 'ptask') return;
    try {
      var d = regData_(r, false), mail = {}, who = {}; (d.doers || []).forEach(function (x) { mail[norm_(String(x.name).split(' - ')[0])] = x.email; });
      d.tasks.forEach(function (t) {
        var day = r.kind === 'ea' ? t.l : t.p, open = r.kind === 'ea' ? t.s === 'P' : !t.s; if (!open || !day || day > today) return;
        if (!(t.n in who)) who[t.n] = pushUser_(t.n, mail[norm_(String(t.n).split(' - ')[0])]);
        var u = who[t.n]; if (u) (out[u.id] = out[u.id] || []).push({ t: t.t, late: today - day, reg: r.id });
      });
    } catch (e) { console.warn('push ' + r.id + ': ' + e); }
  });
  return out;
}
// Runs with the 10-minute timer. Once a day from 9:30 (not on Sunday) a summary; later only new critical alerts.
function pushTick_(alerts) {
  if (!pushSubs_().length) return;
  var props = PropertiesService.getScriptProperties(), now = Date.now(), day = Utilities.formatDate(new Date(now), TZ, 'yyyy-MM-dd'), hr = Number(Utilities.formatDate(new Date(now), TZ, 'H')) + Number(Utilities.formatDate(new Date(now), TZ, 'm')) / 60, dow = Number(Utilities.formatDate(new Date(now), TZ, 'u'));
  if (hr < 9.5 || hr > 20.5) return;
  var st = {}; try { st = JSON.parse(props.getProperty('pushcfg_day') || '{}'); } catch (e) {}
  var first = st.d !== day; if (first) st = { d: day, ids: [] };
  var crit = alerts.filter(function (a) { return a.sev === 'critical'; }), warn = alerts.filter(function (a) { return a.sev === 'warning'; });
  var fresh = crit.filter(function (a) { return st.ids.indexOf(a.id) < 0; });
  if (!first && !fresh.length) return;
  st.ids = st.ids.concat(fresh.map(function (a) { return a.id; })).slice(-80);
  props.setProperty('pushcfg_day', JSON.stringify(st)); // saved first, so a failed send is never repeated every 10 minutes
  var admins = rows_('Users').filter(function (u) { return u.role === 'admin' && truthy_(u.active); }).map(function (u) { return u.id; });
  if (first) {
    if (dow === 7) return;
    var top = crit.concat(warn);
    if (top.length) pushTo_(admins, [{ t: 'Aaj ke alert: ' + (crit.length ? crit.length + ' zaroori' + (warn.length ? ', ' : '') : '') + (warn.length ? warn.length + ' dhyan dene wale' : ''), b: top.slice(0, 4).map(function (a) { return '• ' + a.title; }).join('\n') + (top.length > 4 ? '\n+ ' + (top.length - 4) + ' aur' : ''), u: '#alerts', g: 'day' }]);
    var mine = pushMine_(misDay_(now));
    Object.keys(mine).forEach(function (id) {
      var l = mine[id].sort(function (a, b) { return b.late - a.late; }), late = l.filter(function (x) { return x.late > 0; }).length, regs = {}; l.forEach(function (x) { regs[x.reg] = 1; });
      pushTo_([id], [{ t: 'Aapka kaam: ' + l.length + (late ? ' (' + late + ' late)' : ''), b: l.slice(0, 4).map(function (x) { return '• ' + x.t.slice(0, 70) + (x.late ? ' (' + x.late + ' din late)' : ''); }).join('\n') + (l.length > 4 ? '\n+ ' + (l.length - 4) + ' aur' : ''), u: Object.keys(regs).length === 1 ? '#reg:' + l[0].reg : './', g: 'mine' }]);
    });
    return;
  }
  pushTo_(admins, fresh.length > 3 ? [{ t: fresh.length + ' naye zaroori alert', b: fresh.slice(0, 4).map(function (a) { return '• ' + a.title; }).join('\n'), u: '#alerts', g: 'new' }] : fresh.map(function (a) { return { t: a.title, b: a.detail, u: a.reg ? '#reg:' + a.reg : '#alerts', g: a.id }; }));
}
// A task was given to someone in EA Desk or a checklist: tell that person at once.
function pushTask_(me, who, email, tasks, reg) {
  try {
    var u = pushUser_(who, email); if (!u || u.id === me.id || !tasks.length) return;
    pushTo_([u.id], [{ t: 'Naya kaam mila' + (tasks.length > 1 ? ' (' + tasks.length + ')' : ''), b: tasks.slice(0, 4).join('\n').slice(0, 400) + '\n' + me.name + ' ne diya', u: '#reg:' + reg, g: 'task' + Date.now() }]);
  } catch (e) { console.warn('push task: ' + e); }
}
