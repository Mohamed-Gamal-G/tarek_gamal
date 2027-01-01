/* app.js — application UI (English, LTR). Everything runs locally; there are no network requests. */
(function () {
  'use strict';
  var A = window.XAnalysis;
  var $ = function (id) { return document.getElementById(id); };
  var fmt = function (n) { return n === null || n === undefined ? '—' : (typeof n === 'number' ? n.toLocaleString('en-US', { maximumFractionDigits: 2 }) : String(n)); };

  function h(tag, attrs) {
    var e = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      var v = attrs[k];
      if (v === false || v === null || v === undefined) return;
      if (k === 'class') e.className = v;
      else if (k === 'text') e.textContent = v;
      else if (k.slice(0, 2) === 'on') e.addEventListener(k.slice(2), v);
      else e.setAttribute(k, v === true ? '' : v);
    });
    for (var i = 2; i < arguments.length; i++) append(e, arguments[i]);
    return e;
  }
  function append(e, c) {
    if (c === null || c === undefined || c === false) return;
    if (Array.isArray(c)) { c.forEach(function (x) { append(e, x); }); return; }
    e.appendChild(typeof c === 'object' ? c : document.createTextNode(String(c)));
  }

  var state = {
    wb: null, model: null, fileName: '', overrides: {},
    f: { dept: -1, measure: 'total', mgr: '', spv: '', tl: '', agent: '', site: '', wfh: '', status: '', lob: '', q: '', hideZero: false, dateFrom: '', dateTo: '', sla: '' },
    sort: { agents: null, teams: null }, page: { agents: 0, teams: 0, records: 0 }, pageSize: 100,
    tab: 'dash', recAll: false, view: null, cap: { agents: null, teams: null, records: [], dash: null },
    rank: { by: 'tickets', top: 4 }, drill: null, drillQ: ''
  };

  // ------------------------------------------------------------------ Fault Status Scope (exactly four options) + column preferences
  var SCOPES = [['valid', 'Valid on Agent'], ['open', 'Open'], ['pending', 'Pending Feedback'], ['total', 'All']];   // 'total' = All (internal value kept for compatibility)
  function scopeLabel(mz) { for (var i = 0; i < SCOPES.length; i++) if (SCOPES[i][0] === mz) return SCOPES[i][1]; return 'All'; }
  function scopeText(mz) { return mz === 'total' ? 'All Faults' : mz === 'open' ? 'Open Faults' : scopeLabel(mz) + ' Faults'; }
  function scopeSuffix(mz) { return mz === 'total' ? '' : ' (' + scopeLabel(mz) + ')'; }
  /** Records of an employee in a department after the date/SLA filters AND the Fault Status Scope. 'All' returns exactly the unscoped list. */
  function scopedRows(d, a) {
    var list = A.recRows(d, a, state.model.rf), mz = state.f.measure;
    if (mz === 'total') return list;
    return list.filter(function (ri) { return A.statusClass(d, ri) === mz; });
  }
  var COLS_KEY = 'we_faulty_analyzer_columns_v1';   // { "<department name>": ["<source header>", ...] }
  function loadColPrefs() { try { var r = window.localStorage.getItem(COLS_KEY); if (r) { var j = JSON.parse(r); if (j && typeof j === 'object' && !Array.isArray(j)) return j; } } catch (e) { /* storage unavailable */ } return {}; }
  var colPrefs = loadColPrefs();
  function saveColPrefs() { try { window.localStorage.setItem(COLS_KEY, JSON.stringify(colPrefs)); return true; } catch (e) { return false; } }
  /** Saved column selection for a department as source column indexes (source order), or null when none saved / none matches this sheet */
  function prefCols(d) {
    var p = colPrefs[d.name]; if (!Array.isArray(p) || !d.headers) return null;
    var out = []; d.headers.forEach(function (hd, c) { if (hd && p.indexOf(hd) >= 0) out.push(c); });
    return (out.length || !p.length) ? out : null;
  }

  // ------------------------------------------------------------------ تحميل الملف
  function showLoad(text, pct) {
    $('loadStatus').hidden = false;
    $('loadText').textContent = text;
    $('loadBar').style.width = Math.round((pct || 0) * 100) + '%';
  }
  function showError(msg) { var e = $('loadError'); e.hidden = false; e.textContent = msg; }

  async function handleFile(file) {
    if (!file) return;
    $('loadError').hidden = true;
    if (!/\.(xlsb|xlsx|xls)$/i.test(file.name)) { showError('The file "' + file.name + '" is not an Excel file. Supported formats: .xlsb and .xlsx'); return; }
    try {
      showLoad('Reading file…', 0.05);
      var buf = await file.arrayBuffer();
      var wb = await XReader.readWorkbook(buf, file.name, function (t, p) { showLoad(t, 0.1 + p * 0.8); });
      if (!wb.sheets.length) throw new Error('The file contains no readable sheets.');
      showLoad('Analysing data and reconciling counts…', 0.95);
      await new Promise(function (r) { setTimeout(r, 20); });
      state.wb = wb; state.fileName = file.name; state.overrides = {}; state.activeRec = null; rcCache = {}; srcIdxCache = {}; appliedIds = {}; skippedIds = {}; ownMapCache = {}; state.drill = null; state.drillQ = ''; state.issueType = ''; state.outDept = ''; state.rank = { by: 'tickets', top: 4 };
      state.model = A.analyze(wb, {});
      resetFilters(true);
      $('uploadView').hidden = true; $('appView').hidden = false;
      $('fileChip').hidden = false; $('fileChip').textContent = file.name; $('btnChange').hidden = false;
      $('loadStatus').hidden = true;
      refresh();
    } catch (e) {
      $('loadStatus').hidden = true;
      showError(e && e.message ? e.message : String(e));
    }
  }

  function reanalyze(overrides) {
    state.overrides = overrides;
    state.model = A.analyze(state.wb, overrides);
    resetFilters(true);
    refresh();
  }

  // ------------------------------------------------------------------ الفلاتر
  function resetFilters(all) {
    var f = state.f;
    f.dept = -1; f.measure = 'total'; f.mgr = f.spv = f.tl = f.agent = f.site = f.wfh = f.status = f.lob = ''; f.q = ''; f.hideZero = false; f.dateFrom = ''; f.dateTo = ''; f.sla = '';
    state.sort = { agents: null, teams: null }; state.page = { agents: 0, teams: 0, records: 0 };
    $('fQ').value = ''; $('fHideZero').checked = false; $('fMeasure').value = 'total'; $('fDateFrom').value = ''; $('fDateTo').value = ''; $('fSla').value = '';
  }
  var DIM_SEL = { mgr: 'fMgr', spv: 'fSpv', tl: 'fTl', agent: 'fAgent', site: 'fSite', wfh: 'fWfh', status: 'fStatus' };
  var DIM_ALL = { mgr: 'All managers', spv: 'All supervisors', tl: 'All team leaders', agent: 'All employees', site: 'All sites', wfh: 'All', status: 'All statuses' };

  function sanitizeFilters() {
    var m = state.model, f = state.f;
    for (var pass = 0; pass < 3; pass++) {
      var changed = false;
      Object.keys(DIM_SEL).forEach(function (d) {
        if (f[d] === '') return;
        var ok = A.optionsFor(m, f, d).some(function (o) { return o.value === f[d]; });
        if (!ok) { f[d] = ''; changed = true; }
      });
      if (!changed) break;
    }
  }

  function fillSelect(sel, opts, cur, allLabel) {
    sel.textContent = '';
    sel.appendChild(h('option', { value: '', text: allLabel + ' (' + opts.reduce(function (s, o) { return s + o.n; }, 0) + ')' }));
    var frag = document.createDocumentFragment();
    opts.forEach(function (o) { frag.appendChild(h('option', { value: o.value, text: o.label + ' (' + o.n + ')' })); });
    sel.appendChild(frag);
    sel.value = cur;
  }

  function scopeVal(a) { return A.agentValue(a, state.f.dept, state.f.measure); }

  // ---- Unique-employee helpers. The roster has one row per agent per Team Leader assignment; the app shows ONE employee per Employee ID (BSS USER)
  //      and keeps the roster rows (a.rows) so every fault record is still attributed to exactly one Team Leader row (or to "Unattributed").
  function rawRows(list) { var out = []; list.forEach(function (e) { (e.rows && e.rows.length ? e.rows : [e]).forEach(function (r) { out.push(r); }); }); return out; }
  function uniqKeys(list) { var seen = {}, n = 0; list.forEach(function (a) { if (!seen[a.key]) { seen[a.key] = 1; n++; } }); return n; }
  function empFor(a) {
    if (a && a.rows && a.empKey !== undefined) return a;
    var rows = ((state.view && state.view.agents) || []).filter(function (x) { return x.key === a.key; });
    return rows.length ? A.mergeEmployees(rows)[0] : A.mergeEmployees([a])[0];
  }
  function dayText(x) { return typeof x === 'number' ? A.isoOf(x) : ''; }
  /** "TL (start → end); TL2 (start → end)" — the assignment history of one employee (all Team Leaders with their Start/End periods) */
  function assignText(a) {
    return (a.assign || []).map(function (x) {
      if (x.virtual) return 'Unattributed';
      var p = dayText(x.start) && dayText(x.end) ? ' (' + dayText(x.start) + ' → ' + dayText(x.end) + ')' : '';
      return x.tl + p;
    }).join('; ');
  }
  function unattrValue(a, measure) {
    var s = 0, any = false;
    (a.rows || [a]).forEach(function (r) { if (!r.virtual) return; var x = A.agentValue(r, -1, measure); if (x !== null) { s += x; any = true; } });
    return any ? s : 0;
  }

  function refresh() {
    var m = state.model;
    var broken = !!m.error;
    $('appView').classList.toggle('broken', broken);
    renderBanner();
    if (broken) { setTab('dq'); renderDQ(); return; }
    sanitizeFilters();
    var f = state.f;
    // قائمة الأقسام
    var ds = $('fDept'); ds.textContent = '';
    ds.appendChild(h('option', { value: '-1', text: 'All departments' }));
    m.depts.forEach(function (d, i) { ds.appendChild(h('option', { value: String(i), text: d.name + (d.sheetName ? '' : ' (no detail sheet)') })); });
    ds.value = String(f.dept);
    Object.keys(DIM_SEL).forEach(function (d) { fillSelect($(DIM_SEL[d]), A.optionsFor(m, f, d), f[d], DIM_ALL[d]); });
    $('fMeasure').value = f.measure;

    // Fault-date / SLA filters: counters are recomputed from the source records (stored roster counters are used only when neither filter is active)
    A.applyRecordFilter(m, { from: f.dateFrom, to: f.dateTo, sla: f.sla });
    syncRecordFilterUi();
    var agents = A.filterAgents(m, f);
    var emps = A.mergeEmployees(agents);   // one entry per unique Employee ID (built after the counters were recomputed)
    var shown = f.hideZero ? emps.filter(function (a) { return scopeVal(a) !== 0; }) : emps;
    var rowsShown = f.hideZero ? agents.filter(function (a) { return scopeVal(a) !== 0; }) : agents;
    state.view = { agents: agents, shown: shown, rowsShown: rowsShown };
    renderKpis();
    renderActiveTab();
    updateExportButtons();
  }

  // ------------------------------------------------------------------ Fault date / SLA filters
  function recFilterActive() { var f = state.f; return !!(f.dateFrom || f.dateTo || f.sla); }
  var SLA_LABEL = { within: 'Within SLA', after: 'After SLA' };
  function syncRecordFilterUi() {
    var m = state.model, f = state.f, meta = m.recMeta || {}, note = $('recNote');
    $('fDateFrom').value = f.dateFrom; $('fDateTo').value = f.dateTo; $('fSla').value = f.sla;
    ['fDateFrom', 'fDateTo'].forEach(function (id) { if (meta.min) { $(id).min = meta.min; $(id).max = meta.max; } });
    var slaAvail = !!(meta.slaDepts && meta.slaDepts.length);
    Array.prototype.forEach.call($('fSla').options, function (o) { if (o.value) o.disabled = !slaAvail; });
    if (!recFilterActive()) { note.hidden = true; return; }
    var bits = [];
    if (f.dateFrom || f.dateTo) bits.push('Fault date (added_on): ' + (f.dateFrom || 'any') + ' → ' + (f.dateTo || 'any'));
    if (f.sla) bits.push('SLA: ' + SLA_LABEL[f.sla] + ' (source sla_status' + (slaAvail ? ', available in ' + meta.slaDepts.join(', ') : '') + ')');
    var warn = f.dateFrom && f.dateTo && f.dateFrom > f.dateTo;
    note.hidden = false; note.className = 'alert ' + (warn ? 'warn' : 'info');
    note.textContent = (warn ? 'The "from" date is after the "to" date, so no record can match. ' : '') + 'Record filters active — ' + bits.join(' · ');
  }
  function setSla(v) { state.f.sla = v; state.sort = { agents: null, teams: null }; refresh(); }

  // ------------------------------------------------------------------ Banner + KPI cards
  function renderBanner() {
    var m = state.model, b = $('banner');
    b.className = 'alert'; b.textContent = '';
    if (m.error) { b.style.display = ''; b.classList.add('err'); b.textContent = m.error; return; }
    b.style.display = 'none';   // the load / reconciliation summary was removed from the main interface (full detail stays in "Data Quality & Reconciliation")
  }

  /** Figures for a list of employees. Every ratio is zero-safe (null when the denominator is 0). */
  function scopeStats(list, dept, measure) {
    var r = { n: list.length, total: 0, open: 0, main: 0, affected: 0, missing: 0 };
    list.forEach(function (a) {
      var s = A.agentValue(a, dept, 'total'), o = A.agentValue(a, dept, 'open');
      var mv = A.agentValue(a, dept, measure);
      if (s !== null) r.total += s; else r.missing++;
      if (o !== null) r.open += o;
      if (mv !== null) { r.main += mv; if (mv > 0) r.affected++; }
    });
    r.avgAll = r.n ? r.main / r.n : null;
    r.avgAff = r.affected ? r.main / r.affected : null;
    r.rate = r.n ? r.affected / r.n : null;
    return r;
  }
  function r2(x) { return x === null ? null : Math.round(x * 100) / 100; }

  function renderKpis() {
    var m = state.model, f = state.f, v = state.view.shown, box = $('kpis');
    box.textContent = '';
    var st = scopeStats(v, f.dept, f.measure);
    var scopeName = f.dept >= 0 ? m.depts[f.dept].name : 'All departments';
    var scopeWord = scopeText(f.measure);
    var rk = deptRanking(v), topD = rk.length ? rk[0] : null;
    function kpi(id, ico, k, val, sub, hot) {
      box.appendChild(h('div', { class: 'kpi' + (hot ? ' hot' : ''), 'data-kpi': id }, h('span', { class: 'ico', 'aria-hidden': 'true', text: ico }), h('div', { class: 'k', text: k }), h('div', { class: 'v', text: val }), h('div', { class: 's', text: sub || '' })));
    }
    var teamName = f.tl ? m.tlInfo[f.tl].label : '';
    kpi('employees', '👥', 'Employees', fmt(st.n), teamName ? 'Team: ' + teamName : (st.n !== m.stats.employees ? 'of ' + fmt(m.stats.employees) + ' unique employees in the roster' : 'all unique roster employees'));
    kpi('total', '🎫', 'Total Faults', fmt(st.total), scopeName);
    kpi('open', '⏳', 'Open Faults', fmt(st.open), scopeName);
    kpi('affected', '⚠', 'Affected Employees', fmt(st.affected), (st.rate === null ? '—' : fmt(Math.round(st.rate * 10000) / 100) + '%') + ' of ' + fmt(st.n) + ' employees (' + scopeWord + ' > 0)');
    kpi('avgAll', '∅', 'Avg Faults / Employee', st.avgAll === null ? '—' : fmt(r2(st.avgAll)), fmt(st.main) + ' ÷ ' + fmt(st.n) + ' employees (' + scopeWord + ')');
    kpi('avgAff', '◎', 'Avg Faults / Affected Employee', st.avgAff === null ? '—' : fmt(r2(st.avgAff)), fmt(st.main) + ' ÷ ' + fmt(st.affected) + ' affected employees (' + scopeWord + ')');
    kpi('top', '★', 'Top Department', topD && topD.value > 0 ? topD.name : '—', topD && topD.value > 0 ? fmt(topD.value) + (state.rank.by === 'employees' ? ' affected employees' : ' fault tickets') + ' · ' + scopeWord : 'no faults in scope', true);
    if (st.missing) box.appendChild(h('div', { class: 'kpi', 'data-kpi': 'missing' }, h('div', { class: 'k', text: 'Missing values' }), h('div', { class: 'v', text: fmt(st.missing) }), h('div', { class: 's', text: 'employees without a counter — not counted as zero' })));
  }

  // ------------------------------------------------------------------ Department ranking (Dashboard)
  /** One entry per department for the given employees, using the Fault Status Scope (state.f.measure).
   *  tickets = sum of the original per-employee counters; affected = DISTINCT employee keys with value > 0. */
  function deptRanking(list) {
    var m = state.model, f = state.f, out = [];
    m.depts.forEach(function (d, i) {
      var tickets = 0, seen = {}, affected = 0, any = false;
      list.forEach(function (a) {
        var x = A.agentValue(a, i, f.measure);
        if (x === null) return;
        any = true; tickets += x;
        if (x > 0 && !seen[a.key]) { seen[a.key] = 1; affected++; }
      });
      out.push({ di: i, name: d.name, tickets: tickets, affected: affected, any: any, hasSheet: !!d.sheetName });
    });
    var by = state.rank.by, k1 = by === 'employees' ? 'affected' : 'tickets', k2 = by === 'employees' ? 'tickets' : 'affected';
    out.sort(function (x, y) { return (y[k1] - x[k1]) || (y[k2] - x[k2]) || x.name.localeCompare(y.name, 'en', { numeric: true }); });
    var sum = 0; out.forEach(function (o) { sum += o[k1]; });
    out.forEach(function (o, i) { o.rank = i + 1; o.value = o[k1]; o.share = sum > 0 ? o[k1] / sum : null; });
    return out;
  }
  function setMeasure(v) { state.f.measure = v; state.sort = { agents: null, teams: null }; refresh(); }

  function slaGroup() {
    var m = state.model, f = state.f, meta = m.recMeta || {};
    if (!(meta.slaDepts && meta.slaDepts.length)) return h('div', { class: 'seg-g', id: 'segSla' }, h('span', { class: 'lbl', text: 'SLA' }), h('span', { class: 'note', style: 'margin:0', text: 'No SLA column in this workbook' }));
    var b = A.slaBreakdown(m, state.view.agents, { from: f.dateFrom, to: f.dateTo });
    function btn(v, text, on, disabled, title) { return h('button', { type: 'button', 'data-v': v, class: on ? 'on' : '', disabled: disabled, title: title, onclick: function () { if (!disabled) setSla(v); } }, text); }
    return h('div', { class: 'seg-g', id: 'segSla' }, h('span', { class: 'lbl', text: 'SLA' }), h('div', { class: 'seg' },
      btn('', 'All', f.sla === '', false, 'No SLA filter'),
      btn('within', 'Within SLA (' + fmt(b.within) + ')', f.sla === 'within', false, 'Source value "within sla" in ' + b.depts.join(', ')),
      btn('after', 'After SLA (' + fmt(b.after) + ')', f.sla === 'after', false, 'Source value "passed sla" in ' + b.depts.join(', ')),
      btn('valid', 'Valid SLA (n/a)', false, true, 'The workbook has no "Valid SLA" classification, so this category is not offered')));
  }
  function renderDash() {
    var el = $('tab-dash'); el.textContent = '';
    if (state.drill !== null && state.model.depts[state.drill]) { renderDrill(el); return; }
    var f = state.f, m = state.model, v = state.view.shown;
    var scopeWord = scopeText(f.measure);
    function seg(opts, cur, on) {
      return h('div', { class: 'seg' }, opts.map(function (o) { return h('button', { type: 'button', 'data-v': o[0], class: cur === o[0] ? 'on' : '', onclick: function () { on(o[0]); } }, o[1]); }));
    }
    el.appendChild(h('div', { class: 'scope-bar' },
      h('div', { class: 'seg-g', id: 'segScope' }, h('span', { class: 'lbl', text: 'Fault Status Scope' }), seg(SCOPES, f.measure, setMeasure)),
      h('div', { class: 'seg-g', id: 'segRank' }, h('span', { class: 'lbl', text: 'Rank Departments By' }), seg([['tickets', 'Fault Tickets'], ['employees', 'Affected Employees']], state.rank.by, function (x) { state.rank.by = x; refresh(); })),
      slaGroup(),
      h('div', { class: 'seg-g' }, h('span', { class: 'lbl', text: 'Show' }),
        h('select', { class: 'rank-sel', id: 'rankTop', onchange: function (e) { state.rank.top = Number(e.target.value); renderActiveTab(); } },
          [3, 4, 5, 10].map(function (n) { return h('option', { value: n, selected: n === state.rank.top, text: 'Top ' + n }); })))));
    var rk = deptRanking(v);
    var top = rk.slice(0, state.rank.top), max = top.length ? top[0].value : 0;
    el.appendChild(h('div', { class: 'sec', text: 'Department ranking — ' + scopeWord + ' by ' + (state.rank.by === 'employees' ? 'affected employees' : 'fault tickets') }));
    var list = h('div', { class: 'rank', id: 'rankList' });
    list.appendChild(h('div', { class: 'rank-row head' }, h('span', { text: '#' }), h('span', { text: 'Department' }), h('span', { class: 'nv', text: 'Fault Tickets' }), h('span', { class: 'nv', text: 'Affected Employees' }), h('span', { class: 'nv sh', text: 'Share' }), h('span', { class: 'tr-h', text: '' })));
    if (!top.length || max === 0) list.appendChild(h('div', { class: 'empty', text: 'No faults in the current scope — nothing to rank.' }));
    else top.forEach(function (o) {
      list.appendChild(h('button', { type: 'button', class: 'rank-row focus-metric', 'data-di': o.di, title: 'Drill down into ' + o.name, onclick: function () { state.drill = o.di; state.page.drillEmp = 0; state.page.drillRec = 0; state.drillQ = ''; renderActiveTab(); } },
        h('span', { class: 'no', text: o.rank }), h('span', { class: 'nm', text: o.name }),
        h('span', { class: 'nv' + (state.rank.by === 'tickets' ? ' m' : ''), text: fmt(o.tickets) }),
        h('span', { class: 'nv' + (state.rank.by === 'employees' ? ' m' : ''), text: fmt(o.affected) }),
        h('span', { class: 'nv sh', text: o.share === null ? '—' : fmt(Math.round(o.share * 1000) / 10) + '%' }),
        h('span', { class: 'tr' }, h('i', { style: 'width:' + (max ? Math.max(2, Math.round(o.value * 100 / max)) : 0) + '%' }))));
    });
    el.appendChild(list);
    // download model for this tab: the full ranking (all departments), not just the Top N shown
    var cols = [
      { id: 'rank', label: 'Rank', num: true, get: function (o) { return o.rank; } },
      { id: 'name', label: 'Department', get: function (o) { return o.name; }, sticky: true },
      { id: 'tickets', label: 'Fault Tickets (' + scopeWord + ')', num: true, get: function (o) { return o.tickets; } },
      { id: 'affected', label: 'Affected Employees', num: true, get: function (o) { return o.affected; } },
      { id: 'share', label: 'Share (%)', num: true, get: function (o) { return o.share === null ? null : Math.round(o.share * 1000) / 10; } }];
    state.cap.dash = { sheets: [{ name: 'Department Ranking', cap: { cols: cols, rows: rk, footer: null } }] };
    el.insertBefore(dlBar('dash'), el.firstChild);
  }

  // ------------------------------------------------------------------ Department drill-down
  var NUMLIKE = function (v) { return v === null || v === undefined ? '' : (typeof v === 'number' ? A.idText(v) : String(v)); };
  function recordIsOpen(d, row) { return d.statusCol >= 0 && typeof d.data[row][d.statusCol] === 'string' && A.norm(d.data[row][d.statusCol]) === 'open'; }
  function renderDrill(el) {
    var m = state.model, f = state.f, di = state.drill, d = m.depts[di], v = state.view.shown;
    var scopeWord = scopeText(f.measure);
    var q = (state.drillQ || '').trim().toLowerCase();
    el.appendChild(dlBar('dash'));
    el.appendChild(h('div', { class: 'crumb' },
      h('button', { class: 'btn', id: 'drillBack', onclick: function () { state.drill = null; state.drillQ = ''; renderActiveTab(); } }, '← Back to overview'),
      h('h2', { text: d.name }), h('span', { class: 'pill info', text: scopeWord }),
      d.sheetName ? '' : h('span', { class: 'note', text: 'No detail records sheet — only the counters from the roster are available' })));
    var ctx = filterLines(true).filter(function (l) { return /^(Manager|Supervisor|Team|Employee$|Site|WFH|Employee status|Fault date|SLA)/.test(l[0]) && l[1] !== 'All' && l[1] !== 'Any'; }).map(function (l) { return l[0] + ': ' + l[1]; });
    el.appendChild(h('div', { class: 'ctx', id: 'drillCtx', text: 'Filter context kept: ' + (ctx.length ? ctx.join(' · ') : 'no filters applied') + (f.q ? ' · Search: ' + f.q : '') + (f.hideZero ? ' · Hiding employees with 0' : '') }));
    var st = scopeStats(v, di, f.measure);
    var grid = h('div', { class: 'drill-grid', id: 'drillStats' });
    [['Employees in scope', fmt(st.n)], ['Fault Tickets', fmt(st.main)], ['Affected Employees', fmt(st.affected)], ['Avg / Affected Employee', st.avgAff === null ? '—' : fmt(r2(st.avgAff))]].forEach(function (p) { grid.appendChild(h('div', { class: 'mini' }, h('div', { class: 'k', text: p[0] }), h('div', { class: 'v', text: p[1] }))); });
    el.appendChild(grid);
    el.appendChild(h('div', { class: 'seg-g', style: 'margin:6px 0' }, h('span', { class: 'lbl', text: 'Search' }),
      h('input', { class: 'drill-q', id: 'drillQ', type: 'search', placeholder: 'Employee name, BSS USER, TL or any record value…', value: state.drillQ || '', oninput: function (e) { var val = e.target.value; clearTimeout(renderDrill.t); renderDrill.t = setTimeout(function () { state.drillQ = val; state.page.drillEmp = 0; state.page.drillRec = 0; renderActiveTab(); var i2 = $('drillQ'); if (i2) { i2.focus(); i2.setSelectionRange(val.length, val.length); } }, 200); } })));
    // employee-level summary
    var emp = v.map(function (a) {
      var t = a.total[di], o = a.open[di], n = d.byAgent ? scopedRows(d, a).length : null;
      return { a: a, main: A.agentValue(a, di, f.measure), total: t, open: o, recs: d.sheetName ? n : null };
    }).filter(function (r) { return r.main !== null && r.main > 0; });
    var empAll = emp.length;
    if (q) emp = emp.filter(function (r) { return (r.a.name + ' ' + r.a.bss + ' ' + r.a.tlLabel).toLowerCase().indexOf(q) >= 0; });
    el.appendChild(h('div', { class: 'sec', text: 'Employees with faults in ' + d.name + ' (' + fmt(emp.length) + (q ? ' of ' + fmt(empAll) : '') + ')' }));
    var ecols = [
      { id: 'name', label: 'Employee', get: function (r) { return r.a.name; }, sticky: true },
      { id: 'bss', label: 'BSS USER', get: function (r) { return r.a.bss; } },
      { id: 'main', label: 'Fault Tickets (' + scopeWord + ')', num: true, hl: true, get: function (r) { return r.main; } },
      { id: 'total', label: 'Total', num: true, get: function (r) { return r.total; } },
      { id: 'open', label: 'Open', num: true, get: function (r) { return r.open; } },
      { id: 'tl', label: 'TL', get: function (r) { return r.a.tlLabel; } },
      { id: 'spv', label: 'SPV', get: function (r) { return r.a.spv; } },
      { id: 'site', label: 'Site', get: function (r) { return r.a.site; } }];
    var esort = state.sort.drillEmp || { id: 'main', dir: 'desc' };
    var capE = null;
    buildTable({ cols: ecols, rows: emp, sort: esort, pageKey: 'drillEmp', onBuilt: function (c) { capE = c; }, onRow: function (r) { openAgent(r.a); },
      onSort: function (id) { var s = state.sort.drillEmp || { id: 'main', dir: 'desc' }; state.sort.drillEmp = { id: id, dir: s.id === id && s.dir === 'desc' ? 'asc' : 'desc' }; if (s.id !== id && /^(name|bss|tl|spv|site)$/.test(id)) state.sort.drillEmp.dir = 'asc'; state.page.drillEmp = 0; renderActiveTab(); },
      footer: function (c, i) { if (i === 0) return 'Total (' + fmt(emp.length) + ' employees)'; if (!c.num) return ''; var s = 0; emp.forEach(function (r) { var x = c.get(r); if (x !== null) s += x; }); return s; } })
      .forEach(function (n) { el.appendChild(n); });
    // individual fault records
    var recsAll = [], openCol = d.statusCol >= 0;
    var sec = recordsByErrorType(v, [di])[0];
    if (sec.noSheet) {
      el.appendChild(h('div', { class: 'alert warn', text: 'Department ' + d.name + ' has no detail sheet — individual fault records are not available; only the counters are shown. No details are invented.' }));
    } else {
      recsAll = sec.recs;   // already limited by the Fault Status Scope in recordsByErrorType
      if (f.measure !== 'total' && !openCol) el.appendChild(h('div', { class: 'alert warn', text: 'No status column was found in ' + d.sheetName + ', so records of this status scope cannot be identified individually.' }));
      var cs = recordCols(d, recsAll);
      var rcols = [{ id: 'agent', label: 'Employee', get: function (r) { return r.a.name; }, sticky: true }, { id: 'tl', label: 'TL', get: function (r) { return r.a.tlLabel; } },
        { id: 'src', label: 'Source row', num: true, get: function (r) { return d.data[r.row].__src; } }]
        .concat(cs.map(function (c) { return { id: 'c' + c, label: d.headers[c], num: false, get: function (r) { var x = d.data[r.row][c]; return x === undefined ? null : x; } }; }));
      var recs = q ? recsAll.filter(function (r) {
        if ((r.a.name + ' ' + r.a.bss + ' ' + r.a.tlLabel).toLowerCase().indexOf(q) >= 0) return true;
        return cs.some(function (c) { return NUMLIKE(d.data[r.row][c]).toLowerCase().indexOf(q) >= 0; });
      }) : recsAll;
      el.appendChild(h('div', { class: 'sec', text: 'Individual fault records (' + fmt(recs.length) + (q ? ' of ' + fmt(recsAll.length) : '') + ')' }));
      var rs = state.sort.drillRec || { id: 'src', dir: 'asc' }, capR = null;
      buildTable({ cols: rcols, rows: recs, sort: rs, pageKey: 'drillRec', onBuilt: function (c) { capR = c; }, onRow: function (r) { openAgent(r.a); },
        onSort: function (id) { var s = state.sort.drillRec || { id: 'src', dir: 'asc' }; state.sort.drillRec = { id: id, dir: s.id === id && s.dir === 'asc' ? 'desc' : 'asc' }; state.page.drillRec = 0; renderActiveTab(); } })
        .forEach(function (n) { el.appendChild(n); });
      state.cap.dash = { sheets: [{ name: 'Employees - ' + d.name, cap: capE }, { name: 'Records - ' + d.name, cap: capR }] };
      return;
    }
    state.cap.dash = { sheets: [{ name: 'Employees - ' + d.name, cap: capE }] };
  }

  // ------------------------------------------------------------------ جداول عامة
  function cmp(a, b, dir) {
    var an = a === null || a === undefined || a === '', bn = b === null || b === undefined || b === '';
    if (an && bn) return 0; if (an) return 1; if (bn) return -1; // الفارغ دائمًا في النهاية
    var r = (typeof a === 'number' && typeof b === 'number') ? a - b : String(a).localeCompare(String(b), 'en', { numeric: true, sensitivity: 'base' });
    return dir === 'asc' ? r : -r;
  }

  function buildTable(o) {
    // o: {cols:[{id,label,get,num,sticky,hl,cell}], rows, sort:{id,dir}, onSort, onRow, pageKey, footer}
    var sort = o.sort, rows = o.rows.slice();
    var col = o.cols.filter(function (c) { return c.id === sort.id; })[0];
    if (col) rows.sort(function (x, y) { return cmp(col.get(x), col.get(y), sort.dir); });
    if (o.onBuilt) o.onBuilt({ cols: o.cols, rows: rows, footer: o.footer, sort: sort });
    var size = o.limit || state.pageSize, total = rows.length;
    var pages = size > 0 ? Math.max(1, Math.ceil(total / size)) : 1;
    var pg = Math.min(state.page[o.pageKey] || 0, pages - 1); state.page[o.pageKey] = pg;
    var slice = size > 0 ? rows.slice(pg * size, pg * size + size) : rows;

    var thead = h('thead', null, h('tr', null, o.cols.map(function (c) {
      return h('th', { class: (c.num ? 'num ' : '') + (c.sticky ? 'sticky ' : '') + (c.hl ? 'hl' : ''), onclick: c.action ? null : function () { if (hasSelection()) return; o.onSort(c.id); }, title: c.action ? null : 'Click to sort' },
        c.label, c.id === sort.id ? h('span', { class: 'arr', text: sort.dir === 'asc' ? '▲' : '▼' }) : null);
    })));
    var tbody = h('tbody');
    var frag = document.createDocumentFragment();
    slice.forEach(function (r) {
      var tr = h('tr', { class: o.onRow ? 'click' : '' });
      if (o.onRow) tr.addEventListener('click', function () { if (hasSelection()) return; o.onRow(r); });
      if (o.rowId) {   // current-ticket highlight (visual only): the clicked row becomes the active one, instantly, without re-rendering
        var rid = o.rowId(r); tr.setAttribute('data-rid', rid); tr.classList.add('pick');
        if (state.activeRec && state.activeRec.id === rid) tr.classList.add('active');
        tr.addEventListener('click', function (ev) { o.onPick(r, rid, ev); });
        if (o.onOpen) tr.addEventListener('dblclick', function () { try { window.getSelection().removeAllRanges(); } catch (e) { /* ignore */ } o.onOpen(r, rid); });
      }
      o.cols.forEach(function (c) {
        if (c.render) { tr.appendChild(h('td', { class: 'num' + (c.sticky ? ' sticky' : '') }, c.render(r))); return; }
        var v = c.get(r), cls = [];
        if (c.num) { cls.push('num'); if (v === null) cls.push('miss'); else if (v === 0) cls.push('zero'); }
        else cls.push('ltr');
        if (c.sticky) cls.push('sticky'); if (c.hl) cls.push('hl');
        var td = h('td', { class: cls.join(' '), text: c.num ? (v === null ? '—' : fmt(v)) : (v === null || v === undefined ? '' : (typeof v === 'number' ? A.idText(v) : String(v))) });
        if (c.copy && v !== null && v !== undefined && String(v) !== '') makeTicketCell(td, td.textContent);
        tr.appendChild(td);
      });
      frag.appendChild(tr);
    });
    tbody.appendChild(frag);
    var table = h('table', null, thead, tbody);
    if (o.footer) {
      table.appendChild(h('tfoot', null, h('tr', null, o.cols.map(function (c, i) {
        var v = o.footer(c, i);
        return h('td', { class: (c.num ? 'num ' : '') + (c.sticky ? 'sticky' : ''), text: v === null || v === undefined ? '' : (typeof v === 'number' ? fmt(v) : v) });
      }))));
    }
    var wrap = h('div', { class: 'tbl-wrap' }, table);
    if (!slice.length) wrap = h('div', { class: 'empty', text: 'No results match the current filters.' });
    var pager = h('div', { class: 'pager' },
      h('div', { text: total ? 'Showing ' + fmt(pg * size + 1) + '–' + fmt(Math.min(total, pg * size + slice.length)) + ' of ' + fmt(total) : '0' }),
      h('div', { class: 'grp' },
        h('button', { class: 'btn sm', disabled: pg <= 0, onclick: function () { state.page[o.pageKey] = pg - 1; renderActiveTab(); } }, 'Previous'),
        h('span', { text: 'Page ' + (pg + 1) + ' / ' + pages }),
        h('button', { class: 'btn sm', disabled: pg >= pages - 1, onclick: function () { state.page[o.pageKey] = pg + 1; renderActiveTab(); } }, 'Next'),
        h('select', { onchange: function (e) { state.pageSize = Number(e.target.value); state.page = { agents: 0, teams: 0, records: 0 }; renderActiveTab(); } },
          [50, 100, 250, 0].map(function (n) { return h('option', { value: n, selected: n === state.pageSize, text: n ? n + ' / page' : 'All' }); }))));
    return o.limit ? [wrap] : [wrap, pager];
  }

  function defaultSortId() { var f = state.f; return f.dept >= 0 ? 'sel' : (f.measure === 'open' ? 'open' : (f.measure === 'valid' || f.measure === 'pending') ? 'scope' : 'total'); }
  function sortFor(key) { return state.sort[key] || { id: defaultSortId(), dir: 'desc' }; }
  function toggleSort(key, id) {
    var cur = sortFor(key);
    state.sort[key] = { id: id, dir: cur.id === id && cur.dir === 'desc' ? 'asc' : 'desc' };
    if (cur.id !== id && /^(name|bss|tl|spv|mgr|site|wfh|status)$/.test(id)) state.sort[key].dir = 'asc';
    state.page[key] = 0; renderActiveTab();
  }

  function deptCols() {
    var m = state.model, f = state.f;
    return m.depts.map(function (d, i) {
      return { id: 'd' + i, label: d.name + (f.measure === 'total' ? '' : scopeSuffix(f.measure)), num: true, hl: f.dept === i, get: function (a) { return a.total ? A.agentValue(a, i, f.measure) : a['d' + i]; } };
    });
  }

  // ------------------------------------------------------------------ تبويب الموظفين
  function renderAgents() {
    var el = $('tab-agents'); el.textContent = '';
    var v = state.view.shown, f = state.f;
    var cols = [
      { id: 'name', label: 'Employee', get: function (a) { return a.name; }, sticky: true },
      { id: 'dl', label: 'Download', action: true, get: function () { return null; }, render: function (a) {
        return h('button', { class: 'btn sm row-dl', 'data-i': a.i, title: 'Download an Excel file for this employee: ' + a.name, onclick: function (e) { e.stopPropagation(); downloadEmployee(a); } }, '⬇');
      } },
      { id: 'bss', label: 'Agent ID (BSS USER)', get: function (a) { return a.bss; } }
    ];
    if (f.dept >= 0) cols.push({ id: 'sel', label: state.model.depts[f.dept].name + (f.measure === 'total' ? ' (Total)' : scopeSuffix(f.measure)) + ' ◄', num: true, hl: true, get: function (a) { return A.agentValue(a, f.dept, f.measure); } });
    cols = cols.concat([
      { id: 'total', label: 'Total Faulty', num: true, get: function (a) { return A.agentValue(a, -1, 'total'); } },
      { id: 'open', label: 'Open Faulty', num: true, get: function (a) { return A.agentValue(a, -1, 'open'); } }
    ]);
    if (f.dept < 0 && (f.measure === 'valid' || f.measure === 'pending')) cols.push({ id: 'scope', label: scopeLabel(f.measure) + ' ◄', num: true, hl: true, get: function (a) { return A.agentValue(a, -1, f.measure); } });
    cols = cols.concat([
      { id: 'tl', label: 'TL', get: function (a) { return a.tlLabel; } },
      { id: 'hist', label: 'Assignment history (TL: Start → End)', get: function (a) { return assignText(a); } },
      { id: 'unattr', label: 'Unattributed faults', num: true, get: function (a) { return unattrValue(a, f.measure); } },
      { id: 'spv', label: 'SPV', get: function (a) { return a.spv; } },
      { id: 'mgr', label: 'MGR', get: function (a) { return a.mgr; } },
      { id: 'site', label: 'Site', get: function (a) { return a.site; } },
      { id: 'wfh', label: 'WFH', get: function (a) { return a.wfh; } },
      { id: 'status', label: 'Status', get: function (a) { return a.status; } }
    ]).concat(deptCols());
    el.appendChild(dlBar('agents'));
    var t = buildTable({
      cols: cols, rows: v, sort: sortFor('agents'), pageKey: 'agents', onBuilt: function (c) { state.cap.agents = c; },
      onSort: function (id) { toggleSort('agents', id); },
      onRow: openAgent,
      footer: function (c, i) {
        if (i === 0) return 'Total (' + fmt(v.length) + ' employees)';
        if (!c.num) return '';
        var s = 0; v.forEach(function (a) { var x = c.get(a); if (x !== null) s += x; }); return s;
      }
    });
    t.forEach(function (x) { el.appendChild(x); });
  }

  // ------------------------------------------------------------------ تبويب الفرق
  function teamRows() {
    var m = state.model, map = {}, list = [];
    state.view.rowsShown.forEach(function (a) {
      var t = map[a.tlKey]; if (!t) { t = map[a.tlKey] = { key: a.tlKey, label: a.tlLabel, spvs: {}, mgrs: {}, agents: [] }; list.push(t); }
      t.agents.push(a); t.spvs[a.spv] = 1; t.mgrs[a.mgr] = 1;
    });
    list.forEach(function (t) {
      t.spv = Object.keys(t.spvs).join(' + '); t.mgr = Object.keys(t.mgrs).join(' + ');
      t.n = uniqKeys(t.agents); t.unattr = !!t.agents.length && t.agents.every(function (x) { return x.virtual; });
      t.tot = m.depts.map(function (d, i) { return sumDept(t.agents, i, 'total'); });
      t.opn = m.depts.map(function (d, i) { return sumDept(t.agents, i, 'open'); });
      t.val = m.depts.map(function (d, i) { return sumDept(t.agents, i, 'valid'); });
      t.pen = m.depts.map(function (d, i) { return sumDept(t.agents, i, 'pending'); });
      t.valT = sumNN(t.val); t.penT = sumNN(t.pen);
      t.total = sumNN(t.tot); t.open = sumNN(t.opn);
    });
    return list;
  }
  function sumDept(agents, i, measure) { var s = 0, any = false; agents.forEach(function (a) { var x = (measure === 'open' ? a.open : measure === 'valid' ? a.valid : measure === 'pending' ? a.pending : a.total)[i]; if (x !== null) { s += x; any = true; } }); return any ? s : null; }
  function sumNN(arr) { var s = 0, any = false; arr.forEach(function (x) { if (x !== null) { s += x; any = true; } }); return any ? s : null; }

  function renderTeams() {
    var el = $('tab-teams'); el.textContent = '';
    var m = state.model, f = state.f, rows = teamRows();
    var cols = [
      { id: 'tl', label: 'Team Leader (TL)', get: function (t) { return t.label; }, sticky: true },
      { id: 'spv', label: 'SPV', get: function (t) { return t.spv; } },
      { id: 'mgr', label: 'MGR', get: function (t) { return t.mgr; } },
      { id: 'n', label: 'Employees', num: true, get: function (t) { return t.n; } },
      { id: 'total', label: 'Total Faulty', num: true, get: function (t) { return t.total; } },
      { id: 'open', label: 'Open Faulty', num: true, get: function (t) { return t.open; } }
    ].concat((f.measure === 'valid' || f.measure === 'pending') ? [{ id: 'scope', label: scopeLabel(f.measure) + ' ◄', num: true, hl: true, get: function (t) { return f.measure === 'valid' ? t.valT : t.penT; } }] : []).concat(m.depts.map(function (d, i) {
      return { id: 'd' + i, label: d.name + (f.measure === 'total' ? '' : scopeSuffix(f.measure)), num: true, hl: f.dept === i, get: function (t) { return (f.measure === 'open' ? t.opn : f.measure === 'valid' ? t.val : f.measure === 'pending' ? t.pen : t.tot)[i]; } };
    }));
    el.appendChild(dlBar('teams'));
    var ua = rows.filter(function (r) { return r.unattr; })[0];
    if (ua) {
      var uv = f.measure === 'open' ? ua.open : f.measure === 'valid' ? ua.valT : f.measure === 'pending' ? ua.penT : ua.total;
      var rc = {}; (m.unattr || []).forEach(function (u) { rc[u.reason] = (rc[u.reason] || 0) + 1; });
      el.appendChild(h('div', { class: 'alert warn', id: 'unattrNote', text: 'Unattributed: ' + fmt(uv) + ' fault record(s) (' + scopeText(f.measure) + ') of transferred employees cannot be given to a Team Leader — ' + (Object.keys(rc).length ? Object.keys(rc).map(function (k) { return k + ': ' + rc[k]; }).join(' · ') + ' (all scopes, no filters)' : 'see Data Quality & Reconciliation') + '. They stay in the employee and department totals and are listed in Data Quality & Reconciliation.' }));
    }
    var t = buildTable({
      cols: cols, rows: rows, sort: sortFor('teams'), pageKey: 'teams', onBuilt: function (c) { state.cap.teams = c; },
      onSort: function (id) { toggleSort('teams', id); },
      onRow: function (r) { state.f.tl = r.key; state.f.agent = ''; state.page.agents = 0; setTab('agents'); refresh(); },
      footer: function (c, i) { if (i === 0) return 'Total (' + rows.filter(function (r) { return !r.unattr; }).length + ' TL' + (ua ? ' + Unattributed' : '') + ')'; if (!c.num) return ''; var s = 0; rows.forEach(function (r) { var x = c.get(r); if (x !== null) s += x; }); return s; }
    });
    t.forEach(function (x) { el.appendChild(x); });
  }

  // ------------------------------------------------------------------ تبويب السجلات
  var COMPACT = /^(id|ticket_number|ticket_id|ticket_type|serial|reference|reason|sub_reason|complaint_reason|comment|error_comment|status|evalidation_status|validation_status|added_by|added_on|last_edit_by|last_edit_on|sla_status|mistaken_user|mistaken|mistaken_cca|creator|supporter|cca_leader|cca_group)$/i;

  function recordCols(d, rowsIdx) {
    var pc = prefCols(d); if (pc) return pc;   // user-selected columns (Show All Sheet Columns), source order
    var cols = [];
    d.headers.forEach(function (hd, c) {
      if (!hd) return;
      var n = A.norm(hd);
      if (n === 'agent name' || n === 'tl') return; // lookup (VLOOKUP) columns — roster data is shown instead
      if (!state.recAll && !COMPACT.test(hd)) return;
      var any = false;
      for (var i = 0; i < rowsIdx.length; i++) if (d.data[rowsIdx[i].row][c] != null) { any = true; break; }
      if (any || c === d.keyCol) cols.push(c);
    });
    return cols;
  }

  function renderRecords() {
    var el = $('tab-records'); el.textContent = '';
    state.cap.records = [];
    el.appendChild(dlBar('records'));
    var m = state.model, f = state.f, agents = state.view.shown;
    var counts = m.depts.map(function (d) { var n = 0; agents.forEach(function (a) { if (d.byAgent) n += scopedRows(d, a).length; }); return n; });
    var head = h('div', { class: 'chips' });
    m.depts.forEach(function (d, i) {
      head.appendChild(h('button', { class: 'btn sm' + (f.dept === i ? ' primary' : ''), disabled: !d.sheetName, onclick: function () { f.dept = i; state.page.records = 0; refresh(); } }, d.name + ' (' + fmt(counts[i]) + ')'));
    });
    head.appendChild(h('button', { class: 'btn sm', id: 'btnColumns', title: 'Choose which source columns are shown in the record tables', onclick: function () { openColumnSelector(); } }, 'Show All Sheet Columns'));
    head.appendChild(h('button', { class: 'btn sm', id: 'btnSpecial', title: 'Prepare a report for the highlighted ticket (optional)', onclick: function () { openSpecialExport(); } }, 'Special Export'));
    head.appendChild(h('span', { class: 'cur-ticket', id: 'curTicket' }));
    updateCurrentLabel();
    el.appendChild(head);
    if (!agents.length) {
      el.appendChild(h('div', { class: 'empty', text: 'No employees match the current filters, so there are no records to display.' }));
      return;
    }
    var depts = f.dept >= 0 ? [f.dept] : m.depts.map(function (d, i) { return i; });
    var shownAny = false;
    // وضع "كل الموظفين": نفس منطق الموظف الواحد، لكن recordsByErrorType يجمع سجلات كل الموظفين الظاهرين
    if (f.dept < 0 && f.agent === '' && agents.length === m.stats.employees) {
      var outside = 0; m.depts.forEach(function (d) { if (d.sheetName && d.unmatchedRows) outside += d.unmatchedRows; });
      if (outside) el.appendChild(h('div', { class: 'note', text: 'Note: ' + fmt(outside) + ' record(s) in the department sheets do not belong to any employee in sheet "' + m.rosterSheet + '" (not shown here and not assigned to anyone — each one is listed in Data Quality & Reconciliation).' }));
    }
    recordsByErrorType(agents, depts).forEach(function (sec) {
      var di = sec.di, d = sec.d, recs = sec.recs;
      if (sec.noSheet) { if (f.dept >= 0) el.appendChild(h('div', { class: 'alert warn', text: 'Department ' + d.name + ' has no detail sheet — only the counts are available; no details are invented.' })); return; }
      if (!recs.length) { if (f.dept >= 0) el.appendChild(h('div', { class: 'empty', text: 'No records in ' + d.name + ' for the current filters.' })); return; }
      shownAny = true;
      var cs = recordCols(d, recs), tkCol = colMap(d).ticket;
      var cols = [
        { id: 'agent', label: 'Employee', get: function (r) { return r.a.name; }, sticky: true },
        { id: 'tl', label: 'TL', get: function (r) { return r.a.tlLabel; } }
      ].concat(cs.map(function (c) {
        return { id: 'c' + c, copy: c === tkCol, label: d.headers[c], get: function (r) { var v = d.data[r.row][c]; return v === undefined ? null : v; }, num: false };
      }));
      var secCap = null;
      el.appendChild(h('div', { class: 'sec' }, d.name + ' — ' + fmt(recs.length) + ' record(s)  (sheet: ' + d.sheetName + ', matched by column "' + d.keyHeader + '")  ',
        h('button', { class: 'btn sm sec-dl', 'data-dept': di, title: 'Download only this fault type', onclick: function () { downloadRecordSection(secCap); } }, '⬇ Download')));
      var key = 'records' + di;
      state.sort[key] = state.sort[key] || { id: null, dir: 'desc' };
      var multi = depts.length > 1;
      if (multi) { // عدة أقسام: نعرض حتى 300 سجل لكل قسم بدون صفحات (التصدير والزر "عرض كل السجلات" يشملان الكل)
        var tt = buildTable({ cols: cols, rows: recs, limit: 300, rowId: function (r) { return recId(d, r); }, onPick: function (r, rid, ev) { rowClick(di, r, rid, ev); }, onOpen: function (r, rid) { rowDbl(di, r, rid); }, onBuilt: function (c) { c.name = d.name; c.d = d; secCap = c; state.cap.records.push(c); }, sort: state.sort[key], pageKey: key, onSort: function (id) { var s = state.sort[key]; state.sort[key] = { id: id, dir: s.id === id && s.dir === 'asc' ? 'desc' : 'asc' }; renderRecords(); } });
        el.appendChild(tt[0]);
        if (recs.length > 300) el.appendChild(h('div', { class: 'note' }, 'Showing only the first 300 of ' + fmt(recs.length) + ' records; the download includes all. ',
          h('button', { class: 'btn sm', onclick: function () { f.dept = di; state.page.records = 0; refresh(); } }, 'Show all ' + d.name + ' records')));
      } else {
        var t2 = buildTable({ cols: cols, rows: recs, rowId: function (r) { return recId(d, r); }, onPick: function (r, rid, ev) { rowClick(di, r, rid, ev); }, onOpen: function (r, rid) { rowDbl(di, r, rid); }, onBuilt: function (c) { c.name = d.name; c.d = d; secCap = c; state.cap.records.push(c); }, sort: state.sort[key], pageKey: 'records', onSort: function (id) { var s = state.sort[key]; state.sort[key] = { id: id, dir: s.id === id && s.dir === 'asc' ? 'desc' : 'asc' }; state.page.records = 0; renderRecords(); } });
        t2.forEach(function (x) { el.appendChild(x); });
      }
    });
    if (!shownAny && f.dept < 0) el.appendChild(h('div', { class: 'empty', text: f.agent !== '' || agents.length === 1 ? 'No detail records for this employee.' : 'No detail records for the employees currently shown.' }));
  }

  /* نقطة الدخول (Entry point) لتجميع سجلات الأخطاء حسب نوع الخطأ (= القسم/شيت السجلات).
   * نفس الدالة تخدم: موظف واحد، أو مجموعة موظفين، أو "كل الموظفين" — الفرق الوحيد هو قائمة agents.
   * الناتج: [{ di, d, recs:[{a,row}], noSheet }] بنفس ترتيب أقسام شيت الموظفين.
   * قيم ناقصة: قسم بلا شيت → noSheet=true (لا تفاصيل تُختلق)؛ قسم بلا سجلات → recs فارغة؛ كل سجل يُحسب مرة واحدة فقط لموظفه (مفتاح الربط). */
  function recordsByErrorType(agents, deptIdxs) {
    var m = state.model;
    return deptIdxs.map(function (di) {
      var d = m.depts[di];
      if (!d.sheetName || !d.byAgent) return { di: di, d: d, recs: [], noSheet: true };
      var recs = [];
      rawRows(agents).forEach(function (a) { scopedRows(d, a).forEach(function (ri) { recs.push({ a: a, row: ri }); }); });   // each record sits on exactly one roster row: its Team Leader row, or Unattributed
      return { di: di, d: d, recs: recs, noSheet: false };
    });
  }
  async function downloadRecordSection(cap) {
    try {
      if (!cap) throw new Error('There is no data for this type.');
      var info = tabInfo('records', cap.rows.length, true);
      info.rows.splice(6, 0, [{ v: 'Error type (department)', s: 'bold' }, cap.name]);
      var blob = await XWriter.build({ sheets: [info, captureToSheet('Records - ' + cap.name, cap)] });
      var fname = 'Faulty_Records_' + safeName(scopeName()) + '_' + safeName(cap.name) + '_' + stamp().file + '.xlsx';
      download(blob, fname); msg('Downloaded "' + cap.name + '" records (' + fmt(cap.rows.length) + ' records) → ' + fname, 'ok');
    } catch (e) { msg('Download failed: ' + (e && e.message ? e.message : e), 'err'); }
  }

  // ------------------------------------------------------------------ تبويب المطابقة وجودة البيانات
  function sheetHeaders(name) {
    var s = null; state.wb.sheets.forEach(function (x) { if (x.name === name) s = x; });
    if (!s) return [];
    for (var r = 0; r < Math.min(10, s.rows.length); r++) {
      var row = s.rows[r]; if (!row) continue;
      var n = 0; for (var c = 0; c < row.length; c++) if (row[c] != null) n++;
      if (n >= 3) { var out = []; for (var k = 0; k < row.length; k++) out[k] = A.clean(row[k]); return out; }
    }
    return [];
  }
  function colSelect(headers, cur, allowNone) {
    var s = h('select');
    if (allowNone) s.appendChild(h('option', { value: '', text: '(none)' }));
    headers.forEach(function (x, i) { if (x) s.appendChild(h('option', { value: i, text: x + '  [' + colLetter(i) + ']' })); });
    s.value = cur >= 0 ? String(cur) : '';
    return s;
  }
  function colLetter(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }

  // ---- Phase 1: تسميات أنواع المشاكل + جدول ربط الأقسام + قائمة السجلات المُعلَّمة (قابلة للتتبع)
  var ISSUE_LABEL = { error_cell: 'Excel error cell', precision_lost: 'Precision lost (> 2^53)', precision_risk: 'Precision risk (16+ digits)', duplicate_ticket: 'Duplicate ticket candidate', id_whitespace: 'ID whitespace / invisible chars', mixed_id_type: 'Informational: mixed text/number ID (review flag)' };
  var LEVEL_LABEL = { warn: 'Warning', info: 'Informational', error: 'Error' };
  /** How each flagged type is classified and whether it may be used for matching / duplicate detection */
  var ISSUE_CLASS = {
    duplicate_ticket: { group: 'Confirmed duplicate candidates', use: 'Candidate list only (same ticket reference + same employee, in the same sheet). Never merged or deleted.' },
    precision_lost: { group: 'Precision Lost (uncertain)', use: 'Never used for duplicate detection, merging or record identification. Original value cannot be recovered.' },
    precision_risk: { group: 'Precision risk (uncertain)', use: 'Never used for matching or identification; digits beyond 15 may already be altered in the source.' },
    error_cell: { group: 'Excel error cells', use: 'Preserved as found; not converted to zero or blank.' },
    id_whitespace: { group: 'ID whitespace / invisible characters', use: 'Flag only; nothing trimmed, merged or reassigned.' },
    mixed_id_type: { group: 'Informational review flags', use: 'Informational only — not an error. Values unchanged pending business confirmation.' }
  };
  var OUT_REASON = { not_in_roster: 'Employee key not found in the roster', blank: 'Employee key is blank' };
  var HOW_LABEL = { name: 'Same name (automatic)', alias: 'Approved alias', manual: 'Manual override', none: 'No sheet' };
  function mappingStatusText(mp) {
    if (mp.status === 'accepted') return 'ACCEPTED — all ' + fmt(mp.validation.agents) + ' employees reconcile (Total and Open)';
    if (mp.status === 'rejected') return 'REJECTED — ' + mp.reason;
    if (mp.status === 'manual') return 'Manual — result: ' + mp.state;
    if (mp.status === 'by-name') return mp.state === 'empty' ? 'Empty sheet (no records)' : (mp.state === 'ok' ? 'Reconciled' : mp.state);
    return 'Not mapped';
  }
  function renderMappingBlock(el, m) {
    el.appendChild(h('div', { class: 'sec', text: '3b) Department → sheet mapping validation' }));
    el.appendChild(h('div', { class: 'note', text: 'Every department is tied to a records sheet either by identical name, by an explicitly approved alias (OMS → SLS), or by your manual choice above. An alias is applied only when ALL employee Total and Open counts reconcile with the roster; otherwise it is rejected and shown here — it is never forced.' }));
    var rows = (m.mappings || []).map(function (mp) {
      var v = mp.validation || {};
      var cls = mp.status === 'rejected' ? 'warn' : (mp.status === 'accepted' ? 'ok' : 'mut');
      return h('tr', null,
        h('td', { text: mp.dept }),
        h('td', { class: 'ltr', text: mp.sheet || '(none)' }),
        h('td', { text: (HOW_LABEL[mp.how] || mp.how) + (mp.alias ? ': ' + mp.alias : '') }),
        h('td', { class: 'ltr', text: v.keyHeader || '' }),
        h('td', { class: 'num', text: v.agents ? fmt(v.agentsTotalOk) + ' / ' + fmt(v.agents) : '—' }),
        h('td', { class: 'num', text: v.agents ? fmt(v.agentsOpenOk) + ' / ' + fmt(v.agents) : '—' }),
        h('td', { class: 'num', text: v.storedSum === null || v.storedSum === undefined ? '—' : fmt(v.storedSum) + ' / ' + fmt(v.computedSum) }),
        h('td', { class: 'num', text: v.storedOpenSum === null || v.storedOpenSum === undefined ? '—' : fmt(v.storedOpenSum) + ' / ' + fmt(v.computedOpenSum) }),
        h('td', null, h('span', { class: 'pill ' + cls, text: mappingStatusText(mp) })));
    });
    el.appendChild(h('div', { class: 'tbl-wrap' }, h('table', null,
      h('thead', null, h('tr', null, ['Department', 'Records sheet', 'How mapped', 'Match column', 'Employees reconciled (Total)', 'Employees reconciled (Open)', 'Total: file / computed', 'Open: file / computed', 'Validation result'].map(function (x) { return h('th', { text: x }); }))),
      h('tbody', null, rows))));
  }
  function renderIssues(el, m) {
    var issues = m.issues || [];
    el.appendChild(h('div', { class: 'sec', text: '6) Flagged records — source workbook, sheet, row, original value, issue type' }));
    el.appendChild(h('div', { class: 'note', text: 'Every flagged item below is shown exactly as found in the source; nothing is trimmed, merged, deleted, reassigned or reconstructed. Row = Excel row number in the source sheet. Confirmed duplicate candidates, precision-damaged (uncertain) values and informational review flags are kept in separate classes. The whole list is included in this tab\'s Excel download.' }));
    var counts = {}; issues.forEach(function (i) { counts[i.type] = (counts[i.type] || 0) + 1; });
    // classification summary
    var srows = Object.keys(ISSUE_LABEL).filter(function (t) { return counts[t]; }).map(function (t) {
      var lv = (issues.filter(function (i) { return i.type === t; })[0] || {}).level;
      return h('tr', { 'data-type': t }, h('td', { text: ISSUE_CLASS[t].group }), h('td', { text: ISSUE_LABEL[t] }), h('td', { class: 'num', text: fmt(counts[t]) }), h('td', null, h('span', { class: 'pill ' + (lv === 'info' ? 'info' : 'warn'), text: LEVEL_LABEL[lv] || lv })), h('td', { text: ISSUE_CLASS[t].use }));
    });
    if (srows.length) el.appendChild(h('div', { class: 'tbl-wrap', id: 'issueClasses' }, h('table', null, h('thead', null, h('tr', null, ['Class', 'Issue type', 'Count', 'Level', 'How it is treated'].map(function (x) { return h('th', { text: x }); }))), h('tbody', null, srows))));
    var sel = state.issueType || '';
    var chips = h('div', { class: 'grp', style: 'margin:6px 0;display:flex;gap:6px;flex-wrap:wrap' });
    chips.appendChild(h('button', { class: 'btn sm' + (sel === '' ? ' primary' : ''), onclick: function () { state.issueType = ''; state.page.issues = 0; renderActiveTab(); } }, 'All (' + fmt(issues.length) + ')'));
    Object.keys(ISSUE_LABEL).forEach(function (t) {
      if (!counts[t]) return;
      chips.appendChild(h('button', { class: 'btn sm' + (sel === t ? ' primary' : ''), 'data-type': t, onclick: function () { state.issueType = t; state.page.issues = 0; renderActiveTab(); } }, ISSUE_LABEL[t] + ' (' + fmt(counts[t]) + ')'));
    });
    el.appendChild(chips);
    if (!issues.length) { el.appendChild(h('div', { class: 'alert ok', text: 'No flagged records.' })); return; }
    var rows = sel ? issues.filter(function (i) { return i.type === sel; }) : issues;
    var cols = [
      { id: 'workbook', label: 'Workbook', get: function (r) { return r.workbook; } },
      { id: 'sheet', label: 'Sheet', get: function (r) { return r.sheet; } },
      { id: 'row', label: 'Row', get: function (r) { return r.row; } },
      { id: 'col', label: 'Column', get: function (r) { return (r.col ? '[' + r.col + '] ' : '') + r.header; } },
      { id: 'original', label: 'Original value', get: function (r) { return r.original; } },
      { id: 'type', label: 'Issue type', get: function (r) { return ISSUE_LABEL[r.type] || r.type; } },
      { id: 'level', label: 'Level', get: function (r) { return LEVEL_LABEL[r.level] || r.level; } },
      { id: 'dept', label: 'Department', get: function (r) { return r.dept || ''; } },
      { id: 'detail', label: 'Details', get: function (r) { return r.detail; } }
    ];
    buildTable({ cols: cols, rows: rows, sort: state.sort.issues || { id: 'sheet', dir: 'asc' }, onSort: function (id) { toggleSort('issues', id); }, pageKey: 'issues' }).forEach(function (n) { el.appendChild(n); });
  }

  // ---- Carry-forward: every record whose employee key is not in the roster, listed individually (never assigned to anyone)
  // ---- Reconciliation helpers for the transfer / unattributed / outside-roster reports
  function dName(m, name) { for (var i = 0; i < m.depts.length; i++) if (m.depts[i].name === name) return m.depts[i]; return null; }
  function srcIndex(d) { if (!d._srcIdx) { var mp = {}; (d.data || []).forEach(function (r, i) { mp[r.__src] = i; }); d._srcIdx = mp; } return d._srcIdx; }
  function origCols(d) { var c = []; (d.headers || []).forEach(function (hd, i) { if (hd !== null && hd !== undefined && String(hd) !== '') c.push(i); }); return c; }
  function alnum(x) { return String(x).toLowerCase().replace(/[^a-z0-9]/g, ''); }
  /** Outside-roster records whose key differs from a roster key ONLY by punctuation/case-insensitive characters — reported for manual verification, never merged. */
  function nearMatches(m) {
    var norm = {}; m.agents.forEach(function (a) { if (a.virtual) return; var k = alnum(a.bss); if (k && !norm[k]) norm[k] = a; });
    var out = [];
    (m.outside || []).forEach(function (r) {
      if (r.reason !== 'not_in_roster') return;
      var a = norm[alnum(r.key)]; if (!a || String(a.bss).toLowerCase() === String(r.key).toLowerCase()) return;
      out.push({ dept: r.dept, sheet: r.sheet, row: r.row, key: r.keyVisible || r.key, candidate: a.bss, name: a.name });
    });
    return out;
  }
  function transferRows(m) {
    return (m.transfers || []).map(function (t) {
      var per = t.periods.map(function (p) { return p.tl + ' (' + (p.valid ? A.isoOf(p.start) + ' → ' + A.isoOf(p.end) : 'invalid period') + ')'; }).join('; ');
      var cnt = t.rows.map(function (i) { var a = m.agents[i]; return a.tl + ': ' + fmt(A.agentValue(a, -1, 'total')); });
      return { t: t, name: t.name, bss: t.bss, periods: per, counts: cnt.join('; '), unattr: t.unattributed, status: t.status === 'ok' ? 'Validated' : 'Exception', problems: t.problems.join(' / ') };
    });
  }
  function reconRows(m) {
    return m.depts.map(function (d, di) {
      var linked = 0, ua = 0;
      m.agents.forEach(function (a) { var l = d.byAgent && d.byAgent[a.i]; if (l) { linked += l.length; if (a.virtual) ua += l.length; } });
      var out = (m.outside || []).filter(function (r) { return r.dept === d.name; }).length;
      var n = d.sheetName ? d.nrows : null;
      return { dept: d.name, sheet: d.sheetName || '(none)', records: n, linked: d.sheetName ? linked : null, tl: d.sheetName ? linked - ua : null, unattr: d.sheetName ? ua : null, outside: d.sheetName ? out : null, ok: d.sheetName ? (linked + out === n) : null };
    });
  }

  function renderTransfers(el, m) {
    var tr = transferRows(m), exc = tr.filter(function (x) { return x.status === 'Exception'; }).length;
    el.appendChild(h('div', { class: 'sec', id: 'transferSec', text: '8) Transferred employees — assignment periods and historical Team Leader attribution' }));
    if (!tr.length) { el.appendChild(h('div', { class: 'alert ok', text: 'No employee appears on more than one roster row.' })); }
    else {
      el.appendChild(h('div', { class: 'note', id: 'transferNote', text: fmt(tr.length) + ' employee(s) appear on more than one roster row: ' + fmt(tr.length - exc) + ' validated (exactly two valid, non-overlapping Start/End periods), ' + fmt(exc) + ' exception(s). Each fault goes to the Team Leader whose inclusive period contains its added_on date; otherwise it is Unattributed. Start/End Date are used for these employees only.' }));
      var cols = [{ id: 'name', label: 'Employee', get: function (r) { return r.name; } }, { id: 'bss', label: 'BSS USER', get: function (r) { return r.bss; } }, { id: 'periods', label: 'Assignment periods (TL, Start → End)', get: function (r) { return r.periods; } },
        { id: 'counts', label: 'Faults per Team Leader (All)', get: function (r) { return r.counts; } }, { id: 'unattr', label: 'Unattributed', num: true, get: function (r) { return r.unattr; } }, { id: 'status', label: 'Validation', get: function (r) { return r.status; } }, { id: 'problems', label: 'Exception details', get: function (r) { return r.problems; } }];
      buildTable({ cols: cols, rows: tr, sort: state.sort.transfers || { id: 'name', dir: 'asc' }, onSort: function (id) { var s0 = state.sort.transfers || { id: 'name', dir: 'asc' }; state.sort.transfers = { id: id, dir: s0.id === id && s0.dir === 'asc' ? 'desc' : 'asc' }; state.page.transfers = 0; renderActiveTab(); }, pageKey: 'transfers' }).forEach(function (n) { el.appendChild(n); });
    }
    var ua = m.unattr || [];
    el.appendChild(h('div', { class: 'sec', id: 'unattrSec', text: '9) Unattributed fault records of transferred employees (' + fmt(ua.length) + ')' }));
    if (!ua.length) el.appendChild(h('div', { class: 'alert ok', text: 'Every fault of a transferred employee falls inside exactly one assignment period.' }));
    else {
      var rc = {}; ua.forEach(function (u) { rc[u.reason] = (rc[u.reason] || 0) + 1; });
      el.appendChild(h('div', { class: 'note', id: 'unattrCounts', text: Object.keys(rc).map(function (k) { return k + ': ' + rc[k]; }).join(' · ') + '. They are counted in the employee and department totals but belong to no Team Leader.' }));
      var uc = [{ id: 'dept', label: 'Department', get: function (r) { return r.dept; } }, { id: 'sheet', label: 'Source sheet', get: function (r) { return r.sheet; } }, { id: 'row', label: 'Source row', num: true, get: function (r) { return r.row; } },
        { id: 'name', label: 'Employee', get: function (r) { return r.name; } }, { id: 'key', label: 'BSS USER', get: function (r) { return r.key; } }, { id: 'raw', label: 'added_on (original)', get: function (r) { return r.rawDate; } }, { id: 'day', label: 'Fault date', get: function (r) { return r.day || ''; } },
        { id: 'reason', label: 'Reason', get: function (r) { return r.reason; } }, { id: 'periods', label: 'Assignment periods', get: function (r) { return r.periods; } }];
      buildTable({ cols: uc, rows: ua, sort: state.sort.unattr || { id: 'dept', dir: 'asc' }, onSort: function (id) { var s0 = state.sort.unattr || { id: 'dept', dir: 'asc' }; state.sort.unattr = { id: id, dir: s0.id === id && s0.dir === 'asc' ? 'desc' : 'asc' }; state.page.unattr = 0; renderActiveTab(); }, pageKey: 'unattr' }).forEach(function (n) { el.appendChild(n); });
    }
    var ps = m.preStart || [], nb = ps.filter(function (x) { return x.kind === 'before'; }).length;
    el.appendChild(h('div', { class: 'sec', id: 'preSec', text: '10) Records of non-transferred employees dated outside their own Start/End Date (' + fmt(ps.length) + ')' }));
    if (!ps.length) el.appendChild(h('div', { class: 'alert ok', text: 'No such records.' }));
    else {
      el.appendChild(h('div', { class: 'note', id: 'preCounts', text: fmt(nb) + ' dated before the Start Date · ' + fmt(ps.length - nb) + ' dated after the End Date. Reported only — their Team Leader assignment is unchanged.' }));
      var pc = [{ id: 'dept', label: 'Department', get: function (r) { return r.dept; } }, { id: 'row', label: 'Source row', num: true, get: function (r) { return r.row; } }, { id: 'name', label: 'Employee', get: function (r) { return r.name; } }, { id: 'key', label: 'BSS USER', get: function (r) { return r.key; } }, { id: 'tl', label: 'Team Leader (unchanged)', get: function (r) { return r.tl; } },
        { id: 'day', label: 'Fault date', get: function (r) { return r.day; } }, { id: 'start', label: 'Start Date', get: function (r) { return r.start; } }, { id: 'end', label: 'End Date', get: function (r) { return r.end; } }, { id: 'kind', label: 'Position', get: function (r) { return r.kind === 'before' ? 'Before Start Date' : 'After End Date'; } }];
      buildTable({ cols: pc, rows: ps, sort: state.sort.pre || { id: 'dept', dir: 'asc' }, onSort: function (id) { var s0 = state.sort.pre || { id: 'dept', dir: 'asc' }; state.sort.pre = { id: id, dir: s0.id === id && s0.dir === 'asc' ? 'desc' : 'asc' }; state.page.pre = 0; renderActiveTab(); }, pageKey: 'pre' }).forEach(function (n) { el.appendChild(n); });
    }
    var nm = nearMatches(m);
    el.appendChild(h('div', { class: 'sec', id: 'nearSec', text: '11) Employee IDs for manual verification (' + fmt(nm.length) + ' record(s))' }));
    if (!nm.length) el.appendChild(h('div', { class: 'alert ok', text: 'No outside-roster key differs from a roster key only by punctuation.' }));
    else {
      el.appendChild(h('div', { class: 'note', id: 'nearNote', text: 'These keys are NOT in the roster, but equal a roster key once punctuation is ignored. They are kept unmatched, not normalised and not merged — verify manually.' }));
      var nc = [{ id: 'dept', label: 'Department', get: function (r) { return r.dept; } }, { id: 'row', label: 'Source row', num: true, get: function (r) { return r.row; } }, { id: 'key', label: 'Key in the fault record', get: function (r) { return r.key; } }, { id: 'cand', label: 'Similar roster ID', get: function (r) { return r.candidate; } }, { id: 'name', label: 'Roster employee', get: function (r) { return r.name; } }];
      buildTable({ cols: nc, rows: nm, sort: state.sort.near || { id: 'dept', dir: 'asc' }, onSort: function (id) { var s0 = state.sort.near || { id: 'dept', dir: 'asc' }; state.sort.near = { id: id, dir: s0.id === id && s0.dir === 'asc' ? 'desc' : 'asc' }; state.page.near = 0; renderActiveTab(); }, pageKey: 'near' }).forEach(function (n) { el.appendChild(n); });
    }
    var rr = reconRows(m);
    el.appendChild(h('div', { class: 'sec', id: 'reconSec', text: '12) Source records vs. linked, Unattributed and outside-roster records' }));
    var rcn = [{ id: 'dept', label: 'Department', get: function (r) { return r.dept; } }, { id: 'sheet', label: 'Source sheet', get: function (r) { return r.sheet; } }, { id: 'records', label: 'Source records', num: true, get: function (r) { return r.records; } },
      { id: 'tl', label: 'Attributed to a Team Leader', num: true, get: function (r) { return r.tl; } }, { id: 'unattr', label: 'Unattributed', num: true, get: function (r) { return r.unattr; } }, { id: 'outside', label: 'Outside roster (assigned to nobody)', num: true, get: function (r) { return r.outside; } },
      { id: 'ok', label: 'Check', get: function (r) { return r.ok === null ? '—' : r.ok ? 'OK' : 'MISMATCH'; } }];
    buildTable({ cols: rcn, rows: rr, sort: state.sort.recon || { id: 'dept', dir: 'asc' }, onSort: function (id) { var s0 = state.sort.recon || { id: 'dept', dir: 'asc' }; state.sort.recon = { id: id, dir: s0.id === id && s0.dir === 'asc' ? 'desc' : 'asc' }; state.page.recon = 0; renderActiveTab(); }, pageKey: 'recon',
      footer: function (c, i) { if (i === 0) return 'Total'; if (!c.num) return ''; var s = 0; rr.forEach(function (r) { var x = c.get(r); if (x !== null) s += x; }); return s; } }).forEach(function (n) { el.appendChild(n); });
  }

  function renderOutside(el, m) {
    var all = m.outside || [];
    el.appendChild(h('div', { class: 'sec', id: 'outsideSec', text: '7) Records outside the roster — department, source sheet, row, original employee key, reason' }));
    el.appendChild(h('div', { class: 'note', text: 'These department-sheet records cannot be linked to any employee in the roster. They are listed here exactly as found and are NOT assigned to anyone, not counted for any employee and not merged. Row = Excel row number in the source sheet. The full list is included in this tab\'s Excel download.' }));
    var nIn = all.filter(function (r) { return r.reason === 'not_in_roster'; }).length, nBl = all.length - nIn;
    el.appendChild(h('div', { class: 'note', id: 'outsideCounts', text: fmt(all.length) + ' record(s) in total: ' + fmt(nIn) + ' with a key not found in the roster' + (nBl ? ', ' + fmt(nBl) + ' with a blank key' : '') + '.' }));
    if (!all.length) { el.appendChild(h('div', { class: 'alert ok', text: 'Every record in the department sheets is linked to a roster employee.' })); return; }
    var per = {}; all.forEach(function (r) { per[r.dept] = (per[r.dept] || 0) + 1; });
    var sel = state.outDept || '';
    var chips = h('div', { class: 'chips', id: 'outsideChips' });
    chips.appendChild(h('button', { class: 'btn sm' + (sel === '' ? ' primary' : ''), onclick: function () { state.outDept = ''; state.page.outside = 0; renderActiveTab(); } }, 'All (' + fmt(all.length) + ')'));
    Object.keys(per).forEach(function (dn) { chips.appendChild(h('button', { class: 'btn sm' + (sel === dn ? ' primary' : ''), onclick: function () { state.outDept = dn; state.page.outside = 0; renderActiveTab(); } }, dn + ' (' + fmt(per[dn]) + ')')); });
    el.appendChild(chips);
    var rows = sel ? all.filter(function (r) { return r.dept === sel; }) : all;
    var cols = [
      { id: 'dept', label: 'Department', get: function (r) { return r.dept; } },
      { id: 'sheet', label: 'Source sheet', get: function (r) { return r.sheet; } },
      { id: 'row', label: 'Source row', num: true, get: function (r) { return r.row; } },
      { id: 'khdr', label: 'Key column', get: function (r) { return r.keyHeader; } },
      { id: 'key', label: 'Original employee key', get: function (r) { return r.reason === 'blank' ? '' : (r.keyVisible || r.key); } },
      { id: 'reason', label: 'Unmatched reason', get: function (r) { return OUT_REASON[r.reason] || r.reason; } },
      { id: 'assigned', label: 'Assigned to', get: function () { return 'Nobody'; } }
    ];
    buildTable({ cols: cols, rows: rows, sort: state.sort.outside || { id: 'dept', dir: 'asc' }, onSort: function (id) { var s0 = state.sort.outside || { id: 'dept', dir: 'asc' }; state.sort.outside = { id: id, dir: s0.id === id && s0.dir === 'asc' ? 'desc' : 'asc' }; state.page.outside = 0; renderActiveTab(); }, pageKey: 'outside' }).forEach(function (n) { el.appendChild(n); });
  }

  function renderDQ() {
    var el = $('tab-dq'); el.textContent = '';
    el.appendChild(dlBar('dq'));
    var m = state.model;
    // 1) الشيتات
    el.appendChild(h('div', { class: 'sec', text: '1) Sheets found in the file' }));
    var roleName = { roster: 'Roster sheet (hierarchy + counters)', dept: 'Department records sheet', ignored: 'Ignored (summary / pivot / helper)', orphan: 'Looks like a fault sheet — unused' };
    var rosterNames = state.wb.sheets.map(function (s) { return s.name; });
    var t1 = h('table', null, h('thead', null, h('tr', null, ['Sheet', 'Rows', 'Role'].map(function (x) { return h('th', { text: x }); }))),
      h('tbody', null, (m.sheetsInfo && m.sheetsInfo.length ? m.sheetsInfo : state.wb.sheets.map(function (s) { return { name: s.name, rows: s.rows.length, role: 'ignored' }; })).map(function (s) {
        return h('tr', null, h('td', { class: 'ltr', text: s.name }), h('td', { class: 'num', text: fmt(s.rows) }), h('td', { text: roleName[s.role] || s.role }));
      })));
    el.appendChild(h('div', { class: 'tbl-wrap' }, t1));

    // 2) ربط شيت الموظفين
    el.appendChild(h('div', { class: 'sec', text: '2) Roster sheet column mapping' }));
    var rsSel = h('select');
    rosterNames.forEach(function (n) { rsSel.appendChild(h('option', { value: n, text: n })); });
    rsSel.value = m.rosterSheet || (A.detectRoster(state.wb) ? A.detectRoster(state.wb).sheet.name : rosterNames[0]);
    var rosterHeaders = sheetHeaders(rsSel.value);
    var fieldSel = {};
    var rosterBox = h('div', { class: 'map' });
    function drawRoster() {
      rosterBox.textContent = '';
      var hs = sheetHeaders(rsSel.value);
      var cur = (m.rosterSheet === rsSel.value && m.rosterCols) ? m.rosterCols : {};
      var tbl = h('table'); var tb = h('tbody');
      A.ROSTER_FIELDS.forEach(function (fd) {
        var guess = cur[fd.id] !== undefined ? cur[fd.id] : -1;
        if (guess < 0) { hs.forEach(function (x, i) { if (guess < 0 && fd.labels.indexOf(A.norm(x)) >= 0) guess = i; }); }
        var s = colSelect(hs, guess, true); fieldSel[fd.id] = { el: s, init: guess };
        tb.appendChild(h('tr', null, h('td', { text: fd.ar + (fd.required ? ' *' : '') }), h('td', null, s)));
      });
      tbl.appendChild(tb); rosterBox.appendChild(tbl);
    }
    rsSel.addEventListener('change', drawRoster);
    drawRoster();
    el.appendChild(h('div', { class: 'note', text: 'Columns are detected automatically from the headers. Change them here only if detection is wrong or incomplete (* required).' }));
    el.appendChild(h('div', null, h('label', { text: 'Roster sheet: ' }), rsSel));
    el.appendChild(rosterBox);

    // 3) الأقسام والمطابقة
    var deptSel = {};
    if (!m.error) {
      el.appendChild(h('div', { class: 'sec', text: '3) Departments: mapping and reconciliation with the original numbers' }));
      el.appendChild(h('div', { class: 'note', text: 'Match column = the column in the department sheet that holds the employee ID (BSS USER). Its name differs from sheet to sheet, so the app tests every column and picks the one that reproduces the roster numbers exactly. Status column = the column "Open" is counted from.' }));
      var rowsT = m.depts.map(function (d, di) {
        var shSel = h('select'); shSel.appendChild(h('option', { value: '', text: '(none)' }));
        rosterNames.forEach(function (n) { if (n !== m.rosterSheet) shSel.appendChild(h('option', { value: n, text: n })); });
        shSel.value = d.sheetName || '';
        var hs = d.sheetName ? sheetHeaders(d.sheetName) : [];
        var kSel = colSelect(hs, d.keyCol === undefined ? -1 : d.keyCol, true), sSel = colSelect(hs, d.statusCol === undefined ? -1 : d.statusCol, true);
        deptSel[d.name] = { sh: shSel, k: kSel, s: sSel, init: { sh: d.sheetName || '', k: d.keyCol === undefined ? -1 : d.keyCol, s: d.statusCol === undefined ? -1 : d.statusCol } };
        var pill = d.state === 'ok' ? h('span', { class: 'pill ok', text: 'Match 100%' }) : d.state === 'warn' ? h('span', { class: 'pill warn', text: 'Difference' }) : d.state === 'unverified' ? h('span', { class: 'pill mut', text: 'Unverified' }) : d.state === 'empty' ? h('span', { class: 'pill mut', text: 'Empty' }) : h('span', { class: 'pill err', text: d.state === 'nosheet' ? 'No sheet' : 'No key column' });
        return h('tr', null,
          h('td', { text: d.name }), h('td', null, shSel), h('td', null, kSel), h('td', null, sSel),
          h('td', { class: 'num', text: fmt(d.nrows) }),
          h('td', { class: 'num', text: d.state === 'nosheet' || d.state === 'nokey' ? '—' : fmt(d.storedSum) + ' / ' + fmt(d.computedSum) }),
          h('td', { class: 'num', text: d.state === 'nosheet' || d.state === 'nokey' ? '—' : fmt(d.storedOpenSum) + ' / ' + fmt(d.computedOpenSum) }),
          h('td', { class: 'num', text: d.state === 'nosheet' || d.state === 'nokey' ? '—' : fmt(d.agentsTotalOk) + ' / ' + fmt(m.stats.agents) }),
          h('td', { class: 'num', text: d.state === 'nosheet' || d.state === 'nokey' ? '—' : fmt(d.unmatchedRows) }),
          h('td', null, pill));
      });
      el.appendChild(h('div', { class: 'tbl-wrap map' }, h('table', null,
        h('thead', null, h('tr', null, ['Department', 'Records sheet', 'Match column (employee)', 'Status column (Open)', 'Records', 'Total: file / computed', 'Open: file / computed', 'Employees matched', 'Records outside roster', 'Result'].map(function (x) { return h('th', { text: x }); }))),
        h('tbody', null, rowsT))));
      // تغيير شيت القسم يحدّث قائمة الأعمدة
      Object.keys(deptSel).forEach(function (nm) {
        var o = deptSel[nm];
        o.sh.addEventListener('change', function () {
          var hs = sheetHeaders(o.sh.value);
          [o.k, o.s].forEach(function (sel) { sel.textContent = ''; sel.appendChild(h('option', { value: '', text: '(none)' })); hs.forEach(function (x, i) { if (x) sel.appendChild(h('option', { value: i, text: x + '  [' + colLetter(i) + ']' })); }); });
        });
      });
    }
    if (!m.error) renderMappingBlock(el, m);
    el.appendChild(h('div', { style: 'margin:10px 0' }, h('button', { class: 'btn primary', onclick: applyMapping }, 'Apply mapping and re-analyse'), ' ',
      h('button', { class: 'btn', onclick: function () { reanalyze({}); } }, 'Back to automatic detection')));

    function applyMapping() {
      var ov = { rosterSheet: rsSel.value, rosterCols: {}, depts: {} };
      Object.keys(fieldSel).forEach(function (id) { var v = fieldSel[id].el.value; if (v !== '') ov.rosterCols[id] = Number(v); else ov.rosterCols[id] = -1; });
      Object.keys(deptSel).forEach(function (nm) {
        var o = deptSel[nm], e = {};
        if (o.sh.value !== o.init.sh) e.sheet = o.sh.value;
        if (o.sh.value === o.init.sh && o.k.value !== (o.init.k >= 0 ? String(o.init.k) : '')) e.keyCol = o.k.value === '' ? -1 : Number(o.k.value);
        if (o.sh.value === o.init.sh && o.s.value !== (o.init.s >= 0 ? String(o.init.s) : '')) e.statusCol = o.s.value === '' ? -1 : Number(o.s.value);
        if (o.sh.value !== o.init.sh) { if (o.k.value !== '') e.keyCol = Number(o.k.value); if (o.s.value !== '') e.statusCol = Number(o.s.value); }
        if (Object.keys(e).length) ov.depts[nm] = e;
      });
      reanalyze(ov);
    }

    // 4) ملاحظات جودة البيانات
    if (!m.error) {
      el.appendChild(h('div', { class: 'sec', text: '4) Data quality notes and differences found' }));
      if (!m.dq.length) el.appendChild(h('div', { class: 'alert ok', text: 'No notes.' }));
      m.dq.forEach(function (x) {
        el.appendChild(h('div', { class: 'dq-item ' + x.level }, h('div', { class: 't', text: x.title + (x.count ? '  —  ' + fmt(x.count) : '') }), h('div', { class: 'd', text: x.detail || '' })));
      });
      if (m.warnings.length) m.warnings.forEach(function (w) { el.appendChild(h('div', { class: 'alert warn', text: w })); });
      el.appendChild(h('div', { class: 'sec', text: '5) Assumptions used' }));
      el.appendChild(h('div', { class: 'note' },
        h('div', { text: '• Displayed numbers are the original values stored in the roster sheet (COUNTIF results in the file); they are not redefined. They are verified by recounting from the records.' }),
        h('div', { text: '• Employee-ID matching is case-insensitive (like Excel COUNTIF) and does not trim spaces.' }),
        h('div', { text: '• "Open" = a record whose status column value is Open. "Total" = all records (regardless of validation status).' }),
        h('div', { text: '• Department records whose employee key is not in the roster are assigned to nobody (nothing is invented) and are listed under "Records outside the roster".' }),
        h('div', { text: '• An empty value is shown as "—" and excluded from totals; a genuine zero is shown as 0.' })));
      renderIssues(el, m);
      renderOutside(el, m);
      renderTransfers(el, m);
    }
  }

  // ------------------------------------------------------------------ نافذة الموظف
  function openAgent(a) {
    a = empFor(a);
    var m = state.model, body = $('modalBody'); body.textContent = '';
    body.appendChild(h('div', { class: 'ag-head' }, h('h2', { class: 'ltr', text: a.name }),
      h('div', { class: 'ag-meta' }, [['BSS', a.bss], ['TL', a.tlLabel], ['Assignment history', assignText(a)], ['SPV', a.spv], ['MGR', a.mgr], ['Site', a.site], ['WFH', a.wfh], ['Status', a.status]].map(function (p) { return h('span', { class: 'ltr', text: p[0] + ': ' + p[1] }); }))));
    if ((a.rows || []).length > 1) {
      body.appendChild(h('div', { class: 'sec', text: 'Fault attribution by Team Leader (each fault record counted once)' }));
      body.appendChild(h('div', { class: 'tbl-wrap' }, h('table', { id: 'modalAssign' },
        h('thead', null, h('tr', null, ['Team Leader', 'Start Date', 'End Date', 'Total', 'Open', 'Scope: ' + scopeLabel(state.f.measure)].map(function (x) { return h('th', { text: x }); }))),
        h('tbody', null, a.rows.map(function (r) {
          return h('tr', null, h('td', { text: r.virtual ? 'Unattributed' : r.tl }), h('td', { class: 'ltr', text: r.virtual ? '—' : dayText(r.start) }), h('td', { class: 'ltr', text: r.virtual ? '—' : dayText(r.end) }),
            h('td', { class: 'num', text: fmt(A.agentValue(r, -1, 'total')) }), h('td', { class: 'num', text: fmt(A.agentValue(r, -1, 'open')) }), h('td', { class: 'num', text: fmt(A.agentValue(r, -1, state.f.measure)) }));
        })))));
    }
    var rows = m.depts.map(function (d, i) {
      var n = d.byAgent ? scopedRows(d, a).length : 0;
      return h('tr', null, h('td', { text: d.name }), h('td', { class: 'num' + (a.total[i] === 0 ? ' zero' : ''), text: fmt(a.total[i]) }), h('td', { class: 'num' + (a.open[i] === 0 ? ' zero' : ''), text: fmt(a.open[i]) }),
        h('td', { class: 'num' }, d.sheetName ? (n ? h('button', { class: 'btn sm', onclick: function () { closeModal(); state.f.agent = String(a.empIdx !== undefined ? a.empIdx : a.i); state.f.dept = i; state.page.records = 0; setTab('records'); refresh(); } }, 'View ' + n + ' record(s)') : '0') : 'No sheet'));
    });
    body.appendChild(h('div', { class: 'tbl-wrap' }, h('table', null,
      h('thead', null, h('tr', null, ['Department', 'Total', 'Open', 'Detail records'].map(function (x) { return h('th', { text: x }); }))),
      h('tbody', null, rows),
      h('tfoot', null, h('tr', null, h('td', { text: 'Total' }), h('td', { class: 'num', text: fmt(A.agentValue(a, -1, 'total')) }), h('td', { class: 'num', text: fmt(A.agentValue(a, -1, 'open')) }), h('td'))))));
    body.appendChild(h('div', { style: 'margin-top:12px;display:flex;gap:8px;flex-wrap:wrap' },
      h('button', { class: 'btn primary', onclick: function () { exportAgent(a); } }, 'Export this employee\'s report'),
      h('button', { class: 'btn', onclick: function () { closeModal(); state.f.agent = String(a.empIdx !== undefined ? a.empIdx : a.i); setTab('records'); refresh(); } }, 'All records'),
      h('button', { class: 'btn', onclick: function () { closeModal(); state.f.agent = String(a.empIdx !== undefined ? a.empIdx : a.i); setTab('agents'); refresh(); } }, 'Isolate this employee in the filters')));
    $('modal').hidden = false;
  }
  function closeModal() { $('modal').hidden = true; }

  // ------------------------------------------------------------------ التبويبات
  function setTab(t) {
    state.tab = t;
    Array.prototype.forEach.call($('tabs').children, function (b) { b.classList.toggle('on', b.getAttribute('data-tab') === t); });
    ['dash', 'agents', 'teams', 'records', 'links', 'dq'].forEach(function (x) { $('tab-' + x).hidden = x !== t; });
  }
  function renderActiveTab() {
    if (state.tab === 'dash') renderDash();
    else if (state.tab === 'agents') renderAgents();
    else if (state.tab === 'teams') renderTeams();
    else if (state.tab === 'records') renderRecords();
    else if (state.tab === 'links') renderLinks();
    else renderDQ();
  }

  // ------------------------------------------------------------------ التصدير
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function stamp() { var d = new Date(); return { text: d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' + pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds()), file: d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) + '_' + pad(d.getHours()) + pad(d.getMinutes()) }; }
  function safeName(s) { return String(s).replace(/[^\w؀-ۿ\-]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) || 'All'; }
  function filterLines(ignoreDept) {
    var m = state.model, f = state.f, L = [];
    L.push(['Department', ignoreDept ? 'All departments' : (f.dept >= 0 ? m.depts[f.dept].name : 'All departments')]);
    L.push(['Fault status scope', scopeText(f.measure)]);
    L.push(['Manager (MGR)', f.mgr || 'All']);
    L.push(['Supervisor (SPV)', f.spv || 'All']);
    L.push(['Team Leader (TL)', f.tl ? m.tlInfo[f.tl].label : 'All']);
    L.push(['Employee', f.agent !== '' ? m.agents[Number(f.agent)].name + ' — ' + m.agents[Number(f.agent)].bss : 'All']);
    L.push(['Site', f.site || 'All']); L.push(['WFH', f.wfh || 'All']); L.push(['Employee status', f.status || 'All']);
    L.push(['Fault date from (added_on)', f.dateFrom || 'Any']); L.push(['Fault date to (added_on)', f.dateTo || 'Any']);
    L.push(['SLA classification (sla_status)', f.sla === 'within' ? 'Within SLA' : f.sla === 'after' ? 'After SLA' : 'All']);
    L.push(['Search text', f.q || '—']);
    L.push(['Hide employees with 0', f.hideZero && !ignoreDept ? 'Yes' : 'No']);
    return L;
  }
  function infoSheet(title, extra, ignoreDept) {
    var ts = stamp(), rows = [];
    rows.push([{ v: title, s: 'title' }]);
    rows.push([{ v: 'Employee Performance & Fault Analysis', s: 'bold' }]); rows.push([{ v: 'Team Leader: Tarek | Supervisor: Islam Swailem', s: 'bold' }]);
    rows.push([{ v: 'Generated at', s: 'bold' }, ts.text]);
    rows.push([{ v: 'Source workbook', s: 'bold' }, state.fileName]);
    rows.push([{ v: 'Roster sheet', s: 'bold' }, state.model.rosterSheet]);
    rows.push([]);
    rows.push([{ v: 'Applied filters', s: 'bold' }]);
    filterLines(ignoreDept).forEach(function (l) { rows.push([l[0], l[1]]); });
    rows.push([]);
    (extra || []).forEach(function (l) { rows.push(l); });
    rows.push([]);
    rows.push([{ v: 'Notes', s: 'bold' }]);
    rows.push([{ v: 'Counts are the original values stored in the roster sheet (COUNTIF results); "—"/blank = missing value, 0 = genuine zero. Source workbook was not modified.', s: 'muted' }]);
    return { name: 'Report Info', rows: rows, widths: [38, 70] };
  }
  function numCell(v) { return v === null || v === undefined ? null : v; }

  function agentTable(list, opts) {
    var m = state.model, f = state.f, selD = opts.dept;
    var hdr = ['Manager', 'Supervisor', 'Team Leader', 'Agent Name', 'Agent ID (BSS USER)', 'TeleOpti ID', 'Site', 'WFH', 'Status'];
    var style = hdr.map(function () { return 'hdr'; });
    if (selD >= 0) { hdr.push((m.depts[selD].name) + ' — ' + (f.measure === 'total' ? 'Total' : scopeLabel(f.measure)) + ' (selected)'); style.push('hdrHl'); }
    hdr.push('Total Faulty', 'Open Faulty'); style.push('hdr', 'hdr');
    m.depts.forEach(function (d) { hdr.push(d.name + ' — Total'); style.push('hdr'); });
    m.depts.forEach(function (d) { hdr.push(d.name + ' — Open'); style.push('hdr'); });
    hdr.push('Assignment history (TL: Start → End)', 'Unattributed faults (' + scopeLabel(f.measure) + ')'); style.push('hdr', 'hdr');
    var rows = [hdr.map(function (x, i) { return { v: x, s: style[i] }; })];
    list.forEach(function (a) {
      var r = [a.mgr, a.spv, a.tlLabel, a.name, a.bss, a.tele === '' ? null : a.tele, a.site, a.wfh, a.status];
      if (selD >= 0) r.push(numCell(A.agentValue(a, selD, f.measure)));
      r.push(numCell(A.agentValue(a, -1, 'total')), numCell(A.agentValue(a, -1, 'open')));
      m.depts.forEach(function (d, i) { r.push(numCell(a.total[i])); });
      m.depts.forEach(function (d, i) { r.push(numCell(a.open[i])); });
      r.push(assignText(a), unattrValue(a, f.measure));
      rows.push(r);
    });
    var widths = [22, 24, 28, 28, 22, 12, 10, 7, 14]; if (selD >= 0) widths.push(18);
    widths.push(12, 12); m.depts.forEach(function () { widths.push(13); }); m.depts.forEach(function () { widths.push(13); }); widths.push(60, 14);
    return { rows: rows, widths: widths };
  }

  function teamsSheet(list) {
    var m = state.model, map = {}, teams = [];
    rawRows(list).forEach(function (a) { var t = map[a.tlKey]; if (!t) { t = map[a.tlKey] = { label: a.tlLabel, spvs: {}, mgrs: {}, agents: [] }; teams.push(t); } t.agents.push(a); t.spvs[a.spv] = 1; t.mgrs[a.mgr] = 1; });
    var hdr = ['Team Leader', 'Supervisor', 'Manager', 'Agents', 'Total Faulty', 'Open Faulty'];
    m.depts.forEach(function (d) { hdr.push(d.name + ' — Total'); }); m.depts.forEach(function (d) { hdr.push(d.name + ' — Open'); });
    var rows = [hdr.map(function (x) { return { v: x, s: 'hdr' }; })];
    teams.forEach(function (t) {
      var tot = m.depts.map(function (d, i) { return sumDept(t.agents, i, 'total'); }), opn = m.depts.map(function (d, i) { return sumDept(t.agents, i, 'open'); });
      rows.push([t.label, Object.keys(t.spvs).join(' + '), Object.keys(t.mgrs).join(' + '), uniqKeys(t.agents), numCell(sumNN(tot)), numCell(sumNN(opn))].concat(tot.map(numCell), opn.map(numCell)));
    });
    var widths = [30, 26, 22, 9, 12, 12]; m.depts.forEach(function () { widths.push(13, 13); });
    return { name: 'Teams (TL)', rows: rows, widths: widths.slice(0, 6).concat(m.depts.map(function () { return 13; }), m.depts.map(function () { return 13; })), freeze: 1, filterRow: 1 };
  }

  var COMMON = [
    ['Record ID', /^id$/i], ['Ticket / Reference', /^(ticket_number|ticket_id|serial|dsl_number|reference)$/i], ['Reason', /^(reason|complaint_reason)$/i],
    ['Sub Reason', /^sub_reason$/i], ['Comment', /^(comment|error_comment)$/i], ['Added By', /^added_by$/i], ['Added On', /^added_on$/i], ['Last Edit On', /^last_edit_on$/i]
  ];
  function commonIdx(d) {
    return COMMON.map(function (p) { for (var i = 0; i < d.headers.length; i++) if (d.headers[i] && p[1].test(d.headers[i])) return i; return -1; });
  }

  function detailSheets(list, deptIdxs) {
    var m = state.model, sheets = [], combined = [], used = 0;
    var chdr = ['Department', 'Manager', 'Supervisor', 'Team Leader', 'Agent Name', 'Agent ID (BSS USER)', 'Source Sheet', 'Source Row', 'Status'].concat(COMMON.map(function (p) { return p[0]; }));
    combined.push(chdr.map(function (x) { return { v: x, s: 'hdr' }; }));
    var per = [];
    deptIdxs.forEach(function (di) {
      var d = m.depts[di]; if (!d.sheetName || !d.data) return;
      var recs = [];
      rawRows(list).forEach(function (a) { scopedRows(d, a).forEach(function (ri) { recs.push({ a: a, row: ri }); }); });
      if (!recs.length) return;
      used += recs.length;
      var cols = prefCols(d); if (!cols) { cols = []; d.headers.forEach(function (hd, c) { if (!hd) return; var n = A.norm(hd); if (n === 'agent name' || n === 'tl') return; cols.push(c); }); }
      var rows = [['Manager', 'Supervisor', 'Team Leader', 'Agent Name', 'Agent ID (BSS USER)', 'Source Row'].concat(cols.map(function (c) { return d.headers[c]; })).map(function (x) { return { v: x, s: 'hdr' }; })];
      var ci = commonIdx(d);
      recs.forEach(function (r) {
        var row = d.data[r.row], a = r.a;
        rows.push([a.mgr, a.spv, a.tlLabel, a.name, a.bss, row.__src].concat(cols.map(function (c) { var v = overlayCell(d, row, c, row[c]); return v === undefined ? null : v; })));
        combined.push([d.name, a.mgr, a.spv, a.tlLabel, a.name, a.bss, d.sheetName, row.__src, d.statusCol >= 0 ? row[d.statusCol] : null].concat(ci.map(function (c) { return c >= 0 && row[c] !== undefined ? overlayCell(d, row, c, row[c]) : null; })));
      });
      per.push({ name: 'Details - ' + d.name, rows: rows, widths: [20, 22, 26, 26, 22, 9].concat(cols.map(function () { return 18; })), freeze: 1, filterRow: 1 });
    });
    if (used) sheets.push({ name: 'All Records', rows: combined, widths: [20, 20, 22, 26, 26, 22, 16, 9, 18, 12, 22, 22, 18, 50, 18, 18, 18], freeze: 1, filterRow: 1 });
    return { sheets: sheets.concat(per), used: used };
  }


  // ------------------------------------------------------------------ زر تحميل كل تبويب
  var TAB_AR = { dash: 'Dashboard', agents: 'Employees', teams: 'Teams (TL)', records: 'Fault Records', dq: 'Data Quality & Reconciliation' };
  function dlBar(tab) {
    return h('div', { class: 'dl-bar' },
      h('button', { class: 'btn primary dl-btn', id: 'dl-' + tab, 'data-dl': tab, title: 'Download only this tab as an Excel file in the same layout', onclick: function () { downloadTab(tab); } }, '⬇ Download this tab (Excel)'));
  }
  function colWidth(c, rows) {
    var w = String(c.label).length + 2, n = Math.min(rows.length, 400);
    for (var i = 0; i < n; i++) { var v = c.get(rows[i]); if (v !== null && v !== undefined) { var l = String(v).length; if (l > w) w = l; } }
    return c.num ? Math.max(11, Math.min(w, 22)) : Math.max(10, Math.min(w + 1, 42));
  }
  // converts the table as displayed (columns/order/highlight/totals) into an Excel sheet
  function captureToSheet(name, cap) {
    var cols = cap.cols.filter(function (c) { return !c.action; }), hdr = cols.map(function (c) { return { v: c.label, s: c.hl ? 'hdrY' : 'hdr' }; });
    var rows = [hdr];
    cap.rows.forEach(function (r) {
      rows.push(cols.map(function (c) {
        var v = c.get(r);
        if (cap.d && /^c\d+$/.test(c.id)) v = overlayCell(cap.d, cap.d.data[r.row], Number(c.id.slice(1)), v);   // saved corrections (export copy only)
        if (v === null || v === undefined || v === '') return null;
        if (c.num) return { v: v, s: c.hl ? (v === 0 ? 'hlZero' : 'hlNum') : (v === 0 ? 'zero' : 'num') };
        return { v: typeof v === 'number' && Math.abs(v) >= 1e15 ? A.idText(v) : (typeof v === 'number' || typeof v === 'boolean' ? v : String(v)), s: c.hl ? 'hlCell' : 'cell' };
      }));
    });
    var ft = [];
    if (cap.footer) {
      cols.forEach(function (c, i) { var v = cap.footer(c, i); ft.push(v === null || v === undefined || v === '' ? { v: ' ', s: c.num ? 'footNum' : 'foot' } : { v: v, s: c.num ? 'footNum' : 'foot' }); });
      rows.push(ft);
    }
    var stickyFirst = cols[0] && cols[0].sticky ? 1 : 0;
    return { name: name, rows: rows, widths: cols.map(function (c) { return colWidth(c, cap.rows); }), freeze: 1, freezeCols: stickyFirst, filterRow: cap.rows.length ? 1 : 0, rtl: false };
  }
  function tabInfo(tab, rowsCount, withFilters) {
    var ts = stamp(), rows = [];
    rows.push([{ v: 'Tab export — ' + TAB_AR[tab], s: 'title' }]);
    rows.push([{ v: 'Employee Performance & Fault Analysis', s: 'bold' }]); rows.push([{ v: 'Team Leader: Tarek | Supervisor: Islam Swailem', s: 'bold' }]);
    rows.push([{ v: 'Generated at', s: 'bold' }, ts.text]);
    rows.push([{ v: 'Source workbook', s: 'bold' }, state.fileName]);
    rows.push([{ v: 'Rows exported', s: 'bold' }, rowsCount]);
    if (withFilters) {
      rows.push([]); rows.push([{ v: 'Applied filters', s: 'bold' }]);
      filterLines(false).forEach(function (l) { rows.push([l[0], l[1]]); });
    }
    return { name: 'Report Info', rows: rows, widths: [38, 70] };
  }
  function scopeName() {
    var f = state.f, m = state.model;
    return f.agent !== '' ? m.agents[Number(f.agent)].name : (f.tl ? m.tlInfo[f.tl].label : (f.spv || f.mgr || 'All'));
  }

  function dqSheets() {
    var m = state.model, sheets = [], roleName = { roster: 'Roster sheet', dept: 'Department records', ignored: 'Ignored (summary / pivot / helper)', orphan: 'Looks like a fault sheet — unused' };
    var info = (m.sheetsInfo && m.sheetsInfo.length) ? m.sheetsInfo : state.wb.sheets.map(function (s) { return { name: s.name, rows: s.rows.length, role: 'ignored' }; });
    var H = function (arr) { return arr.map(function (x) { return { v: x, s: 'hdr' }; }); };
    sheets.push({ name: '1 Sheets', rows: [H(['Sheet', 'Rows', 'Role'])].concat(info.map(function (s) { return [{ v: s.name, s: 'cell' }, { v: s.rows, s: 'num' }, { v: roleName[s.role] || s.role, s: 'cell' }]; })), widths: [24, 12, 40], freeze: 1, rtl: false });
    if (m.rosterHeaders && m.rosterCols) {
      var rr = [H(['Field', 'Mapped column', 'Letter'])];
      A.ROSTER_FIELDS.forEach(function (fd) { var c = m.rosterCols[fd.id]; rr.push([{ v: fd.ar + (fd.required ? ' *' : ''), s: 'cell' }, { v: c >= 0 ? m.rosterHeaders[c] : '(not found)', s: 'cell' }, { v: c >= 0 ? colLetter(c) : '', s: 'cell' }]); });
      sheets.push({ name: '2 Roster Mapping', rows: rr, widths: [32, 30, 8], freeze: 1, rtl: false });
    }
    if (!m.error) {
      var stName = { ok: 'Match 100%', warn: 'Difference', unverified: 'Unverified', nosheet: 'No sheet', nokey: 'No key column', empty: 'Empty sheet' };
      var dr = [H(['Department', 'Records sheet', 'Match column (agent)', 'Status column (Open)', 'Records', 'Total: file', 'Total: computed', 'Open: file', 'Open: computed', 'Agents matched', 'Records outside roster', 'Result'])];
      m.depts.forEach(function (d) {
        var ok = d.state !== 'nosheet' && d.state !== 'nokey' && d.state !== 'empty';
        dr.push([{ v: d.name, s: 'cell' }, { v: d.sheetName || '(none)', s: 'cell' }, { v: d.keyHeader || '', s: 'cell' }, { v: d.statusHeader || '', s: 'cell' },
          { v: d.nrows === undefined ? null : d.nrows, s: 'num' }, { v: ok ? d.storedSum : null, s: 'num' }, { v: ok ? d.computedSum : null, s: 'num' }, { v: ok ? d.storedOpenSum : null, s: 'num' }, { v: ok ? d.computedOpenSum : null, s: 'num' },
          { v: ok ? d.agentsTotalOk : null, s: 'num' }, { v: ok ? d.unmatchedRows : null, s: 'num' }, { v: stName[d.state] || d.state, s: d.state === 'ok' ? 'cell' : 'hl' }]);
      });
      sheets.push({ name: '3 Departments', rows: dr, widths: [24, 18, 22, 22, 10, 12, 14, 12, 14, 14, 18, 16], freeze: 1, rtl: false });
      var fr = [H(['Level', 'Finding', 'Count', 'Details'])];
      m.dq.forEach(function (x) { fr.push([{ v: x.level, s: 'cell' }, { v: x.title, s: 'cell' }, { v: x.count === undefined ? null : x.count, s: 'num' }, { v: x.detail || '', s: 'cell' }]); });
      m.warnings.forEach(function (w) { fr.push([{ v: 'warn', s: 'cell' }, { v: w, s: 'cell' }, null, null]); });
      sheets.push({ name: '4 Data Quality', rows: fr, widths: [9, 60, 10, 110], freeze: 1, rtl: false });
      var mr = [H(['Department', 'Records sheet', 'How mapped', 'Alias', 'Match column', 'Employees reconciled (Total)', 'Employees in roster', 'Employees reconciled (Open)', 'Total: file', 'Total: computed', 'Open: file', 'Open: computed', 'Status', 'Reason / note'])];
      (m.mappings || []).forEach(function (mp) {
        var v = mp.validation || {};
        mr.push([{ v: mp.dept, s: 'cell' }, { v: mp.sheet || '(none)', s: 'cell' }, { v: HOW_LABEL[mp.how] || mp.how, s: 'cell' }, { v: mp.alias || '', s: 'cell' }, { v: v.keyHeader || '', s: 'cell' },
          { v: v.agents ? v.agentsTotalOk : null, s: 'num' }, { v: v.agents || null, s: 'num' }, { v: v.agents ? v.agentsOpenOk : null, s: 'num' },
          { v: v.storedSum === undefined ? null : v.storedSum, s: 'num' }, { v: v.computedSum === undefined ? null : v.computedSum, s: 'num' }, { v: v.storedOpenSum === undefined ? null : v.storedOpenSum, s: 'num' }, { v: v.computedOpenSum === undefined ? null : v.computedOpenSum, s: 'num' },
          { v: mappingStatusText(mp), s: mp.status === 'rejected' ? 'hl' : 'cell' }, { v: mp.reason || mp.note || '', s: 'cell' }]);
      });
      sheets.push({ name: '5 Mapping Validation', rows: mr, widths: [22, 16, 24, 14, 16, 14, 12, 14, 10, 12, 10, 12, 44, 60], freeze: 1, rtl: false });
      var ir = [H(['Issue #', 'Source workbook', 'Sheet', 'Row', 'Column', 'Header', 'Original value', 'Issue type', 'Level', 'Department', 'Group', 'Rows in group', 'Details'])];
      (m.issues || []).forEach(function (i) {
        ir.push([{ v: i.id, s: 'num' }, { v: i.workbook, s: 'cell' }, { v: i.sheet, s: 'cell' }, { v: i.row, s: 'num' }, { v: i.col, s: 'cell' }, { v: i.header, s: 'cell' },
          { v: i.original === null || i.original === undefined ? '' : String(i.original), s: 'cell' }, { v: ISSUE_LABEL[i.type] || i.type, s: 'cell' }, { v: LEVEL_LABEL[i.level] || i.level, s: 'cell' }, { v: i.dept || '', s: 'cell' }, { v: i.group || '', s: 'cell' }, { v: i.groupRows ? i.groupRows.join(', ') : '', s: 'cell' }, { v: i.detail || '', s: 'cell' }]);
      });
      sheets.push({ name: '6 Flagged Records', rows: ir, widths: [9, 22, 16, 8, 8, 20, 26, 28, 14, 20, 18, 20, 110], freeze: 1, filterRow: (m.issues || []).length ? 1 : 0, rtl: false });
      var orr = [H(['Department', 'Source sheet', 'Source row', 'Key column', 'Original employee key', 'Unmatched reason', 'Assigned to'])];
      (m.outside || []).forEach(function (r) { orr.push([{ v: r.dept, s: 'cell' }, { v: r.sheet, s: 'cell' }, { v: r.row, s: 'num' }, { v: r.keyHeader || '', s: 'cell' }, { v: r.reason === 'blank' ? '' : (r.keyVisible || r.key), s: 'cell' }, { v: OUT_REASON[r.reason] || r.reason, s: 'cell' }, { v: 'Nobody', s: 'cell' }]); });
      sheets.push({ name: '7 Outside Roster', rows: orr, widths: [22, 18, 12, 22, 30, 38, 12], freeze: 1, filterRow: (m.outside || []).length ? 1 : 0, rtl: false });
      // 8-12: transferred employees, Unattributed, outside own period, manual verification, source reconciliation
      var tr = [H(['Employee', 'BSS USER', 'Assignment periods (TL, Start → End)', 'Faults per Team Leader (All)', 'Unattributed', 'Validation', 'Exception details'])];
      transferRows(m).forEach(function (r) { tr.push([{ v: r.name, s: 'cell' }, { v: r.bss, s: 'cell' }, { v: r.periods, s: 'cell' }, { v: r.counts, s: 'cell' }, { v: r.unattr, s: 'num' }, { v: r.status, s: r.status === 'Exception' ? 'hl' : 'cell' }, { v: r.problems, s: 'cell' }]); });
      sheets.push({ name: '8 Transferred Employees', rows: tr, widths: [28, 22, 80, 50, 12, 12, 60], freeze: 1, filterRow: tr.length > 1 ? 1 : 0, rtl: false });
      var ur = [H(['Department', 'Source sheet', 'Source row', 'Employee', 'BSS USER', 'added_on (original)', 'Fault date', 'Status', 'Reason', 'Assignment periods'])];
      (m.unattr || []).forEach(function (u) { ur.push([{ v: u.dept, s: 'cell' }, { v: u.sheet, s: 'cell' }, { v: u.row, s: 'num' }, { v: u.name, s: 'cell' }, { v: u.key, s: 'cell' }, { v: u.rawDate, s: 'cell' }, { v: u.day || '', s: 'cell' }, { v: u.status || '', s: 'cell' }, { v: u.reason, s: 'cell' }, { v: u.periods, s: 'cell' }]); });
      sheets.push({ name: '9 Unattributed Records', rows: ur, widths: [22, 18, 11, 28, 22, 20, 12, 18, 26, 90], freeze: 1, filterRow: ur.length > 1 ? 1 : 0, rtl: false });
      var pr = [H(['Department', 'Source row', 'Employee', 'BSS USER', 'Team Leader (unchanged)', 'Fault date', 'Start Date', 'End Date', 'Position'])];
      (m.preStart || []).forEach(function (r) { pr.push([{ v: r.dept, s: 'cell' }, { v: r.row, s: 'num' }, { v: r.name, s: 'cell' }, { v: r.key, s: 'cell' }, { v: r.tl, s: 'cell' }, { v: r.day, s: 'cell' }, { v: r.start, s: 'cell' }, { v: r.end, s: 'cell' }, { v: r.kind === 'before' ? 'Before Start Date' : 'After End Date', s: 'cell' }]); });
      sheets.push({ name: '10 Outside Own Period', rows: pr, widths: [22, 11, 28, 22, 26, 12, 12, 12, 20], freeze: 1, filterRow: pr.length > 1 ? 1 : 0, rtl: false });
      var nr = [H(['Department', 'Source sheet', 'Source row', 'Key in the fault record', 'Similar roster ID', 'Roster employee', 'Note'])];
      nearMatches(m).forEach(function (r) { nr.push([{ v: r.dept, s: 'cell' }, { v: r.sheet, s: 'cell' }, { v: r.row, s: 'num' }, { v: r.key, s: 'cell' }, { v: r.candidate, s: 'cell' }, { v: r.name, s: 'cell' }, { v: 'Kept unmatched — not normalised, not merged; verify manually', s: 'cell' }]); });
      sheets.push({ name: '11 Manual Verification', rows: nr, widths: [22, 18, 11, 30, 30, 28, 52], freeze: 1, filterRow: nr.length > 1 ? 1 : 0, rtl: false });
      var cr = [H(['Department', 'Source sheet', 'Source records', 'Linked to roster rows', 'Attributed to a Team Leader', 'Unattributed', 'Outside roster', 'Check'])];
      reconRows(m).forEach(function (r) { cr.push([{ v: r.dept, s: 'cell' }, { v: r.sheet, s: 'cell' }, { v: r.records, s: 'num' }, { v: r.linked, s: 'num' }, { v: r.tl, s: 'num' }, { v: r.unattr, s: 'num' }, { v: r.outside, s: 'num' }, { v: r.ok === null ? '—' : r.ok ? 'OK' : 'MISMATCH', s: r.ok === false ? 'hl' : 'cell' }]); });
      sheets.push({ name: '12 Source Reconciliation', rows: cr, widths: [24, 18, 14, 18, 24, 14, 16, 12], freeze: 1, rtl: false });
      // Outside-roster records with ALL original columns of the source sheet (values untouched), one sheet per department
      m.depts.forEach(function (d) {
        var list = (m.outside || []).filter(function (r) { return r.dept === d.name; });
        if (!list.length || !d.data || !d.headers) return;
        var cols = origCols(d), ix = srcIndex(d);
        var rows = [H(['Source row', 'Original employee key', 'Unmatched reason', 'Assigned to'].concat(cols.map(function (c) { return String(d.headers[c]); })))];
        list.forEach(function (r) {
          var row = d.data[ix[r.row]];
          rows.push([{ v: r.row, s: 'num' }, { v: r.reason === 'blank' ? '' : (r.keyVisible || r.key), s: 'cell' }, { v: OUT_REASON[r.reason] || r.reason, s: 'cell' }, { v: 'Nobody', s: 'cell' }].concat(row ? cols.map(function (c) { var v = row[c]; return v === undefined ? null : v; }) : cols.map(function () { return null; })));
        });
        sheets.push({ name: ('Outside - ' + d.name).replace(/[\\\/?*\[\]:]/g, '_').slice(0, 31), rows: rows, widths: [11, 28, 34, 10].concat(cols.map(function () { return 18; })), freeze: 1, filterRow: 1, rtl: false });
      });
    }
    return sheets;
  }


  // ------------------------------------------------------------------ تحميل ملف لكل موظف (صف في تبويب الموظفون)
  function employeeRecordCaps(a) {
    var m = state.model, caps = [];
    m.depts.forEach(function (d, di) {
      var recs = [];
      if (d.byAgent) (a.rows || [a]).forEach(function (r) { scopedRows(d, r).forEach(function (ri) { recs.push({ a: r, row: ri }); }); });
      if (!d.sheetName || !recs.length) return;
      var cs = recordCols(d, recs);
      var cols = [
        { id: 'agent', label: 'Employee', get: function (r) { return r.a.name; }, sticky: true },
        { id: 'tl', label: 'TL', get: function (r) { return r.a.tlLabel; } }
      ].concat(cs.map(function (c) { return { id: 'c' + c, label: d.headers[c], num: false, get: function (r) { var v = d.data[r.row][c]; return v === undefined ? null : v; } }; }));
      caps.push({ name: d.name, d: d, cols: cols, rows: recs, footer: null });
    });
    return caps;
  }
  function employeeSheets(a) {
    var m = state.model, f = state.f, ts = stamp();
    var agentCap = state.cap.agents ? { cols: state.cap.agents.cols, rows: [a], footer: null } : null;
    if (!agentCap) throw new Error('Open the "Employees" tab first.');
    var caps = employeeRecordCaps(a), n = 0;
    caps.forEach(function (c) { n += c.rows.length; });
    var info = [[{ v: 'Employee export', s: 'title' }], [{ v: 'Employee Performance & Fault Analysis', s: 'bold' }], [{ v: 'Team Leader: Tarek | Supervisor: Islam Swailem', s: 'bold' }],
      [{ v: 'Generated at', s: 'bold' }, ts.text], [{ v: 'Source workbook', s: 'bold' }, state.fileName], [],
      [{ v: 'Employee', s: 'bold' }, a.name], [{ v: 'Agent ID (BSS USER)', s: 'bold' }, a.bss], [{ v: 'Team Leader', s: 'bold' }, a.tlLabel],
      [{ v: 'Supervisor', s: 'bold' }, a.spv], [{ v: 'Manager', s: 'bold' }, a.mgr], [{ v: 'Site / WFH / Status', s: 'bold' }, a.site + ' / ' + a.wfh + ' / ' + a.status], [],
      [{ v: 'Department focus', s: 'bold' }, f.dept >= 0 ? m.depts[f.dept].name : 'All departments'], [{ v: 'Fault status scope', s: 'bold' }, scopeText(f.measure)],
      [{ v: 'Fault records included', s: 'bold' }, n]];
    var sheets = [{ name: 'Report Info', rows: info, widths: [38, 70] }, captureToSheet('Agents', agentCap)];
    if (caps.length) caps.forEach(function (c) { sheets.push(captureToSheet('Records - ' + c.name, c)); });
    else sheets.push({ name: 'Records', rows: [[{ v: 'No detail fault records for this employee.', s: 'muted' }]], widths: [90] });
    return { sheets: sheets, records: n };
  }
  async function downloadEmployee(a) {
    try {
      var es = employeeSheets(a), f = state.f, m = state.model;
      var blob = await XWriter.build({ sheets: es.sheets });
      var fname = 'Faulty_Agents_' + safeName(a.name) + (f.dept >= 0 ? '_' + safeName(m.depts[f.dept].name) : '') + '_' + stamp().file + '.xlsx';
      download(blob, fname);
      msg('Downloaded the file for employee "' + a.name + '" (' + fmt(es.records) + ' records) → ' + fname, 'ok');
    } catch (e) { msg('Employee download failed: ' + (e && e.message ? e.message : e), 'err'); }
  }

  async function downloadTab(tab) {
    try {
      var sheets, count = 0, tag = { dash: 'Dashboard', agents: 'Agents', teams: 'Teams', records: 'Records', dq: 'DataQuality' }[tab];
      var f = state.f, m = state.model;
      if (tab === 'dash') {
        if (!state.cap.dash) { renderActiveTab(); }
        var dc = state.cap.dash; if (!dc) throw new Error('There is no data displayed in this tab.');
        sheets = [null]; dc.sheets.forEach(function (x) { count += x.cap.rows.length; sheets.push(captureToSheet(x.name, x.cap)); });
        sheets[0] = tabInfo(tab, count, true);
        if (state.drill !== null) sheets[0].rows.push([], [{ v: 'Drill-down department', s: 'bold' }, state.model.depts[state.drill].name]);
      } else if (tab === 'agents' || tab === 'teams') {
        var cap = state.cap[tab];
        if (!cap) { renderActiveTab(); cap = state.cap[tab]; }
        if (!cap) throw new Error('There is no data displayed in this tab.');
        count = cap.rows.length;
        sheets = [tabInfo(tab, count, true), captureToSheet(tab === 'agents' ? 'Agents' : 'Teams (TL)', cap)];
      } else if (tab === 'records') {
        var caps = state.cap.records || [];
        if (caps.length) {
          sheets = [null]; caps.forEach(function (c) { count += c.rows.length; sheets.push(captureToSheet('Records - ' + c.name, c)); });
          sheets[0] = tabInfo(tab, count, true);
        } else {
          sheets = [tabInfo(tab, 0, true), { name: 'Records', rows: [[{ v: !state.view.shown.length ? 'No employees match the current filters — nothing to display.' : 'No fault records for the current filters.', s: 'muted' }]], widths: [90] }];
        }
      } else {
        sheets = dqSheets(); count = sheets.reduce(function (s, x) { return s + Math.max(0, x.rows.length - 1); }, 0);
        sheets.unshift(tabInfo(tab, count, false));
      }
      var blob = await XWriter.build({ sheets: sheets });
      var fname = 'Faulty_' + tag + (tab === 'dq' ? '' : '_' + safeName(scopeName()) + (tab === 'dash' && state.drill !== null ? '_' + safeName(m.depts[state.drill].name) : (f.dept >= 0 ? '_' + safeName(m.depts[f.dept].name) : ''))) + '_' + stamp().file + '.xlsx';
      download(blob, fname);
      msg('Downloaded the "' + TAB_AR[tab] + '" tab (' + fmt(count) + ' rows) → ' + fname, 'ok');
    } catch (e) {
      msg('Tab download failed: ' + (e && e.message ? e.message : e), 'err');
    }
  }

  function download(blob, name) {
    state.lastApplied = Object.keys(appliedIds).length; state.lastSkipped = Object.keys(skippedIds).length; appliedIds = {}; skippedIds = {};
    var url = URL.createObjectURL(blob), a = h('a', { href: url, download: name });
    document.body.appendChild(a); a.click();
    setTimeout(function () { a.remove(); URL.revokeObjectURL(url); }, 1500);
  }
  function msg(text, level) { if (state.lastApplied || state.lastSkipped) { if (level === 'ok') text += ' Saved corrections applied to ' + state.lastApplied + ' record(s)' + (state.lastSkipped ? '; ' + state.lastSkipped + ' saved report(s) did not match the loaded workbook and were skipped' : '') + '.'; state.lastApplied = 0; state.lastSkipped = 0; } var e = $('exMsg'); e.hidden = false; e.className = 'alert ' + (level || 'info'); e.textContent = text; clearTimeout(msg.t); msg.t = setTimeout(function () { e.hidden = true; }, 9000); }

  async function exportTeam() {
    var v = state.view.shown, f = state.f, m = state.model;
    if (!v.length) { msg('No employees match the current filters — nothing to export.', 'warn'); return; }
    var list = v.slice();
    var sid = sortFor('agents'); // same order as the table
    var cols = { total: function (a) { return A.agentValue(a, -1, 'total'); }, open: function (a) { return A.agentValue(a, -1, 'open'); }, name: function (a) { return a.name; } };
    var getter = sid.id === 'sel' ? function (a) { return A.agentValue(a, f.dept, f.measure); } : /^d\d+$/.test(sid.id) ? function (a) { return A.agentValue(a, Number(sid.id.slice(1)), f.measure); } : (cols[sid.id] || cols.total);
    list.sort(function (x, y) { return cmp(getter(x), getter(y), sid.dir); });
    var at = agentTable(list, { dept: f.dept });
    var sumS = 0, sumO = 0; list.forEach(function (a) { var s = A.agentValue(a, f.dept, 'total'), o = A.agentValue(a, f.dept, 'open'); if (s !== null) sumS += s; if (o !== null) sumO += o; });
    var info = infoSheet('Selected Team Report — current filter', [
      [{ v: 'Employees in report', s: 'bold' }, list.length],
      [{ v: 'Total Faulty (' + (f.dept >= 0 ? m.depts[f.dept].name : 'all departments') + ')', s: 'bold' }, sumS],
      [{ v: 'Open Faulty (' + (f.dept >= 0 ? m.depts[f.dept].name : 'all departments') + ')', s: 'bold' }, sumO]
    ]);
    var blob = await XWriter.build({ sheets: [info, { name: 'Agents', rows: at.rows, widths: at.widths, freeze: 1, filterRow: 1 }, teamsSheet(list)] });
    var tlName = f.tl ? m.tlInfo[f.tl].label : (f.spv || f.mgr || 'All');
    var fname = 'Faulty_Team_' + safeName(tlName) + (f.dept >= 0 ? '_' + safeName(m.depts[f.dept].name) : '') + '_' + stamp().file + '.xlsx';
    download(blob, fname); msg('Exported ' + list.length + ' employees → ' + fname, 'ok');
  }

  async function exportAgent(a) {
    var m = state.model, f = state.f;
    if (!a) { msg('Select a single employee first (from the "Employee" filter or by clicking their row).', 'warn'); return; }
    var hdr = ['Department', 'Total Faulty', 'Open Faulty', 'Detail records found', 'Detail sheet', 'Match column'].map(function (x) { return { v: x, s: 'hdr' }; });
    var rows = [hdr];
    m.depts.forEach(function (d, i) { rows.push([d.name, numCell(a.total[i]), numCell(a.open[i]), d.sheetName ? (d.byAgent ? scopedRows(d, a).length : 0) : null, d.sheetName || '(no detail sheet)', d.keyHeader || '']); });
    rows.push([{ v: 'Total', s: 'bold' }, { v: A.agentValue(a, -1, 'total'), s: 'bold' }, { v: A.agentValue(a, -1, 'open'), s: 'bold' }]);
    var deptIdxs = f.dept >= 0 ? [f.dept] : m.depts.map(function (d, i) { return i; });
    var det = detailSheets([a], deptIdxs);
    var info = infoSheet('Selected Employee Report', [
      [{ v: 'Employee', s: 'bold' }, a.name], [{ v: 'Agent ID (BSS USER)', s: 'bold' }, a.bss], [{ v: 'Team Leader', s: 'bold' }, a.tlLabel],
      [{ v: 'Supervisor', s: 'bold' }, a.spv], [{ v: 'Manager', s: 'bold' }, a.mgr], [{ v: 'Site / WFH / Status', s: 'bold' }, a.site + ' / ' + a.wfh + ' / ' + a.status],
      [{ v: 'Detail records included', s: 'bold' }, det.used]
    ].concat(f.dept >= 0 ? [[{ v: 'Details limited to', s: 'bold' }, m.depts[f.dept].name]] : []));
    // employee report: employee-specific filters only
    info.rows = info.rows.filter(function () { return true; });
    var blob = await XWriter.build({ sheets: [info, { name: 'Agent Summary', rows: rows, widths: [26, 14, 14, 20, 20, 22], freeze: 1 }].concat(det.sheets) });
    var fname = 'Faulty_Agent_' + safeName(a.name) + '_' + stamp().file + '.xlsx';
    download(blob, fname); msg('Exported the employee report → ' + fname + ' (' + det.used + ' detail records)', 'ok');
  }

  async function exportAll() {
    var f = state.f, m = state.model;
    var f2 = Object.assign({}, f); // ignores the department and hide-zero only
    var list = A.filterAgents(m, f2);
    if (!list.length) { msg('No employees match the current filters.', 'warn'); return; }
    var emps = A.mergeEmployees(list);
    var at = agentTable(emps, { dept: -1 });
    var info = infoSheet('All Departments Report (one row per employee)', [[{ v: 'Employees in report', s: 'bold' }, emps.length]], true);
    var blob = await XWriter.build({ sheets: [info, { name: 'All Departments', rows: at.rows, widths: at.widths, freeze: 1, filterRow: 1 }, teamsSheet(list)] });
    var fname = 'Faulty_AllDepartments_' + safeName(f.tl ? m.tlInfo[f.tl].label : (f.spv || f.mgr || 'All')) + '_' + stamp().file + '.xlsx';
    download(blob, fname); msg('Exported ' + list.length + ' employees (all departments) → ' + fname, 'ok');
  }

  async function exportDetail() {
    var f = state.f, m = state.model, list = state.view.shown;
    if (!list.length) { msg('No employees match the current filters.', 'warn'); return; }
    var deptIdxs = f.dept >= 0 ? [f.dept] : m.depts.map(function (d, i) { return i; });
    var det = detailSheets(list, deptIdxs);
    if (!det.used) { msg('No detail records for the selected employees/department (the detail sheet may be missing or the counter is zero).', 'warn'); return; }
    var info = infoSheet('Detailed Fault Report', [
      [{ v: 'Employees in report', s: 'bold' }, list.length], [{ v: 'Fault records exported', s: 'bold' }, det.used],
      [{ v: 'Note', s: 'bold' }, 'Source columns "Agent Name"/"TL" (lookup formulas) are replaced by roster Manager/Supervisor/Team Leader/Agent columns.']
    ]);
    var blob = await XWriter.build({ sheets: [info].concat(det.sheets) });
    var fname = 'Faulty_Details_' + safeName(f.tl ? m.tlInfo[f.tl].label : (f.agent !== '' ? m.agents[Number(f.agent)].name : (f.spv || f.mgr || 'All'))) + (f.dept >= 0 ? '_' + safeName(m.depts[f.dept].name) : '') + '_' + stamp().file + '.xlsx';
    download(blob, fname); msg('Exported ' + det.used + ' detail records → ' + fname, 'ok');
  }

  function selectedAgent() {
    var f = state.f, v = state.view ? state.view.shown : [];
    if (f.agent !== '') return empFor(state.model.agents[Number(f.agent)]);
    if (v.length === 1) return v[0];
    return null;
  }
  function updateExportButtons() {
    var ok = !state.model.error && state.view && state.view.shown.length > 0;
    ['exTeam', 'exAll', 'exDetail'].forEach(function (id) { $(id).disabled = !ok; });
    $('exAgent').disabled = !selectedAgent();
    var dpt = state.model.depts[state.f.dept]; $('exCurDept').disabled = !(ok && dpt && dpt.sheetName); $('exCurDept').title = dpt ? 'Fault records of ' + dpt.name + ' for the current filters' : 'Select a department in the Department filter first';
    $('exFiltered').disabled = !ok;
    $('exAgent').title = selectedAgent() ? 'Employee report: ' + selectedAgent().name : 'Select a single employee first';
  }

  // ------------------------------------------------------------------ Department Quick Links (exact labels and URLs supplied by the user; opened as-is in a new browser tab)
  var QUICK_LINKS = [
    ['OMS', 'https://10.19.44.2/ireport/validation/validation_list.php'],
    ['FV Validation', 'https://10.19.44.2/ireport/validation/OP_view_list.php'],
    ['CLM Tech', 'https://10.19.44.2/ireport/validation/clm_tech_audit_op_view_list.php'],
    ['CLM Non-Tech', 'https://10.19.44.2/ireport/validation/clm_nontech_audit_op_view_list.php'],
    ['FV Concession', 'https://10.19.44.2/ireport/validation/fv_concession_op_view_list.php'],
    ['Activation Follow UP', 'https://10.19.44.2/ireport/validation/activation_follow_up_op_view_list.php'],
    ['BO', 'https://10.19.44.2/ireport/validation/OP_view_list.php'],
    ['Tech Validation', 'https://10.19.44.2/ireport/bss_clm/Tech_Validation_OP_View_list.php?qs=3371280~serial~equals&f=all'],
    ['Non-Tech Validation', 'https://10.19.44.2/ireport/bss_clm/nontech_validation_logs_list.php'],
    ['Tech Complaint', 'https://10.19.44.2/ireport/complaint_validation/validation_operation_view_list.php'],
    ['Non-Tech Complaint', 'https://10.19.44.2/ireport/complaint_validation/validation_operation_view_list.php'],
    ['CST Complaint', 'https://10.19.44.2/ireport/complaint_validation/quality_validation_operation_view_list.php?a=return']
  ];
  function renderLinks() {
    var el = $('tab-links'); el.textContent = '';
    var grid = h('div', { class: 'ql-grid', id: 'quickLinks' });
    QUICK_LINKS.forEach(function (q) {
      grid.appendChild(h('a', { class: 'btn ql-btn', href: q[1], target: '_blank', rel: 'noopener noreferrer', 'data-dept': q[0], text: q[0] }));
    });
    el.appendChild(grid);
  }

  // ------------------------------------------------------------------ Show All Sheet Columns (column selector for the fault record tables)
  function defaultRecordCols(d) {
    var cols = [], all = d.data.map(function (r, i) { return { row: i }; });
    d.headers.forEach(function (hd, c) {
      if (!hd) return;
      var n = A.norm(hd);
      if (n === 'agent name' || n === 'tl') return;
      if (!COMPACT.test(hd)) return;
      var any = false;
      for (var i = 0; i < all.length; i++) if (d.data[all[i].row][c] != null) { any = true; break; }
      if (any || c === d.keyCol) cols.push(c);
    });
    return cols;
  }
  function openColumnSelector() {
    var m = state.model, body = $('modalBody'); body.textContent = '';
    var avail = []; m.depts.forEach(function (d, i) { if (d.sheetName && d.headers && d.headers.some(function (x) { return !!x; })) avail.push(i); });
    if (!avail.length) { body.appendChild(h('h2', { text: 'Show All Sheet Columns' })); body.appendChild(h('div', { class: 'empty', text: 'No department sheet with columns is available.' })); $('modal').hidden = false; return; }
    var cur = (state.f.dept >= 0 && avail.indexOf(state.f.dept) >= 0) ? state.f.dept : avail[0];
    var work = {};   // department name -> array of selected header names (edits are kept while switching department; nothing is saved until Save)
    function selectedFor(d) {
      if (work[d.name]) return work[d.name];
      var pc = prefCols(d), cols = pc || defaultRecordCols(d), names = [];
      cols.forEach(function (c) { names.push(d.headers[c]); });
      work[d.name] = names; return names;
    }
    var sel = h('select', { id: 'colDept', onchange: function (e) { cur = Number(e.target.value); draw(); } },
      avail.map(function (i) { return h('option', { value: i, selected: i === cur, text: m.depts[i].name + ' (' + m.depts[i].sheetName + ')' }); }));
    var list = h('div', { class: 'col-list', id: 'colList' });
    var msgBox = h('div', { class: 'note', id: 'colMsg' });
    function draw() {
      var d = m.depts[cur], on = selectedFor(d); list.textContent = '';
      d.headers.forEach(function (hd, c) {
        if (!hd) return;
        var cb = h('input', { type: 'checkbox', 'data-col': hd, checked: on.indexOf(hd) >= 0, onchange: function (e) {
          var names = work[d.name], k = names.indexOf(hd);
          if (e.target.checked && k < 0) { names.push(hd); } else if (!e.target.checked && k >= 0) { names.splice(k, 1); }
        } });
        list.appendChild(h('label', { class: 'col-item' }, cb, ' ', hd));
      });
    }
    body.appendChild(h('h2', { text: 'Show All Sheet Columns' }));
    body.appendChild(h('div', { class: 'settings-row' }, h('label', { for: 'colDept', text: 'Department sheet' }), sel));
    body.appendChild(h('div', { style: 'display:flex;gap:8px;margin:8px 0' },
      h('button', { class: 'btn sm', id: 'colAll', onclick: function () { var d = m.depts[cur]; work[d.name] = d.headers.filter(function (x) { return !!x; }); draw(); } }, 'Select all'),
      h('button', { class: 'btn sm', id: 'colDefault', onclick: function () { var d = m.depts[cur]; work[d.name] = defaultRecordCols(d).map(function (c) { return d.headers[c]; }); draw(); } }, 'Default layout')));
    body.appendChild(list); body.appendChild(msgBox);
    body.appendChild(h('div', { style: 'display:flex;gap:8px;margin-top:12px' },
      h('button', { class: 'btn primary', id: 'colSave', onclick: function () {
        Object.keys(work).forEach(function (k) { colPrefs[k] = work[k].slice(); });
        // keep source order of the saved names for every department that was edited
        m.depts.forEach(function (d) { if (work[d.name]) { var o = []; d.headers.forEach(function (hd) { if (hd && work[d.name].indexOf(hd) >= 0 && o.indexOf(hd) < 0) o.push(hd); }); colPrefs[d.name] = o; } });
        var ok = saveColPrefs();
        if (!ok) { msgBox.className = 'alert warn'; msgBox.textContent = 'The selection is applied for this session only: browser storage is not available, so it could not be saved.'; state.page.records = 0; renderActiveTab(); return; }
        state.page.records = 0; closeModal(); renderActiveTab();
      } }, 'Save'),
      h('button', { class: 'btn', id: 'colCancel', onclick: function () { closeModal(); } }, 'Cancel')));
    draw(); $('modal').hidden = false;
  }

  // ------------------------------------------------------------------ Current ticket highlight + Special Export + saved reports (Update 7)
  // The highlight is only a visual marker; nothing here ever modifies the imported workbook or the fault data.
  function recId(d, r) { var rw = d.data[r.row]; return d.name + '|' + (rw && rw.__src != null ? rw.__src : r.row); }
  function normHdr(x) { return String(x == null ? '' : x).toLowerCase().replace(/[\s_\-]+/g, ' ').trim(); }
  function cellText(v) { if (v === null || v === undefined) return ''; if (typeof v === 'number') return A.idText(v); var t = String(v).trim(); return /^#(N\/A|REF!|VALUE!|NAME\?|DIV\/0!|NULL!|NUM!)/i.test(t) ? '' : t; }
  function pickRecord(di, r, rid) {
    state.activeRec = { id: rid, di: di, row: r.row, a: r.a };
    var root = $('tab-records');
    if (root) {
      var old = root.querySelectorAll('tr.active'); for (var i = 0; i < old.length; i++) old[i].classList.remove('active');
      var nw = root.querySelectorAll('tr[data-rid]'); for (var j = 0; j < nw.length; j++) if (nw[j].getAttribute('data-rid') === rid) nw[j].classList.add('active');
    }
    updateCurrentLabel();
  }
  function updateCurrentLabel() {
    var e = $('curTicket'); if (!e) return;
    var ar = state.activeRec;
    if (!ar) { e.textContent = 'Click a row to highlight the ticket you are working on (double-click opens Special Export).'; return; }
    var f = extractFields(ar);
    e.textContent = 'Current ticket: ' + (f.ticket || ('row ' + ar.row)) + ' — ' + (f.name || '');
  }

  // ---- field detection (only what the source sheet really has; nothing is invented)
  function findCol(d, res, skip) {
    for (var k = 0; k < res.length; k++) for (var i = 0; i < d.headers.length; i++) {
      if (!d.headers[i] || (skip && skip.indexOf(i) >= 0)) continue;
      if (res[k].test(normHdr(d.headers[i]))) return i;
    }
    return -1;
  }
  var RE_TICKET = [/^ticket (number|id|no)$/, /^ticket$/, /^sn$/, /^serial (number|no)$/, /^serial$/, /^reference( number| no)?$/];
  var RE_LINE = [/^landline( number| no)?$/, /^(phone|telephone|tel)( number| no)?$/, /^msisdn$/, /^service (number|no)$/, /^dsl( number| no)?$/, /^(contact|mobile) (number|no)$/];
  var RE_REF = [/^(reference|references|reference link|reference number|wiki|wiki link|wiki reference|ir|ir link|ir reference)$/];
  var RE_REASON = [/^(reason|complaint reason|fault reason)$/], RE_COMMENT = [/^(comment|error comment)$/], RE_NAME = [/^agent name$/];
  var RE_LTYPE = [/^landline type$/], RE_LCOMMENT = [/^leader comment$/], RE_SRCID = [/^id$/];
  function mailFrom(ibs) { var m = /(?:^|[._\-\s@])(\d+)$/.exec(String(ibs || '').trim()); return m ? 'OUT' + m[1] : ''; }
  function normLType(x) { var t = String(x == null ? '' : x).trim().toUpperCase(); return t === 'FBB' || t === 'FV' ? t : ''; }
  var rcCache = {};
  function colMap(d) {   // which original columns can receive saved corrections (only columns that really exist)
    var k = d.name + '|' + d.sheetName; if (rcCache[k]) return rcCache[k];
    var t = findCol(d, RE_TICKET);
    return (rcCache[k] = { ticket: t, line: findCol(d, RE_LINE, [t]), type: findCol(d, RE_LTYPE), lc: findCol(d, RE_LCOMMENT), id: findCol(d, RE_SRCID) });
  }
  function extractFields(ar) {
    var d = state.model.depts[ar.di], rw = d.data[ar.row], H = d.headers, a = ar.a, cm = colMap(d);
    var cTicket = cm.ticket, cLine = cm.line;
    var cReason = findCol(d, RE_REASON), cComment = findCol(d, RE_COMMENT), cName = findCol(d, RE_NAME);
    var nm = cName >= 0 ? cellText(rw[cName]) : '';
    var ibs = d.keyCol >= 0 ? cellText(rw[d.keyCol]) : '';
    var src = {
      name: nm ? 'sheet column "' + H[cName] + '"' : 'employee roster',
      ibs: ibs ? 'sheet column "' + d.keyHeader + '"' : (a && a.bss ? 'employee roster' : ''),
      ticket: cTicket >= 0 ? 'sheet column "' + H[cTicket] + '"' : '',
      landline: cLine >= 0 ? 'sheet column "' + H[cLine] + '"' : '',
      reason: cReason >= 0 ? 'sheet column "' + H[cReason] + '"' : '', comment: cComment >= 0 ? 'sheet column "' + H[cComment] + '"' : ''
    };
    if (!ibs && a && a.bss && !a.virtual) ibs = String(a.bss);
    var tk = cTicket >= 0 ? cellText(rw[cTicket]) : '';
    return {
      name: nm || (a && !a.virtual ? String(a.name || '') : ''), ibs: ibs, mail: mailFrom(ibs),
      landline: cLine >= 0 ? cellText(rw[cLine]) : '', landlineType: cm.type >= 0 ? normLType(rw[cm.type]) : '', ticket: tk,
      dept: d.name, reason: cReason >= 0 ? cellText(rw[cReason]) : '', comment: cComment >= 0 ? cellText(rw[cComment]) : '',
      src: src, srcRow: rw.__src != null ? rw.__src : ar.row, sheet: d.sheetName || '',
      srcDept: d.name, srcId: cm.id >= 0 ? cellText(rw[cm.id]) : '', srcTicket: tk,
      own: ownerOf(a)
    };
  }
  // Stable source-record identity = original department + source sheet + source row + the source record's own id (or, if the sheet has none, its ORIGINAL ticket value).
  // Editable fields (ticket, landline, name, username, department) are never part of it.
  function fpOf(srcId, srcTicket) { return srcId ? String(srcId) : (srcTicket ? '~' + srcTicket : ''); }
  function reportId(f) { return [f.srcDept, f.sheet, f.srcRow, fpOf(f.srcId, f.srcTicket)].join('|'); }
  function normalizeReport(r) {   // accepts Update 6 reports (no source fields) and Update 7 reports
    var o = {}; Object.keys(r).forEach(function (k) { o[k] = r[k]; });
    if (typeof o.srcDept !== 'string') o.srcDept = String(o.id || '').split('|')[0] || String(o.dept || '');
    ['ownMgr', 'ownMgrId', 'ownSpv', 'ownSpvId', 'ownTlKey', 'ownTlLabel', 'ownTlId', 'ownBss', 'sheet', 'srcId', 'srcTicket', 'landlineType', 'employee', 'ibs', 'mail', 'landline', 'ticket', 'dept', 'reason', 'comment', 'leaderComment', 'reference', 'leader', 'supervisor', 'reviewDate', 'savedAt', 'file'].forEach(function (k) { if (o[k] == null) o[k] = ''; o[k] = String(o[k]); });
    o.landlineType = normLType(o.landlineType);
    if (o.srcRow == null) o.srcRow = '';
    return o;
  }

  // ---- persistence: IndexedDB (versioned; an upgrade never deletes data). Falls back to memory only if the browser refuses IndexedDB.
  var DB_NAME = 'we_faulty_analyzer', DB_VER = 2, STORE = 'reports', META = 'ticketMeta', ELOG = 'emailLog';   // v2 adds two NEW stores; the reports store and its data are never touched by the upgrade
  var reports = [], dbHandle = null, dbMode = 'pending', dbReady = null, idxCache = null;
  function openDb() {
    if (dbReady) return dbReady;
    dbReady = new Promise(function (res) {
      try {
        if (!window.indexedDB) { dbMode = 'memory'; return res(null); }
        var q = window.indexedDB.open(DB_NAME, DB_VER);
        q.onupgradeneeded = function () { var db = q.result; if (!db.objectStoreNames.contains(STORE)) db.createObjectStore(STORE, { keyPath: 'id' }); if (!db.objectStoreNames.contains(META)) db.createObjectStore(META, { keyPath: 'id' }); if (!db.objectStoreNames.contains(ELOG)) db.createObjectStore(ELOG, { autoIncrement: true }); };
        q.onsuccess = function () { dbHandle = q.result; dbMode = 'idb'; res(dbHandle); };
        q.onerror = q.onblocked = function () { dbMode = 'memory'; res(null); };
      } catch (e) { dbMode = 'memory'; res(null); }
    });
    return dbReady;
  }
  function tx(mode, fn, store) {
    return openDb().then(function (db) {
      if (!db) return null;
      return new Promise(function (res, rej) { var t = db.transaction(store || STORE, mode), s = t.objectStore(store || STORE), out = fn(s); t.oncomplete = function () { res(out && out.result !== undefined ? out.result : null); }; t.onerror = t.onabort = function () { rej(t.error || new Error('Storage error')); }; });
    });
  }
  function loadReports() {
    return tx('readonly', function (s) { return s.getAll(); }).then(function (all) { if (all) reports = all.map(normalizeReport); sortReports(); idxCache = null; updateSavedCount(); return reports; }).catch(function () { dbMode = 'memory'; return reports; });
  }
  function sortReports() { reports.sort(function (x, y) { return (x.savedAt || '') < (y.savedAt || '') ? -1 : (x.savedAt || '') > (y.savedAt || '') ? 1 : 0; }); }
  function putReports(list) {   // upsert by id: never creates a duplicate
    list.forEach(function (r) { var k = -1; for (var i = 0; i < reports.length; i++) if (reports[i].id === r.id) { k = i; break; } if (k >= 0) reports[k] = r; else reports.push(r); });
    sortReports(); idxCache = null; updateSavedCount();
    return tx('readwrite', function (s) { list.forEach(function (r) { s.put(r); }); return null; }).then(function () { return dbMode === 'idb'; }).catch(function () { dbMode = 'memory'; return false; });
  }
  function replaceReports(list) {   // one transaction: either the whole replacement is stored or nothing changes
    var prev = reports; reports = list.slice(); sortReports(); idxCache = null; updateSavedCount();
    return tx('readwrite', function (s) { s.clear(); list.forEach(function (r) { s.put(r); }); return null; }).then(function () { return true; }).catch(function (e) { reports = prev; idxCache = null; updateSavedCount(); throw e; });
  }
  function clearReports() {
    reports = []; idxCache = null; updateSavedCount();
    return tx('readwrite', function (s) { return s.clear(); }).then(function () { return tx('readwrite', function (s) { return s.clear(); }, META); }).then(function () { metaCache = {}; }).catch(function () { dbMode = 'memory'; });
  }
  // ---- Ticket metadata (original ticket creation date + actual source status), stored SEPARATELY from the saved reports; never mixed with savedAt or internal review info
  var metaCache = {};
  function loadMeta() { return tx('readonly', function (s) { return s.getAll(); }, META).then(function (all) { if (all) { metaCache = {}; all.forEach(function (m) { metaCache[m.id] = m; }); } return metaCache; }).catch(function () { return metaCache; }); }
  function putMeta(list) { list = list.map(function (m) { var o = metaCache[m.id], c = {}; if (o) Object.keys(o).forEach(function (k) { c[k] = o[k]; }); Object.keys(m).forEach(function (k) { c[k] = m[k]; }); return (metaCache[m.id] = c); }); return list.length ? tx('readwrite', function (s) { list.forEach(function (m) { s.put(m); }); return null; }, META).catch(function () { return null; }) : Promise.resolve(null); }
  function replaceMeta(list) { metaCache = {}; list.forEach(function (m) { metaCache[m.id] = m; }); return tx('readwrite', function (s) { s.clear(); list.forEach(function (m) { s.put(m); }); return null; }, META).catch(function () { return null; }); }
  function logEmail(entry) { entry.at = new Date().toISOString(); return tx('readwrite', function (s) { s.add(entry); return null; }, ELOG).catch(function () { return null; }); }
  function updateSavedCount() { var e = $('spCount'); if (e) e.textContent = storageNote(); }
  function storageNote() {
    var n = reports.length + ' report(s) saved';
    return dbMode === 'idb' ? n + ' on this computer (browser storage).' : dbMode === 'memory' ? n + ' — browser storage is NOT available: reports are kept only until this page is closed. Use "Backup JSON" to keep them.' : n + '.';
  }
  var LEADERS_KEY = 'we_faulty_analyzer_leaders_v1';
  function loadLeaders() { var o = { leader: 'Tarek', supervisor: 'Islam Swailem' }; try { var j = JSON.parse(window.localStorage.getItem(LEADERS_KEY) || 'null'); if (j && typeof j === 'object') { if (typeof j.leader === 'string') o.leader = j.leader; if (typeof j.supervisor === 'string') o.supervisor = j.supervisor; } } catch (e) { /* storage unavailable */ } return o; }
  function saveLeaders(o) { try { window.localStorage.setItem(LEADERS_KEY, JSON.stringify(o)); } catch (e) { /* ignore */ } }
  function todayISO() { var t = new Date(); return t.getFullYear() + '-' + pad(t.getMonth() + 1) + '-' + pad(t.getDate()); }
  function sameSource(a, b) {   // same original record? (fingerprint wildcard only for Update 6 reports that never stored one)
    if (a.srcDept !== b.srcDept || a.sheet !== b.sheet || String(a.srcRow) !== String(b.srcRow)) return false;
    var x = fpOf(a.srcId, a.srcTicket), y = fpOf(b.srcId, b.srcTicket);
    return x === y || !x || !y;
  }
  function findBySource(f) { for (var i = 0; i < reports.length; i++) if (sameSource(reports[i], f)) return reports[i]; return null; }

  // ---- Normal Excel export: saved corrections are applied to an exported COPY only (never to the workbook in memory), matched by the stable source identity
  var appliedIds = {}, skippedIds = {};
  function reportIndex() {
    if (idxCache) return idxCache; var m = {};
    reports.forEach(function (r) { var k = r.srcDept + '|' + r.sheet + '|' + r.srcRow; (m[k] = m[k] || []).push(r); });
    return (idxCache = m);
  }
  function overlayCell(d, rw, c, v) {
    var cm = colMap(d); if (d.__refc === undefined) d.__refc = findCol(d, RE_REF);
    if (c !== cm.ticket && c !== cm.line && c !== cm.type && c !== cm.lc && c !== d.__refc) return v;
    var list = reportIndex()[d.name + '|' + d.sheetName + '|' + rw.__src]; if (!list) return v;
    var rowId = cm.id >= 0 ? cellText(rw[cm.id]) : '', rowTicket = cm.ticket >= 0 ? cellText(rw[cm.ticket]) : '', rep = null;
    for (var i = 0; i < list.length; i++) {
      var r = list[i], bad = false;
      if (r.srcId) bad = !rowId || r.srcId !== rowId; else if (r.srcTicket && rowTicket && r.srcTicket !== rowTicket) bad = true;
      if (bad) { skippedIds[r.id] = true; continue; }
      rep = r; break;
    }
    if (!rep) return v;
    var nv = c === cm.ticket ? rep.ticket : c === cm.line ? rep.landline : c === cm.type ? rep.landlineType : c === d.__refc ? rep.reference : rep.leaderComment;
    if (!nv || nv === cellText(v)) return v;   // an empty saved value never blanks an original cell
    appliedIds[rep.id] = true; return nv;
  }

  // ---- Special Export form (opens in the existing modal)
  function cpBtn(get, what) {   // subtle copy control for one value; never reaches the table row / current-ticket state
    return h('button', { class: 'cpy', type: 'button', title: 'Copy ' + what, 'aria-label': 'Copy ' + what, onclick: function (e) {
      e.preventDefault(); e.stopPropagation();
      var t = String(get() == null ? '' : get()); if (!t.trim()) { toast('Nothing to copy — ' + what + ' is empty', true); return; }
      copyText(t).then(function (ok) { toast(ok ? 'Copied successfully' : 'Copy failed — select the text and press Ctrl+C', !ok); });
    } }, '⧉');
  }
  function hierDefaults(f, ld) {   // Team Leader / Supervisor defaults for a NEW report: top selection when it fits the ticket's roster owner, else the roster owner, else the last saved values
    var sel = hierSel(), m = state.model, own = f.own || {};
    var selTl = sel.tl ? (m.tlInfo[sel.tl] ? m.tlInfo[sel.tl].label : sel.tl) : '';
    var r = {};
    if (sel.tl && (!own.tlKey || own.tlKey === sel.tl)) { r.leader = selTl; r.tlNote = 'the Team Leader selected at the top'; }
    else if (own.tlLabel) { r.leader = own.tlLabel; r.tlNote = sel.tl ? 'the roster Team Leader of this ticket (the top selection belongs to someone else)' : 'the roster Team Leader of this ticket'; }
    else { r.leader = ld.leader; r.tlNote = 'your last saved Team Leader'; }
    if (sel.spv && (!own.spv || own.spv === sel.spv)) { r.sup = sel.spv; r.supNote = 'the Supervisor selected at the top'; }
    else if (own.spv) { r.sup = own.spv; r.supNote = sel.spv ? 'the roster Supervisor of this ticket (the top selection belongs to someone else)' : 'the roster Supervisor of this ticket'; }
    else { r.sup = ld.supervisor; r.supNote = 'your last saved Supervisor'; }
    return r;
  }
  function openSpecialExport() {
    var body = $('modalBody'); body.textContent = '';
    body.appendChild(h('h2', { text: 'Special Export' }));
    var ar = state.activeRec;
    var live = h('div', { id: 'spForm' });
    body.appendChild(live);
    if (!ar || !state.model || !state.model.depts[ar.di]) {
      live.appendChild(h('div', { class: 'note', id: 'spNone', text: 'No ticket is highlighted. Close this window, click the row you are working on in the table (double-click opens this form), then open Special Export again.' }));
    } else {
      var f = extractFields(ar), saved = findBySource(f), ld = loadLeaders(), dfl = hierDefaults(f, ld);
      var v = saved ? { name: saved.employee, ibs: saved.ibs, mail: saved.mail, landline: saved.landline, lt: saved.landlineType, ticket: saved.ticket, dept: saved.dept, lc: saved.leaderComment, ref: saved.reference || '', leader: saved.leader, sup: saved.supervisor } :
        { name: f.name, ibs: f.ibs, mail: f.mail, landline: f.landline, lt: f.landlineType, ticket: f.ticket, dept: f.dept, lc: '', ref: '', leader: dfl.leader, sup: dfl.sup };
      var mailTouched = !!(saved && saved.mail !== mailFrom(saved.ibs));
      var inputs = {};
      var warn = h('div', { class: 'alert warn', id: 'spWarn', hidden: true });
      function field(key, label, srcNote) {
        var inp = h('input', { type: 'text', id: 'sp_' + key, value: v[key] || '', dir: 'auto', oninput: function () { v[key] = inp.value; mark(key); if (key === 'ibs' && !mailTouched) { v.mail = mailFrom(inp.value); inputs.mail.value = v.mail; mark('mail'); } if (key === 'mail') mailTouched = true; checkMail(); } });
        inputs[key] = inp;
        var note = h('div', { class: 'fnote', id: 'spn_' + key, text: srcNote });
        return h('label', { class: 'sp-field' }, h('span', { class: 'flabel' }, label, cpBtn(function () { return inp.value; }, label)), inp, note);
      }
      function mark(key) { var inp = inputs[key]; if (inp) inp.classList.toggle('empty', !inp.value.trim()); }
      function checkMail() { var w = $('spWarn'); if (!w) return; var bad = !inputs.mail.value.trim(); w.hidden = !bad; w.textContent = bad ? (inputs.ibs.value.trim() ? 'Mail Address is empty: the IBS username has no valid final number, so nothing was generated. Type it manually if needed.' : 'Mail Address is empty: there is no IBS username to generate it from.') : ''; }
      var lt = h('select', { id: 'sp_ltype', 'aria-label': 'Landline Type', onchange: function () { v.lt = lt.value; } }, ['', 'FBB', 'FV'].map(function (o) { return h('option', { value: o, selected: o === v.lt, text: o || 'None' }); }));
      var lineField = field('landline', 'Landline Number / Type', f.src.landline ? 'From ' + f.src.landline : 'Not in this sheet — left empty, type it if needed');
      var lineInp = inputs.landline, lineRow = h('div', { class: 'sp-line' }); lineField.insertBefore(lineRow, lineInp); lineRow.appendChild(lineInp); lineRow.appendChild(lt); lineRow.appendChild(cpBtn(function () { return lt.value; }, 'Landline Type'));
      var grid = h('div', { class: 'sp-grid' },
        field('name', 'Full Employee Name', 'From ' + f.src.name),
        field('ibs', 'IBS Username', f.src.ibs ? 'From ' + f.src.ibs : 'Not found — type it'),
        field('mail', 'Mail Address (OUT + final number of the IBS username)', 'Generated from the IBS username — editable'),
        lineField,
        field('ticket', 'Ticket Number / SN', f.src.ticket ? 'From ' + f.src.ticket : 'Not in this sheet — left empty, type it if needed'),
        field('dept', 'Department', 'From the selected department'));
      live.appendChild(h('div', { class: 'note', text: 'Report for the highlighted ticket (source row ' + f.srcRow + (f.sheet ? ', sheet "' + f.sheet + '"' : '') + '). Fields are filled from the source sheet where the column exists; empty fields are yours to complete. Nothing here changes the imported workbook.' }));
      if (saved) live.appendChild(h('div', { class: 'note', text: 'A report for this ticket was already saved on ' + saved.reviewDate + ' — your saved values are shown. Saving again updates it (no duplicate is created).' }));
      live.appendChild(grid); live.appendChild(warn);
      Object.keys(inputs).forEach(mark); checkMail();
      var ro = function (label, val, srcNote) { return h('div', { class: 'sp-field' }, h('span', { class: 'flabel' }, label, cpBtn(function () { return val; }, label)), h('div', { class: 'ro', text: val }), h('div', { class: 'fnote', text: srcNote })); };
      live.appendChild(h('div', { class: 'sp-grid' }, ro('Original Fault Reason (read-only)', f.reason, f.src.reason ? 'From ' + f.src.reason : 'Not in this sheet'), ro('Original Source Comment (read-only)', f.comment, f.src.comment ? 'From ' + f.src.comment : 'Not in this sheet')));
      var lc = h('textarea', { id: 'sp_lc', rows: 4, placeholder: 'Write your comment about this fault…', oninput: function () { v.lc = lc.value; } }); lc.value = v.lc || '';
      live.appendChild(h('label', { class: 'sp-field' }, h('span', { class: 'flabel' }, 'Leader Comment (yours — kept separate from the source comment)', cpBtn(function () { return lc.value; }, 'Leader Comment')), lc));
      var rf = h('input', { type: 'text', id: 'sp_reference', dir: 'auto', placeholder: 'Optional — reference number, internal reference, Wiki / IR link', value: v.ref, oninput: function () { v.ref = rf.value; refNote(); } }), rfNote = h('div', { class: 'fnote', id: 'spn_reference' });
      function refNote() { var u = refUrl(rf.value); rfNote.textContent = !rf.value.trim() ? 'Optional. Left empty it is simply omitted everywhere (no empty label, no invented reference).' : u ? 'Valid link — it will be clickable in the Email Preview and opens in a new tab.' : 'Plain-text reference (not a web link) — shown as ordinary reference information.'; }
      refNote();
      var rfOpen = h('button', { class: 'cpy', type: 'button', id: 'sp_refopen', title: 'Open this link in a new tab', 'aria-label': 'Open reference link', onclick: function (e) { e.preventDefault(); e.stopPropagation(); var u = refUrl(rf.value); if (u) window.open(u, '_blank', 'noopener,noreferrer'); else toast('Not a valid http(s) link', true); } }, '↗');
      live.appendChild(h('label', { class: 'sp-field' }, h('span', { class: 'flabel' }, 'Reference (optional)', cpBtn(function () { return rf.value; }, 'Reference'), rfOpen), rf, rfNote));
      var li = h('input', { type: 'text', id: 'sp_leader', value: v.leader, oninput: function () { v.leader = li.value; } }), si = h('input', { type: 'text', id: 'sp_sup', value: v.sup, oninput: function () { v.sup = si.value; } });
      live.appendChild(h('div', { class: 'sp-grid' }, h('label', { class: 'sp-field' }, h('span', { class: 'flabel' }, 'Team Leader', cpBtn(function () { return li.value; }, 'Team Leader')), li), h('label', { class: 'sp-field' }, h('span', { class: 'flabel' }, 'Supervisor', cpBtn(function () { return si.value; }, 'Supervisor')), si)));
      if (!saved) live.appendChild(h('div', { class: 'fnote', id: 'spn_hier', text: 'Team Leader and Supervisor default to ' + dfl.tlNote + ' / ' + dfl.supNote + ' — both stay editable and your saved values are never overwritten when you reopen the report.' }));
      live.appendChild(h('div', { style: 'display:flex;gap:8px;margin:12px 0 4px;flex-wrap:wrap' },
        h('button', { class: 'btn primary', id: 'spSave', onclick: function () {
          var again = findBySource(f);   // re-check at save time: the same source record always updates its one report
          var rep = { id: again ? again.id : reportId(f), v: 2, srcDept: f.srcDept, sheet: f.sheet, srcRow: f.srcRow, srcId: f.srcId, srcTicket: f.srcTicket, ownMgr: f.own.mgr, ownMgrId: f.own.mgrId, ownSpv: f.own.spv, ownSpvId: f.own.spvId, ownTlKey: f.own.tlKey, ownTlLabel: f.own.tlLabel, ownTlId: f.own.tlId, ownBss: f.own.bss,
            dept: v.dept.trim(), employee: v.name.trim(), ibs: v.ibs.trim(), mail: v.mail.trim(), landlineType: v.lt, landline: v.landline.trim(), ticket: v.ticket.trim(),
            reason: f.reason, comment: f.comment, leaderComment: v.lc, leader: v.leader.trim(), supervisor: v.sup.trim(), reference: v.ref.trim(), reviewDate: todayISO(), savedAt: new Date().toISOString(), file: state.fileName || '' };
          saveLeaders({ leader: rep.leader, supervisor: rep.supervisor });
          var loc0 = locateSource(rep), mt0 = loc0 ? [ticketMetaOf(loc0.d, loc0.ri, rep.id)] : [];
          putReports([rep]).then(function (persisted) { return putMeta(mt0).then(function () { return persisted; }); }).then(function (persisted) {
            closeModal();
            msg('Report saved for ' + (rep.ticket || ('row ' + rep.srcRow)) + ' — ' + (rep.employee || 'employee') + '. ' + (persisted ? reports.length + ' report(s) saved on this computer.' : 'Warning: browser storage is not available, so it is kept only until this page is closed — use Backup JSON.'), persisted ? 'ok' : 'warn');
          });
        } }, 'Save report & continue'),
        h('button', { class: 'btn', id: 'spCopyAll', type: 'button', title: 'Copy every field of this report as clean text', onclick: function () {
          var mt = ticketMetaOf(state.model.depts[ar.di], ar.row, ''), L = [['Employee Name', v.name], ['IBS Username', v.ibs], ['OUT / Employee ID', v.mail], ['Landline Number', v.landline], ['Landline Type', v.lt], ['Ticket / SN', v.ticket], ['Department', v.dept], ['Ticket Creation Date', mt.ticketDay !== null && mt.ticketDay !== undefined ? fmtDay(mt.ticketDay) : ''], ['Actual Ticket Status', mt.status], ['Fault Reason', f.reason], ['Original Source Comment', f.comment], ['Leader Comment', v.lc], ['Reference', v.ref], ['Team Leader', v.leader], ['Supervisor', v.sup]];
          copyText(L.filter(function (x) { return String(x[1] || '').trim() !== ''; }).map(function (x) { return x[0] + ': ' + String(x[1]).trim(); }).join('\n')).then(function (ok) { toast(ok ? 'Copied successfully' : 'Copy failed — select the text and press Ctrl+C', !ok); });
        } }, 'Copy All Report Details'),
        h('button', { class: 'btn', id: 'spCancel', onclick: function () { closeModal(); } }, 'Cancel')));
    }
    body.appendChild(h('hr', { class: 'sp-hr' }));
    body.appendChild(h('div', { class: 'sp-saved' },
      h('div', { class: 'note', id: 'spCount', text: storageNote() }),
      h('div', { style: 'display:flex;gap:8px;flex-wrap:wrap;margin-top:6px' },
        h('button', { class: 'btn sm', id: 'spExport', onclick: function () { exportSpecial('all'); } }, 'Export saved reports (Excel)'),
        h('button', { class: 'btn sm', id: 'spClear', onclick: function () { askClear(); } }, 'Clear saved reports…')),
      h('div', { id: 'spClearBox' })));
    $('modal').hidden = false;
    openDb().then(function () { if (!reports.length) loadReports(); else updateSavedCount(); });
  }
  function askClear() {
    var box = $('spClearBox'); if (!box) return; box.textContent = '';
    if (!reports.length) { box.appendChild(h('div', { class: 'note', text: 'There are no saved reports to clear.' })); return; }
    box.appendChild(h('div', { class: 'alert warn', style: 'margin-top:8px' }, 'Delete all ' + reports.length + ' saved report(s) from this computer? This cannot be undone — use Backup JSON first if unsure. ',
      h('button', { class: 'btn sm', id: 'spClearYes', onclick: function () { clearReports().then(function () { box.textContent = ''; box.appendChild(h('div', { class: 'note', text: 'All saved reports were deleted.' })); }); } }, 'Yes, delete'),
      ' ', h('button', { class: 'btn sm', id: 'spClearNo', onclick: function () { box.textContent = ''; } }, 'Cancel')));
  }

  // ---- Organizational ownership (Manager / Supervisor / Team Leader) stored with every saved report; never derived from the agent name alone
  var ownMapCache = {};
  function ownerOf(a) {
    a = a || {};
    return { mgr: String(a.mgr || ''), mgrId: String(a.mgrId == null ? '' : a.mgrId), spv: String(a.spv || ''), spvId: String(a.spvId == null ? '' : a.spvId), tlKey: String(a.tlKey || ''), tlLabel: String(a.tlLabel || ''), tlId: String(a.tlId == null ? '' : a.tlId), bss: a.virtual ? '' : String(a.bss || '') };
  }
  function ensureOwnership() {   // backfills reports saved before ownership was stored, from the loaded workbook; unresolved ones stay "unknown"
    var m = state.model; if (!m || !reports.length) return Promise.resolve(0);
    var fix = [];
    reports.forEach(function (r) {
      if (r.ownTlKey) return;
      var di = -1; m.depts.forEach(function (d, i) { if (d.name === r.srcDept && d.sheetName === r.sheet) di = i; });
      if (di < 0) return;
      var d = m.depts[di], ri = -1; for (var i = 0; i < d.data.length; i++) if (String(d.data[i].__src) === String(r.srcRow)) { ri = i; break; }
      if (ri < 0) return;
      var cm = colMap(d), rw = d.data[ri], rowId = cm.id >= 0 ? cellText(rw[cm.id]) : '', rowTicket = cm.ticket >= 0 ? cellText(rw[cm.ticket]) : '';
      if (r.srcId ? (!rowId || r.srcId !== rowId) : (r.srcTicket && rowTicket && r.srcTicket !== rowTicket)) return;   // different workbook: do not guess
      var map = ownMapCache[d.name];
      if (!map) { map = ownMapCache[d.name] = {}; if (d.byAgent) m.agents.forEach(function (a) { A.recRows(d, a, m.rf).forEach(function (x) { map[x] = a; }); }); }
      var a = map[ri]; if (!a) return;
      var o = ownerOf(a), c = normalizeReport(r);
      c.ownMgr = o.mgr; c.ownMgrId = o.mgrId; c.ownSpv = o.spv; c.ownSpvId = o.spvId; c.ownTlKey = o.tlKey; c.ownTlLabel = o.tlLabel; c.ownTlId = o.tlId; c.ownBss = o.bss;
      fix.push(c);
    });
    return fix.length ? putReports(fix).then(function () { return fix.length; }) : Promise.resolve(0);
  }
  function hierSel() { var f = state.f; return { mgr: f.mgr || '', spv: f.spv || '', tl: f.tl || '' }; }
  function hierText(sel) {
    var m = state.model, p = [];
    if (sel.mgr) p.push('Manager "' + sel.mgr + '"'); if (sel.spv) p.push('Supervisor "' + sel.spv + '"');
    if (sel.tl) p.push('Team Leader "' + (m.tlInfo[sel.tl] ? m.tlInfo[sel.tl].label : sel.tl) + '"');
    return p.length ? p.join(' › ') : 'all Managers / Supervisors / Team Leaders';
  }
  function hierConsistent(sel) {   // is there at least one employee under exactly this Manager/Supervisor/Team Leader combination?
    if (!sel.mgr && !sel.spv && !sel.tl) return true;
    return state.model.agents.some(function (a) { return !a.virtual && (!sel.mgr || a.mgr === sel.mgr) && (!sel.spv || a.spv === sel.spv) && (!sel.tl || a.tlKey === sel.tl); });
  }
  function inHier(r, sel) { return (!sel.mgr || r.ownMgr === sel.mgr) && (!sel.spv || r.ownSpv === sel.spv) && (!sel.tl || r.ownTlKey === sel.tl); }

  // ---- Special Excel export: ONLY saved reports; Department scope (current / all) AND the active Manager / Supervisor / Team Leader selection are applied together
  var REPORT_COLS = [['No.', 6], ['Team Leader', 26], ['Supervisor', 24], ['IBS Username', 24], ['Landline Type', 13], ['Landline Number', 16], ['Ticket / SN', 20], ['Department', 18], ['Fault Reason', 28], ['Original Source Comment', 40], ['Leader Comment', 40], ['Reference', 36], ['Review Date', 14]];
  function deptOrder(name) { var m = state.model; if (m) for (var i = 0; i < m.depts.length; i++) if (m.depts[i].name === name) return i; return 999; }
  async function exportSpecial(scope) {
    try {
      var cur = null, m = state.model;
      if (scope === 'current') {
        cur = m && state.f.dept >= 0 && m.depts[state.f.dept] ? m.depts[state.f.dept].name : null;
        if (!cur) { msg('Select a department in the Department filter first, or use "Special Export – All Departments".', 'warn'); return; }
      }
      await openDb(); await loadReports(); await ensureOwnership();
      var sel = hierSel(), narrowed = !!(sel.mgr || sel.spv || sel.tl), where = hierText(sel) + (cur ? ' in ' + cur : ' in all departments');
      if (!hierConsistent(sel)) { msg('The current Manager / Supervisor / Team Leader selection is inconsistent (no employee belongs to all of ' + hierText(sel) + '). Nothing was exported — change or reset the selection.', 'warn'); return; }
      var inDept = reports.filter(function (r) { return !cur || r.srcDept === cur; });
      var list = inDept.filter(function (r) { return inHier(r, sel); });
      var unknown = narrowed ? inDept.filter(function (r) { return !r.ownTlKey; }).length : 0;
      if (!list.length) { msg((narrowed ? 'No saved Special Export reports match ' + where + '. Nothing was exported (the scope was not widened).' : 'There are no saved Special Export reports' + (cur ? ' for ' + cur : '') + ' yet.') + (unknown ? ' ' + unknown + ' saved report(s) have no identified Team Leader (saved from a different workbook) and cannot be matched.' : ''), 'warn'); return; }
      list.sort(function (x, y) { var a = deptOrder(x.srcDept), b = deptOrder(y.srcDept); if (a !== b) return a - b; if (x.srcDept !== y.srcDept) return x.srcDept < y.srcDept ? -1 : 1; return (x.savedAt || '') < (y.savedAt || '') ? -1 : (x.savedAt || '') > (y.savedAt || '') ? 1 : 0; });
      var rows = [REPORT_COLS.map(function (c) { return { v: c[0], s: 'hdr' }; })];
      list.forEach(function (r, i) {
        var t = function (x) { return x === '' || x == null ? null : { v: String(x), s: 'cell' }; };
        rows.push([{ v: i + 1, s: 'cell' }, t(r.leader || r.ownTlLabel), t(r.supervisor || r.ownSpv), t(r.ibs), t(r.landlineType), t(r.landline), t(r.ticket), t(r.dept), t(r.reason), t(r.comment), t(r.leaderComment), t(r.reference), t(r.reviewDate)]);
      });
      var sheets = [{ name: 'Special Export', rows: rows, widths: REPORT_COLS.map(function (c) { return c[1]; }), freeze: 1, filterRow: 1, rtl: false }];
      var cnt = {}, order = []; list.forEach(function (r) { if (!cnt[r.srcDept]) { cnt[r.srcDept] = 0; order.push(r.srcDept); } cnt[r.srcDept]++; });
      if (!cur) {
        var sr = [[{ v: 'Department', s: 'hdr' }, { v: 'Saved Reports', s: 'hdr' }]];
        order.forEach(function (n) { sr.push([{ v: n, s: 'cell' }, { v: cnt[n], s: 'num' }]); });
        sr.push([{ v: 'Total', s: 'bold' }, { v: list.length, s: 'num' }]);
        sr.push([]); sr.push([{ v: 'Scope', s: 'bold' }, hierText(sel)]);
        sheets.push({ name: 'Summary', rows: sr, widths: [28, 40], freeze: 1, rtl: false });
      }
      var blob = await XWriter.build({ sheets: sheets });
      var tag = sel.tl ? (m.tlInfo[sel.tl] ? m.tlInfo[sel.tl].label : sel.tl) : (sel.spv || sel.mgr || 'All');
      var fname = 'Special_Export_' + (cur ? safeName(cur) : 'All_Departments') + '_' + safeName(tag) + '_' + stamp().file + '.xlsx';
      download(blob, fname); msg('Special Export: ' + list.length + ' saved report(s) for ' + where + ' → ' + fname + (unknown ? ' (' + unknown + ' report(s) with no identified Team Leader were not included)' : ''), 'ok');
    } catch (e) { msg('Special Export failed: ' + (e && e.message ? e.message : e), 'err'); }
  }

  // ---- Global Backup JSON / Restore Backup (main toolbar)
  var BACKUP_KIND = 'special-export-reports', BACKUP_VER = 4;   // v4 = v3 + optional ticketMeta; v1-v3 backups still restore
  async function backupReports() {
    await openDb(); await loadReports(); await ensureOwnership(); await loadMeta();
    if (!reports.length) { msg('There are no saved Special Export reports to back up yet.', 'warn'); return; }
    var byDept = {}; reports.forEach(function (r) { byDept[r.srcDept] = (byDept[r.srcDept] || 0) + 1; });
    var j = { app: 'WE Faulty Analyzer', kind: BACKUP_KIND, version: BACKUP_VER, exportedAt: new Date().toISOString(), sourceWorkbook: state.fileName || '', counts: { total: reports.length, byDepartment: byDept }, reports: reports, ticketMeta: Object.keys(metaCache).map(function (k) { return metaCache[k]; }).filter(function (m) { return reports.some(function (r) { return r.id === m.id; }); }) };
    var blob = new Blob([JSON.stringify(j, null, 1)], { type: 'application/json' });
    var fname = 'My_TL_Backup_' + todayISO() + '.json'; download(blob, fname); msg('Backup of ' + reports.length + ' saved report(s) → ' + fname, 'ok');
  }
  function validateBackup(j) {   // throws a readable Error; never touches stored data
    if (!j || typeof j !== 'object' || Array.isArray(j)) throw new Error('the file is not a backup created by this application');
    if (j.kind !== BACKUP_KIND) throw new Error('the file is not a Special Export backup');
    if (typeof j.version !== 'number' || j.version < 1) throw new Error('the backup has no valid version');
    if (j.version > BACKUP_VER) throw new Error('the backup was created by a newer version of the application (backup version ' + j.version + ')');
    if (!Array.isArray(j.reports)) throw new Error('the backup has no reports list');
    var seen = {}, out = [];
    j.reports.forEach(function (r, i) {
      if (!r || typeof r !== 'object' || Array.isArray(r)) throw new Error('entry ' + (i + 1) + ' is not a report');
      if (typeof r.id !== 'string' || !r.id) throw new Error('entry ' + (i + 1) + ' has no identifier');
      if (r.srcRow === undefined || r.srcRow === null || r.srcRow === '') throw new Error('entry ' + (i + 1) + ' has no source row');
      ['employee', 'ibs', 'mail', 'landline', 'ticket', 'dept', 'leaderComment', 'reference', 'leader', 'supervisor', 'reviewDate', 'sheet', 'srcDept', 'srcId', 'landlineType', 'reason', 'comment', 'ownMgr', 'ownMgrId', 'ownSpv', 'ownSpvId', 'ownTlKey', 'ownTlLabel', 'ownTlId', 'ownBss'].forEach(function (k) {
        if (r[k] !== undefined && r[k] !== null && typeof r[k] !== 'string') throw new Error('entry ' + (i + 1) + ' has an invalid value for "' + k + '"');
      });
      var n = normalizeReport(r); if (!n.srcDept) throw new Error('entry ' + (i + 1) + ' has no source department');
      if (seen[n.id]) throw new Error('entry ' + (i + 1) + ' repeats identifier "' + n.id + '"');
      seen[n.id] = true; out.push(n);
    });
    return out;
  }
  function validateMeta(j) {   // optional (absent in v1-v3 backups); malformed → the whole file is rejected, nothing changes
    if (j.ticketMeta === undefined) return [];
    if (!Array.isArray(j.ticketMeta)) throw new Error('ticketMeta is not a list');
    return j.ticketMeta.map(function (m, i) { if (!m || typeof m !== 'object' || typeof m.id !== 'string' || !m.id) throw new Error('ticket metadata entry ' + (i + 1) + ' is invalid'); return m; });
  }
  function restoreReports() {
    var inp = h('input', { type: 'file', accept: '.json,application/json', style: 'display:none', id: 'spRestoreFile' });
    inp.addEventListener('change', function () {
      var file = inp.files && inp.files[0]; inp.remove(); if (!file) return;
      var fr = new FileReader();
      fr.onerror = function () { msg('Restore failed: the file could not be read. Nothing was changed.', 'err'); };
      fr.onload = function () {
        var list, meta;
        try { var j = JSON.parse(String(fr.result)); list = validateBackup(j); j.__meta = validateMeta(j); meta = j; }
        catch (e) { msg('Restore failed: invalid backup — ' + (e && e.message ? e.message : e) + '. Nothing was changed.', 'err'); return; }
        openDb().then(loadReports).then(function () { showRestoreChoice(list, meta, file.name); });
      };
      fr.readAsText(file);
    });
    document.body.appendChild(inp); inp.click();
  }
  function showRestoreChoice(list, meta, fname) {
    var body = $('modalBody'); body.textContent = '';
    body.appendChild(h('h2', { text: 'Restore Backup' }));
    body.appendChild(h('div', { class: 'note', text: 'File: ' + fname + ' — ' + list.length + ' saved report(s)' + (meta.exportedAt ? ', created ' + meta.exportedAt.slice(0, 10) : '') + '. Currently saved in the application: ' + reports.length + '.' }));
    var box = h('div', { id: 'rsBox' });
    function done(text, level) { closeModal(); msg(text, level || 'ok'); }
    function doMerge() {
      var add = 0, upd = 0, keep = 0, out = [], idMap = {};
      list.forEach(function (n) {
        var ex = findBySource(n) || (function () { for (var i = 0; i < reports.length; i++) if (reports[i].id === n.id) return reports[i]; return null; })();
        if (!ex) { add++; out.push(n); idMap[n.id] = n.id; return; }
        if ((n.savedAt || '') > (ex.savedAt || '')) { var c = normalizeReport(n); c.id = ex.id; out.push(c); upd++; idMap[n.id] = ex.id; } else keep++;
      });
      var mm = (meta.__meta || []).filter(function (x) { return idMap[x.id]; }).map(function (x) { var c = {}; Object.keys(x).forEach(function (k) { c[k] = x[k]; }); c.id = idMap[x.id]; return c; });
      putReports(out).then(function () { return putMeta(mm); }).then(function () { done('Merge finished: ' + add + ' added, ' + upd + ' updated, ' + keep + ' kept (your saved version was newer); other saved reports untouched. Total saved: ' + reports.length + '.'); }).catch(function (e) { done('Merge failed: ' + (e && e.message ? e.message : e), 'err'); });
    }
    function doReplace() { replaceReports(list).then(function () { return replaceMeta(meta.__meta || []); }).then(function () { done('Saved reports replaced by the backup: ' + reports.length + ' report(s).'); }).catch(function (e) { done('Replace failed, previous reports kept: ' + (e && e.message ? e.message : e), 'err'); }); }
    body.appendChild(h('div', { style: 'display:flex;gap:8px;flex-wrap:wrap;margin:10px 0' },
      h('button', { class: 'btn primary', id: 'rsMerge', title: 'Add the backup reports to the existing ones; matching records are updated, nothing is duplicated', onclick: doMerge }, 'Merge Backup'),
      h('button', { class: 'btn', id: 'rsReplace', title: 'Delete the existing saved reports and use only the backup', onclick: function () {
        box.textContent = '';
        box.appendChild(h('div', { class: 'alert warn' }, 'Replace all ' + reports.length + ' currently saved report(s) with the ' + list.length + ' report(s) from the backup? Existing reports that are not in the backup will be lost. ',
          h('button', { class: 'btn sm', id: 'rsReplaceYes', onclick: doReplace }, 'Yes, replace'), ' ', h('button', { class: 'btn sm', id: 'rsReplaceNo', onclick: function () { box.textContent = ''; } }, 'Cancel')));
      } }, 'Replace Saved Reports'),
      h('button', { class: 'btn', id: 'rsCancel', onclick: function () { closeModal(); msg('Restore cancelled. Nothing was changed.', 'info'); } }, 'Cancel')));
    body.appendChild(box); $('modal').hidden = false;
  }

  // ------------------------------------------------------------------ Update 9: Fault Record interaction, Ticket copy, Theme Manager
  var DBL_MS = 260, clickTimer = null, toastTimer = null;
  function clearRecord() {
    state.activeRec = null;
    var root = $('tab-records');
    if (root) { var old = root.querySelectorAll('tr.active'); for (var i = 0; i < old.length; i++) old[i].classList.remove('active'); }
    updateCurrentLabel();
  }
  // Single click: select (instant) / second separate click on the same row: unselect. The UNselect waits one double-click interval so a genuine double-click can cancel it (no flicker); selecting never waits.
  function rowClick(di, r, rid, ev) {
    if (hasSelection()) return;   // the user is selecting text to copy: do not change the highlighted row
    if (ev && ev.detail > 1) return;   // 2nd/3rd click of a double/triple click: the dblclick handler decides
    if (clickTimer) { clearTimeout(clickTimer); clickTimer = null; }
    if (state.activeRec && state.activeRec.id === rid) {
      clickTimer = setTimeout(function () { clickTimer = null; if (state.activeRec && state.activeRec.id === rid) clearRecord(); }, DBL_MS);
    } else pickRecord(di, r, rid);
  }
  function rowDbl(di, r, rid) {
    if (hasSelection()) return;
    if (clickTimer) { clearTimeout(clickTimer); clickTimer = null; }
    pickRecord(di, r, rid);   // the form always opens for the double-clicked row, which ends up highlighted
    openSpecialExport();
  }
  function toast(text, isErr) {
    var t = $('toast'); if (!t) return;
    t.textContent = text; t.className = 'toast' + (isErr ? ' err' : ''); t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, 1800);
  }
  function copyText(text) {   // Promise<boolean>; Clipboard API first, then a textarea + execCommand fallback (works on file:// and without permission)
    function fb() { try { var ta = h('textarea', { style: 'position:fixed;left:-9999px;top:0;opacity:0' }); ta.value = text; document.body.appendChild(ta); ta.select(); var ok = document.execCommand('copy'); ta.remove(); return ok; } catch (e) { return false; } }
    if (navigator.clipboard && navigator.clipboard.writeText) return navigator.clipboard.writeText(text).then(function () { return true; }, function () { return fb(); });
    return Promise.resolve(fb());
  }
  function refUrl(t) {   // a Reference that is a valid http(s) URL (original text preserved); '' otherwise — never guessed or constructed
    t = String(t || '').trim(); if (!t || /\s/.test(t)) return '';
    try { var u = new URL(t); return u.protocol === 'http:' || u.protocol === 'https:' ? t : ''; } catch (e) { return ''; }
  }
  function copyHtml(html, plain) {   // resolves 'rich' | 'plain' | false
    if (navigator.clipboard && window.ClipboardItem && navigator.clipboard.write) {
      try { return navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([plain], { type: 'text/plain' }) })]).then(function () { return 'rich'; }, function () { return copyHtmlLegacy(html, plain); }); } catch (e) { /* fall through */ }
    }
    return copyHtmlLegacy(html, plain);
  }
  function copyHtmlLegacy(html, plain) {   // rich copy (formatting is kept when pasted into Outlook); falls back to plain text
    return new Promise(function (res) {
      try {
        var box = h('div', { style: 'position:fixed;left:-9999px;top:0;opacity:0' }); box.innerHTML = html; document.body.appendChild(box);
        var rg = document.createRange(); rg.selectNodeContents(box); var sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(rg);
        var ok = document.execCommand('copy'); sel.removeAllRanges(); box.remove();
        if (ok) return res('rich');
      } catch (e) { /* fall through */ }
      copyText(plain).then(function (ok2) { res(ok2 ? 'plain' : false); });
    });
  }
  function makeTicketCell(td, text) {   // the Ticket ID cell: selectable on its own, copy affordance on hover, never touches the row selection
    td.className += ' tkt'; td.setAttribute('data-v', text); td.textContent = '';
    var tv = h('span', { class: 'tv', text: text }), cp = h('span', { class: 'cp', role: 'button', tabindex: '-1', title: 'Copy Ticket ID', 'aria-label': 'Copy Ticket ID' });
    td.appendChild(tv); td.appendChild(cp);
    td.addEventListener('click', function (ev) {
      ev.stopPropagation();
      if (ev.target === cp) { copyText(text).then(function (ok) { toast(ok ? 'Copied successfully' : 'Copy failed — select the text and press Ctrl+C', !ok); }); return; }
      try { var rg = document.createRange(); rg.selectNodeContents(tv); var s = window.getSelection(); s.removeAllRanges(); s.addRange(rg); } catch (e) { /* ignore */ }
    });
    td.addEventListener('dblclick', function (ev) { ev.stopPropagation(); });
  }
  document.addEventListener('copy', function (e) {   // Ctrl+C on a selected Ticket ID copies exactly the stored text (leading zeros etc.)
    var s = window.getSelection(); if (!s || !s.rangeCount || s.isCollapsed) return;
    function cell(n) { var el = n && (n.nodeType === 1 ? n : n.parentElement); return el && el.closest ? el.closest('td.tkt') : null; }
    var a = cell(s.anchorNode), b = cell(s.focusNode);
    if (!a || a !== b) return;
    e.clipboardData.setData('text/plain', a.getAttribute('data-v')); e.preventDefault(); toast('Copied successfully');
  });

  // ---- Update 12: every cell / heading / value is selectable; a hover copy button copies exactly that one value
  function hasSelection() { try { var s = window.getSelection(); return !!(s && !s.isCollapsed && String(s).length); } catch (e) { return false; } }
  (function initFieldCopy() {
    var btn = null, cur = null, SEL = 'td, th, .kpi .k, .kpi .v, .kpi .s, .rank .nm, .rank .val, .ag-head h2, .sec, .about-box p, h2, h3';
    function ensure() { if (btn) return btn; btn = h('button', { id: 'cpFloat', type: 'button', hidden: true, title: 'Copy this value', 'aria-label': 'Copy this value', text: '\u29C9' }); document.body.appendChild(btn);
      btn.addEventListener('mousedown', function (e) { e.preventDefault(); e.stopPropagation(); });
      btn.addEventListener('click', function (e) { e.preventDefault(); e.stopPropagation(); if (!cur) return; var t = valueOf(cur); copyText(t).then(function (ok) { toast(ok ? 'Copied successfully' : 'Copy failed \u2014 select the text and press Ctrl+C', !ok); }); });
      btn.addEventListener('dblclick', function (e) { e.stopPropagation(); });
      return btn; }
    function valueOf(el) { var v = el.getAttribute('data-v'); if (v !== null) return v; var c = el.cloneNode(true); [].slice.call(c.querySelectorAll('.cp,.arr,button')).forEach(function (x) { x.remove(); }); return (c.textContent || '').replace(/\u00a0/g, ' ').trim(); }
    function hide() { if (btn) btn.hidden = true; cur = null; }
    document.addEventListener('mouseover', function (e) {
      var el = e.target && e.target.closest ? e.target.closest(SEL) : null;
      if (!el || el.closest('#modal .ec-prev, #cpFloat, .acc-pop, thead') || el.classList.contains('tkt') || el.closest('td.tkt')) { if (!(btn && e.target === btn)) hide(); return; }
      if (el.closest('.modal-box') && el.tagName !== 'TD' && el.tagName !== 'TH') { hide(); return; }
      if (!valueOf(el)) { hide(); return; }
      cur = el; var b = ensure(), r = el.getBoundingClientRect();
      b.style.left = Math.max(2, Math.min(window.innerWidth - 24, r.right - 22)) + 'px'; b.style.top = Math.max(2, r.top + 1) + 'px'; b.hidden = false;
    });
    document.addEventListener('scroll', hide, true); window.addEventListener('resize', hide);
  })();
  // ---- Theme Manager: data-theme (light|dark) + data-accent on <html>; preferences in localStorage only (never in IndexedDB / reports / templates)
  var THEME_KEY = 'we_faulty_analyzer_theme_v1';
  var ACCENTS = [["purple", "WE Purple"], ["blue", "Blue"], ["teal", "Teal"], ["slate", "Slate"], ["red", "Red"], ["green", "Green"], ["orange", "Orange"], ["pink", "Pink"], ["indigo", "Indigo"], ["cyan", "Cyan"], ["amber", "Amber"], ["rose", "Rose"], ["emerald", "Emerald"], ["violet", "Violet"], ["lime", "Lime"], ["sky", "Sky"], ["fuchsia", "Fuchsia"]];
  function themePrefs() { var p = { mode: 'system', accent: 'purple' }; try { var j = JSON.parse(window.localStorage.getItem(THEME_KEY) || 'null'); if (j) { if (/^(system|light|dark)$/.test(j.mode)) p.mode = j.mode; if (ACCENTS.some(function (x) { return x[0] === j.accent; })) p.accent = j.accent; } } catch (e) { /* ignore */ } return p; }
  function applyTheme(p) {
    var mq = window.matchMedia ? window.matchMedia('(prefers-color-scheme: dark)') : null;
    var dark = p.mode === 'dark' || (p.mode === 'system' && !!(mq && mq.matches));
    document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light'); document.documentElement.setAttribute('data-accent', p.accent);
  }
  function initTheme() {
    var p = themePrefs(), m = $('themeMode'), a = $('themeAccent'), pop = $('accPop'); if (!m || !a || !pop) return;
    m.value = p.mode; applyTheme(p);
    function mark() {
      [].slice.call(pop.querySelectorAll('.sw')).forEach(function (b) { b.setAttribute('aria-checked', b.getAttribute('data-a') === p.accent ? 'true' : 'false'); });
      var nm = ACCENTS.filter(function (x) { return x[0] === p.accent; })[0]; $('accLabel').textContent = nm ? nm[1] : 'Accent';
    }
    function save() { try { window.localStorage.setItem(THEME_KEY, JSON.stringify(p)); } catch (e) { /* ignore */ } applyTheme(p); mark(); }
    function close() { pop.hidden = true; a.setAttribute('aria-expanded', 'false'); }
    mark();
    m.addEventListener('change', function () { p = { mode: m.value, accent: p.accent }; save(); });
    a.addEventListener('click', function (e) { e.stopPropagation(); pop.hidden = !pop.hidden; a.setAttribute('aria-expanded', pop.hidden ? 'false' : 'true'); });
    pop.addEventListener('click', function (e) { e.stopPropagation(); var b = e.target.closest ? e.target.closest('.sw') : null; if (!b) return; p = { mode: m.value, accent: b.getAttribute('data-a') }; save(); });
    [].slice.call(pop.querySelectorAll('.sw')).forEach(function (b) { b.addEventListener('mouseenter', function () { $('accName').textContent = b.title; }); b.addEventListener('focus', function () { $('accName').textContent = b.title; }); });
    document.addEventListener('click', close); document.addEventListener('keydown', function (e) { if (e.key === 'Escape') close(); });
    if (window.matchMedia) { var mq = window.matchMedia('(prefers-color-scheme: dark)'), on = function () { if (p.mode === 'system') applyTheme(p); }; if (mq.addEventListener) mq.addEventListener('change', on); else if (mq.addListener) mq.addListener(on); }
  }

  // ------------------------------------------------------------------ Update 9: Email data (source ticket date/status), Template Engine, Preview Builder, Outlook adapter
  var MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function dayNum(y, m, d) { return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 864e5); }
  function dayParts(day) { var t = new Date(Date.UTC(1899, 11, 30) + day * 864e5); return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate() }; }
  function isoDay(day) { var p = dayParts(day); return p.y + '-' + pad(p.m) + '-' + pad(p.d); }
  function dayFromISO(iso) { var q = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); if (!q) return null; var d = dayNum(+q[1], +q[2], +q[3]), p = dayParts(d); return p.m === +q[2] && p.d === +q[3] ? d : null; }
  function fmtDay(day) { if (day === null || day === undefined) return ''; var p = dayParts(day); return pad(p.d) + ' ' + MONTHS[p.m - 1] + ' ' + p.y; }
  function localDay(date) { return dayNum(date.getFullYear(), date.getMonth() + 1, date.getDate()); }   // LOCAL calendar day (no UTC shift)
  function parseDateText(v) {   // source date strings → Excel-style day number; null when not a valid date (never guessed)
    var t = String(v == null ? '' : v).trim(), q, d;
    if ((q = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?$/.exec(t))) d = [+q[1], +q[2], +q[3]];
    else if ((q = /^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})(?:[ T].*)?$/.exec(t))) d = [+q[3], +q[2], +q[1]];   // day first (Egypt)
    else if ((q = /^(\d{1,2})[ \-]([A-Za-z]{3})[a-z]*[ \-,]+(\d{4})/.exec(t))) { var mi = MONTHS.map(function (x) { return x.toLowerCase(); }).indexOf(q[2].toLowerCase()); if (mi < 0) return null; d = [+q[3], mi + 1, +q[1]]; }
    else return null;
    if (d[1] < 1 || d[1] > 12 || d[2] < 1 || d[2] > 31) return null;
    var n = dayNum(d[0], d[1], d[2]), p = dayParts(n); return p.m === d[1] && p.d === d[2] ? n : null;
  }
  var RE_TDATE = [/^(added on|created on|ticket date|creation date|created date|date created)$/];
  function ticketDay(d, ri) {   // original ticket creation day from the mapped source column (Added On …); null when missing/invalid
    var c = d.dateCol >= 0 ? d.dateCol : findCol(d, RE_TDATE); if (c < 0) return { day: null, header: '' };
    var v = d.data[ri][c], day = null;
    if (typeof v === 'number' && isFinite(v) && v >= 1 && v < 2958466) day = Math.floor(v);
    else if (typeof v === 'string') day = parseDateText(v);
    return { day: day, header: d.headers[c] || '' };
  }
  function ticketStatus(d, ri) {   // ACTUAL source ticket status (never an internal review label); '' when the sheet has no identifiable status column / the cell is empty
    if (d.statusCol < 0) return { status: '', header: '' };
    var v = d.data[ri][d.statusCol]; return { status: v == null ? '' : String(typeof v === 'number' ? A.idText(v) : v).trim(), header: d.statusHeader || d.headers[d.statusCol] || '' };
  }
  var srcIdxCache = {};
  function locateSource(r) {   // saved report → {d, ri} in the loaded workbook, only when it is the same source record (dept + sheet + row + source id / original ticket)
    var m = state.model; if (!m) return null;
    var di = -1; m.depts.forEach(function (d, i) { if (d.name === r.srcDept && d.sheetName === r.sheet) di = i; });
    if (di < 0) return null;
    var d = m.depts[di], ix = srcIdxCache[d.name]; if (!ix) { ix = srcIdxCache[d.name] = {}; d.data.forEach(function (rw, i) { ix[rw.__src] = i; }); }
    var ri = ix[r.srcRow]; if (ri === undefined) return null;
    var cm = colMap(d), rw = d.data[ri], rowId = cm.id >= 0 ? cellText(rw[cm.id]) : '', rowTicket = cm.ticket >= 0 ? cellText(rw[cm.ticket]) : '';
    if (r.srcId ? (!rowId || r.srcId !== rowId) : (r.srcTicket && rowTicket && r.srcTicket !== rowTicket)) return null;
    return { d: d, ri: ri };
  }
  var RE_RD = [/^tool record id$/, /^rd( number| no)?$/, /^record (number|no)$/], RE_UPD = [/^(last edit on|last edited on|last update|last updated|last update date|updated on)$/];
  function srcDay(d, ri, c) { if (c < 0) return null; var v = d.data[ri][c]; if (typeof v === 'number' && isFinite(v) && v >= 1 && v < 2958466) return Math.floor(v); return typeof v === 'string' ? parseDateText(v) : null; }
  function srcRefText(d, ri) {   // a real Reference value only: attachment lists (JSON) are not a Reference
    if (d.__refc2 === undefined) { var t = colMap(d).ticket, c = findCol(d, RE_REF); d.__refc2 = c === t ? -1 : c; }
    if (d.__refc2 < 0) return ''; var v = cellText(d.data[ri][d.__refc2]); return !v || /^[\[{]/.test(v) ? '' : v;
  }
  function ticketMetaOf(d, ri, id) {
    var td = ticketDay(d, ri), st = ticketStatus(d, ri);
    if (d.__rdc === undefined) { d.__rdc = findCol(d, RE_RD); d.__updc = findCol(d, RE_UPD); }
    var rd = d.__rdc >= 0 ? cellText(d.data[ri][d.__rdc]) : '';
    return { id: id, ticketDay: td.day, dateHeader: td.header, status: st.status, statusHeader: st.header, rd: rd, updDay: srcDay(d, ri, d.__updc), refText: srcRefText(d, ri), capturedAt: new Date().toISOString(), workbook: state.fileName || '' };
  }
  function followOverlay(m) { var s = metaCache[m.id]; m.followStatus = s && s.followStatus || ''; m.followAt = s && s.followAt || ''; m.lastReportAt = s && s.lastReportAt || ''; return m; }
  function markFollow(items, type) {   // Coaching / Warning set the follow-up status; every prepared email sets the Last Report Date. Extra fields are merged into the ticketMeta store (the source ticket date is never touched).
    var now = new Date().toISOString();
    return putMeta(items.map(function (t) { var o = { id: t.id, lastReportAt: now }; if (type === 'Coaching' || type === 'Warning') { o.followStatus = type; o.followAt = now; } return o; }));
  }
  function metaFor(r) {   // live source (loaded workbook) first, else the stored snapshot, else unavailable — nothing is invented
    var loc = locateSource(r);
    if (loc) { var m = ticketMetaOf(loc.d, loc.ri, r.id); m.from = 'workbook'; return m; }
    var s = metaCache[r.id]; if (s) { var c = {}; Object.keys(s).forEach(function (k) { c[k] = s[k]; }); c.from = 'snapshot'; return c; }
    return { id: r.id, ticketDay: null, status: '', statusHeader: '', dateHeader: '', from: 'none' };
  }
  function syncMeta() {   // stores/refreshes snapshots for every saved report whose source record is in the loaded workbook (separate store, reports untouched)
    var up = [];
    reports.forEach(function (r) { var loc = locateSource(r); if (!loc) return; var m = ticketMetaOf(loc.d, loc.ri, r.id), o = metaCache[r.id]; if (!o || o.ticketDay !== m.ticketDay || o.status !== m.status || o.rd !== m.rd || o.updDay !== m.updDay || o.refText !== m.refText) up.push(m); });
    return putMeta(up);
  }

  // ---- Fixed approved templates (frozen; wording and punctuation exactly as approved; only [Agent Name], [Period], [Faulty Details] are dynamic)
  var FIXED_TEMPLATES = Object.freeze([
    Object.freeze({ id: 'coaching', name: 'Coaching', subject: 'Faulty Coaching – [Period]', body: Object.freeze([
      'Dear [Agent Name],', 'Please find below the faulty cases recorded against you:', '[Faulty Details]',
      'Please review the above cases, follow the correct procedures, and make sure to avoid repeating these mistakes.', 'Feel free to reach out if you need any clarification.', 'Best Regards,']) }),
    Object.freeze({ id: 'warning', name: 'Warning', subject: 'Faulty Warning – [Period]', body: Object.freeze([
      'Dear [Agent Name],', 'The below faulty cases have been recorded against you:', '[Faulty Details]',
      'Please consider this a formal warning. You are expected to follow the correct procedures and ensure that these mistakes are not repeated.', 'Immediate improvement is required.', 'Best Regards,']) }),
    Object.freeze({ id: 'pending', name: 'Pending Feedback', subject: 'Faulty Feedback Required – [Period]', body: Object.freeze([
      'Dear [Agent Name],', 'Please review the below faulty cases and share your feedback regarding each observation:', '[Faulty Details]',
      'Kindly provide your feedback and clarification on the above cases so we can proceed accordingly.', 'Best Regards,']) })
  ]);
  function esc(x) { return String(x == null ? '' : x).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function employeeIdOf(r) {   // authoritative BSS id first (its trailing number), the validated IBS-username rule only as a fallback; '' when unavailable
    var a = mailFrom(r.ownBss || ''), b = mailFrom(r.ibs || '');
    var o = a || b; return o ? o.slice(3) : '';
  }
  function endDot(t) { return /[.!?؟…]$/.test(t) ? t : t + '.'; }
  var VAR_NAMES = ['Agent Full Name', 'Agent Name', 'Employee ID', 'OUT', 'Team Leader', 'Supervisor', 'Department', 'Period', 'Total Faults', 'Faulty Details', 'Ticket / SN', 'Ticket Creation Date', 'Actual Ticket Status', 'Fault Type', 'Landline Type', 'Landline Number', 'Fault Reason', 'Original Source Comment', 'Leader Comment', 'Reference', 'RD Number', 'Last Update Date', 'Last Report Date', 'Report Saved Date', 'Email Created Date', 'Email Created Time'];
  var VAR_ALIAS = { 'employee name': 'Agent Full Name', 'tickets': 'Faulty Details', 'source comment': 'Original Source Comment', 'landline': 'Landline Number', 'leader': 'Team Leader', 'ibs username': 'IBS Username', 'mail address': 'Mail Address' };
  // custom templates only: {{Variable}}; unknown ones stay visible and are reported
  function fillCustom(txt, vars, asHtml, warn) {
    return txt.replace(/\{\{\s*([^}]+?)\s*\}\}/g, function (all, nm) {
      var key = nm.toLowerCase(), canon = null;
      VAR_NAMES.forEach(function (v) { if (v.toLowerCase() === key) canon = v; });
      if (!canon && VAR_ALIAS[key]) canon = VAR_ALIAS[key];
      if (!canon || !(canon in vars)) { warn.push(all); return asHtml ? esc(all) : all; }
      var v = vars[canon]; if (canon === 'Faulty Details') return asHtml ? v.html : v.text;
      return asHtml ? esc(v) : String(v);
    });
  }

  // ---- Outlook Web adapter (optional, online only): Microsoft Graph POST /me/messages, delegated Mail.ReadWrite, OAuth 2.0 authorization code + PKCE (no secret, no stored token)
  var OL_KEY = 'we_faulty_analyzer_outlook_v1', olToken = null;
  function outlookCfg() { var o = { clientId: '', tenant: '', webmailUrl: '', composeUrl: '' }; try { var j = JSON.parse(window.localStorage.getItem(OL_KEY) || 'null'); if (j) { if (typeof j.clientId === 'string') o.clientId = j.clientId.trim(); if (typeof j.tenant === 'string') o.tenant = j.tenant.trim(); if (typeof j.webmailUrl === 'string') o.webmailUrl = j.webmailUrl.trim(); if (typeof j.composeUrl === 'string') o.composeUrl = j.composeUrl.trim(); } } catch (e) { /* ignore */ } return o; }
  function olRedirect() { return location.origin + location.pathname; }
  function outlookReady() {
    var c = outlookCfg();
    if (!c.clientId) return { ok: false, why: 'Outlook is not configured: enter the Application (client) ID registered in Microsoft Entra for this app. Draft creation needs Microsoft 365 configuration and IT approval; nothing was created.' };
    if (location.protocol === 'file:') return { ok: false, why: 'This copy of the application was opened from a file (file://). Microsoft sign-in cannot redirect back to a file, so automatic draft creation is not possible here. Open the application from http://localhost (see OUTLOOK_SETUP.md) or use Copy Subject / Copy Body / Open Outlook Web. Nothing was created.' };
    if (!(window.crypto && crypto.subtle)) return { ok: false, why: 'This browser context has no Web Crypto (needed for PKCE). Nothing was created.' };
    return { ok: true };
  }
  function b64url(buf) { var s = ''; new Uint8Array(buf).forEach(function (b) { s += String.fromCharCode(b); }); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function olRandom(n) { var a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }
  async function outlookSignIn() {
    if (olToken && olToken.exp > Date.now() + 60000) return olToken.value;
    var c = outlookCfg(), verifier = olRandom(48), state0 = olRandom(16);
    var challenge = b64url(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier)));
    try { window.localStorage.setItem('we_ol_pkce', JSON.stringify({ v: verifier, s: state0 })); } catch (e) { throw new Error('Browser storage is needed for sign-in.'); }
    var url = 'https://login.microsoftonline.com/' + encodeURIComponent(c.tenant || 'organizations') + '/oauth2/v2.0/authorize?client_id=' + encodeURIComponent(c.clientId) + '&response_type=code&redirect_uri=' + encodeURIComponent(olRedirect()) + '&response_mode=query&scope=' + encodeURIComponent('Mail.ReadWrite') + '&code_challenge=' + challenge + '&code_challenge_method=S256&state=' + state0;
    var pop = window.open(url, 'we_outlook_signin', 'width=520,height=680'); if (!pop) throw new Error('The sign-in window was blocked by the browser. Allow pop-ups for this page and try again.');
    var code = await new Promise(function (res, rej) {
      var done = false;
      function on(ev) { if (ev.origin !== location.origin || !ev.data || ev.data.type !== 'we-ol-code') return; done = true; window.removeEventListener('message', on); clearInterval(iv); ev.data.error ? rej(new Error(ev.data.error)) : res(ev.data); }
      window.addEventListener('message', on);
      var iv = setInterval(function () { if (pop.closed && !done) { clearInterval(iv); window.removeEventListener('message', on); rej(new Error('The sign-in window was closed before sign-in finished.')); } }, 500);
    });
    var saved = null; try { saved = JSON.parse(window.localStorage.getItem('we_ol_pkce') || 'null'); window.localStorage.removeItem('we_ol_pkce'); } catch (e) { /* ignore */ }
    if (!saved || saved.s !== code.state) throw new Error('Sign-in response did not match this request (state). Nothing was created.');
    var body = new URLSearchParams({ client_id: c.clientId, grant_type: 'authorization_code', code: code.code, redirect_uri: olRedirect(), code_verifier: saved.v, scope: 'Mail.ReadWrite' });
    var resp = await fetch('https://login.microsoftonline.com/' + encodeURIComponent(c.tenant || 'organizations') + '/oauth2/v2.0/token', { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: body.toString() });
    var j = await resp.json().catch(function () { return {}; });
    if (!resp.ok || !j.access_token) throw new Error('Sign-in failed' + (j.error_description ? ': ' + String(j.error_description).split('\n')[0] : (j.error ? ': ' + j.error : '')) + '.');
    olToken = { value: j.access_token, exp: Date.now() + (Number(j.expires_in) || 3000) * 1000 };   // memory only; never written to storage
    return olToken.value;
  }
  function addrList(t) { return String(t || '').split(/[;,\s]+/).filter(Boolean); }
  var RE_MAIL = /^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/;
  async function outlookCreateDraft(mail) {   // never sends; returns {id, webLink}
    var token = await outlookSignIn();
    function rec(list) { return list.map(function (a) { return { emailAddress: { address: a } }; }); }
    var resp = await fetch('https://graph.microsoft.com/v1.0/me/messages', { method: 'POST', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      body: JSON.stringify({ subject: mail.subject, body: { contentType: 'HTML', content: mail.html }, toRecipients: rec(mail.to), ccRecipients: rec(mail.cc), bccRecipients: rec(mail.bcc) }) });
    var j = await resp.json().catch(function () { return {}; });
    if (resp.status === 401) olToken = null;
    if (!resp.ok) throw new Error('Outlook refused the request (' + resp.status + ')' + (j.error && j.error.message ? ': ' + j.error.message : '') + (resp.status === 403 ? ' — the Mail.ReadWrite permission may need admin consent.' : '') + '. No draft was created.');
    return { id: j.id, webLink: j.webLink };
  }
  (function outlookCallback() {   // runs inside the sign-in popup after Microsoft redirects back to this page
    try {
      if (!window.opener || window.opener === window) return;
      var q = new URLSearchParams(location.search);
      if (!q.get('state') || !(q.get('code') || q.get('error'))) return;
      window.opener.postMessage({ type: 'we-ol-code', code: q.get('code'), state: q.get('state'), error: q.get('error') ? (q.get('error_description') || q.get('error')) : null }, location.origin);
      window.close();
    } catch (e) { /* ignore */ }
  })();

  // ---- Email Center (Update 12). Reads saved reports and/or the loaded workbook — never copies or modifies them, never sends, never invents recipients/text.
  // One unified collection (emailColl) holds the tickets added from BOTH sources; source / hierarchy / date / status filters only change what is LISTED, never what was added.
  var TPL_KEY = 'we_faulty_analyzer_email_template_v1', CC_KEY = 'we_faulty_analyzer_cc_v1';
  function loadTpl() { var o = { to: '', subject: '', body: '' }; try { var j = JSON.parse(window.localStorage.getItem(TPL_KEY) || 'null'); if (j && typeof j === 'object') ['to', 'subject', 'body'].forEach(function (k) { if (typeof j[k] === 'string') o[k] = j[k]; }); } catch (e) { /* ignore */ } return o; }
  function loadCcMem() { try { var j = JSON.parse(window.localStorage.getItem(CC_KEY) || 'null'); return j && typeof j === 'object' ? j : {}; } catch (e) { return {}; } }
  function saveCcMem(tl, list) { if (!tl) return; var m = loadCcMem(); m[tl] = list; try { window.localStorage.setItem(CC_KEY, JSON.stringify(m)); } catch (e) { /* ignore */ } }
  function outOf(r) { return r.mail || mailFrom(r.ibs) || ''; }
  function agentKeyOf(r) { return r.ownBss ? 'b:' + r.ownBss : 'i:' + String(r.ibs || '').toLowerCase(); }
  function tlKeyOf(r) { return r.ownTlKey || '?'; }
  function tlLabelOf(r) { return r.ownTlKey ? (r.ownTlLabel || r.ownTlKey) : '(owner not identified)'; }
  var RE_EMAIL_COL = [/^e-?mail( address)?$/, /^mail( address)?$/, /^email id$/];
  var STATUS_CANON = ['Open', 'Valid on Agent', 'Coaching', 'Warning', 'Closed'];
  function skey(s) { return String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim(); }
  function dmy(day) { if (day === null || day === undefined) return ''; var p = dayParts(day); return pad(p.d) + '/' + pad(p.m) + '/' + p.y; }
  function dayOfISO(iso) { if (!iso) return null; var t = new Date(iso); return isNaN(t.getTime()) ? null : localDay(t); }
  var NAME_PREFIX = /^(abd|abdel|abdul|abdal|abu|abo|el|al|bin|ibn|ben)$/i;
  function firstName(full, tokens) {   // first name only (compound prefixes such as "Abdel Rahman" / "El Sayed" keep their second token); the stored full name is never changed
    var t = String(full || '').trim().split(/\s+/).filter(Boolean); if (!t.length) return '';
    var n = tokens || 1; if (n === 1 && NAME_PREFIX.test(t[0]) && t.length > 1) n = 2;
    return t.slice(0, n).join(' ');
  }
  function greetingNames(names) {   // unique agents → "A", "A and B", "A, B and C"; two different agents with the same first name are told apart by a second token
    var firsts = names.map(function (n) { return firstName(n); }), cnt = {};
    firsts.forEach(function (f) { cnt[f.toLowerCase()] = (cnt[f.toLowerCase()] || 0) + 1; });
    var out = names.map(function (n, i) { return cnt[firsts[i].toLowerCase()] > 1 ? firstName(n, 2) : firsts[i]; }).filter(Boolean);
    return out.length <= 1 ? (out[0] || '') : out.slice(0, -1).join(', ') + ' and ' + out[out.length - 1];
  }
  function webmailCfg() {   // Webmail Launch URL (default from js/config.js, overridable in the Email Center) and the optional verified compose URL template ({to} {cc} {subject} {body})
    var c = (window.WE_CONFIG || {}), o = outlookCfg();
    function ok(u) { return refUrl(u); }
    return { launch: ok(o.webmailUrl) || ok(c.webmailUrl) || '', compose: ok(o.composeUrl.replace(/\{(to|cc|subject|body)\}/g, 'x')) ? o.composeUrl : (ok(String(c.owaComposeUrl || '').replace(/\{(to|cc|subject|body)\}/g, 'x')) ? c.owaComposeUrl : '') };
  }
  function fillUrl(tpl, v) { return tpl.replace(/\{(to|cc|subject|body)\}/g, function (a, k) { return encodeURIComponent(v[k] || ''); }); }
  function srcEmail(d, ri) {   // a VERIFIED address only: an e-mail-looking value in a real e-mail column of the source sheet; '' otherwise (OUT is never an address)
    var c = findCol(d, RE_EMAIL_COL); if (c < 0) return '';
    var v = cellText(d.data[ri][c]); return RE_MAIL.test(v) ? v : '';
  }
  var emailColl = [];   // [{id, r (record snapshot), src:'saved'|'system', addedTo: day|null}]  — module level: survives closing / reopening the Email Center
  function effStatus(t) { return t.meta.followStatus || t.meta.status || ''; }
  function updDayOf(t) { var a = t.meta.updDay, b = dayOfISO(t.meta.followAt), v = [a, b].filter(function (x) { return x !== null && x !== undefined; }); return v.length ? Math.max.apply(null, v) : null; }
  function reportDayOf(t) { return dayOfISO(t.meta.lastReportAt); }
  function liveItem(r, src) {   // always derived from the stored record: latest saved report (if any) + source meta (live workbook or stored snapshot) + follow-up overlay
    var sv = null; for (var i = 0; i < reports.length; i++) if (reports[i].id === r.id) { sv = reports[i]; break; }
    var rr = sv || r, loc = locateSource(rr), m = metaFor(rr); followOverlay(m);
    return { r: rr, id: rr.id, meta: m, saved: !!sv, src: src || (sv ? 'saved' : 'system'), email: loc ? srcEmail(loc.d, loc.ri) : '' };
  }
  function openEmailCenter() {
    var body = $('modalBody'); body.textContent = '';
    var tpl = loadTpl(), pick = {}, selMgr = state.f.mgr || '', selSpv = state.f.spv || '', selTl = state.f.tl || '', selAg = '';
    var S = { src: 'saved', tid: 'coaching', basis: 'ticket', from: '', to: '', statuses: {}, lc: 'yes', endOverride: '', rTo: '', cc: [], toTouched: false, ccTouched: false };
    STATUS_CANON.forEach(function (s) { S.statuses[skey(s)] = true; });
    var statusLabels = {}; STATUS_CANON.forEach(function (s) { statusLabels[skey(s)] = s; });
    body.appendChild(h('h2', { text: 'Email Center' }));
    body.appendChild(h('div', { class: 'note', text: 'Choose a source, Team Leader and Agent, filter by date and status, tick tickets and press Add Selected. Everything you add stays in the email collection while you change source, agent or filters. Nothing is sent automatically and no recipients or wording are invented.' }));
    var sysCache = {};
    function model() { return state.model; }
    function pool() {
      if (S.src === 'saved') return reports.map(function (r) { return { mgr: r.ownMgr || '', spv: r.ownSpv || '', tlKey: tlKeyOf(r), tlLabel: tlLabelOf(r), agKey: agentKeyOf(r), agLabel: (r.employee || '(no name)') + ' — ' + (r.ibs || '') }; });
      var m = model(); if (!m) return [];
      return m.agents.filter(function (a) { return !a.virtual; }).map(function (a) { return { mgr: a.mgr || '', spv: a.spv || '', tlKey: a.tlKey || '?', tlLabel: a.tlKey ? (a.tlLabel || a.tlKey) : '(owner not identified)', agKey: String(a.key), agLabel: (a.name || '(no name)') + ' — ' + (a.bss || ''), a: a }; });
    }
    function uniq(list, kf, lf) { var seen = {}, out = []; list.forEach(function (p) { var k = kf(p); if (k === '' || seen[k]) return; seen[k] = 1; out.push([k, lf(p)]); }); out.sort(function (x, y) { return x[1] < y[1] ? -1 : x[1] > y[1] ? 1 : 0; }); return out; }
    function fill(sel, first, opts, cur) { sel.textContent = ''; sel.appendChild(h('option', { value: '', text: first })); var has = false; opts.forEach(function (o) { if (o[0] === cur) has = true; sel.appendChild(h('option', { value: o[0], selected: o[0] === cur, text: o[1] })); }); sel.value = has ? cur : ''; return has ? cur : ''; }
    // changing source / hierarchy / agent only clears the tick-boxes of the LIST — the collection is never touched
    var srcSel = h('select', { id: 'ecSource', onchange: function () { S.src = srcSel.value; selAg = ''; pick = {}; drawWho(); refresh(); } }, h('option', { value: 'saved', text: 'Saved Special Export Reports' }), h('option', { value: 'system', text: 'System Filter Records (loaded workbook)' }));
    var mgrSel = h('select', { id: 'ecMgr', onchange: function () { selMgr = mgrSel.value; selAg = ''; pick = {}; drawWho(); refresh(); } });
    var spvSel = h('select', { id: 'ecSpv', onchange: function () { selSpv = spvSel.value; selAg = ''; pick = {}; drawWho(); refresh(); } });
    var tlSel = h('select', { id: 'ecTl', onchange: function () { selTl = tlSel.value; selAg = ''; pick = {}; drawWho(); refresh(); } });
    var agSel = h('select', { id: 'ecAgent', onchange: function () { selAg = agSel.value; pick = {}; refresh(); } });
    function drawWho() {
      var P = pool(), n = P.length;
      selMgr = fill(mgrSel, 'All managers', uniq(P, function (p) { return p.mgr; }, function (p) { return p.mgr; }), selMgr);
      P = P.filter(function (p) { return !selMgr || p.mgr === selMgr; });
      selSpv = fill(spvSel, 'All supervisors', uniq(P, function (p) { return p.spv; }, function (p) { return p.spv; }), selSpv);
      P = P.filter(function (p) { return !selSpv || p.spv === selSpv; });
      selTl = fill(tlSel, n ? 'Select a Team Leader…' : (S.src === 'saved' ? 'No saved reports yet' : 'Load a workbook first'), uniq(P, function (p) { return p.tlKey; }, function (p) { return p.tlLabel; }), selTl);
      P = P.filter(function (p) { return selTl && p.tlKey === selTl; });
      selAg = fill(agSel, selTl ? 'Select an Agent…' : 'Select a Team Leader first', uniq(P, function (p) { return p.agKey; }, function (p) { return p.agLabel; }), selAg);
    }
    function systemItems() {
      var m = model(); if (!m || !selTl || !selAg) return [];
      var key = selTl + '|' + selAg; if (sysCache[key]) return sysCache[key];
      var out = [];
      m.agents.forEach(function (a) {
        if (a.virtual || String(a.key) !== selAg || (a.tlKey || '?') !== selTl) return;
        m.depts.forEach(function (d, di) {
          if (!d.sheetName || !d.byAgent) return;
          A.recRows(d, a, null).forEach(function (ri) {
            var f = extractFields({ di: di, row: ri, a: a }), id = reportId(f), sv = findBySource(f), r = sv;
            if (!r) r = { id: id, employee: f.name, ibs: f.ibs, mail: f.mail, landline: f.landline, landlineType: f.landlineType, ticket: f.ticket, dept: f.dept, reason: f.reason, comment: f.comment, leaderComment: '', reference: '', leader: f.own.tlLabel, supervisor: f.own.spv, ownMgr: f.own.mgr, ownSpv: f.own.spv, ownTlKey: f.own.tlKey, ownTlLabel: f.own.tlLabel, ownBss: f.own.bss, srcDept: f.srcDept, sheet: f.sheet, srcRow: f.srcRow, srcId: f.srcId, srcTicket: f.srcTicket, savedAt: '' };
            var mt = ticketMetaOf(d, ri, id); mt.from = 'workbook'; followOverlay(mt);
            out.push({ r: r, id: id, meta: mt, saved: !!sv, src: 'system', email: srcEmail(d, ri) });
          });
        });
      });
      out.sort(function (x, y) { var a = deptOrder(x.r.srcDept), b = deptOrder(y.r.srcDept); return a !== b ? a - b : (+x.r.srcRow) - (+y.r.srcRow); });
      return (sysCache[key] = out);
    }
    function candidates() {
      if (!selTl || !selAg) return [];
      if (S.src === 'system') return systemItems().map(function (t) { followOverlay(t.meta); return t; });
      return reports.filter(function (r) { return tlKeyOf(r) === selTl && agentKeyOf(r) === selAg && (!selMgr || r.ownMgr === selMgr) && (!selSpv || r.ownSpv === selSpv); }).map(function (r) { return liveItem(r, 'saved'); });
    }
    function dayOfT(t) { return S.basis === 'ticket' ? t.meta.ticketDay : S.basis === 'update' ? updDayOf(t) : reportDayOf(t); }
    var fromD = null, toD = null;
    function listFilter(all) {
      fromD = S.from ? dayFromISO(S.from) : null; toD = S.to ? dayFromISO(S.to) : null;
      var active = fromD !== null || toD !== null, noDate = 0;
      var stOpts = {}; STATUS_CANON.forEach(function (s) { stOpts[skey(s)] = { label: s, n: 0 }; });
      all.forEach(function (t) { var st = effStatus(t), k = st ? skey(st) : '\u0001na'; if (!stOpts[k]) { stOpts[k] = { label: st || '(status not available)', n: 0 }; if (!(k in S.statuses)) S.statuses[k] = true; } stOpts[k].n++; });
      var shown = all.filter(function (t) {
        if (active) { var d = dayOfT(t); if (d === null || d === undefined) { noDate++; return false; } if ((fromD !== null && d < fromD) || (toD !== null && d > toD)) return false; }
        var st = effStatus(t), k = st ? skey(st) : '\u0001na'; return S.statuses[k] !== false;
      });
      return { shown: shown, noDate: noDate, stOpts: stOpts };
    }
    function inColl(id) { for (var i = 0; i < emailColl.length; i++) if (emailColl[i].id === id) return true; return false; }
    function addSelected() {
      var all = candidates(), lf = listFilter(all), added = 0, dup = 0;
      lf.shown.forEach(function (t) {
        if (!pick[t.id]) return;
        if (inColl(t.id)) { dup++; return; }
        emailColl.push({ id: t.id, r: t.r, src: t.src, addedTo: toD }); added++;
      });
      pick = {}; refresh();
      showMsg(added ? added + ' ticket(s) added to the email collection (now ' + emailColl.length + ' in total).' + (dup ? ' ' + dup + ' already in the collection were skipped.' : '') : (dup ? 'The selected ticket(s) are already in the collection — nothing was duplicated.' : 'Tick at least one ticket in the list first.'), added ? 'ok' : 'warn');
    }
    function collItems() { return emailColl.map(function (e) { var t = liveItem(e.r, e.src); t.addedTo = e.addedTo; return t; }); }
    function groups(items) {
      var map = {}, order = [];
      items.forEach(function (t) { var k = agentKeyOf(t.r); if (!map[k]) { map[k] = { key: k, name: t.r.employee || '(no name)', empId: employeeIdOf(t.r), first: t.r, items: [] }; order.push(k); } map[k].items.push(t); });
      order.sort(function (a, b) { return map[a].name < map[b].name ? -1 : map[a].name > map[b].name ? 1 : 0; });
      order.forEach(function (k) { map[k].items.sort(function (x, y) { var a = deptOrder(x.r.srcDept), b = deptOrder(y.r.srcDept); return a !== b ? a - b : (+x.r.srcRow) - (+y.r.srcRow); }); });
      return order.map(function (k) { return map[k]; });
    }
    function recFields(t, withLc) {   // ordered [label, value, kind]; every value comes from the stored record — empty values are left out, never replaced
      var r = t.r, m = t.meta, out = [];
      function add(l, v, k) { v = v == null ? '' : String(v).trim(); if (v) out.push([l, v, k || '']); }
      add('RD Number', m.rd);
      add('Faulty Ticket Number', /^_*$/.test(String(r.ticket || '')) ? '' : r.ticket);
      if (r.landline) add('Landline', (r.landlineType ? r.landlineType + ' ' : '') + r.landline);
      var ref = (r.reference || '').trim() || (m.refText || ''); add('Reference', ref, 'ref');
      add('Original Customer Comment', r.comment, 'multi');
      add('Department / Fault Source', r.dept);
      add('Fault Reason', r.reason);
      add('Ticket Creation Date', dmy(m.ticketDay));
      add('Last Update / Follow-up Date', dmy(updDayOf(t)));
      add('Current Fault Status', effStatus(t) || 'Not available');
      add('Last Report Date', dmy(reportDayOf(t)));
      if (withLc) add('Team Leader Comment', r.leaderComment, 'multi');
      return out;
    }
    function buildDetails(gs, withLc) {
      var html = '', text = [];
      gs.forEach(function (g, gi) {
        var head = 'Agent: ' + g.name + (g.empId ? ' (out' + g.empId + ')' : ''), tot = 'Total Fault Records: ' + g.items.length;
        html += '<p style="margin:' + (gi ? '18px' : '0') + ' 0 8px"><b>' + esc(head) + '</b><br><b>' + esc(tot) + '</b></p>';
        var tx = [head + '\n' + tot];
        g.items.forEach(function (t, i) {
          var fs = recFields(t, withLc), hh = 'Fault Record ' + (i + 1);
          html += '<p style="margin:0 0 12px"><u><b>' + esc(hh) + '</b></u><br>' + fs.map(function (f) {
            var v = esc(f[1]).replace(/\r?\n/g, '<br>');
            if (f[2] === 'ref' && refUrl(f[1])) v = '<a href="' + esc(f[1]) + '" target="_blank" rel="noopener noreferrer">' + esc(f[1]) + '</a>';
            return '<b>' + esc(f[0]) + ':</b> ' + v;
          }).join('<br>') + '</p>';
          tx.push(hh + '\n' + fs.map(function (f) { return f[0] + ': ' + f[1]; }).join('\n'));
        });
        text.push(tx.join('\n\n'));
      });
      return { html: html, text: text.join('\n\n\n') };
    }
    var customBox;
    function endDayOf(items, warns) {
      var o = S.endOverride ? dayFromISO(S.endOverride) : null; if (o !== null) return o;
      var ds = []; items.forEach(function (t) { var d = (t.addedTo !== null && t.addedTo !== undefined) ? t.addedTo : t.meta.ticketDay; if (d !== null && d !== undefined) ds.push(d); });
      if (ds.length) return Math.max.apply(null, ds);
      warns.push('No ticket dates or range end are available — today\'s date is used in the Subject. Set "Report period ends" to choose another.'); return localDay(new Date());
    }
    function compose(now) {   // the ONE place that builds the email: preview, copy, open and draft all use this result
      var items = collItems(), res = { items: items, warns: [], now: now, groups: groups(items) };
      if (!items.length) return res;
      var withLc = S.lc === 'yes', det = buildDetails(res.groups, withLc), endDay = endDayOf(items, res.warns);
      var period = dmy(endDay); res.period = period;
      var tlNames = []; items.forEach(function (t) { var n = t.r.leader || t.r.ownTlLabel || ''; if (n && tlNames.indexOf(n) < 0) tlNames.push(n); });
      var gname = greetingNames(res.groups.map(function (g) { return g.name; }));
      var cd = dmy(localDay(now)), ct = pad(now.getHours()) + ':' + pad(now.getMinutes()), first = items[0];
      var vars = { 'Agent Full Name': res.groups.map(function (g) { return g.name; }).join(', '), 'Agent Name': gname, 'Employee ID': res.groups[0].empId, 'OUT': res.groups[0].empId ? 'out' + res.groups[0].empId : '', 'Team Leader': tlNames.join(' & '), 'Supervisor': first.r.supervisor || first.r.ownSpv || '',
        'Department': items.map(function (t) { return t.r.dept; }).filter(function (x, i, a) { return a.indexOf(x) === i; }).join(', '), 'Period': period, 'Total Faults': String(items.length), 'Faulty Details': det,
        'Ticket / SN': first.r.ticket || '', 'Ticket Creation Date': dmy(first.meta.ticketDay), 'Actual Ticket Status': effStatus(first), 'Fault Type': first.r.reason || '', 'Landline Type': first.r.landlineType || '', 'Landline Number': first.r.landline || '', 'Fault Reason': first.r.reason || '',
        'Original Source Comment': first.r.comment || '', 'Leader Comment': withLc ? (first.r.leaderComment || '') : '', 'Reference': first.r.reference || first.meta.refText || '', 'RD Number': first.meta.rd || '', 'Last Update Date': dmy(updDayOf(first)), 'Last Report Date': dmy(reportDayOf(first)),
        'Report Saved Date': first.r.savedAt ? dmy(localDay(new Date(first.r.savedAt))) : '', 'Email Created Date': cd, 'Email Created Time': ct, 'IBS Username': first.r.ibs || '', 'Mail Address': outOf(first.r) };
      res.vars = vars; res.createdDate = cd; res.createdTime = ct;
      var fx = FIXED_TEMPLATES.filter(function (t) { return t.id === S.tid; })[0];
      if (fx) {
        res.tplName = fx.name; res.kind = fx.name;
        res.subject = fx.name + ' – Faulty Report' + (tlNames.length ? ' – TL ' + tlNames.join(' & ') : '') + ' – Till ' + period;
        var ps = fx.body.map(function (p) { return p === '[Faulty Details]' ? null : p.replace('[Agent Name]', gname); });
        res.html = '<div style="font-family:\'Segoe UI\',Calibri,Arial,sans-serif;font-size:11pt">' + fx.body.map(function (p, i) { return p === '[Faulty Details]' ? det.html : '<p>' + esc(ps[i]) + '</p>'; }).join('') + '</div>';
        res.text = fx.body.map(function (p, i) { return p === '[Faulty Details]' ? det.text : ps[i]; }).join('\n\n');
      } else {
        res.tplName = 'Custom (my own)'; res.kind = 'Custom'; var w = [];
        res.subject = fillCustom(tpl.subject, vars, false, w);
        var bodyT = fillCustom(tpl.body, vars, false, w);
        var bodyH = esc(tpl.body).replace(/\{\{\s*([^}]+?)\s*\}\}/g, function (all2, nm) { var k = nm.toLowerCase(), cn = null; VAR_NAMES.forEach(function (v) { if (v.toLowerCase() === k) cn = v; }); if (!cn && VAR_ALIAS[k]) cn = VAR_ALIAS[k]; if (!cn || !(cn in vars)) return all2; return cn === 'Faulty Details' ? '\u0002FD\u0002' : esc(vars[cn]); });
        var parts = bodyH.split('\u0002FD\u0002'), out2 = '';
        parts.forEach(function (pt, i) { out2 += (pt ? '<p>' + pt.split(/\n{2,}/).map(function (x) { return x.replace(/\n/g, '<br>'); }).join('</p><p>') + '</p>' : '') + (i < parts.length - 1 ? det.html : ''); });
        res.html = '<div style="font-family:\'Segoe UI\',Calibri,Arial,sans-serif;font-size:11pt">' + out2 + '</div>'; res.text = bodyT;
        if (w.length) res.warns.push('Unknown placeholder(s) left as typed: ' + w.filter(function (x, i, a) { return a.indexOf(x) === i; }).join(' '));
        if (!tpl.subject.trim() && !tpl.body.trim()) res.empty = 'custom';
      }
      var naN = items.filter(function (t) { return !effStatus(t); }).length;
      if (naN) res.warns.push('Status could not be identified for ' + naN + ' ticket(s) (workbook not loaded / no status column); they show "Not available".');
      res.to = addrList(S.rTo); res.cc = S.cc.slice();
      return res;
    }
    // ---- UI
    var listBox = h('div', { class: 'ec-list', id: 'ecList' }), statusBox = h('div', { class: 'ec-status', id: 'ecStatus' }), countLine = h('div', { class: 'note', id: 'ecCount' }), collBox = h('div', { class: 'ec-coll', id: 'ecColl' }), prev = h('div', { class: 'ec-prev', id: 'ecPrev' }), msgBox = h('div', { id: 'ecMsg' });
    var tSel = h('select', { id: 'ecTemplate', onchange: function () { S.tid = tSel.value; customBox.hidden = S.tid !== 'custom'; refresh(); } }, FIXED_TEMPLATES.map(function (t) { return h('option', { value: t.id, text: t.name }); }).concat([h('option', { value: 'custom', text: 'Custom (my own)' })]));
    var basisSel = h('select', { id: 'ecBasis', onchange: function () { S.basis = basisSel.value; refresh(); } }, h('option', { value: 'ticket', text: 'Ticket Creation Date' }), h('option', { value: 'update', text: 'Last Update / Follow-up Date' }), h('option', { value: 'report', text: 'Last Report Date' }));
    var fromI = h('input', { type: 'date', id: 'ecFrom', oninput: function () { S.from = fromI.value; refresh(); } }), toI = h('input', { type: 'date', id: 'ecToDate', oninput: function () { S.to = toI.value; refresh(); } });
    var endI = h('input', { type: 'date', id: 'ecEnd', oninput: function () { S.endOverride = endI.value; refresh(); } });
    var lcSel = h('select', { id: 'ecLc', onchange: function () { S.lc = lcSel.value; refresh(); } }, h('option', { value: 'yes', text: 'Yes' }), h('option', { value: 'no', text: 'No' }));
    var rTo = h('input', { type: 'text', id: 'ecTo', placeholder: 'To — type the agent\'s address or employee ID (e.g. out123456)', oninput: function () { S.rTo = rTo.value; S.toTouched = true; refresh(true); } });
    var toNote = h('div', { class: 'fnote', id: 'ecToNote' });
    var ccBox = h('div', { class: 'ec-chips', id: 'ecCcChips' }), ccIn = h('input', { type: 'text', id: 'ecCc', placeholder: 'CC — add one or more addresses (Enter, comma or ; to add)' });
    function addCc(txt) {
      var bad = [];
      String(txt || '').split(/[;,\s]+/).filter(Boolean).forEach(function (a) { if (!RE_MAIL.test(a)) { bad.push(a); return; } if (S.cc.map(function (x) { return x.toLowerCase(); }).indexOf(a.toLowerCase()) < 0) S.cc.push(a); });
      S.ccTouched = true; ccIn.value = ''; if (selTl) saveCcMem(selTl, S.cc);
      if (bad.length) showMsg('Not a valid e-mail address: ' + bad.join(', ') + ' — not added to CC.', 'err');
      drawCc(); refresh(true);
    }
    function drawCc() { ccBox.textContent = ''; S.cc.forEach(function (a, i) { ccBox.appendChild(h('span', { class: 'ec-chip', 'data-cc': a }, a + ' ', h('button', { type: 'button', class: 'x', title: 'Remove', 'aria-label': 'Remove ' + a, onclick: function () { S.cc.splice(i, 1); S.ccTouched = true; if (selTl) saveCcMem(selTl, S.cc); drawCc(); refresh(true); } }, '×'))); }); }
    ccIn.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ',' || e.key === ';') { e.preventDefault(); addCc(ccIn.value); } });
    ccIn.addEventListener('blur', function () { if (ccIn.value.trim()) addCc(ccIn.value); });
    ccIn.addEventListener('paste', function () { setTimeout(function () { if (/[;,\s]/.test(ccIn.value.trim())) addCc(ccIn.value); }, 0); });
    function saveTpl() { try { window.localStorage.setItem(TPL_KEY, JSON.stringify(tpl)); } catch (e) { /* ignore */ } }
    var sj = h('input', { type: 'text', id: 'ecSubject', placeholder: 'Subject (custom template)', value: tpl.subject, oninput: function () { tpl.subject = sj.value; saveTpl(); refresh(); } });
    var bd = h('textarea', { id: 'ecBody', rows: 5, placeholder: 'Custom template text. Use {{Agent Name}}, {{Period}}, {{Faulty Details}} …', oninput: function () { tpl.body = bd.value; saveTpl(); refresh(); } }); bd.value = tpl.body;
    customBox = h('div', { id: 'ecCustom', hidden: true }, h('label', { class: 'sp-field' }, 'Subject', sj), h('label', { class: 'sp-field' }, 'Text', bd), h('div', { class: 'fnote', text: 'Fields: ' + VAR_NAMES.map(function (x) { return '{{' + x + '}}'; }).join(' ') + ' — your custom text is stored separately from the three approved templates.' }));
    function stLine(t) { var s = effStatus(t) || 'status n/a'; return t.meta.followStatus && t.meta.status && skey(t.meta.status) !== skey(t.meta.followStatus) ? s + ' (source: ' + t.meta.status + ')' : s; }
    function drawList(lf, all) {
      listBox.textContent = '';
      if (!selAg) { listBox.appendChild(h('div', { class: 'empty', text: S.src === 'saved' ? (reports.length ? 'Select a Team Leader and an Agent.' : 'No saved reports yet. Use Special Export on a highlighted ticket and press "Save report & continue".') : (model() ? 'Select a Team Leader and an Agent.' : 'Load a workbook to use System Filter Records.') })); return; }
      if (!lf.shown.length) { listBox.appendChild(h('div', { class: 'empty', id: 'ecNoMatch', text: all.length ? 'No ticket matches the current date / status filters (' + all.length + ' available for this agent).' : (S.src === 'saved' ? 'This agent has no saved tickets.' : 'No source fault records for this agent in the loaded workbook.') })); return; }
      lf.shown.forEach(function (t) {
        var added = inColl(t.id);
        listBox.appendChild(h('label', { class: 'ec-item', 'data-id': t.id, style: added ? 'opacity:.6' : '' }, h('input', { type: 'checkbox', 'data-id': t.id, disabled: added, checked: !added && !!pick[t.id], onchange: function (e) { pick[t.id] = e.target.checked; updPickCount(); } }), ' ',
          h('b', { text: t.r.ticket || t.r.landline || ('row ' + t.r.srcRow) }), ' · ' + t.r.dept + ' · ' + (t.meta.ticketDay !== null && t.meta.ticketDay !== undefined ? dmy(t.meta.ticketDay) : 'no ticket date') + ' · ' + stLine(t) + (t.saved ? ' · saved report' : ' · system record') + (added ? ' · ✓ already added' : '')));
      });
    }
    var addBtn = h('button', { class: 'btn primary', id: 'ecAdd', type: 'button', onclick: addSelected }, 'Add Selected');
    function updPickCount() { var n = Object.keys(pick).filter(function (k) { return pick[k]; }).length; addBtn.textContent = 'Add Selected' + (n ? ' (' + n + ')' : ''); }
    function drawStatus(lf) {
      statusBox.textContent = '';
      Object.keys(lf.stOpts).sort(function (a, b) { var ia = STATUS_CANON.map(skey).indexOf(a), ib = STATUS_CANON.map(skey).indexOf(b); if (ia < 0) ia = 99; if (ib < 0) ib = 99; return ia - ib || (lf.stOpts[a].label < lf.stOpts[b].label ? -1 : 1); }).forEach(function (k) {
        var on = S.statuses[k] !== false;
        statusBox.appendChild(h('label', { class: 'ec-st' + (on ? ' on' : '') }, h('input', { type: 'checkbox', 'data-s': k, checked: on, onchange: function (e) { S.statuses[k] = e.target.checked; refresh(); } }), ' ' + lf.stOpts[k].label + ' (' + lf.stOpts[k].n + ')'));
      });
    }
    function showMsg(text, level) { msgBox.textContent = ''; msgBox.appendChild(h('div', { class: 'alert ' + (level === 'ok' ? 'ok' : level === 'err' ? 'err' : level === 'warn' ? 'warn' : ''), id: 'ecMsgText', text: text })); }
    function drawColl(res) {
      collBox.textContent = '';
      collBox.appendChild(h('div', { class: 'flabel', text: 'Email collection — ' + res.items.length + ' ticket(s), ' + res.groups.length + ' agent(s)' }));
      if (!res.items.length) { collBox.appendChild(h('div', { class: 'empty', id: 'ecCollEmpty', text: 'Nothing added yet. Tick tickets above and press Add Selected.' })); return; }
      res.groups.forEach(function (g) {
        collBox.appendChild(h('div', { class: 'ec-cg', 'data-agent': g.key }, h('b', { text: g.name + (g.empId ? ' (out' + g.empId + ')' : '') }), ' — ' + g.items.length + ' ticket(s)'));
        g.items.forEach(function (t) {
          collBox.appendChild(h('div', { class: 'ec-ci', 'data-id': t.id }, h('span', { text: (t.r.ticket || t.r.landline || ('row ' + t.r.srcRow)) + ' · ' + t.r.dept + ' · ' + (dmy(t.meta.ticketDay) || 'no ticket date') + ' · ' + stLine(t) + ' · ' + (t.saved ? 'saved report' : 'system record') }),
            h('button', { type: 'button', class: 'btn sm', 'data-rm': t.id, title: 'Remove this ticket from the email', onclick: function () { emailColl = emailColl.filter(function (e) { return e.id !== t.id; }); refresh(); } }, 'Remove')));
        });
      });
      collBox.appendChild(h('button', { type: 'button', class: 'btn sm', id: 'ecClearColl', onclick: function () { emailColl = []; refresh(); } }, 'Clear collection'));
    }
    function fieldCopy(label, getter) { return h('button', { type: 'button', class: 'fld-copy', title: 'Copy ' + label, 'aria-label': 'Copy ' + label, onclick: function () { var v = getter(); if (!v) { toast('Nothing to copy', true); return; } copyText(v).then(function (ok) { toast(ok ? 'Copied successfully' : 'Copy failed — select the text and press Ctrl+C', !ok); }); } }, '⧉'); }
    function drawPrev(res) {
      prev.textContent = '';
      if (!res.items.length) { prev.appendChild(h('div', { class: 'empty', id: 'ecEmpty', text: 'The email collection is empty, so no email is prepared. Add tickets first.' })); return; }
      if (res.empty === 'custom') { prev.appendChild(h('div', { class: 'empty', text: 'The custom template is empty. Type a subject and text, or choose one of the approved templates.' })); return; }
      var rc = h('div', { class: 'ec-rcp', id: 'ecRcp' },
        h('div', null, h('b', { text: 'To: ' }), h('span', { id: 'ecRcpTo', text: res.to.join('; ') || '(not entered)' }), res.to.length ? fieldCopy('To', function () { return res.to.join('; '); }) : null),
        h('div', null, h('b', { text: 'CC: ' }), h('span', { id: 'ecRcpCc', text: res.cc.join('; ') || '(none)' }), res.cc.length ? fieldCopy('CC', function () { return res.cc.join('; '); }) : null),
        h('div', null, h('b', { text: 'Subject: ' }), h('span', { id: 'ecRcpSubject', text: res.subject }), fieldCopy('Subject', function () { return res.subject; })));
      prev.appendChild(rc);
      res.warns.forEach(function (w) { prev.appendChild(h('div', { class: 'note', text: '⚠ ' + w })); });
      var box = h('div', { class: 'ec-mail', id: 'ecMail' }); box.innerHTML = res.html; prev.appendChild(box);   // built only from escaped values by compose()
      [].slice.call(box.querySelectorAll('a')).forEach(function (a) { a.setAttribute('target', '_blank'); a.setAttribute('rel', 'noopener noreferrer'); });
    }
    function refresh(keepInputs) {
      var all = candidates(), lf = listFilter(all);
      var res = compose(new Date());
      if (!S.toTouched && res.groups) {
        var ems = res.items.map(function (t) { return t.email; }).filter(function (x, i, a) { return x && a.indexOf(x) === i; }), one = res.groups.length === 1;
        var em = one && ems.length === 1 ? ems[0] : ''; if (S.rTo !== em) { S.rTo = em; rTo.value = em; res = compose(new Date()); }
        toNote.textContent = em ? 'Filled from the verified source e-mail column — you can change it.' : 'Type the agent\'s address or employee ID (OUT). An OUT id is not an address, so none is filled in for you.';
      } else toNote.textContent = 'Entered manually.';
      if (!S.ccTouched && !S.cc.length && selTl) { var mem = loadCcMem()[selTl]; if (mem && mem.length) { S.cc = mem.slice(); drawCc(); res = compose(new Date()); } }
      countLine.textContent = selAg ? 'Listed: ' + lf.shown.length + ' of ' + all.length + ' ticket(s) for this agent' + (lf.noDate ? ' (' + lf.noDate + ' without a date for this filter were left out)' : '') + '. Collection: ' + emailColl.length + '.' : 'Collection: ' + emailColl.length + ' ticket(s).';
      drawList(lf, all); drawStatus(lf); drawColl(res); drawPrev(res); updPickCount();
    }
    var HIST = [];
    function markPrepared(c, kind) { var type = c.kind; return markFollow(c.items, type).then(function () { refresh(); }); }
    function actionsFor() {
      function guard(fn) { return function () { var c = compose(new Date()); if (!c.items.length || !c.html) { showMsg('The email collection is empty, so no email was prepared.', 'warn'); return; } if (c.empty === 'custom') { showMsg('The custom template is empty. Type a subject and text first.', 'warn'); return; } fn(c); }; }
      function entry(c, action) { var f = c.items[0].r; return { action: action, source: 'collection', agent: c.groups.map(function (g) { return g.name; }).join('; '), agentKey: agentKeyOf(f), ownTlKey: f.ownTlKey, template: c.tplName, subject: c.subject, count: c.items.length, reportIds: c.items.filter(function (t) { return t.saved; }).map(function (t) { return t.r.id; }), sourceKeys: c.items.map(function (t) { return t.id; }), to: c.to, cc: c.cc, createdDate: c.createdDate, createdTime: c.createdTime }; }
      function copyBody(c, action, after) { return copyHtml(c.html, c.text).then(function (how) { if (how) { logEmail(entry(c, action)); toast(how === 'plain' ? 'Rich clipboard unavailable — plain text copied' : 'Copied successfully'); markPrepared(c); } else toast('Copy failed — your browser blocked the clipboard', true); if (after) after(how); return how; }); }
      function badTo(c) { var bad = c.cc.filter(function (a) { return !RE_MAIL.test(a); }); return bad; }
      return h('div', { class: 'ec-actions' },
        h('button', { class: 'btn primary', id: 'ecCopyEmail', title: 'Copies the formatted email body (bold, paragraphs, record blocks). To, CC and Subject have their own ⧉ copy buttons above the preview.', onclick: guard(function (c) { copyBody(c, 'copy-body'); }) }, 'Copy Email'),
        h('button', { class: 'btn', id: 'ecOpenCompany', title: 'Copies the formatted email, then opens your company webmail (a new-message window when a compose URL is configured) — press Ctrl+V in the message body', onclick: guard(function (c) {
          var w = webmailCfg(); if (!w.launch && !w.compose) { showMsg('No valid Webmail URL is configured. Enter it under "Webmail and Outlook connection".', 'warn'); return; }
          copyBody(c, 'copy-body', function (how) {
            var url = w.compose ? fillUrl(w.compose, { to: c.to.join(';'), cc: c.cc.join(';'), subject: c.subject, body: how ? '' : c.text }) : w.launch;
            window.open(url, '_blank', 'noopener'); logEmail(entry(c, 'open-webmail'));
            showMsg(how ? 'The formatted email was copied and the company webmail opened in a new tab' + (w.compose ? ' (new message with To / CC / Subject filled in)' : '') + '. Click inside the message body and press Ctrl+V.' + (w.compose ? '' : ' This webmail link opens the mailbox; start a New message there, then paste. A compose URL can be added in the connection settings.') + ' The browser cannot paste into another site for you.' : 'The clipboard was blocked; the company webmail was opened — use Copy Email and paste.', how ? 'info' : 'warn');
          });
        }) }, 'Open Company Webmail'),
        h('button', { class: 'btn', id: 'ecOpenWeb', title: 'Copies the formatted email, then opens a new Microsoft 365 Outlook Web message with To, CC and Subject filled in — press Ctrl+V in the body', onclick: guard(function (c) {
          copyBody(c, 'copy-body', function (how) {
            var q = 'subject=' + encodeURIComponent(c.subject) + (c.to.length ? '&to=' + encodeURIComponent(c.to.join(';')) : '') + (c.cc.length ? '&cc=' + encodeURIComponent(c.cc.join(';')) : ''), url = 'https://outlook.office.com/mail/deeplink/compose?' + q, note = '';
            if (!how) { var u2 = url + '&body=' + encodeURIComponent(c.text); if (u2.length <= 1900) { url = u2; note = ' The clipboard was blocked, so the plain-text body was placed in the link.'; } else note = ' The clipboard was blocked and the body is too long for the link.'; }
            window.open(url, '_blank', 'noopener'); logEmail(entry(c, 'open-outlook-web'));
            showMsg('Microsoft 365 Outlook Web opened a new message (To, CC and Subject filled in).' + (how ? ' The formatted body is on the clipboard — click inside the body and press Ctrl+V.' : '') + note, how ? 'info' : 'warn');
          });
        }) }, 'Open Outlook Web (Microsoft 365)'),
        h('button', { class: 'btn', id: 'ecDraft', onclick: guard(function (c) {
          var st = outlookReady(); if (!st.ok) { showMsg(st.why, 'warn'); return; }
          var bad = c.to.concat(c.cc).filter(function (a) { return !RE_MAIL.test(a); });
          if (bad.length) { showMsg('Not a valid e-mail address: ' + bad.join(', ') + '. No draft was created (an employee ID can only be resolved by Outlook itself when you paste into a message).', 'err'); return; }
          showMsg('Opening Microsoft sign-in and creating the draft…', 'info');
          outlookCreateDraft({ subject: c.subject, html: c.html, to: c.to, cc: c.cc, bcc: [] }).then(function (d) {
            logEmail(entry(c, 'draft')); markPrepared(c);
            showMsg('Draft created in Outlook Drafts (not sent). ' + (d.webLink ? 'Opening it in Outlook Web…' : ''), 'ok'); if (d.webLink) window.open(d.webLink, '_blank', 'noopener');
          }).catch(function (e) { showMsg((e && e.message ? e.message : String(e)) + ' No draft was created.', 'err'); });
        }) }, 'Create Draft in Outlook Web (Microsoft 365 Graph)'));
    }
    var actionsHost = h('div', { id: 'ecActionsHost' });
    var outBtn = h('button', { class: 'btn sm', id: 'ecUseOut', type: 'button', title: 'Put the agent\'s employee ID (out…) in To when it is known', onclick: function () { var ids = compose(new Date()).groups.map(function (g) { return g.empId ? 'out' + g.empId : ''; }).filter(Boolean); if (!ids.length) { showMsg('No employee ID is known for the agent(s) in the collection.', 'warn'); return; } S.rTo = ids.join('; '); rTo.value = S.rTo; S.toTouched = true; refresh(); } }, 'Use employee ID');
    body.appendChild(h('div', { class: 'sp-grid' },
      h('div', null, h('div', { class: 'flabel', text: '1 · Source, hierarchy and Agent' }),
        h('label', { class: 'sp-field' }, 'Email data source', srcSel),
        h('div', { class: 'ec-opts' }, h('label', { class: 'sp-field' }, 'Manager', mgrSel), h('label', { class: 'sp-field' }, 'Supervisor', spvSel)),
        h('label', { class: 'sp-field' }, 'Team Leader', tlSel), h('label', { class: 'sp-field' }, 'Agent', agSel),
        h('div', { class: 'ec-opts' }, h('label', { class: 'sp-field' }, 'From', fromI), h('label', { class: 'sp-field' }, 'To', toI)),
        h('label', { class: 'sp-field' }, 'Date range applies to', basisSel),
        h('div', { class: 'flabel', text: 'Fault status (one or many)' }), statusBox,
        h('div', { class: 'flabel', text: 'Tickets' }), countLine, listBox,
        h('div', { style: 'display:flex;gap:6px;margin:4px 0;flex-wrap:wrap' }, addBtn, h('button', { class: 'btn sm', id: 'ecAll', type: 'button', onclick: function () { var lf = listFilter(candidates()); lf.shown.forEach(function (t) { if (!inColl(t.id)) pick[t.id] = true; }); refresh(); } }, 'Select all listed'), h('button', { class: 'btn sm', id: 'ecNone', type: 'button', onclick: function () { pick = {}; refresh(); } }, 'Clear ticks')),
        collBox),
      h('div', null, h('div', { class: 'flabel', text: '2 · Template and recipients' }),
        h('div', { class: 'ec-opts' }, h('label', { class: 'sp-field' }, 'Template', tSel), h('label', { class: 'sp-field' }, 'Include Team Leader Comment', lcSel)),
        h('label', { class: 'sp-field' }, 'Report period ends (optional — otherwise the end of the added range)', endI), customBox,
        h('label', { class: 'sp-field' }, 'To (recipient)', rTo), h('div', { style: 'display:flex;gap:6px;align-items:center' }, outBtn, toNote),
        h('label', { class: 'sp-field' }, 'CC (several allowed)', ccBox, ccIn))));
    body.appendChild(h('div', { class: 'flabel', text: '3 · Preview (To / CC / Subject first, then the body that is copied)' })); body.appendChild(prev);
    body.appendChild(actionsHost); body.appendChild(msgBox);
    var cfg0 = outlookCfg(), wm0 = webmailCfg();
    var cid = h('input', { type: 'text', id: 'olClient', placeholder: 'Application (client) ID from Microsoft Entra', value: cfg0.clientId }), ten = h('input', { type: 'text', id: 'olTenant', placeholder: 'Tenant ID or domain (empty = organizations)', value: cfg0.tenant });
    var wmI = h('input', { type: 'text', id: 'olWebmail', placeholder: 'Webmail Launch URL', value: wm0.launch }), cmI = h('input', { type: 'text', id: 'olCompose', placeholder: 'Compose URL template (optional) — use {to} {cc} {subject} {body}; leave empty if not verified', value: wm0.compose });
    var cands = h('select', { id: 'olComposeCand', onchange: function () { if (cands.value) cmI.value = cands.value; } }, h('option', { value: '', text: 'Candidate compose links to TEST (unverified)…' }),
      h('option', { value: 'https://outlook.office.com/mail/deeplink/compose?to={to}&cc={cc}&subject={subject}', text: 'Microsoft 365 Outlook Web' }),
      h('option', { value: 'https://mail.xceedcc.com/owa/?ae=Item&a=New&t=IPM.Note&to={to}&cc={cc}&subject={subject}', text: 'On-premises OWA (new message) — may need adjusting for your server' }));
    body.appendChild(h('details', { class: 'ec-outlook', id: 'ecOutlook' }, h('summary', { text: 'Webmail and Outlook connection (optional)' }),
      h('div', { class: 'note', text: 'Webmail Launch URL opens your mailbox. The Compose URL template is optional and separate: fill it only after you have tested it in your own webmail (a browser cannot confirm another site\'s composer). The formatted body is always copied first so you can paste it with Ctrl+V. Automatic drafts use Microsoft Graph (Mail.ReadWrite only — it cannot send) and need Microsoft 365, an Entra app registration and IT approval; the page must be opened from http://localhost or https. Nothing secret or token-like is ever stored.' }),
      h('div', { class: 'ec-opts' }, h('label', { class: 'sp-field' }, 'Webmail Launch URL', wmI), h('label', { class: 'sp-field' }, 'Compose URL template (optional)', cmI)), cands,
      h('div', { class: 'ec-opts' }, h('label', { class: 'sp-field' }, 'Graph Client ID', cid), h('label', { class: 'sp-field' }, 'Graph Tenant', ten)),
      h('div', { class: 'fnote', id: 'olRedirect', text: 'Redirect URI to register: ' + (location.protocol === 'file:' ? '(not available when opened from a file)' : olRedirect()) }),
      h('button', { class: 'btn sm', id: 'olSave', onclick: function () {
        var bad = [wmI.value, cmI.value.replace(/\{(to|cc|subject|body)\}/g, 'x')].filter(function (u) { return u.trim() && !refUrl(u); });
        if (bad.length) { showMsg('Not a valid http(s) URL: ' + bad.join(', ') + '. Nothing was saved.', 'err'); return; }
        try { window.localStorage.setItem(OL_KEY, JSON.stringify({ clientId: cid.value.trim(), tenant: ten.value.trim(), webmailUrl: wmI.value.trim(), composeUrl: cmI.value.trim() })); showMsg('Connection settings saved on this computer.', 'ok'); } catch (e) { showMsg('Could not save the settings (browser storage unavailable).', 'err'); }
      } }, 'Save settings')));
    actionsHost.appendChild(actionsFor());
    drawWho(); drawCc(); refresh(); $('modal').hidden = false;
    openDb().then(function () { return loadReports(); }).then(function () { return ensureOwnership(); }).then(function () { return loadMeta(); }).then(function () { return syncMeta(); }).then(function () { sysCache = {}; drawWho(); refresh(); });
  }

  // ------------------------------------------------------------------ Update 10: Main Action Toolbar (connects to the existing functions; no export logic lives here)
  function ensureRecordCaps() { if (state.tab !== 'records' || !state.cap.records || !state.cap.records.length) renderRecords(); }   // fills state.cap.records (also while another tab is shown)
  async function exportCurrentDept() {
    var m = state.model, f = state.f, d = m.depts[f.dept];
    if (!d || !d.sheetName) { msg('Select a department in the Department filter first.', 'warn'); return; }
    ensureRecordCaps();
    var cap = (state.cap.records || []).filter(function (c) { return c.name === d.name; })[0];
    if (!cap) { msg('No fault records in ' + d.name + ' for the current filters — nothing to export.', 'warn'); return; }
    await downloadRecordSection(cap);
  }
  async function exportFilteredScope() { ensureRecordCaps(); await downloadTab('records'); }
  function scopeHtml(kind) {
    var f = state.f, m = state.model, sel = hierSel(), d = m.depts[f.dept];
    var tl = sel.tl ? (m.tlInfo[sel.tl] ? m.tlInfo[sel.tl].label : sel.tl) : '';
    function row(k, v) { return '<div>' + esc(k) + ': ' + (v ? '<b>' + esc(v) + '</b>' : '<span class="all">All</span>') + '</div>'; }
    var dep = kind === 'sp' ? '<div>Current Department: ' + (d ? '<b>' + esc(d.name) + '</b>' : '<span class="all">none selected</span>') + '</div><div>All Departments: <span class="all">every department</span>, same hierarchy</div>'
      : '<div>Department: ' + (d ? '<b>' + esc(d.name) + '</b>' : '<span class="all">All departments</span>') + '</div>';
    return row('Manager', sel.mgr) + row('Supervisor', sel.spv) + row('Team Leader', tl) + dep;
  }
  function openAbout() {   // content comes from js/config.js (WE_CONFIG.about) — one editable place
    var c = (window.WE_CONFIG && window.WE_CONFIG.about) || null, body = $('modalBody'); body.textContent = '';
    var box = h('div', { class: 'about-box', id: 'aboutBox' }); body.appendChild(box);
    if (!c) { box.appendChild(h('div', { class: 'note', text: 'About content is not configured (js/config.js).' })); $('modal').hidden = false; return; }
    box.appendChild(h('h2', { text: c.heading })); box.appendChild(h('div', { class: 'about-role', text: c.role }));
    (c.paragraphs || []).forEach(function (t) { box.appendChild(h('p', { text: t })); });
    if ((c.features || []).length) { box.appendChild(h('p', { text: c.featuresTitle || '' })); box.appendChild(h('ul', null, (c.features || []).map(function (t) { return h('li', { text: t }); }))); }
    if (c.closing) box.appendChild(h('p', { text: c.closing }));
    box.appendChild(h('h3', { text: c.thanksTitle || '' }));
    (c.thanks || []).forEach(function (t) { box.appendChild(h('p', { text: t })); });
    var foot = h('div', { class: 'about-foot', id: 'aboutFoot' });
    (c.footer || []).forEach(function (t, i, a) { var line = h('div', { text: t }); if (i === a.length - 1 && c.monogram) line.appendChild(h('span', { class: 'mono', title: 'S', 'aria-hidden': 'true', text: c.monogram })); foot.appendChild(line); });
    box.appendChild(foot);
    if (c.notice) box.appendChild(h('div', { class: 'about-notice', text: c.notice }));
    $('modal').hidden = false;
  }
  var actionBarReady = false;
  function initActionBar() {
    if (actionBarReady) return; actionBarReady = true;   // one set of listeners, ever
    var bar = $('actionBar'), menus = [].slice.call(bar.querySelectorAll('.ab-menu'));
    function parts(mn) { return { btn: mn.querySelector('.ab-btn'), pop: mn.querySelector('.ab-pop') }; }
    function items(pop) { return [].slice.call(pop.querySelectorAll('.ab-item')).filter(function (b) { return !b.disabled; }); }
    function closeAll(except, refocus) {
      menus.forEach(function (mn) { var p = parts(mn); if (mn === except || p.pop.hidden) return; p.pop.hidden = true; p.btn.setAttribute('aria-expanded', 'false'); if (refocus) p.btn.focus(); });
    }
    function open(mn, focusFirst) {
      var p = parts(mn); closeAll(mn);
      var sc = p.pop.querySelector('.ab-scope'); if (sc && state.model) sc.innerHTML = scopeHtml(mn.getAttribute('data-menu'));
      if (state.model) updateExportButtons();
      p.pop.classList.remove('end'); p.pop.hidden = false; p.btn.setAttribute('aria-expanded', 'true');
      if (p.pop.getBoundingClientRect().right > window.innerWidth - 8) p.pop.classList.add('end');
      if (focusFirst) { var it = items(p.pop)[0]; if (it) it.focus(); }
    }
    menus.forEach(function (mn) {
      var p = parts(mn);
      p.btn.addEventListener('click', function (e) { e.stopPropagation(); if (p.pop.hidden) open(mn, false); else closeAll(null, false); });
      p.btn.addEventListener('keydown', function (e) { if (e.key === 'ArrowDown') { e.preventDefault(); open(mn, true); } });
      p.pop.addEventListener('keydown', function (e) {
        var list = items(p.pop), i = list.indexOf(document.activeElement);
        if (e.key === 'ArrowDown') { e.preventDefault(); (list[i + 1] || list[0]).focus(); }
        else if (e.key === 'ArrowUp') { e.preventDefault(); (list[i - 1] || list[list.length - 1]).focus(); }
        else if (e.key === 'Home') { e.preventDefault(); list[0] && list[0].focus(); }
        else if (e.key === 'End') { e.preventDefault(); list[list.length - 1] && list[list.length - 1].focus(); }
        else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); closeAll(null, true); }
        else if (e.key === 'Tab') closeAll(null, false);
      });
      p.pop.addEventListener('click', function (e) {   // runs after the item's own handler (bound in wire()); closes the menu and shows a short busy state until the result message appears
        var it = e.target.closest ? e.target.closest('.ab-item') : null; if (!it || it.disabled) return;
        closeAll(null, false); p.btn.focus();
        if (/^(exCurDept|exAll|exTeam|exAgent|exDetail|exFiltered|exSpecCur|exSpecAll|btnBackup)$/.test(it.id)) {
          var box = $('exMsg'), done = false;
          p.btn.classList.add('busy'); p.btn.setAttribute('aria-busy', 'true');
          var stop = function () { if (done) return; done = true; obs.disconnect(); p.btn.classList.remove('busy'); p.btn.removeAttribute('aria-busy'); };
          var obs = new MutationObserver(stop); obs.observe(box, { attributes: true, childList: true, characterData: true, subtree: true });
          setTimeout(stop, 8000);
        }
      });
    });
    document.addEventListener('click', function (e) { if (!bar.contains(e.target)) closeAll(null, false); });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeAll(null, false); });
    window.addEventListener('blur', function () { closeAll(null, false); });
    $('btnEmail').addEventListener('click', function () { closeAll(null, false); openEmailCenter(); });
    $('btnAbout').addEventListener('click', function () { closeAll(null, false); openAbout(); });
    $('exCurDept').addEventListener('click', function () { exportCurrentDept().catch(function (e) { msg('Export failed: ' + e.message, 'err'); }); });
    $('exFiltered').addEventListener('click', function () { exportFilteredScope().catch(function (e) { msg('Export failed: ' + e.message, 'err'); }); });
  }

  // ------------------------------------------------------------------ ربط الأحداث
  function wire() {
    initTheme(); initActionBar();
    var drop = $('drop'), inp = $('file');
    drop.addEventListener('click', function () { inp.click(); });
    drop.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); inp.click(); } });
    inp.addEventListener('change', function () { handleFile(inp.files[0]); inp.value = ''; });
    ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
    drop.addEventListener('drop', function (e) { if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]); });
    window.addEventListener('dragover', function (e) { e.preventDefault(); }); window.addEventListener('drop', function (e) { e.preventDefault(); });
    $('btnChange').addEventListener('click', function () {
      $('appView').hidden = true; $('uploadView').hidden = false; $('fileChip').hidden = true; $('btnChange').hidden = true; state.model = null; state.wb = null; state.drill = null; state.drillQ = '';
    });
    $('fDept').addEventListener('change', function (e) { state.f.dept = Number(e.target.value); state.sort = { agents: null, teams: null }; state.page = { agents: 0, teams: 0, records: 0 }; refresh(); });
    $('fMeasure').addEventListener('change', function (e) { state.f.measure = e.target.value; state.sort = { agents: null, teams: null }; refresh(); });
    Object.keys(DIM_SEL).forEach(function (d) { $(DIM_SEL[d]).addEventListener('change', function (e) { state.f[d] = e.target.value; state.page = { agents: 0, teams: 0, records: 0 }; refresh(); }); });
    var qt; $('fQ').addEventListener('input', function (e) { clearTimeout(qt); var val = e.target.value; qt = setTimeout(function () { state.f.q = val; state.page = { agents: 0, teams: 0, records: 0 }; refresh(); }, 150); });
    $('fDateFrom').addEventListener('change', function (e) { state.f.dateFrom = e.target.value; state.page = { agents: 0, teams: 0, records: 0 }; refresh(); });
    $('fDateTo').addEventListener('change', function (e) { state.f.dateTo = e.target.value; state.page = { agents: 0, teams: 0, records: 0 }; refresh(); });
    $('fSla').addEventListener('change', function (e) { setSla(e.target.value); });
    $('fHideZero').addEventListener('change', function (e) { state.f.hideZero = e.target.checked; state.page = { agents: 0, teams: 0, records: 0 }; refresh(); });
    $('btnReset').addEventListener('click', function () { resetFilters(); refresh(); });
    $('tabs').addEventListener('click', function (e) { var t = e.target.getAttribute && e.target.getAttribute('data-tab'); if (t) { setTab(t); renderActiveTab(); } });
    $('exTeam').addEventListener('click', function () { exportTeam().catch(function (e) { msg('Export failed: ' + e.message, 'err'); }); });
    $('exAgent').addEventListener('click', function () { exportAgent(selectedAgent()).catch(function (e) { msg('Export failed: ' + e.message, 'err'); }); });
    $('exAll').addEventListener('click', function () { exportAll().catch(function (e) { msg('Export failed: ' + e.message, 'err'); }); });
    $('exDetail').addEventListener('click', function () { exportDetail().catch(function (e) { msg('Export failed: ' + e.message, 'err'); }); });
    $('exSpecCur').addEventListener('click', function () { exportSpecial('current'); });
    $('exSpecAll').addEventListener('click', function () { exportSpecial('all'); });
    $('btnBackup').addEventListener('click', function () { backupReports(); });
    $('btnRestore').addEventListener('click', function () { restoreReports(); });
    $('modalX').addEventListener('click', closeModal);
    $('modal').addEventListener('click', function (e) { if (e.target === $('modal')) closeModal(); });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape') closeModal(); });
  }
  wire();
  loadReports();   // saved Special Export reports (IndexedDB)
  window.__app = { state: state, employeeSheets: employeeSheets }; // للاختبار فقط
})();
