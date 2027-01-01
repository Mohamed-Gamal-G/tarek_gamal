/* analysis.js — نموذج البيانات + المطابقة + الفلاتر (منطق خالص بدون DOM، قابل للاختبار في Node).
 *
 * منطق الملف كما تم اكتشافه من الملف الفعلي:
 *  - شيت الموظفين (SUM): صف لكل موظف + (المدير/السوبر/التيم ليدر/الموقع/WFH) + عدّادات كل قسم (Total + Open).
 *  - كل قسم له شيت سجلات تفصيلية. عدّاد الموظف في SUM = COUNTIF(عمود_الربط في شيت القسم = BSS USER).
 *    عمود الربط يختلف من شيت لآخر (mistaken / mistaken_user / mistaken_cca / creator / supporter).
 *  - هنا نكتشف عمود الربط بالمطابقة (Reconciliation): نجرّب كل عمود ونختار الذي يعيد إنتاج أرقام SUM بالضبط.
 *  - الأرقام المعروضة = الأرقام الأصلية المخزّنة في SUM (لا نعيد تعريفها)، والتحقق يتم بالمقارنة مع السجلات.
 */
(function (g) {
  'use strict';

  var clean = function (s) { return s == null ? '' : String(s).replace(/\s+/g, ' ').trim(); };
  var norm = function (s) { return clean(s).toLowerCase(); };
  var isNum = function (v) { return typeof v === 'number' && isFinite(v); };

  var ROSTER_FIELDS = [
    { id: 'bss', labels: ['bss user', 'bss'], required: true, ar: 'Employee ID (BSS USER)' },
    { id: 'name', labels: ['agent name'], required: true, ar: 'Employee name (Agent Name)' },
    { id: 'tlId', labels: ['tl id'], ar: 'Team Leader ID (TL ID)' },
    { id: 'tl', labels: ['tl'], required: true, ar: 'Team Leader (TL)' },
    { id: 'spvId', labels: ['spv id'], ar: 'Supervisor ID (SPV ID)' },
    { id: 'spv', labels: ['spv'], required: true, ar: 'Supervisor (SPV)' },
    { id: 'mgrId', labels: ['manager id'], ar: 'Manager ID' },
    { id: 'mgr', labels: ['mgr', 'manager'], required: true, ar: 'Manager (MGR)' },
    { id: 'site', labels: ['site'], ar: 'Site' },
    { id: 'wfh', labels: ['wfh'], ar: 'WFH' },
    { id: 'status', labels: ['status'], ar: 'Employee status' },
    { id: 'lob', labels: ['lob'], ar: 'LOB' },
    { id: 'tele', labels: ['teleopti_id', 'teleopti id'], ar: 'TeleOpti ID' },
    { id: 'login', labels: ['login'], ar: 'Login' },
    { id: 'perm', labels: ['perm id'], ar: 'Perm ID' },
    { id: 'gender', labels: ['gender'], ar: 'Gender' },
    { id: 'group', labels: ['group name'], ar: 'Group' },
    { id: 'profile', labels: ['profile'], ar: 'Profile' },
    { id: 'contract', labels: ['contract'], ar: 'Contract' },
    { id: 'start', labels: ['start date'], ar: 'Assignment start (Start Date)' },
    { id: 'end', labels: ['end date'], ar: 'Assignment end (End Date)' }
  ];

  // ===== Phase 1: مساعدات سلامة البيانات =====
  var MAX_SAFE = 9007199254740991;
  /** نص الرقم كما هو دون اختلاق أرقام: الصحيح الآمن كنص كامل؛ الأكبر يُعرض بالصيغة العلمية (لا نخترع أرقامًا) */
  function idText(v) {
    if (typeof v !== 'number') return v == null ? '' : String(v);
    if (Number.isInteger(v) && Math.abs(v) <= MAX_SAFE) return String(v);
    return Math.abs(v) >= 1e15 ? v.toExponential() : String(v);
  }
  function colLetter(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  /** يُظهر المسافات والرموز غير المرئية بشكل صريح (\t، NBSP …) */
  var ODD = new RegExp('[\\u0000-\\u001f\\u007f\\u00a0\\u200b-\\u200f\\u2028\\u2029\\ufeff]', 'g');
  function visible(s) {
    return String(s).replace(new RegExp('[\\u0000-\\u001f\\u007f\\u00a0\\u200b-\\u200f\\u2028\\u2029\\ufeff ]', 'g'), function (ch) {
      if (ch === ' ') return '·';
      if (ch === '\t') return '\\t'; if (ch === '\n') return '\\n'; if (ch === '\r') return '\\r';
      var h = ch.charCodeAt(0).toString(16); return '\\u' + ('0000' + h).slice(-4);
    });
  }
  function hasOddSpace(s) { return typeof s === 'string' && (s !== s.trim() || new RegExp('[\\u0000-\\u001f\\u007f\\u00a0\\u200b-\\u200f\\u2028\\u2029\\ufeff]').test(s)); }
  /** أسماء بديلة معتمدة صراحةً (قابلة للتتبع): تُجرَّب فقط إذا لم يوجد شيت بنفس اسم القسم، وتُقبل فقط بعد مطابقة كل الموظفين */
  var DEPT_ALIASES = [
    { dept: 'OMS', sheet: 'SLS', note: 'Explicitly approved by the user; accepted only if every employee Total and Open count matches the SUM sheet.' }
  ];
  var TICKET_COL = /^(ticket[_ ]?(number|id|no|1|ref)|ticket|serial|dsl[_ ]?number)$/i;

  function findHeaderRow(rows, test) {
    var lim = Math.min(rows.length, 10);
    for (var r = 0; r < lim; r++) {
      var row = rows[r];
      if (!row) continue;
      var h = [];
      for (var c = 0; c < row.length; c++) h[c] = norm(row[c]);
      if (test(h)) return r;
    }
    return -1;
  }
  function hasAll(h, labels) {
    for (var i = 0; i < labels.length; i++) if (h.indexOf(labels[i]) < 0) return false;
    return true;
  }
  function idx(h, labels) {
    for (var i = 0; i < labels.length; i++) { var k = h.indexOf(labels[i]); if (k >= 0) return k; }
    return -1;
  }

  function deptKey(s) {
    return norm(s).replace(/validation/g, 'valid').replace(/concession/g, 'con').replace(/complaint/g, 'com')
      .replace(/follow\s*up/g, '').replace(/[^a-z0-9]/g, '');
  }

  function canonMap(values) {
    // يجمع القيم التي تختلف فقط في الحروف الكبيرة/الصغيرة والمسافات تحت تسمية واحدة (الأكثر تكرارًا)
    var groups = {};
    values.forEach(function (v) {
      var raw = clean(v); var k = raw.toLowerCase();
      var g0 = groups[k] || (groups[k] = { counts: {}, total: 0 });
      g0.counts[raw] = (g0.counts[raw] || 0) + 1; g0.total++;
    });
    var map = {}, variants = [];
    Object.keys(groups).forEach(function (k) {
      var best = null, bc = -1, n = 0;
      Object.keys(groups[k].counts).forEach(function (raw) { n++; if (groups[k].counts[raw] > bc) { bc = groups[k].counts[raw]; best = raw; } });
      map[k] = best;
      if (n > 1) variants.push(Object.keys(groups[k].counts));
    });
    return { map: map, variants: variants };
  }

  // ---------------------------------------------------------------------------
  function listSheets(wb) {
    return wb.sheets.map(function (s) { return s.name; });
  }

  /** اختيار شيت الموظفين تلقائيًا (يعيد null إذا لم يوجد) */
  function detectRoster(wb) {
    var best = null;
    wb.sheets.forEach(function (s) {
      var hr = findHeaderRow(s.rows, function (h) {
        return h.indexOf('bss user') >= 0 && h.indexOf('tl') >= 0 && h.indexOf('spv') >= 0 && (h.indexOf('mgr') >= 0 || h.indexOf('manager') >= 0);
      });
      if (hr < 0) return;
      var h = (s.rows[hr] || []).map(norm);
      var score = 10 + (h.indexOf('total faulty') >= 0 ? 20 : 0) + (h.indexOf('agent name') >= 0 ? 2 : 0);
      if (!best || score > best.score) best = { sheet: s, headerRow: hr, score: score };
    });
    return best;
  }

  function getSheet(wb, name) {
    for (var i = 0; i < wb.sheets.length; i++) if (wb.sheets[i].name === name) return wb.sheets[i];
    return null;
  }

  /**
   * التحليل الكامل.
   * overrides (اختياري): { rosterSheet, rosterCols:{id:colIdx}, depts:{ deptName:{sheet,keyCol,statusCol} } }
   */
  /** Source SLA values (exact, case/space-insensitive) -> category. Anything else, including blank, stays 'unclassified' and is never counted as Within or After. */
  var SLA_MAP = { 'within sla': 'within', 'passed sla': 'after' };
  var SLA_SOURCE = { within: 'within sla', after: 'passed sla' };
  function dayOf(iso) { var p = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || ''); return p ? Math.round((Date.UTC(+p[1], +p[2] - 1, +p[3]) - Date.UTC(1899, 11, 30)) / 864e5) : null; }
  function isoOf(day) { return new Date(Date.UTC(1899, 11, 30) + day * 864e5).toISOString().slice(0, 10); }
  /** Normalises a record filter {from,to,sla}; returns null when nothing is active */
  function recFilter(rf) {
    if (!rf) return null;
    var out = { from: rf.from || '', to: rf.to || '', sla: rf.sla === 'within' || rf.sla === 'after' ? rf.sla : '' };
    out.fromD = out.from ? dayOf(out.from) : null; out.toD = out.to ? dayOf(out.to) : null;
    if (out.from && out.fromD === null) out.from = ''; if (out.to && out.toD === null) out.to = '';
    return (out.from || out.to || out.sla) ? out : null;
  }
  function rowPasses(d, ri, f) {
    if (f.from || f.to) {
      var dy = d.rowDay ? d.rowDay[ri] : null;
      if (dy === null || dy === undefined) return false;           // unknown date never matches a date filter
      if (f.from && dy < f.fromD) return false;
      if (f.to && dy > f.toD) return false;
    }
    if (f.sla) return !!d.rowSla && d.rowSla[ri] === f.sla;      // blank / unknown / no SLA column never matches
    return true;
  }
  /** Row indices (into d.data) of agent a's records in department d that pass the filter */
  function recRows(d, a, rf) {
    var rs = a.rows && a.rows.length ? a.rows : [a], list = [], f = recFilter(rf);   // a merged employee (one Employee ID) reads the records of each of its roster rows; a record sits on exactly one row
    rs.forEach(function (r) { var l = d && d.byAgent && d.byAgent[r.i]; if (l) list = list.concat(l); });
    return f ? list.filter(function (ri) { return rowPasses(d, ri, f); }) : list;
  }
  function isOpenRow(d, ri) { return d.statusCol >= 0 && typeof d.data[ri][d.statusCol] === 'string' && norm(d.data[ri][d.statusCol]) === 'open'; }
  /** Fault Status Scope classification of a record: 'open' | 'valid' (exactly "Valid on Agent") | 'pending' (starts with "Pending Feedback") | 'other'; null when the sheet has no status column. Missing/unknown statuses are never one of the three categories. */
  function statusClass(d, ri) {
    if (d.statusCol < 0) return null;
    var v = d.data[ri][d.statusCol];
    if (typeof v !== 'string') return 'other';
    var n = norm(v);
    if (n === 'open') return 'open';
    if (n === 'valid on agent') return 'valid';
    if (n === 'pending feedback' || n.indexOf('pending feedback ') === 0) return 'pending';
    return 'other';
  }
  /** Swaps every employee's per-department counters for counts recomputed from the source records (or restores the stored counters when no filter is active) */
  function applyRecordFilter(model, rf) {
    var f = recFilter(rf); model.rf = f;
    model.agents.forEach(function (a) {
      if (!a.totalSrc) { a.totalSrc = a.total; a.openSrc = a.open; }
      // Fault Status Scope counters (Valid on Agent / Pending Feedback): the roster has no stored counters for them, so they are always counted from the source records (date/SLA filters respected)
      a.valid = []; a.pending = [];
      model.depts.forEach(function (d, di) {
        if (!d.sheetName || !d.byAgent || d.state === 'nosheet' || d.state === 'nokey') { a.valid[di] = null; a.pending[di] = null; return; }
        if (d.state === 'empty') { a.valid[di] = 0; a.pending[di] = 0; return; }
        if (d.statusCol < 0) { a.valid[di] = null; a.pending[di] = null; return; }
        var nv = 0, np = 0;
        recRows(d, a, f).forEach(function (ri) { var c = statusClass(d, ri); if (c === 'valid') nv++; else if (c === 'pending') np++; });
        a.valid[di] = nv; a.pending[di] = np;
      });
      if (!f) { a.total = a.totalSrc; a.open = a.openSrc; return; }
      a.total = []; a.open = [];
      model.depts.forEach(function (d, di) {
        if (!d.sheetName || !d.byAgent || d.state === 'nosheet' || d.state === 'nokey') { a.total[di] = null; a.open[di] = null; return; }   // no records to filter: unknown, not zero
        if (d.state === 'empty') { a.total[di] = 0; a.open[di] = 0; return; }   // sheet has headers but no records: a genuine zero
        var rows = recRows(d, a, f);
        a.total[di] = rows.length;
        a.open[di] = d.statusCol >= 0 ? rows.filter(function (ri) { return isOpenRow(d, ri); }).length : null;
      });
    });
  }
  /** Counts of SLA classes among the given agents' records (date filter applied, SLA filter ignored) */
  function slaBreakdown(model, agents, rf) {
    var f = recFilter(Object.assign({}, rf || {}, { sla: '' })), out = { within: 0, after: 0, unclassified: 0, depts: [], column: 'sla_status' };
    model.depts.forEach(function (d) {
      if (!d.sheetName || d.slaCol < 0 || !d.byAgent) return;
      out.depts.push(d.name);
      agents.forEach(function (a) { (d.byAgent[a.i] || []).forEach(function (ri) { if (f && !rowPasses(d, ri, f)) return; out[d.rowSla[ri]]++; }); });
    });
    return out;
  }

  function analyze(wb, overrides) {
    overrides = overrides || {};
    var model = { warnings: [], dq: [], sheetsInfo: [], depts: [], agents: [], rosterCols: {}, overrides: overrides, issues: [], outside: [], mappings: [], workbook: wb.fileName || '' };
    var issueSeq = 0;
    function addIssue(type, level, sheet, row, colIdx, header, original, detail, extra) {
      var it = { id: ++issueSeq, type: type, level: level, workbook: model.workbook, sheet: sheet, row: row, col: colIdx >= 0 ? colLetter(colIdx) : '', header: header || '', original: original, detail: detail || '' };
      if (extra) for (var k in extra) it[k] = extra[k];
      model.issues.push(it); return it;
    }

    // 1) شيت الموظفين
    var rs = null, headerRow = -1;
    if (overrides.rosterSheet) {
      rs = getSheet(wb, overrides.rosterSheet);
      if (rs) headerRow = findHeaderRow(rs.rows, function (h) { return h.length > 2; });
    } else {
      var det = detectRoster(wb);
      if (det) { rs = det.sheet; headerRow = det.headerRow; }
    }
    if (!rs || headerRow < 0) {
      model.error = 'The roster sheet (with BSS USER / TL / SPV / MGR columns) was not found. Choose the sheet and columns manually in "Map Columns".';
      model.needMapping = true;
      return model;
    }
    model.rosterSheet = rs.name;
    var hdrRaw = (rs.rows[headerRow] || []);
    var H = hdrRaw.map(norm);
    model.rosterHeaders = hdrRaw.map(clean);
    var cols = {};
    ROSTER_FIELDS.forEach(function (f) {
      var ov = overrides.rosterCols && overrides.rosterCols[f.id];
      cols[f.id] = (ov !== undefined && ov !== null && ov !== '') ? Number(ov) : idx(H, f.labels);
    });
    model.rosterCols = cols;
    var missing = ROSTER_FIELDS.filter(function (f) { return f.required && cols[f.id] < 0; });
    if (missing.length) {
      model.error = 'Required columns missing in sheet "' + rs.name + '": ' + missing.map(function (f) { return f.ar; }).join(', ') + '. Select them manually in "Map Columns".';
      model.needMapping = true;
      return model;
    }

    // 2) كتلة أعمدة الأقسام (Total / Open) في شيت الموظفين
    var totalIdx = H.indexOf('total faulty'), openTotalIdx = H.indexOf('total open faulty');
    var blockT = [], blockO = [];
    if (totalIdx > 0) {
      for (var c = totalIdx - 1; c >= 0 && clean(hdrRaw[c]) !== '' && H[c] !== 'wfh'; c--) blockT.unshift(c);
    }
    if (openTotalIdx > 0) {
      for (var c2 = openTotalIdx - 1; c2 >= 0 && clean(hdrRaw[c2]) !== '' && H[c2] !== 'open'; c2--) blockO.unshift(c2);
    }
    model.totalCol = totalIdx; model.openTotalCol = openTotalIdx;
    var deptNames = blockT.map(function (c) { return clean(hdrRaw[c]); });
    var openByName = {};
    blockO.forEach(function (c) { openByName[norm(hdrRaw[c])] = c; });
    var depts = deptNames.map(function (nm, i) {
      var oc = openByName[norm(nm)];
      if (oc === undefined && blockO.length === blockT.length) oc = blockO[i];
      return { name: nm, totalCol: blockT[i], openCol: oc === undefined ? -1 : oc, key: deptKey(nm) };
    });
    model.depts = depts;
    model.countsFromRoster = depts.length > 0;
    if (!depts.length) {
      model.warnings.push('Department counter columns (before Total Faulty) were not found in the roster sheet; departments will not be shown.');
    }
    if (blockT.length !== blockO.length && blockO.length) {
      model.warnings.push('The number of Total department columns (' + blockT.length + ') differs from Open (' + blockO.length + '). Columns were matched by name.');
    }

    // 3) الموظفون
    var agents = [], byKey = {}, dupKeys = {}, blankKeyRows = 0, idTypes = {}, idSpace = [];
    var rows = rs.rows;
    var rawVals = { site: [], wfh: [], status: [], lob: [], mgr: [], spv: [] };
    for (var r = headerRow + 1; r < rows.length; r++) {
      var row = rows[r]; if (!row) continue;
      var bssRaw = row[cols.bss];
      var bss = clean(bssRaw);
      if (!bss) { if (clean(row[cols.name])) blankKeyRows++; continue; }
      var a = { i: agents.length, srcRow: r + 1, bss: bss, key: String(bssRaw).toLowerCase(), raw: row };
      ['bss', 'tlId', 'spvId', 'mgrId'].forEach(function (f) {
        var cv = f === 'bss' ? bssRaw : (cols[f] >= 0 ? row[cols[f]] : null);
        var cc = f === 'bss' ? cols.bss : cols[f];
        if (cv == null || cc < 0) return;
        if (!idTypes[f]) idTypes[f] = { str: [], num: [], col: cc };
        idTypes[f][typeof cv === 'number' ? 'num' : 'str'].push(r + 1);
        if (hasOddSpace(cv)) idSpace.push({ field: f, row: r + 1, col: cc, raw: cv, agentKey: String(cv), bss: bss });
      });
      a.name = clean(row[cols.name]);
      ['tl', 'spv', 'mgr', 'site', 'wfh', 'status', 'lob', 'tele', 'login', 'perm', 'gender', 'group', 'profile', 'contract', 'tlId', 'spvId', 'mgrId', 'start', 'end'].forEach(function (f) {
        var v = cols[f] >= 0 ? row[cols[f]] : null;
        a[f] = v == null ? '' : (typeof v === 'number' ? v : clean(v));
      });
      a.total = []; a.open = [];
      depts.forEach(function (d, di) {
        var tv = row[d.totalCol], ov = d.openCol >= 0 ? row[d.openCol] : null;
        a.total[di] = isNum(tv) ? tv : null;      // null = قيمة مفقودة (تختلف عن الصفر الحقيقي)
        a.open[di] = isNum(ov) ? ov : null;
      });
      a.storedTotal = totalIdx >= 0 && isNum(row[totalIdx]) ? row[totalIdx] : null;
      a.storedOpen = openTotalIdx >= 0 && isNum(row[openTotalIdx]) ? row[openTotalIdx] : null;
      if (byKey[a.key] !== undefined) { dupKeys[a.key] = (dupKeys[a.key] || 1) + 1; }
      else byKey[a.key] = a.i;
      agents.push(a);
      ['site', 'wfh', 'status', 'lob', 'mgr', 'spv'].forEach(function (f) { rawVals[f].push(a[f]); });
    }
    model.agents = agents;
    model.byKey = byKey;
    agents.forEach(function (a) { a.empIdx = byKey[a.key]; });   // index of the employee's first roster row: one value per unique Employee ID
    if (!agents.length) { model.error = 'The roster sheet is empty (no rows with a BSS USER).'; return model; }
    // خلايا الخطأ في صفوف الموظفين (تُحفظ ولا تُحوَّل لصفر)
    var agentRow = {}; agents.forEach(function (a) { agentRow[a.srcRow] = true; });
    var rosterErr = (rs.errors || []).filter(function (e) { return agentRow[e[0]]; });
    rosterErr.forEach(function (e) {
      addIssue('error_cell', 'warn', rs.name, e[0], e[1], model.rosterHeaders[e[1]] || '', e[2], 'Excel error value in the roster sheet; treated as missing (not as 0) in all calculations.');
    });
    if (rosterErr.length) model.dq.push({ level: 'warn', title: 'Excel error cells in roster sheet "' + rs.name + '"', count: rosterErr.length, detail: 'Each cell is listed in the Flagged Records table below (sheet, row, column, error value).' });
    // أرقام كبيرة في شيت الموظفين
    var rosterBig = [];
    agents.forEach(function (ag) { var rw = rows[ag.srcRow - 1]; for (var bc = 0; bc < rw.length; bc++) { var bv = rw[bc]; if (typeof bv === 'number' && isFinite(bv) && Math.abs(bv) >= 1e15) rosterBig.push([ag.srcRow, bc, bv]); } });
    rosterBig.forEach(function (b) {
      addIssue(Math.abs(b[2]) > MAX_SAFE ? 'precision_lost' : 'precision_risk', 'warn', rs.name, b[0], b[1], model.rosterHeaders[b[1]] || '', idText(b[2]),
        'Numeric value with 16+ digits. Excel keeps only 15 significant digits, so trailing digits may already be altered in the source; the original cannot be recovered and is not reconstructed.');
    });
    // معرّفات بمسافات/رموز غير مرئية — تُعلَّم فقط، لا تُقصّ ولا تُدمج ولا يُعاد تعيين سجلات لها
    idSpace.forEach(function (x) { x.issue = addIssue('id_whitespace', 'warn', rs.name, x.row, x.col, model.rosterHeaders[x.col] || x.field, visible(x.raw),
      'ID contains leading/trailing whitespace or invisible characters. Matching uses the exact original text (like COUNTIF), so no records are matched to the trimmed form automatically, and nothing was trimmed, merged or reassigned.', { field: x.field }); });
    // اختلاط النص والرقم في عمود معرّف واحد
    Object.keys(idTypes).forEach(function (f) {
      var t = idTypes[f]; if (!t.str.length || !t.num.length) return;
      var minor = t.str.length < t.num.length ? t.str : t.num, minorType = t.str.length < t.num.length ? 'text' : 'number';
      var distinctMinor = {};
      minor.forEach(function (rw) { var cv = rows[rw - 1][t.col]; distinctMinor[idText(cv)] = (distinctMinor[idText(cv)] || 0) + 1; addIssue('mixed_id_type', 'info', rs.name, rw, t.col, model.rosterHeaders[t.col] || f, idText(cv), 'Informational review flag (not an error; no business confirmation yet, value unchanged): mixed text/number values in an ID column (this cell is the minority type: ' + minorType + '). Leading zeros of numeric IDs cannot be verified.'); });
      model.dq.push({ level: 'info', title: 'Informational review flag — mixed text/number values in roster ID column "' + (model.rosterHeaders[t.col] || f) + '"', count: minor.length,
        detail: minor.length + ' ' + minorType + '-typed value(s) vs ' + (t.str.length + t.num.length - minor.length) + ' of the other type. Distinct minority values: ' + Object.keys(distinctMinor).slice(0, 8).map(function (k) { return '"' + k + '" × ' + distinctMinor[k]; }).join(', ') + '. Listed individually in the Flagged Records table; nothing changed.' });
    });

    // 4) توحيد القيم (حروف/مسافات) + مفاتيح التيم ليدر
    var canon = {};
    ['site', 'wfh', 'status', 'lob', 'mgr', 'spv'].forEach(function (f) {
      var cm = canonMap(rawVals[f]); canon[f] = cm;
      agents.forEach(function (a) { var k = clean(a[f]).toLowerCase(); a[f + 'Raw'] = a[f]; a[f] = k === '' ? '' : cm.map[k]; });
      if (cm.variants.length) {
        model.dq.push({ level: 'info', title: 'Values that differ only by letter case/spacing in column ' + f.toUpperCase(),
          detail: cm.variants.map(function (v) { return v.map(function (x) { return '"' + x + '"'; }).join(' ≈ '); }).join(' | ') + ' — grouped in the filters only (the source file is unchanged).' });
      }
    });
    // التيم ليدر: المفتاح = TL ID إن وُجد (لأن الاسم قد يتكرر لشخصين مختلفين أو يُكتب بأكثر من شكل)
    var tlInfo = {};
    agents.forEach(function (a) {
      var k = a.tlId !== '' && a.tlId != null ? 'id:' + a.tlId : 'nm:' + norm(a.tl);
      a.tlKey = k;
      var t = tlInfo[k] || (tlInfo[k] = { key: k, id: a.tlId, names: {}, spvs: {} });
      var nm = clean(a.tl); t.names[nm] = (t.names[nm] || 0) + 1;
      t.spvs[a.spv] = (t.spvs[a.spv] || 0) + 1;
    });
    var labelCount = {};
    Object.keys(tlInfo).forEach(function (k) {
      var t = tlInfo[k], best = '', bc = -1;
      Object.keys(t.names).forEach(function (n) { if (t.names[n] > bc) { bc = t.names[n]; best = n; } });
      t.label = best || '(no name)'; labelCount[t.label.toLowerCase()] = (labelCount[t.label.toLowerCase()] || 0) + 1;
    });
    Object.keys(tlInfo).forEach(function (k) {
      var t = tlInfo[k];
      if (labelCount[t.label.toLowerCase()] > 1 && t.id !== '' && t.id != null) t.label = t.label + ' (' + t.id + ')';
    });
    agents.forEach(function (a) { a.tlLabel = tlInfo[a.tlKey].label; });
    model.tlInfo = tlInfo;

    // ملاحظات جودة بيانات الهيكل
    var dupList = Object.keys(dupKeys);
    if (dupList.length) model.dq.push({ level: 'warn', title: 'Duplicate BSS USER IDs in the roster sheet', count: dupList.length,
      detail: 'The Excel counters (COUNTIF) give every copy of the same ID the full count, so summing the roster rows multiplies these faults. This application treats such IDs as transferred employees: one employee, every fault record counted once and attributed by assignment period (see "Transferred employees" below): ' + dupList.slice(0, 8).join(', ') });
    if (blankKeyRows) model.dq.push({ level: 'warn', title: 'Roster rows with a name but no BSS USER were ignored', count: blankKeyRows, detail: '' });
    var multiId = Object.keys(tlInfo).filter(function (k) { return Object.keys(tlInfo[k].names).length > 1; });
    if (multiId.length) model.dq.push({ level: 'info', title: 'Team Leader (same ID) written with more than one name form', count: multiId.length,
      detail: multiId.map(function (k) { return Object.keys(tlInfo[k].names).join(' ≈ '); }).join(' | ') + ' — treated as one person by TL ID.' });
    var nameToIds = {};
    Object.keys(tlInfo).forEach(function (k) { var t = tlInfo[k]; Object.keys(t.names).forEach(function (n) { var L = nameToIds[n.toLowerCase()] = nameToIds[n.toLowerCase()] || []; if (L.indexOf(t.id) < 0) L.push(t.id); }); });
    var sameName = Object.keys(nameToIds).filter(function (n) { return nameToIds[n].length > 1; });
    if (sameName.length) model.dq.push({ level: 'warn', title: 'Same TL name for different people (different TL IDs)', count: sameName.length,
      detail: sameName.map(function (n) { return n + ' → ' + nameToIds[n].join(' / '); }).join(' | ') + ' — separated by TL ID and shown in the filter as name + (ID). Note: a name-based pivot would merge them.' });
    var multiSpv = Object.keys(tlInfo).filter(function (k) { return Object.keys(tlInfo[k].spvs).length > 1; });
    if (multiSpv.length) model.dq.push({ level: 'warn', title: 'Team Leader whose employees are spread over more than one SPV', count: multiSpv.length,
      detail: multiSpv.map(function (k) { return tlInfo[k].label + ' ← ' + Object.keys(tlInfo[k].spvs).join(' + '); }).join(' | ') + ' — the hierarchy is not a strict tree; cascading filters rely on the actual employee rows.' });
    if (cols.mgrId >= 0) {
      var m2 = {};
      agents.forEach(function (a) { var k = String(a.mgrId); (m2[k] = m2[k] || {})[a.mgr] = 1; });
      var multiM = Object.keys(m2).filter(function (k) { return Object.keys(m2[k]).length > 1; });
      if (multiM.length) model.dq.push({ level: 'info', title: 'Same Manager ID with more than one MGR name', count: multiM.length,
        detail: multiM.map(function (k) { return k + ': ' + Object.keys(m2[k]).join(' / '); }).join(' | ') + ' — kept as separate values as in the source (not merged).' });
    }

    // 5) شيتات الأقسام + اكتشاف عمود الربط بالمطابقة
    var usedSheets = {}; usedSheets[rs.name] = true;
    depts.forEach(function (d, di) {
      var ov = (overrides.depts && overrides.depts[d.name]) || {};
      var sh = null, trial = null, how = 'none';
      if (ov.sheet) { sh = getSheet(wb, ov.sheet); how = sh ? 'manual' : 'none'; }
      else {
        var cands = wb.sheets.filter(function (s) { return s.name !== rs.name && deptKey(s.name) === d.key; });
        if (cands.length) { sh = cands[0]; how = 'name'; }
        if (cands.length > 1) model.warnings.push('More than one sheet matches department "' + d.name + '": ' + cands.map(function (s) { return s.name; }).join(', ') + ' — the first was used.');
        if (!sh) {
          // اسم بديل معتمد صراحةً (مثل OMS → SLS): تجربة مشروطة بالتحقق الكامل
          DEPT_ALIASES.forEach(function (al) {
            if (sh || deptKey(al.dept) !== d.key) return;
            var c2 = wb.sheets.filter(function (s) { return s.name !== rs.name && !usedSheets[s.name] && deptKey(s.name) === deptKey(al.sheet); });
            if (c2.length === 1) { sh = c2[0]; trial = al; how = 'alias'; }
          });
        }
      }
      var dqLen = model.dq.length, issLen = model.issues.length, outLen = model.outside.length;
      processDept(d, di, sh, ov);
      var mp = { dept: d.name, sheet: d.sheetName || (sh ? sh.name : null), how: how, status: how === 'name' ? 'by-name' : how === 'manual' ? 'manual' : 'none', state: d.state };
      if (trial) {
        // التحقق: كل الموظفين (Total و Open) يجب أن يطابقوا، ولا غموض في عمود الربط
        var nAg = agents.length, reasons = [];
        if (d.state === 'nosheet' || d.state === 'nokey' || d.state === 'empty') reasons.push('no usable key column found on sheet "' + sh.name + '" (state: ' + d.state + ')');
        else {
          if (d.storedSum === null) reasons.push('no stored counters to reconcile against');
          if (d.agentsTotalOk !== nAg) reasons.push('only ' + d.agentsTotalOk + ' of ' + nAg + ' employee Total counts reconcile');
          if (d.storedSum !== d.computedSum) reasons.push('stored Total ' + d.storedSum + ' ≠ computed ' + d.computedSum);
          if (d.storedOpenSum !== null && d.agentsOpenOk !== nAg) reasons.push('only ' + d.agentsOpenOk + ' of ' + nAg + ' employee Open counts reconcile');
          if (d.keyCandidates && d.keyCandidates.length > 1) reasons.push('ambiguous key column: ' + d.keyCandidates.join(' / ') + ' all reproduce the counts');
        }
        mp.alias = trial.dept + ' → ' + trial.sheet; mp.note = trial.note;
        mp.validation = { agents: nAg, agentsTotalOk: d.agentsTotalOk === undefined ? 0 : d.agentsTotalOk, agentsOpenOk: d.agentsOpenOk === undefined ? 0 : d.agentsOpenOk, storedSum: d.storedSum === undefined ? null : d.storedSum, computedSum: d.computedSum === undefined ? null : d.computedSum, storedOpenSum: d.storedOpenSum === undefined ? null : d.storedOpenSum, computedOpenSum: d.computedOpenSum === undefined ? null : d.computedOpenSum, keyHeader: d.keyHeader || null };
        if (reasons.length) {
          // رفض: لا نفرض الربط — نرجع القسم لحالة "بلا شيت" ونُظهر الفرق
          var attempt = mp.validation;
          model.dq.length = dqLen; model.issues.length = issLen; model.outside.length = outLen; delete usedSheets[sh.name];
          ['sheetName', 'data', 'nrows', 'keyCol', 'keyHeader', 'keyMode', 'statusCol', 'statusHeader', 'statusMode', 'matchedRows', 'unmatchedRows', 'blankKeyRows', 'unmatchedKeys', 'unmatchedTop', 'dateCol', 'slaCol', 'rowDay', 'rowSla', 'dateValid', 'dateMissing', 'dateInvalid', 'dateMin', 'dateMax', 'slaCounts', 'slaOther', 'cTotal', 'cOpen', 'mismatch', 'agentsTotalOk', 'agentsOpenOk', 'storedSum', 'computedSum', 'storedOpenSum', 'computedOpenSum', 'keyCandidates'].forEach(function (k) { delete d[k]; });
          d.sheetName = null; d.byAgent = {}; d.records = []; d.headers = []; d.state = 'nosheet';
          mp.status = 'rejected'; mp.reason = reasons.join('; '); mp.sheet = sh.name; mp.state = 'nosheet'; mp.validation = attempt;
          model.dq.push({ level: 'warn', title: 'Mapping ' + mp.alias + ' was NOT applied (validation failed)', detail: mp.reason + '. The mapping is never forced: department "' + d.name + '" stays without a records sheet and its stored counters are shown as-is. Sheet "' + sh.name + '" remains unused. You can still select it manually in section 3.' });
        } else {
          mp.status = 'accepted'; mp.state = d.state;
          model.dq.push({ level: 'info', title: 'Mapping ' + mp.alias + ' validated and applied', detail: 'Department "' + d.name + '" has no sheet of the same name. Sheet "' + sh.name + '" (explicitly approved alias) was tested as its records sheet: key column "' + d.keyHeader + '" reproduces ' + d.agentsTotalOk + ' of ' + nAg + ' employee Total counts and ' + d.agentsOpenOk + ' of ' + nAg + ' Open counts (stored Total ' + d.storedSum + ' = computed ' + d.computedSum + '; stored Open ' + d.storedOpenSum + ' = computed ' + d.computedOpenSum + '). Applied only because every employee reconciles.' });
        }
      } else if (d.state === 'ok' || d.state === 'warn' || d.state === 'unverified' || d.state === 'empty') {
        mp.validation = { agents: agents.length, agentsTotalOk: d.agentsTotalOk, agentsOpenOk: d.agentsOpenOk, storedSum: d.storedSum, computedSum: d.computedSum, storedOpenSum: d.storedOpenSum, computedOpenSum: d.computedOpenSum, keyHeader: d.keyHeader || null };
      }
      model.mappings.push(mp);
    });
    // Coverage of the fault-date and SLA columns (reported in Data Quality; nothing is calculated or guessed)
    (function () {
      var dd = [], v = 0, miss = 0, inv = 0, mn = null, mx = null, tot = 0;
      model.depts.forEach(function (d) {
        if (!d.sheetName || !d.data) return;
        tot += d.nrows; v += d.dateValid; miss += d.dateMissing; inv += d.dateInvalid;
        if (d.dateMin !== null && (mn === null || d.dateMin < mn)) mn = d.dateMin; if (d.dateMax !== null && (mx === null || d.dateMax > mx)) mx = d.dateMax;
        dd.push({ dept: d.name, sheet: d.sheetName, dateColumn: d.dateCol >= 0 ? d.headers[d.dateCol] : null, records: d.nrows, valid: d.dateValid, missing: d.dateMissing, invalid: d.dateInvalid, min: d.dateMin === null ? null : isoOf(d.dateMin), max: d.dateMax === null ? null : isoOf(d.dateMax), slaColumn: d.slaCol >= 0 ? d.headers[d.slaCol] : null, sla: d.slaCol >= 0 ? d.slaCounts : null, slaOther: d.slaCol >= 0 ? d.slaOther : null });
      });
      model.recMeta = { dateColumn: 'added_on', records: tot, valid: v, missing: miss, invalid: inv, min: mn === null ? null : isoOf(mn), max: mx === null ? null : isoOf(mx), distinctDays: null, depts: dd };
      var slaD = dd.filter(function (x) { return x.slaColumn; });
      model.recMeta.slaDepts = slaD.map(function (x) { return x.dept; });
      var days = {}; model.depts.forEach(function (d) { if (d.rowDay) d.rowDay.forEach(function (x) { if (x !== null) days[x] = 1; }); }); model.recMeta.distinctDays = Object.keys(days).length;
      model.dq.push({ level: 'info', title: 'Fault date filter: column "added_on" (record creation timestamp)', count: tot,
        detail: v + ' record(s) have a valid date, ' + miss + ' are missing, ' + inv + ' are invalid' + (mn === null ? '' : '; range ' + isoOf(mn) + ' to ' + isoOf(mx) + ' (' + model.recMeta.distinctDays + ' distinct day(s))') + '. Present in ' + dd.filter(function (x) { return x.dateColumn && x.records > 0; }).length + ' of ' + dd.filter(function (x) { return x.records > 0; }).length + ' department sheets that contain records. Other date-like columns (transaction_time, received_time, call_datetime, …) describe different events, exist only in some sheets and may hold 0000-00-00 placeholders, so they are not used. Records with a missing or invalid date never match a date filter.' });
      if (slaD.length) {
        var w = 0, af = 0, un = 0, oth = {}; slaD.forEach(function (x) { w += x.sla.within; af += x.sla.after; un += x.sla.unclassified; Object.keys(x.slaOther).forEach(function (k) { oth[k] = (oth[k] || 0) + x.slaOther[k]; }); });
        model.dq.push({ level: 'info', title: 'SLA filter: column "sla_status" found only in ' + slaD.map(function (x) { return x.dept; }).join(', '), count: w + af + un,
          detail: 'Within SLA ("within sla") = ' + w + '; After SLA (source value "passed sla") = ' + af + '; blank / unclassified = ' + un + (Object.keys(oth).length ? ' (unrecognised values: ' + Object.keys(oth).join(', ') + ')' : '') + '. No "Valid SLA" classification exists in this workbook, so that category is not offered. Departments without an SLA column have no SLA data: their records never match a Within/After filter, and blank values are never treated as Within, After or Valid.' });
      } else model.dq.push({ level: 'info', title: 'No SLA classification column (sla_status) found in the department sheets', detail: 'The SLA filter is not available for this workbook.' });
    })();
    function processDept(d, di, sh, ov) {
      d.sheetName = sh ? sh.name : null;
      d.byAgent = {}; d.records = []; d.headers = [];
      d.state = 'nosheet';
      if (!sh) return;
      usedSheets[sh.name] = true;
      var hr = findHeaderRow(sh.rows, function (h) { var n = 0; h.forEach(function (x) { if (x) n++; }); return n >= 3; });
      if (hr < 0) { d.state = 'empty'; return; }
      var hh = (sh.rows[hr] || []);
      var ncol = hh.length;
      d.headers = []; for (var c3 = 0; c3 < ncol; c3++) d.headers[c3] = clean(hh[c3]);
      var data = [];
      for (var rr = hr + 1; rr < sh.rows.length; rr++) {
        var rw = sh.rows[rr]; if (!rw) continue;
        var any = false; for (var q = 0; q < rw.length; q++) if (rw[q] != null) { any = true; break; }
        if (any) { rw.__src = rr + 1; data.push(rw); }
      }
      d.data = data; d.nrows = data.length;
      // Fault date = the 'added_on' column; SLA classification = the 'sla_status' column (exact header match only; nothing is inferred or calculated)
      d.dateCol = -1; d.slaCol = -1;
      d.headers.forEach(function (hx, cx) { var nx = norm(hx); if (nx === 'added_on' && d.dateCol < 0) d.dateCol = cx; if (nx === 'sla_status' && d.slaCol < 0) d.slaCol = cx; });
      d.rowDay = []; d.rowSla = []; d.dateValid = 0; d.dateMissing = 0; d.dateInvalid = 0; d.dateMin = null; d.dateMax = null;
      d.slaCounts = { within: 0, after: 0, unclassified: 0 }; d.slaOther = {};
      data.forEach(function (rwx, ix) {
        var dv = d.dateCol >= 0 ? rwx[d.dateCol] : null, dy = null;
        if (d.dateCol >= 0) {
          if (typeof dv === 'number' && isFinite(dv) && dv >= 1 && dv < 2958466) { dy = Math.floor(dv); d.dateValid++; if (d.dateMin === null || dy < d.dateMin) d.dateMin = dy; if (d.dateMax === null || dy > d.dateMax) d.dateMax = dy; }
          else if (dv == null) d.dateMissing++; else d.dateInvalid++;
        }
        d.rowDay[ix] = dy;
        var sv = d.slaCol >= 0 ? rwx[d.slaCol] : null, sc = null;
        if (d.slaCol >= 0) {
          var sn = typeof sv === 'string' ? norm(sv) : '';
          sc = SLA_MAP[sn] || 'unclassified';
          d.slaCounts[sc]++;
          if (sc === 'unclassified' && sn !== '') d.slaOther[sn] = (d.slaOther[sn] || 0) + 1;
        }
        d.rowSla[ix] = sc;
      });
      // --- Phase 1: خلايا الخطأ والأرقام الكبيرة داخل صفوف البيانات (تُحفظ وتُعرض ولا تُهمَل بصمت)
      var dataRowSet = {}; data.forEach(function (rw) { dataRowSet[rw.__src] = true; });
      var errN = 0, ghostN = 0, errByCol = {};
      (sh.errors || []).forEach(function (e) {
        if (!dataRowSet[e[0]]) { if (e[0] > hr + 1) ghostN++; return; }
        errN++;
        var eh = d.headers[e[1]] || ('(column ' + colLetter(e[1]) + ')');
        errByCol[eh + ' ' + e[2]] = (errByCol[eh + ' ' + e[2]] || 0) + 1;
        addIssue('error_cell', 'warn', sh.name, e[0], e[1], eh, e[2], 'Excel error value in the source cell. It is treated as empty (not 0, not text) for matching and counting; the original error is preserved here.', { dept: d.name });
      });
      d.errorCells = errN; d.ghostErrorCells = ghostN;
      if (errN) model.dq.push({ level: 'warn', title: 'Excel error cells in data rows of ' + d.name + ' (sheet ' + sh.name + ')', count: errN,
        detail: Object.keys(errByCol).map(function (k) { return k + ' × ' + errByCol[k]; }).join(' | ') + '. Each cell is listed in the Flagged Records table (sheet, row, column, error value).' });
      if (ghostN) model.dq.push({ level: 'info', title: 'Error cells in otherwise empty rows of sheet ' + sh.name, count: ghostN, detail: 'Formula columns that extend below the last data row return an error. They hold no record data and are ignored (not listed individually).' });
      var bigL = 0, bigR = 0, bigCols = {};
      var bigCells = [];
      data.forEach(function (rw) { for (var bc = 0; bc < rw.length; bc++) { var bv = rw[bc]; if (typeof bv === 'number' && isFinite(bv) && Math.abs(bv) >= 1e15) bigCells.push([rw.__src, bc, bv]); } });
      bigCells.forEach(function (b) {
        var lost = Math.abs(b[2]) > MAX_SAFE; if (lost) bigL++; else bigR++;
        var bh = d.headers[b[1]] || ('(column ' + colLetter(b[1]) + ')'); bigCols[bh] = (bigCols[bh] || 0) + 1;
        addIssue(lost ? 'precision_lost' : 'precision_risk', 'warn', sh.name, b[0], b[1], bh, idText(b[2]),
          lost ? 'Numeric value above 2^53: not exactly representable and already damaged in the source. Shown in scientific notation only; digits are never reconstructed.'
               : 'Numeric value with 16+ digits. Excel keeps only 15 significant digits, so trailing digits may already be altered in the source (cannot be verified). Shown exactly as stored; never reconstructed.', { dept: d.name });
      });
      if (bigL || bigR) model.dq.push({ level: 'warn', title: 'Possible precision loss in numeric cells of ' + d.name + ' (sheet ' + sh.name + ')', count: bigL + bigR,
        detail: bigL + ' value(s) above 2^53 (certainly damaged) and ' + bigR + ' value(s) with 16+ digits (at risk). Columns: ' + Object.keys(bigCols).map(function (k) { return k + ' × ' + bigCols[k]; }).join(' | ') + '.' });

      // أعداد المخزّن
      var stored = agents.map(function (a) { return a.total[di]; });
      var storedOpen = agents.map(function (a) { return a.open[di]; });
      var haveStored = stored.some(function (x) { return x !== null; });
      if (!data.length) {
        // شيت له عناوين بلا أي سجل: "Empty" وليس "No Key"
        var sS = 0, sO = 0; stored.forEach(function (x) { if (x !== null) sS += x; }); storedOpen.forEach(function (x) { if (x !== null) sO += x; });
        d.keyCol = -1; d.matchedRows = 0; d.unmatchedRows = 0; d.blankKeyRows = 0; d.unmatchedKeys = 0; d.unmatchedTop = [];
        d.storedSum = haveStored ? sS : null; d.computedSum = 0;
        d.storedOpenSum = storedOpen.some(function (x) { return x !== null; }) ? sO : null; d.computedOpenSum = 0;
        d.agentsTotalOk = stored.filter(function (x) { return x === 0; }).length; d.agentsOpenOk = storedOpen.filter(function (x) { return x === 0; }).length;
        d.cTotal = agents.map(function () { return 0; }); d.cOpen = d.cTotal.slice(); d.mismatch = [];
        if (sS > 0 || sO > 0) {
          d.state = 'warn';
          model.dq.push({ level: 'warn', title: 'Sheet ' + sh.name + ' is empty but stored counters for ' + d.name + ' are not zero', detail: 'Stored Total = ' + sS + ', stored Open = ' + sO + ' while the sheet has no records.' });
        } else {
          d.state = 'empty';
          model.dq.push({ level: 'info', title: 'Empty sheet: ' + sh.name + ' (' + d.name + ')', detail: 'The sheet has headers but no records, and every stored counter for this department is 0 — consistent. Classified as Empty (not "No key column").' });
        }
        return;
      }

      function countsFor(c) {
        var m = {};
        for (var i = 0; i < data.length; i++) {
          var v = data[i][c]; if (v == null) continue;
          var k = String(v).toLowerCase();
          m[k] = (m[k] || 0) + 1;
        }
        return m;
      }
      function matchedAgents(m, arr) {
        var ok = 0, hits = 0;
        for (var i = 0; i < agents.length; i++) {
          var cv = m[agents[i].key] || 0;
          if (cv > 0) hits++;
          if (arr[i] !== null && cv === arr[i]) ok++;
        }
        return { ok: ok, hits: hits };
      }
      var keyCol = -1, best = null, scoreList = [];
      if (ov.keyCol !== undefined && ov.keyCol !== null && ov.keyCol !== '') {
        keyCol = Number(ov.keyCol); d.keyMode = 'manual';
      } else {
        for (var c4 = 0; c4 < ncol; c4++) {
          if (!d.headers[c4]) continue;
          var m = countsFor(c4);
          var ma = matchedAgents(m, stored);
          if (ma.hits === 0) continue;
          var sc = (haveStored ? ma.ok : 0) * 100000 + ma.hits;
          scoreList.push({ c: c4, sc: sc });
          if (!best || sc > best.sc) best = { c: c4, sc: sc, ok: ma.ok, hits: ma.hits };
        }
        if (best) { keyCol = best.c; d.keyMode = 'auto'; d.keyCandidates = scoreList.filter(function (x) { return x.sc === best.sc; }).map(function (x) { return d.headers[x.c]; }); }
      }
      d.keyCol = keyCol;
      if (keyCol < 0) { d.state = 'nokey'; return; }
      d.keyHeader = d.headers[keyCol];
      // نوع المعرّف في عمود الربط (نص/رقم): نعلّم الأقلية، لا نغيّر شيئًا
      var kStr = [], kNum = [];
      data.forEach(function (rw) { var kv0 = rw[keyCol]; if (kv0 == null) return; (typeof kv0 === 'number' ? kNum : kStr).push(rw); });
      if (kStr.length && kNum.length) {
        var kMinor = kNum.length < kStr.length ? kNum : kStr, kMinorType = kNum.length < kStr.length ? 'number' : 'text';
        kMinor.forEach(function (rw) { addIssue('mixed_id_type', 'info', sh.name, rw.__src, keyCol, d.keyHeader, idText(rw[keyCol]), 'Mixed text/number values in the employee-ID column used for matching (this cell is the minority type: ' + kMinorType + '). It is matched as text exactly as stored; leading zeros of a numeric ID cannot be verified. Nothing was changed.', { dept: d.name }); });
        model.dq.push({ level: 'info', title: 'Informational review flag — mixed text/number IDs in key column "' + d.keyHeader + '" of ' + d.name, count: kMinor.length, detail: kMinor.length + ' ' + kMinorType + '-typed value(s) among ' + (kStr.length + kNum.length) + ' IDs. Listed in the Flagged Records table.' });
      }
      // مرشحو التكرار: نفس مرجع التذكرة + نفس الموظف داخل نفس الشيت (قائمة فقط — بلا دمج أو حذف)
      var dupG = 0, dupX = 0, dupSkipped = 0, dupCols = [];
      d.headers.forEach(function (hh, ci) {
        if (!TICKET_COL.test(hh)) return;
        var grp = {}, ord = [];
        data.forEach(function (rw) {
          var tv = rw[ci]; if (tv == null) return;
          if (typeof tv === 'number' && Math.abs(tv) > MAX_SAFE) { dupSkipped++; return; }   // قيم تالفة متطابقة ليست دليلًا على التكرار
          var ref = (typeof tv === 'number' ? idText(tv) : String(tv)).trim();
          if (ref === '' || ref === '0' || ref === '_' || /^(null|none|n\/a|-)$/i.test(ref)) return;
          var kv1 = rw[keyCol], gk = ref + '\u0001' + (kv1 == null ? '(blank)' : String(kv1).toLowerCase());
          if (!grp[gk]) { grp[gk] = []; ord.push(gk); }
          grp[gk].push(rw);
        });
        ord.forEach(function (gk) {
          var g1 = grp[gk]; if (g1.length < 2) return;
          dupG++; dupX += g1.length - 1; if (dupCols.indexOf(hh) < 0) dupCols.push(hh);
          var rowNums = g1.map(function (r1) { return r1.__src; }), gid = 'DUP-' + sh.name.replace(/\s+/g, '') + '-' + dupG;
          g1.forEach(function (r1) {
            addIssue('duplicate_ticket', 'warn', sh.name, r1.__src, ci, hh, idText(r1[ci]),
              'Duplicate candidate ' + gid + ': the same ticket reference and the same employee key (' + (r1[keyCol] == null ? 'blank' : '"' + r1[keyCol] + '"') + ') appear in ' + g1.length + ' rows of this sheet: rows ' + rowNums.join(', ') + '. Candidate only — nothing is merged or deleted; every row is still counted exactly as in the source.',
              { dept: d.name, group: gid, groupRows: rowNums });
          });
        });
      });
      d.dupGroups = dupG; d.dupExtraRows = dupX;
      if (dupG) model.dq.push({ level: 'warn', title: 'Duplicate ticket candidates in ' + d.name + ' (sheet ' + sh.name + ')', count: dupG,
        detail: dupG + ' group(s), ' + dupX + ' extra row(s) (same ticket reference "' + dupCols.join(', ') + '" + same employee). All rows of every group are listed in the Flagged Records table with their row numbers. Not merged, not deleted, still counted as in the source.' });
      if (dupSkipped) model.dq.push({ level: 'info', title: 'Rows excluded from duplicate detection in ' + d.name, count: dupSkipped, detail: 'Ticket values above 2^53 are precision-damaged in the source; identical damaged values are not evidence of duplication, so they are not grouped.' });

      // السجلات لكل موظف
      var kmap = countsFor(keyCol);
      var unmatched = {}, unmatchedRows = 0, blankKey = 0, matchedRows = 0;
      for (var i2 = 0; i2 < data.length; i2++) {
        var kv = data[i2][keyCol];
        if (kv == null) { blankKey++; model.outside.push({ dept: d.name, sheet: sh.name, row: data[i2].__src, keyHeader: d.keyHeader, key: '', reason: 'blank', detail: 'Employee-key cell is empty, so the record cannot be linked to any employee.' }); continue; }
        var kk = String(kv).toLowerCase();
        var ai = byKey[kk];
        if (ai === undefined) { unmatchedRows++; model.outside.push({ dept: d.name, sheet: sh.name, row: data[i2].__src, keyHeader: d.keyHeader, key: idText(kv), keyVisible: visible(idText(kv)), reason: 'not_in_roster', detail: 'Key not found in the roster (exact match, case-insensitive, like COUNTIF). Not assigned to any employee.' }); unmatched[kk] = (unmatched[kk] || 0) + 1; continue; }
        (d.byAgent[ai] = d.byAgent[ai] || []).push(i2);
        matchedRows++;
      }
      d.matchedRows = matchedRows; d.unmatchedRows = unmatchedRows; d.blankKeyRows = blankKey;
      d.unmatchedKeys = Object.keys(unmatched).length;
      d.unmatchedTop = Object.keys(unmatched).sort(function (x, y) { return unmatched[y] - unmatched[x]; }).slice(0, 5).map(function (k) { return k + ' (' + unmatched[k] + ')'; });

      // عمود الحالة (Open)
      var stCol = -1;
      if (ov.statusCol !== undefined && ov.statusCol !== null && ov.statusCol !== '') { stCol = Number(ov.statusCol); d.statusMode = 'manual'; }
      else {
        var bestS = null, pref = /(evalidation_st|validation_sta|^status$)/i;
        for (var c5 = 0; c5 < ncol; c5++) {
          if (!d.headers[c5]) continue;
          var hasOpen = false;
          for (var i3 = 0; i3 < data.length; i3++) { var sv = data[i3][c5]; if (typeof sv === 'string' && norm(sv) === 'open') { hasOpen = true; break; } }
          if (!hasOpen) continue;
          var om = {};
          for (var i4 = 0; i4 < data.length; i4++) {
            var sv2 = data[i4][c5], kv2 = data[i4][keyCol];
            if (kv2 == null || typeof sv2 !== 'string' || norm(sv2) !== 'open') continue;
            var k2 = String(kv2).toLowerCase(); om[k2] = (om[k2] || 0) + 1;
          }
          var mo = matchedAgents(om, storedOpen);
          var sc2 = mo.ok * 10 + (pref.test(d.headers[c5]) ? 1 : 0);
          if (!bestS || sc2 > bestS.sc) bestS = { c: c5, sc: sc2, ok: mo.ok };
        }
        if (bestS) { stCol = bestS.c; d.statusMode = 'auto'; }
      }
      d.statusCol = stCol; d.statusHeader = stCol >= 0 ? d.headers[stCol] : '';

      // مطابقة نهائية
      var cT = new Array(agents.length), cO = new Array(agents.length);
      var okT = 0, okO = 0, sumS = 0, sumC = 0, sumSO = 0, sumCO = 0, mism = [];
      for (var ai2 = 0; ai2 < agents.length; ai2++) {
        var list = d.byAgent[ai2] || [];
        // COUNTIF غير حساس لحالة الأحرف، لذا نقارن بنفس العدّاد المبني على kmap
        var ct = kmap[agents[ai2].key] || 0;
        var co = 0;
        if (stCol >= 0) for (var z = 0; z < list.length; z++) { var s3 = data[list[z]][stCol]; if (typeof s3 === 'string' && norm(s3) === 'open') co++; }
        cT[ai2] = ct; cO[ai2] = co;
        var st = agents[ai2].total[di], so = agents[ai2].open[di];
        if (st !== null) { sumS += st; if (st === ct) okT++; else mism.push({ a: ai2, stored: st, computed: ct }); }
        if (so !== null) { sumSO += so; if (so === co) okO++; }
        sumC += ct; sumCO += co;
      }
      d.cTotal = cT; d.cOpen = cO; d.mismatch = mism;
      d.agentsTotalOk = okT; d.agentsOpenOk = okO;
      d.storedSum = haveStored ? sumS : null; d.computedSum = sumC;
      d.storedOpenSum = storedOpen.some(function (x) { return x !== null; }) ? sumSO : null; d.computedOpenSum = sumCO;
      var allOk = haveStored && okT === stored.filter(function (x) { return x !== null; }).length && sumS === sumC;
      var openOk = d.storedOpenSum === null || (okO === storedOpen.filter(function (x) { return x !== null; }).length);
      d.state = !haveStored ? 'unverified' : (allOk && openOk ? 'ok' : 'warn');
      if (d.state === 'warn') model.dq.push({ level: 'warn', title: 'Counter mismatch in department ' + d.name,
        detail: 'Stored in SUM = ' + d.storedSum + ', computed from records = ' + d.computedSum + '; employees that do not match: ' + mism.length +
          '. The file may not have been recalculated, or a wrong key column was chosen — see "Map Columns".' });
      if (unmatchedRows) model.dq.push({ level: 'info', title: 'Records outside the roster in ' + d.name + ' (key not found in the roster)', count: unmatchedRows,
        detail: 'They involve ' + d.unmatchedKeys + ' distinct value(s) in column "' + d.keyHeader + '". They are NOT assigned to any employee (same as COUNTIF in the source). Every record is listed below under "Records outside the roster" with sheet, row and original key. Most frequent: ' + d.unmatchedTop.join(', ') });
      if (blankKey) model.dq.push({ level: 'info', title: 'Records without an employee key in ' + d.name, count: blankKey, detail: 'Key column "' + d.keyHeader + '" is empty. Listed under "Records outside the roster".' });
      // ticket overflow (2^64)
      var ovf = 0, ovfCol = '';
      for (var c6 = 0; c6 < ncol; c6++) {
        if (!/ticket/i.test(d.headers[c6] || '')) continue;
        var cnt = 0;
        for (var i5 = 0; i5 < data.length; i5++) { var tv = data[i5][c6]; if (isNum(tv) && tv >= 1.8446744073709e19 && tv <= 1.8446744073710e19) cnt++; }
        if (cnt > ovf) { ovf = cnt; ovfCol = d.headers[c6]; }
      }
      if (ovf) model.dq.push({ level: 'warn', title: 'Precision-damaged ticket numbers (1.8446744073709552E+19) in ' + d.name, count: ovf,
        detail: 'Column "' + ovfCol + '" contains the value 2^64 (numeric overflow in the source). Shown as stored; the real number cannot be recovered. Classified as Precision Lost — never used for duplicate detection or record identification.' });
    }

    // Phase 1: المعرّفات ذات المسافات — هل توجد سجلات تستخدم الصيغة المقصوصة؟ (للإبلاغ فقط؛ لا مطابقة تلقائية)
    idSpace.forEach(function (x) {
      if (x.field !== 'bss') return;
      var exact = x.agentKey.toLowerCase(), trimmed = x.agentKey.trim().toLowerCase(), hits = [];
      depts.forEach(function (d) {
        if (d.keyCol === undefined || d.keyCol < 0 || !d.data) return;
        d.data.forEach(function (rw) { var v = rw[d.keyCol]; if (v == null) return; var kk = String(v).toLowerCase(); if (kk === trimmed && kk !== exact) hits.push(d.sheetName + ' row ' + rw.__src); });
      });
      x.issue.trimmedMatches = hits.length;
      x.issue.detail += ' Department-sheet records that use the trimmed form: ' + (hits.length ? hits.slice(0, 10).join(', ') + (hits.length > 10 ? ' …' : '') + ' (' + hits.length + ')' : 'none') + '.';
    });
    var spaceBss = idSpace.filter(function (x) { return x.field === 'bss'; });
    if (idSpace.length) model.dq.push({ level: 'warn', title: 'IDs with leading/trailing whitespace or invisible characters in roster "' + rs.name + '"', count: idSpace.length,
      detail: idSpace.map(function (x) { return x.field + ' ' + visible(x.raw) + ' (row ' + x.row + ')'; }).slice(0, 10).join(' | ') + '. Flag only: matching keeps the exact text (like COUNTIF); nothing was trimmed, merged or reassigned.' });

    // 6) مقارنة Total Faulty المخزّن بمجموع الأقسام + القيم المفقودة
    var totMis = 0, blankCells = 0;
    agents.forEach(function (a) {
      var s = 0, anyNull = false;
      a.total.forEach(function (v) { if (v === null) { anyNull = true; blankCells++; } else s += v; });
      a.sumTotal = s;
      var so = 0; a.open.forEach(function (v) { if (v !== null) so += v; }); a.sumOpen = so;
      if (a.storedTotal !== null && a.storedTotal !== s && !anyNull) totMis++;
    });
    if (totMis) model.dq.push({ level: 'warn', title: 'Stored Total Faulty does not equal the sum of departments', count: totMis, detail: 'Check the column formula in the file.' });
    if (blankCells) model.dq.push({ level: 'warn', title: 'Empty (missing) counter cells in the roster sheet', count: blankCells, detail: 'Shown as "—", excluded from totals and not treated as zero.' });

    // شيتات غير مستخدمة
    wb.sheets.forEach(function (s) {
      var used = !!usedSheets[s.name];
      var looksLikeDetail = false;
      if (!used) {
        var hr2 = findHeaderRow(s.rows, function (h) { return h.indexOf('agent name') >= 0 && h.indexOf('tl') >= 0 && h.length > 12 && (h.indexOf('id') >= 0 || h.indexOf('reason') >= 0 || h.indexOf('comment') >= 0); });
        looksLikeDetail = hr2 >= 0 && !(s.name === rs.name);
      }
      model.sheetsInfo.push({ name: s.name, rows: s.rows.length, role: s.name === rs.name ? 'roster' : (used ? 'dept' : (looksLikeDetail ? 'orphan' : 'ignored')) });
    });
    model.sheetsInfo.filter(function (s) { return s.role === 'orphan'; }).forEach(function (s) {
      model.dq.push({ level: 'warn', title: 'Sheet looks like a fault sheet but has no matching department column in the roster: ' + s.name, detail: 'Not used in the calculation. If it is a new department, add a column for it in the roster sheet.' });
    });


    // 7) Transferred employees (the same BSS USER on more than one roster row, each row with its own Team Leader and Start/End Date).
    //    One employee; every fault record is counted ONCE. A record is given to the Team Leader row whose [Start Date, End Date] (inclusive) contains its added_on day.
    //    Anything that cannot be placed reliably becomes Unattributed with an explicit reason. Non-transferred employees keep the existing attribution untouched.
    (function () {
      var nRoster = agents.length, groups = {}, order = [];
      agents.forEach(function (a) { if (!groups[a.key]) { groups[a.key] = []; order.push(a.key); } groups[a.key].push(a); });
      var tKeys = order.filter(function (k) { return groups[k].length > 1; });
      model.transfers = []; model.unattr = []; model.preStart = []; model.transferKeys = {}; model.unassignable = [];
      var isDay = function (v) { return typeof v === 'number' && isFinite(v) && v >= 1 && v < 2958466; };
      var fmtP = function (p) { return p.tl + ' (' + (p.valid ? isoOf(p.start) + ' → ' + isoOf(p.end) : 'invalid period') + ')'; };
      // Excel counters that differ from the records only because of transferred employees (explained in the existing mismatch notes)
      var explained = depts.map(function (d, di) { var n = 0; tKeys.forEach(function (k) { groups[k].forEach(function (a) { if (d.cOpen && d.cOpen[a.i] !== undefined && a.open[di] !== null && a.open[di] !== d.cOpen[a.i]) n++; }); }); return n; });
      var virt = {};
      function virtualFor(k) {
        if (virt[k]) return virt[k];
        var base = groups[k][0], v = {}; for (var p in base) v[p] = base[p];
        var sameSpv = groups[k].every(function (x) { return x.spv === base.spv; }), sameMgr = groups[k].every(function (x) { return x.mgr === base.mgr; });
        v.i = agents.length; v.virtual = true; v.tl = 'Unattributed'; v.tlId = ''; v.tlKey = 'unattributed'; v.tlLabel = 'Unattributed';
        v.spv = sameSpv ? base.spv : 'Unattributed'; v.mgr = sameMgr ? base.mgr : 'Unattributed'; v.spvId = sameSpv ? base.spvId : ''; v.mgrId = sameMgr ? base.mgrId : '';
        v.start = ''; v.end = ''; v.total = []; v.open = []; v.storedTotal = null; v.storedOpen = null; v.sumTotal = 0; v.sumOpen = 0;
        depts.forEach(function (d, di) { v.total[di] = 0; v.open[di] = 0; });
        agents.push(v); virt[k] = v; return v;
      }
      tKeys.forEach(function (k) {
        var rows = groups[k], first = rows[0], problems = [];
        var periods = rows.map(function (a) {
          var s0 = isDay(a.start) ? Math.floor(a.start) : null, e0 = isDay(a.end) ? Math.floor(a.end) : null, ok = s0 !== null && e0 !== null && s0 <= e0;
          if (!ok) problems.push('row ' + a.srcRow + ' (' + a.tl + '): ' + (s0 === null && e0 === null ? 'Start Date and End Date are missing or invalid' : s0 === null ? 'Start Date is missing or invalid' : e0 === null ? 'End Date is missing or invalid' : 'Start Date is after End Date'));
          return { agent: a, tl: a.tl, tlKey: a.tlKey, spv: a.spv, srcRow: a.srcRow, start: s0, end: e0, valid: ok };
        });
        if (rows.length !== 2) problems.unshift('expected exactly 2 assignment rows, found ' + rows.length);
        var vp = periods.filter(function (p) { return p.valid; }).sort(function (x, y) { return x.start - y.start; });
        for (var q = 1; q < vp.length; q++) if (vp[q].start <= vp[q - 1].end) problems.push('assignment periods overlap: ' + fmtP(vp[q - 1]) + ' and ' + fmtP(vp[q]));
        var tr = { key: k, bss: first.bss, name: first.name, rows: rows.map(function (a) { return a.i; }), periods: periods, problems: problems, status: problems.length ? 'exception' : 'ok', counts: {}, unattributed: 0 };
        model.transfers.push(tr); model.transferKeys[k] = tr;
        // redistribute this employee's records (all of them sit on the first roster row today)
        depts.forEach(function (d, di) {
          var recs = (d.byAgent && d.byAgent[first.i]) || [];
          rows.forEach(function (a) { if (d.byAgent) d.byAgent[a.i] = []; });
          if (!d.byAgent) return;
          recs.forEach(function (ri) {
            var reason = null, target = null, day = d.rowDay ? d.rowDay[ri] : null, raw = d.dateCol >= 0 ? d.data[ri][d.dateCol] : null;
            if (d.dateCol < 0) reason = 'Missing fault date';
            else if (day === null || day === undefined) reason = (raw == null || clean(raw) === '') ? 'Missing fault date' : 'Invalid fault date';
            else {
              var hit = vp.filter(function (p) { return day >= p.start && day <= p.end; });
              if (hit.length === 1) target = hit[0].agent;
              else if (hit.length > 1) reason = 'Overlapping or ambiguous assignment periods';
              else if (!vp.length) reason = 'No matching assignment period';
              else if (day < vp[0].start) reason = 'Before assignment period';
              else if (day > Math.max.apply(null, vp.map(function (p) { return p.end; }))) reason = 'After assignment period';
              else reason = 'No matching assignment period';
            }
            if (!target) {
              target = virtualFor(k);
              model.unattr.push({ dept: d.name, di: di, sheet: d.sheetName, row: d.data[ri].__src, key: first.bss, name: first.name, reason: reason, day: day === null || day === undefined ? null : isoOf(day), rawDate: raw == null ? '' : String(raw), periods: periods.map(fmtP).join('; '), status: statusClass(d, ri) });
              tr.unattributed++;
            }
            (d.byAgent[target.i] = d.byAgent[target.i] || []).push(ri);
          });
        });
        // counters of these rows now come from the records they hold (each record exactly once)
        var all = rows.concat(virt[k] ? [virt[k]] : []);
        all.forEach(function (a) {
          depts.forEach(function (d, di) {
            if (!d.sheetName || !d.byAgent || d.state === 'nosheet' || d.state === 'nokey') { if (a.total[di] !== null) model.unassignable.push({ dept: d.name, key: first.bss, name: first.name }); a.total[di] = null; a.open[di] = null; return; }
            var list = d.byAgent[a.i] || [];
            a.total[di] = list.length;
            a.open[di] = d.statusCol >= 0 ? list.filter(function (ri) { return isOpenRow(d, ri); }).length : null;
          });
          var st = 0, so = 0; a.total.forEach(function (v) { if (v !== null) st += v; }); a.open.forEach(function (v) { if (v !== null) so += v; }); a.sumTotal = st; a.sumOpen = so;
        });
        rows.forEach(function (a) { tr.counts[a.i] = a.sumTotal; });
      });
      // non-transferred employees: ownership untouched; records dated outside their own Start/End Date are only reported
      agents.slice(0, nRoster).forEach(function (a) {
        if (groups[a.key].length > 1 || !isDay(a.start) || !isDay(a.end)) return;
        var s0 = Math.floor(a.start), e0 = Math.floor(a.end);
        depts.forEach(function (d, di) {
          ((d.byAgent && d.byAgent[a.i]) || []).forEach(function (ri) {
            var day = d.rowDay ? d.rowDay[ri] : null; if (day === null || day === undefined) return;
            if (day < s0) model.preStart.push({ dept: d.name, di: di, sheet: d.sheetName, row: d.data[ri].__src, key: a.bss, name: a.name, tl: a.tl, kind: 'before', day: isoOf(day), start: isoOf(s0), end: isoOf(e0) });
            else if (day > e0) model.preStart.push({ dept: d.name, di: di, sheet: d.sheetName, row: d.data[ri].__src, key: a.bss, name: a.name, tl: a.tl, kind: 'after', day: isoOf(day), start: isoOf(s0), end: isoOf(e0) });
          });
        });
      });
      if (virt && Object.keys(virt).length) {
        model.tlInfo.unattributed = { key: 'unattributed', id: '', names: { Unattributed: 1 }, spvs: {}, label: 'Unattributed', virtual: true };
      }
      // explain the existing counter-mismatch notes
      model.dq.forEach(function (x) {
        var m3 = /^Counter mismatch in department (.+)$/.exec(x.title); if (!m3) return;
        var di = depts.findIndex(function (d) { return d.name === m3[1]; });
        if (di >= 0 && explained[di]) x.detail += ' ' + explained[di] + ' of the Open differences are transferred employees: the Excel counters give each of their roster rows the full count, while this application counts each fault record once (see "Transferred employees").';
      });
      var beforeN = model.preStart.filter(function (x) { return x.kind === 'before'; }).length, afterN = model.preStart.length - beforeN;
      if (tKeys.length) {
        var exc = model.transfers.filter(function (t) { return t.status === 'exception'; });
        model.dq.push({ level: exc.length ? 'warn' : 'info', title: 'Transferred employees: ' + tKeys.length + ' employee(s) with more than one roster row', count: tKeys.length,
          detail: (tKeys.length - exc.length) + ' validated (exactly two valid, non-overlapping Start/End periods); ' + exc.length + ' exception(s)' + (exc.length ? ': ' + exc.slice(0, 5).map(function (t) { return t.bss + ' — ' + t.problems.join(' / '); }).join(' | ') : '') + '. Each fault is counted once and given to the Team Leader whose period contains its added_on date; Start/End Date are used for these employees only.' });
        var rc = {}; model.unattr.forEach(function (u) { rc[u.reason] = (rc[u.reason] || 0) + 1; });
        model.dq.push({ level: model.unattr.length ? 'warn' : 'info', title: 'Unattributed fault records of transferred employees', count: model.unattr.length,
          detail: model.unattr.length ? Object.keys(rc).map(function (r) { return r + ': ' + rc[r]; }).join(' · ') + '. They stay in the employee and department totals but belong to no Team Leader (shown as "Unattributed"); ownership is never guessed.' : 'Every fault of a transferred employee falls inside exactly one assignment period.' });
      }
      if (model.preStart.length) {
        model.dq.push({ level: 'warn', title: 'Records of non-transferred employees dated outside their own Start/End Date', count: model.preStart.length,
          detail: beforeN + ' dated before the Start Date' + (afterN ? ', ' + afterN + ' dated after the End Date' : '') + '. Reported only: their Team Leader assignment is unchanged.' });
      }
      if (model.unassignable.length) {
        var ud = {}; model.unassignable.forEach(function (u) { ud[u.dept] = 1; });
        model.dq.push({ level: 'warn', title: 'Counters of transferred employees cannot be recomputed for: ' + Object.keys(ud).join(', '), detail: 'These departments have no usable records sheet, so the transferred employees\' counters are shown as "—" instead of being counted under both rows.' });
      }
    })();

    model.stats = {
      agents: agents.filter(function (x) { return !x.virtual; }).length, employees: Object.keys(byKey).length, depts: depts.length, detailSheets: depts.filter(function (d) { return d.sheetName; }).length,
      records: depts.reduce(function (s, d) { return s + (d.nrows || 0); }, 0)
    };
    return model;
  }

  // ---------------------------------------------------------------------------
  // الفلاتر
  var DIMS = ['mgr', 'spv', 'tl', 'agent', 'site', 'wfh', 'status', 'lob'];
  function dimKey(a, dim) { return dim === 'tl' ? a.tlKey : dim === 'agent' ? String(a.empIdx !== undefined ? a.empIdx : a.i) : a[dim]; }
  function dimLabel(a, dim) { return dim === 'tl' ? a.tlLabel : dim === 'agent' ? a.name + ' — ' + a.bss : a[dim]; }

  function matches(a, f, skip) {
    for (var i = 0; i < DIMS.length; i++) {
      var d = DIMS[i];
      if (d === skip) continue;
      var v = f[d];
      if (v !== undefined && v !== '' && dimKey(a, d) !== v) return false;
    }
    if (f.q) {
      var q = String(f.q).toLowerCase().trim();
      if (q) {
        var hay = (a.name + ' ' + a.bss + ' ' + a.tele + ' ' + a.login + ' ' + a.perm).toLowerCase();
        var parts = q.split(/\s+/);
        for (var j = 0; j < parts.length; j++) if (hay.indexOf(parts[j]) < 0) return false;
      }
    }
    return true;
  }
  function filterAgents(model, f) {
    var out = [];
    for (var i = 0; i < model.agents.length; i++) if (matches(model.agents[i], f)) out.push(model.agents[i]);
    return out;
  }
  /** خيارات فلتر = القيم الموجودة في الموظفين الذين يطابقون باقي الفلاتر (تسلسل في الاتجاهين) */
  function optionsFor(model, f, dim) {
    var seen = {}, list = [];
    for (var i = 0; i < model.agents.length; i++) {
      var a = model.agents[i];
      if (!matches(a, f, dim)) continue;
      var k = dimKey(a, dim);
      if (k === '' || k === undefined) continue;
      if (!seen[k]) { seen[k] = { value: k, label: dimLabel(a, dim), n: 0, keys: {} }; list.push(seen[k]); }
      if (!seen[k].keys[a.key]) { seen[k].keys[a.key] = 1; seen[k].n++; }   // counted by unique Employee ID
    }
    list.sort(function (x, y) { return String(x.label).localeCompare(String(y.label), 'en', { sensitivity: 'base', numeric: true }); });
    return list;
  }

  /** One object per unique Employee ID built from the roster rows in `rows` (rows of the same ID are merged; counters are the sums of the rows' counters, so each fault is counted once).
   *  e.rows = the contributing rows, e.assign = [{tl, spv, start, end, virtual}] in period order, e.tl / e.spv = readable lists. */
  function mergeEmployees(rows) {
    var by = {}, out = [];
    rows.forEach(function (a) {
      var e = by[a.key];
      if (!e) { e = by[a.key] = { first: a, rows: [] }; out.push(e); }
      e.rows.push(a);
    });
    return out.map(function (g) {
      var rowsAll = g.rows.slice().sort(function (x, y) { return (x.virtual ? 1 : 0) - (y.virtual ? 1 : 0) || (typeof x.start === 'number' && typeof y.start === 'number' ? x.start - y.start : x.i - y.i); });
      var primary = rowsAll.filter(function (x) { return !x.virtual; })[0] || rowsAll[0];
      if (rowsAll.length === 1 && !primary.virtual) { primary.rows = rowsAll; primary.assign = [{ tl: primary.tl, spv: primary.spv, start: primary.start, end: primary.end, virtual: false }]; primary.empKey = primary.key; return primary; }
      var e = {}; for (var p in primary) e[p] = primary[p];
      e.rows = rowsAll; e.merged = true; e.empKey = primary.key;
      ['total', 'open', 'valid', 'pending'].forEach(function (f) {
        var n = (primary[f] || []).length, arr = [];
        for (var i = 0; i < n; i++) { var s = 0, any = false; rowsAll.forEach(function (r) { var v = r[f] ? r[f][i] : null; if (v !== null && v !== undefined) { s += v; any = true; } }); arr[i] = any ? s : null; }
        e[f] = arr;
      });
      var uniq = function (f) { var seen = {}, o = []; rowsAll.forEach(function (r) { var v = r[f]; if (v !== '' && v != null && !seen[v]) { seen[v] = 1; o.push(v); } }); return o; };
      e.tl = uniq('tl').join(' → '); e.tlLabel = uniq('tlLabel').join(' → '); e.spv = uniq('spv').join(' / ');
      e.assign = rowsAll.map(function (r) { return { tl: r.tl, spv: r.spv, start: typeof r.start === 'number' ? r.start : null, end: typeof r.end === 'number' ? r.end : null, virtual: !!r.virtual }; });
      return e;
    });
  }

  /** قيمة الموظف حسب القسم/المقياس. dept = -1 يعني كل الأقسام */
  function agentValue(a, dept, measure) {
    var arr = measure === 'open' ? a.open : measure === 'valid' ? (a.valid || a.total) : measure === 'pending' ? (a.pending || a.total) : a.total;
    if (dept >= 0) return arr[dept];
    var s = 0, any = false;
    for (var i = 0; i < arr.length; i++) if (arr[i] !== null) { s += arr[i]; any = true; }
    return any ? s : null;
  }
  function agentRecords(model, a, deptIdx) {
    var out = [];
    model.depts.forEach(function (d, di) {
      if (deptIdx >= 0 && di !== deptIdx) return;
      (a.rows && a.rows.length ? a.rows : [a]).forEach(function (r) { var list = d.byAgent && d.byAgent[r.i]; if (list) list.forEach(function (ri) { out.push({ dept: di, row: ri }); }); });
    });
    return out;
  }

  g.XAnalysis = {
    ROSTER_FIELDS: ROSTER_FIELDS, analyze: analyze, detectRoster: detectRoster, filterAgents: filterAgents,
    optionsFor: optionsFor, mergeEmployees: mergeEmployees, agentValue: agentValue, agentRecords: agentRecords, DIMS: DIMS, clean: clean, norm: norm,
    idText: idText, colLetter: colLetter, visible: visible, DEPT_ALIASES: DEPT_ALIASES,
    recFilter: recFilter, recRows: recRows, rowPasses: rowPasses, applyRecordFilter: applyRecordFilter, slaBreakdown: slaBreakdown, isOpenRow: isOpenRow, statusClass: statusClass, SLA_SOURCE: SLA_SOURCE, isoOf: isoOf, dayOf: dayOf
  };
})(typeof window !== 'undefined' ? window : globalThis);
