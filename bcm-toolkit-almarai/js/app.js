/*
 * BCM Implementation Toolkit - web front end.
 * Renders every sheet of the toolkit as a page, keeps the data in the browser
 * (localStorage), recalculates the automatic columns live and exports a populated
 * copy of the original Excel workbook.
 */
(function () {
  'use strict';

  var T = window.BCM_TEMPLATE_DATA;
  var SC = window.BCM_SCHEMA;
  var EN = window.BCM_ENGINE;
  var IO = window.BCM_XLSX;
  var CK = window.BCM_CHECKS;
  var S = SC.S;
  var STORE_KEY = 'almarai-bcm-toolkit-v0.2';

  var INPUTS = SC.inputCells(T);
  var SPEC = {};
  INPUTS.forEach(function (c) { SPEC[c.sheet + '!' + c.addr] = c; });
  var SHEET_DEF = {};
  SC.sheets.forEach(function (d) { SHEET_DEF[d.sheet] = d; });

  // ------------------------------------------------------------------ state
  function freshState() {
    var values = {};
    INPUTS.forEach(function (c) {
      var def = SHEET_DEF[c.sheet];
      if (!def || !def.keepDefaults) return;
      var v = (T.static[c.sheet] || {})[c.addr];
      if (v === undefined || v === null || v === '') return;
      (values[c.sheet] = values[c.sheet] || {})[c.addr] = v;
    });
    return { app: 'bcm-toolkit', template: T.source, version: 1, values: values, ui: { rows: {} }, updated: null };
  }
  // Drop stored values for cells that are no longer inputs (e.g. 00. Document Control,
  // removed in template v0.3), so they are not carried around.
  function prune(values) {
    Object.keys(values).forEach(function (sh) {
      Object.keys(values[sh]).forEach(function (a) { if (!SPEC[sh + '!' + a]) delete values[sh][a]; });
      if (!Object.keys(values[sh]).length) delete values[sh];
    });
    return values;
  }
  function loadState() {
    try {
      var raw = localStorage.getItem(STORE_KEY);
      if (raw) {
        var s = JSON.parse(raw);
        if (s && s.values) { s.ui = s.ui || { rows: {} }; s.ui.rows = s.ui.rows || {}; prune(s.values); return s; }
      }
    } catch (e) { /* storage unavailable - start fresh */ }
    return freshState();
  }
  var state = loadState();
  var saveTimer = null;
  function save() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(function () {
      state.updated = new Date().toISOString();
      try { localStorage.setItem(STORE_KEY, JSON.stringify(state)); setSaved('Saved in this browser'); }
      catch (e) { setSaved('Not saved - browser storage unavailable. Use Backup.'); }
    }, 250);
  }
  function setSaved(msg) { var el = document.getElementById('save-status'); if (el) el.textContent = msg; }

  var book = {
    get: function (sheet, addr) {
      var key = sheet + '!' + addr;
      if (SPEC[key]) { var sv = state.values[sheet]; return sv && sv[addr] !== undefined ? sv[addr] : ''; }
      var st = T.static[sheet];
      return st && st[addr] !== undefined ? st[addr] : '';
    }
  };
  // Duration fields accept any form ("12", "12h", "2 days"); stored as Excel reads them.
  var DUR_HINT = 'Enter a duration, e.g. 12, 12 hours, 2 days, 1 week';
  function normDuration(sheet, addr, raw) {
    var mode = SC.durationMode(sheet, addr);
    if (!mode) return null;
    if (raw === '' || raw === null || raw === undefined || String(raw).trim() === '') return { value: '' };
    if (mode === 'hours') { var h = EN.parseDuration(raw); return h === null ? { error: 'duration' } : { value: h }; }
    var c = EN.canonicalDuration(raw);
    return c === null ? { error: 'duration' } : { value: c };
  }
  function setValue(sheet, addr, v) {
    var spec = SPEC[sheet + '!' + addr];
    if (!spec) return;
    if (typeof v === 'string') {
      if (spec.numeric && v.trim() !== '' && !isNaN(Number(v))) v = Number(v);
      else if (spec.type === 'number' && v.trim() !== '' && !isNaN(Number(v))) v = Number(v);
    }
    var sv = state.values[sheet] = state.values[sheet] || {};
    if (v === '' || v === null || v === undefined) delete sv[addr];
    else sv[addr] = v;
    save();
    scheduleCalc();
  }

  var calc, gapRun = { gaps: [], areas: [], score: null }, issues = [], issueAt = {};
  var AREA_OF = { ps: 'ctx', proc: 'ctx', bup: 'ctx', app: 'ctx', bia: 'bia', dep: 'risk', map: 'risk', ra: 'risk', ss: 'str', req: 'str', dr: 'dr', rr: 'ex', capa: 'capa' };
  // Recalculate everything and re-run the automatic gap analysis.
  function recompute() {
    calc = EN.compute(book, { tpl: T });
    gapRun = CK.gaps(val, todayIso());
    issues = gapRun.gaps.concat(offListIssues());
    issueAt = {};
    issues.forEach(function (x) { var k = x.sheet + '|' + x.addr; if (!issueAt[k] || (x.level === 'red' && issueAt[k].level !== 'red')) issueAt[k] = x; });
  }
  function suggestedCapas() { return CK.newFindings(gapRun.gaps, val); }
  // Dropdown cells holding a value that is not in their list (e.g. typed or imported text).
  function offListIssues() {
    var out = [];
    SC.sheets.forEach(function (def) {
      if (def.kind !== 'table' || !def.usedBy) return;
      var cols = def.cols.filter(function (c) { return !c.auto && !c.fixed && c.options && !c.free; });
      if (!cols.length) return;
      for (var r = def.first; r <= def.last; r++) {
        cols.forEach(function (c) {
          var v = book.get(def.sheet, c.c + r);
          if (v === '') return;
          var opts = optionsFor(c.options, def.sheet, r).map(String);
          if (opts.length && opts.indexOf(String(v)) < 0) {
            var idc = def.cols[0] && def.cols[0].auto ? def.cols[0].c : null;
            out.push({ rule: 'offlist', area: AREA_OF[def.id] || 'ctx', severity: 'Medium', page: def.id, sheet: def.sheet, addr: c.c + r, level: 'red',
              ref: (idc && val(def.sheet, idc + r)) || 'row ' + r, clause: '7.5',
              title: c.label + ': "' + v + '" is not in the dropdown list', fix: 'Pick a value from the list (or add it to the list first).' });
          }
        });
      }
    });
    return out;
  }
  function val(sheet, addr) {
    var c = calc[sheet];
    if (c && addr in c) return c[addr];
    return book.get(sheet, addr);
  }
  var calcTimer = null;
  function scheduleCalc() {
    clearTimeout(calcTimer);
    calcTimer = setTimeout(function () { recompute(); refreshCalc(); }, 120);
  }

  // ------------------------------------------------------------------ utils
  function esc(s) {
    return String(s === undefined || s === null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function fmt(v) {
    if (v === undefined || v === null) return '';
    if (typeof v === 'number') return Math.abs(v - Math.round(v)) < 1e-9 ? String(Math.round(v)) : String(Math.round(v * 100) / 100);
    return String(v);
  }
  var RED = ['Critical', 'Overdue', 'Red - Action Required', 'DUPLICATE', 'Failed', 'GAP - no DR', 'Missing', 'No', 'Incomplete',
    'RTO Not Complied', 'RPO Not Complied', 'Test Overdue', 'Retest Required', 'Recovery Not Compliant', 'Not Evidenced', 'Ineffective', '#VALUE!', '#N/A', '#REF!'];
  var AMBER = ['Significant', 'Partial', 'Amber - Attention', 'In Progress', 'Incomplete Exercise', 'Result Required', 'Pass with Findings',
    'Not Tested', 'Recovery Targets Incomplete', 'Review Date Missing', 'Due \u226430 Days', 'Moderate', 'Planned', 'Scheduled', 'Not Scheduled', 'Under Evaluation'];
  var GREEN = ['Low', 'Yes', 'Complete', 'Completed', 'Passed', 'OK', 'On Track', 'Green - On Track', 'Tested & Current', 'RTO Complied',
    'RPO Complied', 'Current', 'In Place', 'MONITOR', 'N/A'];
  function tone(v) {
    v = String(v);
    if (v === '') return 'none';
    if (/^ESCALATE/.test(v)) return 'red';
    if (/^REVIEW/.test(v)) return 'amber';
    if (RED.indexOf(v) >= 0) return 'red';
    if (AMBER.indexOf(v) >= 0) return 'amber';
    if (GREEN.indexOf(v) >= 0) return 'green';
    return 'grey';
  }
  function badge(v) { return v === '' || v === undefined ? '' : '<span class="badge ' + tone(v) + '">' + esc(fmt(v)) + '</span>'; }
  function toast(msg, kind) {
    var el = document.getElementById('toast');
    el.textContent = msg;
    el.className = 'toast show ' + (kind || '');
    clearTimeout(el._t);
    el._t = setTimeout(function () { el.className = 'toast'; }, kind === 'err' ? 15000 : 4200);
  }
  function engineList(col) {
    var out = [], st = T.static[S.ENG] || {};
    for (var r = 4; r <= 12; r++) { var v = st[col + r]; if (v !== undefined && v !== '') out.push(String(v)); }
    return out;
  }
  var LISTS = {
    lstYN: engineList('A'), lstScore: engineList('C'), lstDepCat: engineList('D'), lstCorpCrit: engineList('E'),
    lstStrategy: engineList('H'), lstTestResult: engineList('I'), lstDRStrategy: engineList('J'), lstSPOF: engineList('L'),
    lstReqCat: engineList('M')
  };
  function nonEmpty(sheet, col, a, b) {
    var out = [];
    for (var r = a; r <= b; r++) { var v = book.get(sheet, col + r); if (v !== '') out.push(String(v)); }
    return out;
  }
  // Options for a dropdown (static list name, array, or dynamic source by row).
  function optionsFor(src, sheet, row) {
    if (Array.isArray(src)) return src;
    if (LISTS[src]) return LISTS[src];
    var L = calc.lists;
    switch (src) {
      case 'psIds': case 'biaIds': case 'riskIds': case 'ssIds': case 'rrIds': case 'businessUnits': case 'divisionSites':
        return L[src];
      case 'depSubCat':
        var f = book.get(S.DEP, 'F' + row);
        return f === 'ICT' ? ['Application', 'Service'] : (f === 'Equipment / Building / Utilities' ? ['Equipment / Building / Utilities'] : []);
      case 'depDetail':
        return assetList(book.get(S.DEP, 'F' + row), book.get(S.DEP, 'G' + row));
      case 'drCat':
        return nonEmpty(S.APP, 'A', 10, 11);
      case 'drArea':
        var c = book.get(S.DR, 'C' + row);
        return c === 'ICT' ? ['Application', 'Service'] : (c === 'Equipment / Building / Utilities' ? ['Equipment / Building / Utilities'] : []);
      case 'drSystem':
        return assetList(book.get(S.DR, 'C' + row), book.get(S.DR, 'D' + row));
      case 'riskAssumptions':
        var cat = book.get(S.RA, 'E' + row);
        var idx = LISTS.lstDepCat.indexOf(cat);
        return idx < 0 ? [] : nonEmpty(S.MAP, SC.numToCol(3 + idx), 5, 24);
      case 'capaSourceRef':
        var t = book.get(S.CAPA, 'C' + row);
        return { Risk: L.riskIds, 'Recovery Plan': L.rrIds, 'IT DR': L.drIds, 'ISO Document': L.docIds, BIA: L.biaIds, Dependency: L.depIds }[t] || [];
    }
    return [];
  }
  function assetList(cat, sub) {
    if (cat === 'ICT' && sub === 'Application') return nonEmpty(S.APP, 'G', 10, 34);
    if (cat === 'ICT' && sub === 'Service') return nonEmpty(S.APP, 'H', 10, 34);
    if (cat === 'Equipment / Building / Utilities' && sub === 'Equipment / Building / Utilities') return nonEmpty(S.APP, 'I', 10, 34);
    return [];
  }

  // ------------------------------------------------------------------ input widgets
  function key(sheet, addr) { return esc(sheet + '|' + addr); }
  function inputHtml(sheet, addr, col, row, extraClass) {
    col = col || {};
    var v = book.get(sheet, addr);
    var k = key(sheet, addr);
    var cls = 'in' + (extraClass ? ' ' + extraClass : '');
    var ph = col.placeholder ? ' placeholder="' + esc(col.placeholder) + '"' : '';
    var type = col.type || 'text';
    if (type === 'select' || col.options) {
      if (col.free) {
        return '<input class="' + cls + '" data-k="' + k + '" data-opt="' + esc(JSON.stringify(col.options)) + '" data-row="' + row + '" value="' + esc(fmt(v)) + '"' + ph + ' autocomplete="off">';
      }
      return '<select class="' + cls + '" data-k="' + k + '" data-opt="' + esc(JSON.stringify(col.options)) + '" data-row="' + row + '">' +
        selectOptions(optionsFor(col.options, sheet, row), v) + '</select>';
    }
    if (col.list) {
      return '<input class="' + cls + '" data-k="' + k + '" data-opt="' + esc(JSON.stringify(col.list)) + '" data-row="' + row + '" value="' + esc(fmt(v)) + '" autocomplete="off">';
    }
    if (type === 'date') return '<input type="date" class="' + cls + '" data-k="' + k + '" value="' + esc(v) + '">';
    if (type === 'number') return '<input type="number" step="any" class="' + cls + '" data-k="' + k + '" value="' + esc(fmt(v)) + '"' + ph + '>';
    if (type === 'textarea') return '<textarea class="' + cls + '" data-k="' + k + '" rows="1"' + ph + '>' + esc(v) + '</textarea>';
    return '<input class="' + cls + '" data-k="' + k + '" value="' + esc(fmt(v)) + '"' + ph + '>';
  }
  function selectOptions(opts, v) {
    var sv = fmt(v);
    var html = '<option value=""></option>';
    var found = false;
    opts.forEach(function (o) {
      var sel = String(o) === sv;
      if (sel) found = true;
      html += '<option' + (sel ? ' selected' : '') + ' value="' + esc(o) + '">' + esc(o) + '</option>';
    });
    if (sv !== '' && !found) html += '<option selected value="' + esc(sv) + '">' + esc(sv) + ' (not in list)</option>';
    return html;
  }
  function calcCell(sheet, addr, isBadge) {
    var v = val(sheet, addr);
    return '<td class="auto" data-calc="' + key(sheet, addr) + '"' + (isBadge ? ' data-badge="1"' : '') + '>' + (isBadge ? badge(v) : esc(fmt(v))) + '</td>';
  }

  // ------------------------------------------------------------------ validation
  function today() { return EN.todaySerial(); }
  function todayIso() { return EN.isoFromSerial(EN.todaySerial()); }
  function validate(def, col, row) {
    if (!def || !col || col.auto || col.fixed) return '';
    var sheet = def.sheet, addr = col.c + row;
    var v = book.get(sheet, addr);
    var hasId = def.cols && def.cols[0] && def.cols[0].auto ? val(sheet, def.cols[0].c + row) !== '' : false;
    if (col.required && hasId && String(v).trim() === '') return 'Required once the row has an ID';
    if (col.requiredIf && book.get(sheet, col.requiredIf + row) !== '' && String(v).trim() === '') return 'Required';
    if (col.positiveIf && book.get(sheet, col.positiveIf + row) !== '' && !(typeof v === 'number' && v > 0)) return 'Enter a number greater than 0';
    if (SC.durationMode(sheet, addr) && String(v).trim() !== '' && EN.parseDuration(v) === null) return DUR_HINT;
    var s = EN.serial(v);
    if (col.notFuture && s !== null && s > today()) return 'Date cannot be in the future';
    if (col.notBefore && s !== null) {
      var o = EN.serial(book.get(sheet, col.notBefore + row));
      if (o !== null && s < o) return 'Cannot be before ' + col.notBefore + row;
    }
    return '';
  }

  // ------------------------------------------------------------------ navigation
  var current = 'dash';
  function renderNav() {
    var groups = [], seen = {};
    var shown = SC.sheets.filter(function (d) { return !d.hidden; });
    shown.forEach(function (d) { if (!seen[d.group]) { seen[d.group] = 1; groups.push(d.group); } });
    var html = '';
    groups.forEach(function (g) {
      html += '<div class="nav-group">' + esc(g) + '</div>';
      shown.filter(function (d) { return d.group === g; }).forEach(function (d) {
        html += '<a href="#' + d.id + '" class="nav-item' + (d.id === current ? ' active' : '') + '" data-id="' + d.id + '">' +
          '<span class="nav-num">' + d.nav + '</span><span class="nav-title">' + esc(d.title) + '</span>' +
          '<span class="nav-count" data-count="' + d.id + '"></span></a>';
      });
    });
    document.getElementById('nav').innerHTML = html;
    updateCounts();
  }
  function usedRows(def) {
    var out = [];
    if (!def.usedBy) return out;
    for (var r = def.first; r <= def.last; r++) {
      if (def.usedBy.some(function (c) { return book.get(def.sheet, c + r) !== ''; })) out.push(r);
    }
    return out;
  }
  function updateCounts() {
    SC.sheets.forEach(function (d) {
      var el = document.querySelector('[data-count="' + d.id + '"]');
      if (!el) return;
      var n = '';
      if (d.kind === 'table' && !d.fixedRows) n = usedRows(d).length || '';
      else if (d.id === 'bia') n = calc.lists.biaIds.length || '';
      else if (d.id === 'reg') n = calc.register.length || '';
      else if (d.id === 'checks') n = issues.filter(function (x) { return x.severity === 'Critical' || x.severity === 'High'; }).length || '';
      if (d.id === 'capa') { var sug = suggestedCapas().length; if (sug) n = (n ? n + ' \u00b7 ' : '') + sug + ' new'; }
      el.textContent = n;
    });
  }
  function go(id) {
    if (!SC.byId(id) || SC.byId(id).hidden) id = 'dash';
    current = id;
    if (location.hash.slice(1) !== id && history.replaceState) history.replaceState(null, '', '#' + id);
    document.querySelectorAll('.nav-item').forEach(function (a) { a.classList.toggle('active', a.getAttribute('data-id') === id); });
    document.body.classList.remove('nav-open');
    renderPage();
    document.getElementById('main').scrollTop = 0;
    window.scrollTo(0, 0);
  }

  // ------------------------------------------------------------------ pages
  function pageHeader(def, extra) {
    var eyebrow = T.sheets.indexOf(def.sheet) >= 0 ? 'Sheet ' + esc(def.nav) + ' \u00b7 ' + esc(def.sheet) : 'Website page - not exported';
    return '<header class="page-head"><div class="eyebrow">' + eyebrow + '</div>' +
      '<h1>' + esc(def.title) + '</h1>' + (def.iso ? '<p class="iso">' + esc(def.iso) + '</p>' : '') +
      (def.note ? '<p class="note">' + esc(def.note) + '</p>' : '') + (extra || '') + '</header>';
  }
  function renderPage() {
    var def = SC.byId(current);
    var html;
    switch (def.kind) {
      case 'form': html = renderForm(def); break;
      case 'table': html = renderTable(def); break;
      case 'grid': html = renderGrid(def); break;
      case 'bia': html = renderBia(def); break;
      case 'erm': html = renderErm(def); break;
      case 'checks': html = renderGaps(def); break;
      case 'view': html = def.id === 'dash' ? renderDashboard(def) : renderRegister(def); break;
    }
    var main = document.getElementById('page');
    main.innerHTML = html;
    autosizeAll(main);
    refreshValidation();
  }

  // ---- forms (00, 03)
  function renderForm(def) {
    var html = pageHeader(def);
    def.sections.forEach(function (sec) {
      html += '<section class="card"><h2>' + esc(sec.title) + '</h2>';
      if (sec.rowsFields) {
        html += '<div class="form-grid">';
        sec.rowsFields.rows.forEach(function (r) {
          var label = book.get(def.sheet, sec.rowsFields.labelCol + r);
          html += '<label class="field"><span>' + esc(label) + '</span>' + inputHtml(def.sheet, sec.rowsFields.col + r, { type: sec.rowsFields.type }, r) + '</label>';
        });
        html += '</div>';
      }
      var grids = sec.grids || (sec.grid ? [sec.grid] : []);
      grids.forEach(function (g) {
        if (g.caption) html += '<h3>' + esc(g.caption) + '</h3>';
        html += '<div class="table-wrap"><table class="sheet-table"><thead><tr>' + (g.labelCol ? '<th>' + esc(g.labelTitle || '') + '</th>' : '');
        g.cols.forEach(function (c) { html += '<th>' + esc(c.label) + '</th>'; });
        html += '</tr></thead><tbody>';
        g.rows.forEach(function (r) {
          html += '<tr>' + (g.labelCol ? '<td class="label-cell">' + esc(book.get(def.sheet, g.labelCol + r)) + '</td>' : '');
          g.cols.forEach(function (c) {
            if (c.autoRows && c.autoRows.indexOf(r) >= 0) html += calcCell(def.sheet, c.c + r);
            else html += '<td>' + inputHtml(def.sheet, c.c + r, c, r) + '</td>';
          });
          html += '</tr>';
        });
        html += '</tbody></table></div>';
      });
      if (sec.fields) {
        html += '<div class="form-grid">';
        sec.fields.forEach(function (f) {
          html += '<label class="field"><span>' + esc(f.label) + '</span>' +
            (f.auto ? '<div class="auto-box" data-calc="' + key(def.sheet, f.addr) + '">' + esc(fmt(val(def.sheet, f.addr))) + '</div>' : inputHtml(def.sheet, f.addr, f, 0)) +
            (f.hint ? '<small>' + esc(f.hint) + '</small>' : '') + '</label>';
        });
        html += '</div>';
      }
      html += '</section>';
    });
    return html;
  }

  // ---- record tables
  function visibleRows(def) {
    if (def.fixedRows) { var all = []; for (var r = def.first; r <= def.last; r++) all.push(r); return all; }
    var used = usedRows(def);
    var lastUsed = used.length ? used[used.length - 1] : def.first - 1;
    var want = Math.max(lastUsed + 1, def.first + (state.ui.rows[def.id] || 3) - 1);
    want = Math.min(want, def.last);
    var rows = [];
    for (var q = def.first; q <= want; q++) rows.push(q);
    return rows;
  }
  // The workbook's cell notes on a column header (guidance for that column).
  function noteFor(sheet, col, beforeRow) {
    var notes = (T.comments || {})[sheet] || {}, best = '';
    for (var r = 1; r < beforeRow; r++) if (notes[col + r]) best = notes[col + r];
    return best;
  }
  function headerRows(cols, extraFirst, sheet, firstRow) {
    var hasGroups = cols.some(function (c) { return c.group; });
    var top = '', bottom = '';
    if (hasGroups) {
      top = '<tr class="group-row">' + (extraFirst ? '<th></th>' : '');
      var i = 0;
      while (i < cols.length) {
        var g = cols[i].group || '', span = 1;
        while (i + span < cols.length && (cols[i + span].group || '') === g) span++;
        top += '<th colspan="' + span + '"' + (g ? ' class="grp"' : '') + '>' + esc(g) + '</th>';
        i += span;
      }
      top += '<th></th></tr>';
    }
    bottom = '<tr>' + (extraFirst ? '<th class="num">#</th>' : '');
    cols.forEach(function (c) {
      var note = sheet ? noteFor(sheet, c.c, firstRow) : '';
      var tip = (c.auto ? 'Automatic (formula)' : '') + (note ? (c.auto ? ' - ' : '') + note : '');
      bottom += '<th style="min-width:' + (c.w || 120) + 'px"' + (c.auto ? ' class="auto-h"' : '') + (tip ? ' title="' + esc(tip) + '"' : '') + '>' +
        esc(c.label) + (note ? ' <span class="info">i</span>' : '') + '</th>';
    });
    bottom += '<th></th></tr>';
    return top + bottom;
  }
  function renderTable(def) {
    var rows = visibleRows(def);
    var html = pageHeader(def, legend());
    if (def.id === 'capa') html += capaPanel();
    html += '<div class="card flush"><div class="table-wrap tall"><table class="sheet-table records" data-sheet="' + esc(def.id) + '"><thead>' +
      headerRows(def.cols, !!def.numCol, def.sheet, def.first) + '</thead><tbody>';
    rows.forEach(function (r) {
      html += '<tr data-row="' + r + '">' + (def.numCol ? '<td class="num">' + esc(book.get(def.sheet, def.numCol + r)) + '</td>' : '');
      def.cols.forEach(function (c) {
        if (c.auto) html += calcCell(def.sheet, c.c + r, c.badge);
        else if (c.fixed) html += '<td class="fixed">' + esc(fmt(book.get(def.sheet, c.c + r))) + '</td>';
        else html += '<td>' + inputHtml(def.sheet, c.c + r, c, r) + '</td>';
      });
      html += '<td class="row-tools">' + (def.fixedRows ? '' : '<button class="icon-btn" data-clear-row="' + r + '" title="Clear this row">\u00d7</button>') + '</td></tr>';
    });
    html += '</tbody></table></div>';
    if (!def.fixedRows) {
      var cap = def.last - def.first + 1;
      html += '<div class="table-foot"><button class="btn ghost" data-add-row="' + def.id + '"' + (rows.length >= cap ? ' disabled' : '') + '>+ Add row</button>' +
        '<span class="muted">' + usedRows(def).length + ' of ' + cap + ' rows used (workbook capacity)</span></div>';
    }
    html += '</div>';
    return html;
  }
  // ---- CAPA suggestions (pre-population from toolkit findings)
  function capaPanel() {
    var list = suggestedCapas();
    if (!list.length) return '<div class="card ok-note">No new findings to raise. Suggested CAPAs appear here when the <a href="#checks">Gap Analysis</a> finds gaps that need a corrective action ' +
      '(requirement flags not captured, overdue strategies, unmitigated critical risks, BIA targets out of line, failed or overdue exercises, IT DR gaps, single points of failure).</div>';
    var html = '<section class="card suggest"><div class="suggest-head"><div><h2>Suggested CAPAs from the Gap Analysis (' + list.length + ')</h2>' +
      '<p class="muted">Pre-filled with source, finding, severity, owner where known, target date and status Open. Add them, then complete root cause and corrective action.</p></div>' +
      '<div class="suggest-actions"><button class="btn" data-capa-add="selected">Add selected</button><button class="btn primary" data-capa-add="all">Add all ' + list.length + '</button></div></div>' +
      '<div class="table-wrap" style="max-height:300px"><table class="sheet-table"><thead><tr><th style="width:34px"><input type="checkbox" data-capa-all checked></th><th>Source Type</th><th>Source Ref</th><th>Finding</th><th>Severity</th><th>Owner</th><th>Target Date</th></tr></thead><tbody>';
    list.forEach(function (f, i) {
      html += '<tr><td><input type="checkbox" data-capa-pick="' + i + '" checked></td><td>' + esc(f.type) + '</td><td>' + esc(f.ref) + '</td><td>' + esc(f.finding) +
        '</td><td>' + sevBadge(f.severity) + '</td><td>' + esc(f.owner || '') + '</td><td>' + esc(f.target) + '</td></tr>';
    });
    return html + '</tbody></table></div></section>';
  }
  function addCapas(list) {
    var C = S.CAPA, added = 0, full = 0;
    var inputCols = SC.byId('capa').cols.filter(function (c) { return !c.auto; }).map(function (c) { return c.c; });
    list.forEach(function (f) {
      var row = null;
      for (var r = 6; r <= 105 && row === null; r++) {
        if (inputCols.every(function (c) { return book.get(C, c + r) === ''; })) row = r;
      }
      if (row === null) { full++; return; }
      var put = { C: f.type, D: f.ref, E: todayIso(), F: f.finding, G: f.severity, K: f.owner || '', L: f.target, M: 'Open',
        U: f.riskId || '', V: f.ssId || '', W: f.rrId || '', X: 'Raised from the Gap Analysis' };
      Object.keys(put).forEach(function (c) { if (put[c] !== '') setValue(C, c + row, put[c]); });
      added++;
    });
    recompute();
    var y = window.scrollY;
    renderPage();
    window.scrollTo(0, y);
    updateCounts();
    toast('Added ' + added + ' CAPA' + (added === 1 ? '' : 's') + (full ? ' - ' + full + ' not added: CAPA register is full (100 rows)' : ''), full ? 'err' : 'ok');
  }

  // ---- Gap Analysis page
  var SEV_TONE = { Critical: 'red', High: 'orange', Medium: 'amber', Low: 'grey' };
  function sevBadge(s) { return '<span class="badge sev-' + (SEV_TONE[s] || 'grey') + '">' + esc(s) + '</span>'; }
  function readyTone(p) { return p === null ? 'none' : (p >= 90 ? 'green' : (p >= 75 ? 'amber' : 'red')); }
  function gapFilter() { return state.ui.gaps = state.ui.gaps || { sev: '', area: '', q: '' }; }
  function filteredGaps() {
    var f = gapFilter(), q = String(f.q || '').toLowerCase();
    return issues.filter(function (g) {
      return (!f.sev || g.severity === f.sev) && (!f.area || g.area === f.area) &&
        (!q || (g.ref + ' ' + g.title + ' ' + g.fix + ' ' + g.sheet).toLowerCase().indexOf(q) >= 0);
    });
  }
  function raisedKeys() {
    var have = {};
    for (var r = 6; r <= 105; r++) have[val(S.CAPA, 'D' + r) + '|' + val(S.CAPA, 'F' + r)] = val(S.CAPA, 'B' + r);
    return have;
  }
  function areaCard(a) {
    var f = gapFilter(), crit = (a.count.Critical || 0) + (a.count.High || 0);
    return '<button type="button" class="area-card' + (f.area === a.id ? ' on' : '') + '" data-gap-area="' + a.id + '">' +
      '<span class="area-title">' + esc(a.title) + '<small>ISO 22301 ' + esc(a.clause) + '</small></span>' +
      '<span class="area-score ' + readyTone(a.score) + '">' + (a.score === null ? '-' : a.score + '%') + '</span>' +
      '<span class="meter"><i class="' + readyTone(a.score) + '" style="width:' + (a.score || 0) + '%"></i></span>' +
      '<span class="area-sub">' + (a.tested ? a.failed + ' gap' + (a.failed === 1 ? '' : 's') + ' in ' + a.tested + ' checks' + (crit ? ' · <b>' + crit + ' critical / high</b>' : '') : 'Nothing to check yet') + '</span></button>';
  }
  function renderGaps(def) {
    var f = gapFilter(), list = filteredGaps(), have = raisedKeys(), sug = suggestedCapas();
    var bySev = {}; issues.forEach(function (g) { bySev[g.severity] = (bySev[g.severity] || 0) + 1; });
    var html = pageHeader(def, '<p class="note">Every page is checked automatically as you type: required entries, consistency (RTO vs MTPD, dates), coverage from BIA to dependencies, risks, ' +
      'strategies, requirements, IT DR and exercises, timeliness, and CAPA closure. Area readiness = share of its checks passed, weighted by severity (Critical 4, High 3, Medium 2, Low 1); overall readiness = average of the areas. ' +
      'The same gaps are highlighted on each page (red / amber) and in the exported Excel file.</p>');
    html += '<div class="gap-top"><div class="gap-score ' + readyTone(gapRun.score) + '"><span>Overall readiness</span><b>' + (gapRun.score === null ? '-' : gapRun.score + '%') + '</b>' +
      '<small>' + issues.length + ' gap' + (issues.length === 1 ? '' : 's') + '</small></div><div class="sev-tiles">';
    CK.SEVERITIES.forEach(function (sv) {
      html += '<button type="button" class="sev-tile sev-' + SEV_TONE[sv] + (f.sev === sv ? ' on' : '') + '" data-gap-sev="' + sv + '"><span>' + sv + '</span><b>' + (bySev[sv] || 0) + '</b></button>';
    });
    html += '</div></div>';
    html += '<div class="area-grid">' + gapRun.areas.map(areaCard).join('') + '</div>';
    html += '<div class="gap-tools"><input type="search" class="in gap-search" placeholder="Search record, gap or sheet" value="' + esc(f.q || '') + '" data-gap-q>' +
      (f.sev || f.area || f.q ? '<button type="button" class="btn" data-gap-clear>Clear filters</button>' : '') +
      '<span class="spacer"></span>' +
      (sug.length ? '<button type="button" class="btn" data-capa-add="urgent">Raise CAPA for Critical &amp; High</button>' : '') +
      '<button type="button" class="btn" data-action="gapcsv">Download gap report (.csv)</button></div>';
    if (!issues.length) return html + '<div class="card ok-note">No gaps found. Every check passed.</div>';
    if (!list.length) return html + '<div class="card ok-note">No gaps match the filters.</div>';
    html += '<section class="card flush"><div class="table-wrap tall"><table class="sheet-table gap-table"><thead><tr><th style="width:86px">Severity</th><th style="width:150px">Area</th>' +
      '<th style="width:170px">Record</th><th>Gap</th><th>How to fix</th><th style="width:60px">ISO</th><th style="width:150px"></th></tr></thead><tbody>';
    var areaTitle = {}; CK.AREAS.forEach(function (a) { areaTitle[a.id] = a.title; });
    list.forEach(function (g) {
      var i = issues.indexOf(g), raised = g.capa ? have[g.capa.key] : '';
      html += '<tr><td>' + sevBadge(g.severity) + '</td><td>' + esc(areaTitle[g.area] || '') + '</td><td>' + esc(g.ref) + '</td><td>' + esc(g.title) +
        '<div class="muted small">' + esc(g.sheet) + ' · ' + esc(g.addr) + '</div></td><td>' + esc(g.fix || '') + '</td><td>' + esc(g.clause || '') + '</td><td class="gap-act">' +
        '<a href="#" data-goto="' + esc(g.sheet + '|' + g.addr) + '">Go to</a>' +
        (g.capa ? (raised ? ' <span class="badge green" title="Already in 16. CAPA Register">' + esc(raised || 'Raised') + '</span>' : ' <button type="button" class="btn small" data-gap-capa="' + i + '">Raise CAPA</button>') : '') +
        '</td></tr>';
    });
    return html + '</tbody></table></div></section>';
  }
  function gapCsv() {
    var areaTitle = {}; CK.AREAS.forEach(function (a) { areaTitle[a.id] = a.title; });
    var have = raisedKeys();
    var rows = [['Severity', 'Area', 'ISO 22301', 'Record', 'Gap', 'How to fix', 'Sheet', 'Cell', 'CAPA']];
    issues.forEach(function (g) {
      rows.push([g.severity, areaTitle[g.area] || '', g.clause || '', g.ref, g.title, g.fix || '', g.sheet, g.addr, g.capa ? (have[g.capa.key] || 'To raise') : '']);
    });
    rows.push([]);
    rows.push(['Readiness', 'Area', 'Checks', 'Gaps']);
    gapRun.areas.forEach(function (a) { rows.push([a.score === null ? '' : a.score + '%', a.title, a.tested, a.failed]); });
    rows.push([gapRun.score === null ? '' : gapRun.score + '%', 'Overall']);
    var csv = rows.map(function (r) { return r.map(function (x) { x = String(x === undefined ? '' : x); return /[",\n]/.test(x) ? '"' + x.replace(/"/g, '""') + '"' : x; }).join(','); }).join('\r\n');
    return new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' });
  }
  function gotoCell(spec) {
    var p = spec.split('|'), sheet = p[0], addr = p[1];
    var def = SC.sheets.filter(function (d) { return d.sheet === sheet && !d.hidden && d.kind !== 'view'; })[0];
    if (!def) return;
    if (def.kind === 'table') {
      // Show enough rows for the target.
      var r = +addr.replace(/\D/g, ''), need = r - def.first + 1;
      if (need > visibleRows(def).length) { state.ui.rows[def.id] = Math.min(need, def.last - def.first + 1); save(); }
    }
    go(def.id);
    var el = document.querySelector('[data-k="' + cssEsc(sheet + '|' + addr) + '"]') || document.querySelector('[data-calc="' + cssEsc(sheet + '|' + addr) + '"]');
    if (!el && def.kind === 'bia') {
      var row = +addr.replace(/\D/g, ''), k = Math.floor((row - SC.BIA.firstRow) / SC.BIA.blockRows) + 1;
      el = document.getElementById('bia-' + k);
    }
    if (!el) return;
    el.scrollIntoView({ block: 'center', inline: 'center' });
    if (el.focus) el.focus({ preventScroll: true });
    el.classList.add('flash');
    setTimeout(function () { el.classList.remove('flash'); }, 1600);
  }

  function legend() {
    return '<div class="legend"><span><i class="sw white"></i>You fill these</span><span><i class="sw yellow"></i>Dropdown</span>' +
      '<span><i class="sw blue"></i>Automatic - calculated like the Excel formulas</span><span><i class="sw red"></i>Gap - see Gap Analysis (amber: needs attention)</span>' +
      '<span>Tip: copy a block of cells in Excel and paste it here with Ctrl+V - it fills across columns and rows</span></div>';
  }

  // ---- simple grids (06, 09)
  function renderGrid(def) {
    var html = pageHeader(def, legend()) + '<div class="card flush"><div class="table-wrap tall"><table class="sheet-table"><thead><tr><th class="num">#</th>';
    def.cols.forEach(function (c) { html += '<th style="min-width:180px">' + esc(c.label) + '</th>'; });
    html += '</tr></thead><tbody>';
    for (var r = def.rows.first; r <= def.rows.last; r++) {
      html += '<tr><td class="num">' + (r - def.rows.first + 1) + '</td>';
      def.cols.forEach(function (c) { html += '<td>' + inputHtml(def.sheet, c.c + r, {}, r) + '</td>'; });
      html += '</tr>';
    }
    return html + '</tbody></table></div></div>';
  }

  // ---- BIA
  function scoreTone(v) { return typeof v === 'number' ? ' s' + v : ''; }
  function renderBia(def) {
    var html = pageHeader(def, legend() +
      '<p class="note">One block per in-scope product / service, in the order of 04. Products &amp; Services (BIA Order). Score each impact type 1-5 across the nine horizons; ' +
      'MTPD is the first horizon where any impact reaches 4. Keep RTO below MTPD. Anchors are in 20. ERM RA Guidance.</p>');
    var blocks = [];
    for (var k = 1; k <= SC.BIA.blocks; k++) if (val(S.BIA, 'E' + SC.BIA.top(k)) !== '') blocks.push(k);
    if (!blocks.length) {
      return html + '<div class="card empty">No BIA blocks yet. Mark products / services as <b>In Scope = Yes</b> in <a href="#ps">04. Products &amp; Services</a> - each one becomes a BIA block here.</div>';
    }
    html += '<div class="chips">';
    blocks.forEach(function (k) { html += '<a class="chip" href="#bia-' + k + '" data-jump="bia-' + k + '">' + esc(val(S.BIA, 'B' + SC.BIA.top(k))) + ' \u00b7 ' + esc(val(S.BIA, 'E' + SC.BIA.top(k))) + '</a>'; });
    html += '</div>';
    var scoreCol = { type: 'select', options: 'lstScore', numeric: true };
    var yn = { type: 'select', options: 'lstYN' };
    blocks.forEach(function (k) {
      var t = SC.BIA.top(k);
      html += '<section class="card bia-block" id="bia-' + k + '"><div class="bia-head"><div><div class="eyebrow">' + esc(val(S.BIA, 'B' + t)) + ' \u00b7 ' + esc(val(S.BIA, 'F' + t)) + '</div>' +
        '<h2>' + esc(val(S.BIA, 'E' + t)) + '</h2><div class="muted">' + esc(val(S.BIA, 'C' + t)) + ' \u00b7 ' + esc(val(S.BIA, 'D' + t)) + '</div></div>' +
        '<div class="kpis"><div><span>Max impact</span><b data-calc="' + key(S.BIA, 'S' + t) + '">' + esc(fmt(val(S.BIA, 'S' + t))) + '</b></div>' +
        '<div><span>MTPD (hrs)</span><b data-calc="' + key(S.BIA, 'AA' + t) + '">' + esc(fmt(val(S.BIA, 'AA' + t))) + '</b></div>' +
        '<div><span>Critical - final</span><b data-calc="' + key(S.BIA, 'W' + t) + '" data-badge="1">' + badge(val(S.BIA, 'W' + t)) + '</b></div></div></div>';
      html += '<div class="table-wrap"><table class="sheet-table bia-table"><thead><tr><th>Dependency</th><th>Will it interrupt the operation?</th><th>Impact Type</th>';
      SC.BIA.horizons.forEach(function (h) { html += '<th class="hz">' + esc(h) + '</th>'; });
      html += '<th class="auto-h" style="min-width:130px">Max Impact Type (auto)</th></tr></thead><tbody>';
      for (var i = 0; i < 7; i++) {
        var r = t + i;
        html += '<tr><td class="label-cell">' + esc(book.get(S.BIA, 'G' + r)) + '</td><td>' + inputHtml(S.BIA, 'H' + r, yn, r) + '</td>' +
          '<td class="label-cell">' + esc(book.get(S.BIA, 'I' + r)) + '</td>';
        SC.BIA.scoreCols.forEach(function (c) { html += '<td class="score">' + inputHtml(S.BIA, c + r, scoreCol, r, 'score-in' + scoreTone(book.get(S.BIA, c + r))) + '</td>'; });
        html += calcCell(S.BIA, 'T' + r) + '</tr>';
      }
      html += '</tbody></table></div>';
      function af(label, inner) { return '<label class="field"><span>' + label + '</span>' + inner + '</label>'; }
      function ab(addr, isBadge) { var v = val(S.BIA, addr); return '<div class="auto-box" data-calc="' + key(S.BIA, addr) + '"' + (isBadge ? ' data-badge="1"' : '') + '>' + (isBadge ? badge(v) : esc(fmt(v))) + '</div>'; }
      html += '<div class="form-grid cols-4">' +
        af('Max Impact Type (auto)', '<div class="auto-box">' + esc(maxTypes(t)) + '</div>') +
        af('Corporate Critical (auto)', ab('U' + t, true)) +
        af('BU Critical (Y/N)', inputHtml(S.BIA, 'V' + t, yn, t)) +
        af('Critical - Final (auto)', ab('W' + t, true)) +
        af('MBCO - Corporate (auto)', ab('X' + t)) +
        af('MBCO - BU', inputHtml(S.BIA, 'Y' + t, { type: 'textarea' }, t)) +
        af('Rationale / Supporting Reasons', inputHtml(S.BIA, 'Z' + t, { type: 'textarea' }, t)) +
        af('CEO MTPD (hrs, auto)', ab('AB' + t)) +
        af('RTO', inputHtml(S.BIA, 'AC' + t, { placeholder: 'e.g. 12, 12 hours, 2 days' }, t) + '<small data-rto-warn="' + t + '"></small>') +
        af('RTO in hours (auto)', ab('AD' + t)) +
        af('RPO in hours (fill if Data/ICT = Yes)', inputHtml(S.BIA, 'AE' + t, { placeholder: 'e.g. 4, 4 hours, 1 day' }, t)) +
        af('Assessment Date', inputHtml(S.BIA, 'AF' + t, { type: 'date' }, t)) +
        af('Valid Until (auto +12 mo)', ab('AG' + t)) +
        af('Risk IDs (auto)', ab('AH' + t)) +
        af('S&amp;S # (auto)', ab('AI' + t)) +
        af('R&amp;R IDs (auto)', ab('AJ' + t)) + '</div></section>';
    });
    return html;
  }
  function maxTypes(t) {
    var out = [];
    for (var i = 0; i < 7; i++) { var v = val(S.BIA, 'T' + (t + i)); if (v !== '') out.push(v); }
    return out.join(', ');
  }

  // ---- Dashboard
  function tile(label, value, sub, warn) {
    return '<div class="tile' + (warn ? ' warn' : '') + '"><div class="tile-label">' + esc(label) + '</div><div class="tile-value" data-dash>' + esc(value) + '</div>' + (sub ? '<div class="tile-sub">' + esc(sub) + '</div>' : '') + '</div>';
  }
  function renderDashboard(def) {
    var D = calc.dashboard;
    var bu = book.get(S.BUP, 'B6') || book.get(S.BUP, 'B5');
    var html = '<header class="page-head"><div class="eyebrow">Sheet 02 \u00b7 02. Dashboard</div><h1>BCM Programme Dashboard' + (bu ? ' - ' + esc(bu) : '') + '</h1>' +
      '<p class="iso">Live counters - review weekly - red items need action, not explanation | ISO 22301: 9.1</p></header>';
    html += gapSummary();
    html += '<div class="dash-grid">';
    html += '<section class="card"><h2>Coverage</h2><div class="tiles">' +
      tile('P&S in scope', D.psInScope) + tile('BIAs completed', D.biaCompleted) + tile('Critical P&S (final)', D.criticalPs) +
      tile('P&S-risk associations', D.psRiskAssoc) + tile('Dependencies registered', D.dependencies) +
      tile('BIA reviews overdue', D.biaOverdue, '', D.biaOverdue > 0) + '</div></section>';
    html += '<section class="card"><h2>Risk &amp; Readiness</h2><div class="tiles">' +
      tile('Risks assessed', D.risks) + tile('Critical / Significant risks', D.critSig, '', D.critSig > 0) + tile('Priority 1-2 risks (BCP)', D.prio12) +
      tile('Solutions defined / overdue', D.ssDefined + ' / ' + D.ssOverdue, '', D.ssOverdue > 0) + tile('Requirement rows (5b)', D.reqRows) + '</div></section>';
    html += '<section class="card"><h2>Governance &amp; Compliance</h2><div class="tiles">' +
      tile('BCP rows (RR plan)', D.bcpRows) + tile('Exercises done / overdue', D.exercisesDone + ' / ' + D.exercisesOverdue, '', D.exercisesOverdue > 0) +
      tile('DR systems / tested-current', D.drSystems + ' / ' + D.drCurrent) + tile('Duplicate S&S mappings', D.ssDuplicates, '', D.ssDuplicates > 0) + '</div></section>';
    html += '<section class="card"><h2>Corrective Action &amp; Improvement</h2><div class="tiles">' +
      tile('Open CAPAs', D.capaOpen) + tile('Overdue CAPAs', D.capaOverdue, '', D.capaOverdue > 0) +
      tile('Effectiveness pending', D.capaPending) + tile('Critical / High open', D.capaCritHigh, '', D.capaCritHigh > 0) + '</div></section>';
    html += '<section class="card span2"><h2>Risk heat map <span class="muted">(residual, from 10. Risk Assessment)</span></h2>' + heatMap() + '</section></div>';
    return html;
  }
  // Dashboard summary of the Gap Analysis: readiness per area and the most urgent gaps.
  function gapSummary() {
    var urgent = issues.filter(function (g) { return g.severity === 'Critical' || g.severity === 'High'; }), sug = suggestedCapas().length;
    var html = '<section class="card gap-summary"><div class="gap-summary-head"><h2>Gap Analysis <a class="muted small-link" href="#checks">open \u2192</a></h2>' +
      '<div class="gap-score small ' + readyTone(gapRun.score) + '"><span>Readiness</span><b>' + (gapRun.score === null ? '-' : gapRun.score + '%') + '</b></div></div><div class="gap-summary-body"><div class="area-list">';
    gapRun.areas.forEach(function (a) {
      html += '<a class="area-row" href="#checks" data-dash-area="' + a.id + '"><span>' + esc(a.title) + '</span><span class="meter"><i class="' + readyTone(a.score) + '" style="width:' + (a.score || 0) + '%"></i></span>' +
        '<b class="' + readyTone(a.score) + '-text">' + (a.score === null ? '-' : a.score + '%') + '</b></a>';
    });
    html += '</div><div class="urgent"><h3>' + urgent.length + ' critical / high gap' + (urgent.length === 1 ? '' : 's') + (sug ? ' \u00b7 <a href="#capa">' + sug + ' CAPA' + (sug === 1 ? '' : 's') + ' to raise</a>' : '') + '</h3>';
    if (!urgent.length) html += '<p class="muted">None - keep the registers current.</p>';
    else html += '<ul>' + urgent.slice(0, 6).map(function (g) {
      return '<li>' + sevBadge(g.severity) + ' <a href="#" data-goto="' + esc(g.sheet + '|' + g.addr) + '">' + esc(g.ref) + '</a> ' + esc(g.title) + '</li>';
    }).join('') + '</ul>' + (urgent.length > 6 ? '<a class="small-link" href="#checks">and ' + (urgent.length - 6) + ' more \u2192</a>' : '');
    return html + '</div></div></section>';
  }
  function heatMap() {
    var counts = {};
    var ra = SC.byId('ra');
    for (var r = ra.first; r <= ra.last; r++) {
      var k = val(S.RA, 'K' + r), m = val(S.RA, 'M' + r);
      if (val(S.RA, 'B' + r) !== '' && k !== '' && m !== '') counts[k + '-' + m] = (counts[k + '-' + m] || 0) + 1;
    }
    var lik = ['Almost Certain', 'Frequent', 'Occasional', 'Infrequent', 'Rare'];
    var imp = ['Negligible', 'Minor', 'Medium', 'Critical', 'Catastrophic'];
    var html = '<div class="heat-wrap"><table class="heat"><tbody>';
    for (var l = 5; l >= 1; l--) {
      html += '<tr><th>' + lik[5 - l] + '</th>';
      for (var i = 1; i <= 5; i++) {
        var ref = Number(book.get(S.ERM, SC.numToCol(4 + i) + (84 - l)));
        var t = ref >= 20 ? 'red' : (ref >= 12 ? 'orange' : (ref >= 7 ? 'yellow' : 'green'));
        var n = counts[l + '-' + i] || 0;
        html += '<td class="h-' + t + '" title="Risk reference ' + ref + '">' + (n ? '<b>' + n + '</b>' : '') + '<span>' + ref + '</span></td>';
      }
      html += '</tr>';
    }
    html += '<tr><th></th>' + imp.map(function (x) { return '<th class="imp">' + x + '</th>'; }).join('') + '</tr></tbody></table></div>';
    return html;
  }

  // ---- 20. ERM RA Guidance: structured view of the sheet (appetite, scales, heat map,
  // detailed impact criteria, treatment). Text comes from the workbook.
  var ERM_CATS = [['B8', 'D'], ['B11', 'E'], ['B14', 'F'], ['B17', 'G'], ['B20', 'H'], ['B23', 'I'], ['B26', 'J']];
  function erm(addr) { return String(book.get(S.ERM, addr) || '').trim(); }
  function ermText(addr) { return '<p class="erm-text">' + esc(erm(addr)) + '</p>'; }
  function appetiteTone(v) { return /zero/i.test(v) ? 'red' : (/low/i.test(v) ? 'amber' : (/high/i.test(v) ? 'green' : 'grey')); }
  function ratingTone(score) { return score >= 20 ? 'red' : (score >= 12 ? 'orange' : (score >= 7 ? 'yellow' : 'green')); }
  function ermCriteria(col) {
    var html = '<table class="sheet-table erm-criteria"><thead><tr><th style="width:70px">Score</th><th style="width:130px">Impact rating</th><th>' + esc(erm(col + '97')) + ' - criteria</th></tr></thead><tbody>';
    for (var r = 99; r <= 103; r++) {
      var lines = erm(col + r).split(/\n+/).map(function (x) { return x.replace(/^\s*-\s*/, '').trim(); }).filter(Boolean);
      html += '<tr><td class="num"><span class="score-pill s' + erm('B' + r) + '">' + esc(erm('B' + r)) + '</span></td><td><b>' + esc(erm('C' + r)) + '</b></td><td><ul class="erm-list">' +
        lines.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul></td></tr>';
    }
    return html + '</tbody></table>';
  }
  function renderErm(def) {
    var html = pageHeader(def, '<p class="note">Read-only. Residual likelihood and impact chosen in <a href="#ra">10. Risk Assessment</a> are rated with this heat map; ' +
      'the numbers in the heat map cells show how many risks in this toolkit sit in each cell.</p>');
    html += '<nav class="erm-toc">' + [['erm-appetite', 'Risk appetite'], ['erm-scales', 'Likelihood & impact'], ['erm-heat', 'Heat map & rating'],
      ['erm-criteria-card', 'Impact criteria'], ['erm-controls', 'Controls & risk'], ['erm-treat', 'Treatment']].map(function (x) {
      return '<a class="chip" href="#' + x[0] + '" data-jump="' + x[0] + '">' + x[1] + '</a>'; }).join('') + '</nav>';
    // Appetite
    html += '<section class="card" id="erm-appetite"><h2>Risk appetite <span class="muted">by risk category</span></h2><div class="erm-grid">';
    ERM_CATS.forEach(function (c) {
      var ap = erm(c[1] + '98');
      html += '<div class="erm-tile"><div class="erm-tile-head"><b>' + esc(erm(c[0])) + '</b>' + (ap ? '<span class="badge ' + appetiteTone(ap) + '">' + esc(ap) + ' appetite</span>' : '') + '</div>' +
        ermText('D' + c[0].slice(1)) + '</div>';
    });
    html += '</div></section>';
    // Likelihood and impact scales
    html += '<section class="card" id="erm-scales"><h2>Likelihood &amp; impact scales</h2><div class="erm-two">';
    html += '<div><h3>' + esc(erm('B56')) + '</h3>' + ermText('D56') + '<table class="sheet-table"><thead><tr><th>Score</th><th>Rating</th><th>Description</th><th>' + esc(erm('F62')) + '</th><th>' + esc(erm('H62')) + '</th></tr></thead><tbody>';
    for (var l = 63; l <= 67; l++) html += '<tr><td class="num"><span class="score-pill s' + erm('C' + l) + '">' + esc(erm('C' + l)) + '</span></td><td><b>' + esc(erm('B' + l)) + '</b></td><td>' + esc(erm('D' + l)) + '</td><td>' + esc(erm('F' + l)) + '</td><td class="nowrap">' + esc(erm('H' + l)) + '</td></tr>';
    html += '</tbody></table><p class="muted small">' + esc(erm('B68')) + '</p></div>';
    html += '<div><h3>' + esc(erm('B59')) + '</h3>' + ermText('D59') + '<table class="sheet-table"><thead><tr><th>Score</th><th>Rating</th><th>Description</th></tr></thead><tbody>';
    for (var i = 71; i <= 75; i++) html += '<tr><td class="num"><span class="score-pill s' + erm('C' + i) + '">' + esc(erm('C' + i)) + '</span></td><td><b>' + esc(erm('B' + i)) + '</b></td><td>' + esc(erm('D' + i)) + '</td></tr>';
    html += '</tbody></table><p class="muted small">' + esc(erm('B76')) + '</p></div></div></section>';
    // Heat map and rating bands
    html += '<section class="card" id="erm-heat"><h2>Risk heat map &amp; rating</h2><p class="erm-text">' + esc(erm('B77')) + '</p><div class="erm-heat">' +
      '<div><div class="axis-y">Likelihood</div>' + heatMap() + '<div class="axis-x">Impact</div></div><div><table class="sheet-table erm-bands"><thead><tr><th>' + esc(erm('B88')) + '</th><th>' + esc(erm('D88')) + '</th><th>BCP priority</th></tr></thead><tbody>';
    [[89, 'red', 1], [90, 'orange', 2], [91, 'yellow', 3], [92, 'green', 4]].forEach(function (b) {
      html += '<tr><td><span class="band h-' + b[1] + '"></span><b>' + esc(erm('B' + b[0])) + '</b></td><td>' + esc(erm('D' + b[0])) + '</td><td class="num">' + b[2] + '</td></tr>';
    });
    html += '</tbody></table></div></div></section>';
    // Detailed impact criteria by category
    var cat = state.ui.ermCat || 'D';
    html += '<section class="card" id="erm-criteria-card"><h2>Detailed impact assessment criteria</h2><p class="muted">Pick a category to see what each impact score means.</p><div class="erm-cats">';
    ERM_CATS.forEach(function (c) {
      html += '<button type="button" class="chip' + (c[1] === cat ? ' on' : '') + '" data-erm-cat="' + c[1] + '">' + esc(erm(c[1] + '97')) +
        ' <span class="badge ' + appetiteTone(erm(c[1] + '98')) + '">' + esc(erm(c[1] + '98')) + '</span></button>';
    });
    html += '</div><div class="table-wrap" id="erm-criteria">' + ermCriteria(cat) + '</div></section>';
    // Controls, inherent / residual
    html += '<section class="card" id="erm-controls"><h2>Controls &amp; risk definitions</h2><div class="erm-grid">';
    [29, 32, 35, 38, 41, 44].forEach(function (r) { html += '<div class="erm-tile"><div class="erm-tile-head"><b>' + esc(erm('B' + r)) + '</b></div>' + ermText('D' + r) + '</div>'; });
    html += '</div>' + (erm('B47') ? '<div class="erm-note">' + esc(erm('B47')) + '</div>' : '') + '</section>';
    // Treatment
    html += '<section class="card" id="erm-treat"><h2>Risk treatment options</h2><div class="erm-grid four">';
    [108, 111, 114, 117].forEach(function (r) { html += '<div class="erm-tile"><div class="erm-tile-head"><b>' + esc(erm('B' + r)) + '</b></div>' + ermText('D' + r) + '</div>'; });
    return html + '</div></section>';
  }

  // ---- Register (15)
  function renderRegister(def) {
    var cols = SC.colRange('A', 'T');
    var badgeCols = { G: 1, M: 1, O: 1, P: 1, Q: 1, T: 1 };
    var html = pageHeader(def, '<p class="note">Read-only - built automatically from 10. Risk Assessment, 11. Strategies &amp; Solutions and 14. Recovery &amp; Response.</p>');
    if (!calc.register.length) return html + '<div class="card empty">No risks yet. Risks appear here once a Risk Assumption is selected in <a href="#ra">10. Risk Assessment</a>.</div>';
    html += '<div class="card flush"><div class="table-wrap tall"><table class="sheet-table"><thead><tr>';
    cols.forEach(function (c) { html += '<th style="min-width:' + (c === 'A' ? 80 : 130) + 'px">' + esc(book.get(S.REG, c + '5')) + '</th>'; });
    html += '</tr></thead><tbody>';
    calc.register.forEach(function (row) {
      html += '<tr>';
      cols.forEach(function (c) { html += '<td class="auto">' + (badgeCols[c] ? badge(row[c]) : esc(fmt(row[c]))) + '</td>'; });
      html += '</tr>';
    });
    return html + '</tbody></table></div></div>';
  }
  // ------------------------------------------------------------------ live refresh
  function refreshCalc() {
    var def = SC.byId(current);
    if (def.kind === 'view') {
      // Views are cheap to re-render and have no inputs.
      var y = window.scrollY;
      renderPage();
      window.scrollTo(0, y);
    } else {
      document.querySelectorAll('[data-calc]').forEach(function (el) {
        var p = el.getAttribute('data-calc').split('|');
        var v = val(p[0], p[1]);
        if (el.getAttribute('data-badge')) el.innerHTML = badge(v);
        else el.textContent = fmt(v);
      });
      if (def.kind === 'bia') {
        document.querySelectorAll('.bia-block').forEach(function (sec) {
          var t = SC.BIA.top(+sec.id.slice(4));
          var box = sec.querySelector('.form-grid .auto-box');
          if (box) box.textContent = maxTypes(t);
        });
      }
      refreshValidation();
    }
    updateCounts();
  }
  function refreshValidation() {
    var def = SC.byId(current);
    if (def.kind === 'table') {
      document.querySelectorAll('.records tr[data-row]').forEach(function (tr) {
        var r = +tr.getAttribute('data-row');
        def.cols.forEach(function (c) {
          if (c.auto || c.fixed) return;
          var el = tr.querySelector('[data-k="' + cssEsc(def.sheet + '|' + c.c + r) + '"]');
          if (!el) return;
          var msg = validate(def, c, r), lvl = msg ? 'red' : '';
          var iss = issueAt[def.sheet + '|' + c.c + r];
          if (!msg && iss) { msg = iss.title + (iss.fix ? ' - ' + iss.fix : ''); lvl = iss.level; }
          el.classList.toggle('invalid', lvl === 'red');
          el.classList.toggle('attention', lvl === 'amber');
          el.title = msg;
        });
      });
    }
    if (def.kind === 'bia') {
      document.querySelectorAll('[data-rto-warn]').forEach(function (el) {
        var t = +el.getAttribute('data-rto-warn');
        var rto = val(S.BIA, 'AD' + t), mtpd = val(S.BIA, 'AA' + t);
        var msg = '';
        if (rto === '#VALUE!') msg = DUR_HINT;
        else if (typeof rto === 'number' && typeof mtpd === 'number' && rto >= mtpd) msg = 'RTO should be shorter than MTPD (' + mtpd + ' hrs) - keep a buffer';
        el.textContent = msg;
        el.className = msg ? 'warn-text' : '';
      });
      document.querySelectorAll('.bia-block [data-k]').forEach(function (el) {
        var k = el.getAttribute('data-k'), iss = issueAt[k];
        var s = el.type === 'date' ? EN.serial(el.value) : null;
        var kp = k.split('|'), badDur = SC.durationMode(kp[0], kp[1]) && el.value.trim() !== '' && EN.parseDuration(el.value) === null;
        var msg = badDur ? DUR_HINT : (s !== null && s > today() ? 'Assessment date cannot be in the future' : (iss ? iss.title : ''));
        el.classList.toggle('invalid', !!msg);
        el.title = msg;
      });
    }
  }
  function cssEsc(s) { return window.CSS && CSS.escape ? CSS.escape(s) : s.replace(/["\\]/g, '\\$&'); }
  function autosize(el) {
    if (el.tagName !== 'TEXTAREA') return;
    el.style.height = 'auto';
    // Keep table rows compact; long text scrolls inside the box (forms allow taller boxes).
    el.style.height = Math.min(el.scrollHeight + 2, el.closest('.sheet-table') ? 110 : 240) + 'px';
  }
  function autosizeAll(root) { root.querySelectorAll('textarea').forEach(autosize); }

  // ------------------------------------------------------------------ events
  function onInput(e) {
    var el = e.target;
    if (el.hasAttribute && el.hasAttribute('data-capa-all')) {
      document.querySelectorAll('[data-capa-pick]').forEach(function (cb) { cb.checked = el.checked; });
      return;
    }
    if (el.hasAttribute && el.hasAttribute('data-gap-q')) {
      if (e.type !== 'input') return;
      gapFilter().q = el.value;
      var pos = el.selectionStart;
      renderPage();
      var box = document.querySelector('[data-gap-q]');
      if (box) { box.focus(); box.setSelectionRange(pos, pos); }
      return;
    }
    var k = el.getAttribute && el.getAttribute('data-k');
    if (!k) return;
    var p = k.split('|');
    var dur = e.type === 'change' ? normDuration(p[0], p[1], el.value) : null;
    if (dur && !dur.error) { el.value = fmt(dur.value); setValue(p[0], p[1], dur.value); refreshValidation(); return; }
    setValue(p[0], p[1], el.value);
    autosize(el);
    if (el.classList.contains('score-in')) {
      el.className = el.className.replace(/\bs[1-5]\b/g, '').trim();
      if (/^[1-5]$/.test(el.value)) el.classList.add('s' + el.value);
    }
  }
  function onFocus(e) {
    var el = e.target;
    var opt = el.getAttribute && el.getAttribute('data-opt');
    if (!opt) return;
    var src = JSON.parse(opt), row = +el.getAttribute('data-row');
    var sheet = el.getAttribute('data-k').split('|')[0];
    var opts = optionsFor(src, sheet, row);
    if (el.tagName === 'SELECT') {
      var html = selectOptions(opts, el.value);
      if (el._opts !== html) { el.innerHTML = html; el._opts = html; }
    } else {
      var dl = document.getElementById('active-list');
      dl.innerHTML = opts.map(function (o) { return '<option value="' + esc(o) + '">'; }).join('');
      el.setAttribute('list', 'active-list');
    }
  }
  function onClick(e) {
    var t = e.target.closest('button, a');
    if (!t) return;
    if (t.hasAttribute('data-add-row')) {
      var def = SC.byId(t.getAttribute('data-add-row'));
      var shown = visibleRows(def).length;
      state.ui.rows[def.id] = shown + 1;
      save();
      var y = window.scrollY;
      renderPage();
      window.scrollTo(0, y);
      var last = document.querySelector('.records tbody tr:last-child [data-k]');
      if (last) last.focus();
      return;
    }
    if (t.hasAttribute('data-clear-row')) {
      var d = SC.byId(current), r = +t.getAttribute('data-clear-row');
      if (!confirm('Clear all entries in this row? IDs of other rows do not change.')) return;
      d.cols.forEach(function (c) { if (!c.auto && !c.fixed) setValue(d.sheet, c.c + r, ''); });
      recompute();
      var yy = window.scrollY;
      renderPage();
      window.scrollTo(0, yy);
      return;
    }
    if (t.hasAttribute('data-goto')) { e.preventDefault(); gotoCell(t.getAttribute('data-goto')); return; }
    if (t.hasAttribute('data-erm-cat')) {
      state.ui.ermCat = t.getAttribute('data-erm-cat');
      save();
      document.querySelectorAll('[data-erm-cat]').forEach(function (b) { b.classList.toggle('on', b === t); });
      document.getElementById('erm-criteria').innerHTML = ermCriteria(state.ui.ermCat);
      return;
    }
    if (t.hasAttribute('data-gap-sev') || t.hasAttribute('data-gap-area')) {
      var gf = gapFilter(), key = t.hasAttribute('data-gap-sev') ? 'sev' : 'area', want = t.getAttribute('data-gap-' + key);
      gf[key] = gf[key] === want ? '' : want;
      save();
      renderPage();
      return;
    }
    if (t.hasAttribute('data-dash-area')) { state.ui.gaps = { sev: '', area: t.getAttribute('data-dash-area'), q: '' }; save(); return; }
    if (t.hasAttribute('data-gap-clear')) { state.ui.gaps = { sev: '', area: '', q: '' }; save(); renderPage(); return; }
    if (t.hasAttribute('data-gap-capa')) {
      var g = issues[+t.getAttribute('data-gap-capa')];
      if (g && g.capa) addCapas([g.capa]);
      return;
    }
    if (t.hasAttribute('data-capa-add')) {
      var list = suggestedCapas();
      if (t.getAttribute('data-capa-add') === 'urgent') list = list.filter(function (f) { return f.severity === 'Critical' || f.severity === 'High'; });
      if (t.getAttribute('data-capa-add') === 'selected') {
        var picked = {};
        document.querySelectorAll('[data-capa-pick]').forEach(function (cb) { if (cb.checked) picked[cb.getAttribute('data-capa-pick')] = 1; });
        list = list.filter(function (f, i) { return picked[i]; });
      }
      if (!list.length) { toast('Nothing selected'); return; }
      addCapas(list);
      return;
    }
    if (t.hasAttribute('data-jump')) {
      e.preventDefault();
      var target = document.getElementById(t.getAttribute('data-jump'));
      if (target) target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      return;
    }
    var action = t.getAttribute('data-action');
    if (action) {
      e.preventDefault();
      var menu = t.closest('details');
      if (menu) menu.removeAttribute('open');
      actions[action]();
    }
  }

  // ------------------------------------------------------------------ paste from Excel
  // Excel puts a block of cells on the clipboard as tab-separated text; cells holding
  // tabs, line breaks or quotes are wrapped in quotes with "" escaping.
  function parseClipboard(text) {
    var rows = [], row = [], cell = '', i = 0, q = false;
    text = text.replace(/\r\n?/g, '\n');
    while (i < text.length) {
      var ch = text[i];
      if (q) {
        if (ch === '"' && text[i + 1] === '"') { cell += '"'; i += 2; continue; }
        if (ch === '"') { q = false; i++; continue; }
        cell += ch; i++; continue;
      }
      if (ch === '"' && cell === '') { q = true; i++; continue; }
      if (ch === '\t') { row.push(cell); cell = ''; i++; continue; }
      if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; i++; continue; }
      cell += ch; i++;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }
  var MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  function pad2(n) { return (n < 10 ? '0' : '') + n; }
  function isoDate(y, m, d) {
    if (y < 100) y += 2000;
    var dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
    return y + '-' + pad2(m) + '-' + pad2(d);
  }
  // Dates as Excel copies them: 2026-01-15, 15/01/2026 (day first), 15-Jan-26, Jan 15 2026, or a serial number.
  function parseDate(s) {
    s = s.trim();
    var m;
    if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return isoDate(+m[1], +m[2], +m[3]);
    if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/.exec(s))) return isoDate(+m[3], +m[2], +m[1]);
    if ((m = /^(\d{1,2})[\s\-\/]([A-Za-z]{3})[A-Za-z]*[\s\-\/,]+(\d{2,4})$/.exec(s)) && MONTHS[m[2].toLowerCase()]) return isoDate(+m[3], MONTHS[m[2].toLowerCase()], +m[1]);
    if ((m = /^([A-Za-z]{3})[A-Za-z]*[\s\-]+(\d{1,2}),?\s+(\d{2,4})$/.exec(s)) && MONTHS[m[1].toLowerCase()]) return isoDate(+m[3], MONTHS[m[1].toLowerCase()], +m[2]);
    if (/^\d{4,5}(\.\d+)?$/.test(s)) return IO.excelToIso(Math.floor(Number(s)));
    return null;
  }
  // Fit a pasted text to the field: match dropdown options, parse dates and numbers.
  function normalizeFor(el, raw) {
    var v = raw.trim();
    if (v === '') return { value: '' };
    var dk = el.getAttribute('data-k').split('|'), dur = normDuration(dk[0], dk[1], v);
    if (dur) return dur.error ? { error: 'duration' } : { value: dur.value };
    if (el.type === 'date') { var d = parseDate(v); return d ? { value: d } : { error: 'date' }; }
    if (el.type === 'number') {
      var n = Number(v.replace(/,/g, ''));
      return isNaN(n) ? { error: 'number' } : { value: String(n) };
    }
    var opt = el.getAttribute('data-opt');
    if (opt) {
      var row = +el.getAttribute('data-row'), sheet = el.getAttribute('data-k').split('|')[0];
      var opts = optionsFor(JSON.parse(opt), sheet, row);
      for (var i = 0; i < opts.length; i++) if (String(opts[i]).toLowerCase() === v.toLowerCase()) return { value: String(opts[i]) };
      if (/^\d+(\.0+)?$/.test(v)) for (var j = 0; j < opts.length; j++) if (String(opts[j]) === String(Number(v))) return { value: String(opts[j]) };
      if (el.tagName === 'SELECT' && opts.length) return { value: v, offList: true };
    }
    return { value: el.tagName === 'TEXTAREA' ? raw.replace(/^\s+|\s+$/g, '') : v };
  }
  function onPaste(e) {
    var el = e.target;
    if (!el.getAttribute || !el.getAttribute('data-k')) return;
    var text = (e.clipboardData || window.clipboardData).getData('text/plain');
    if (!text) return;
    var data = parseClipboard(text);
    // A single value typed into a text box keeps the normal paste behaviour.
    if (data.length === 1 && data[0].length === 1 && el.tagName !== 'SELECT' && el.type !== 'date') return;
    var table = el.closest('table');
    e.preventDefault();
    if (!table) {
      // Form fields: fill the fields of this section in order, so a column (or row)
      // copied from Excel lands field after field.
      var box = el.closest('section') || document.getElementById('page');
      var fields = Array.prototype.slice.call(box.querySelectorAll('[data-k]'));
      var at = fields.indexOf(el), n = { done: 0, bad: 0, offList: 0, overflow: 0, skipped: 0 };
      [].concat.apply([], data).forEach(function (raw, i) {
        var f = fields[at + i];
        if (!f) { if (raw.trim() !== '') n.overflow++; return; }
        var res = normalizeFor(f, raw);
        if (res.error) { n.bad++; return; }
        if (res.offList) n.offList++;
        var q = f.getAttribute('data-k').split('|');
        setValue(q[0], q[1], res.value);
        n.done++;
      });
      return pasteDone(n, 'beyond the last field of this section');
    }
    var td = el.closest('td'), tr = el.closest('tr');
    var cIdx = Array.prototype.indexOf.call(tr.children, td);
    var def = SC.byId(current);
    var startRow = tr.getAttribute('data-row');
    // Record tables grow to fit the pasted block (within the workbook's capacity).
    if (table.classList.contains('records') && startRow && !def.fixedRows) {
      var needed = +startRow + data.length - def.first + 1;
      if (needed > visibleRows(def).length) {
        state.ui.rows[def.id] = Math.min(needed, def.last - def.first + 1);
        var focusKey = el.getAttribute('data-k');
        renderPage();
        el = document.querySelector('[data-k="' + cssEsc(focusKey) + '"]');
        table = el.closest('table'); td = el.closest('td'); tr = el.closest('tr');
      }
    }
    var bodyRows = Array.prototype.filter.call(tr.parentNode.children, function (x) { return x.tagName === 'TR' && !x.classList.contains('section-row'); });
    var rIdx = bodyRows.indexOf(tr);
    var done = 0, skipped = 0, bad = 0, offList = 0, overflow = 0;
    data.forEach(function (cells, i) {
      var row = bodyRows[rIdx + i];
      if (!row) { overflow += cells.length; return; }
      cells.forEach(function (raw, j) {
        var cell = row.children[cIdx + j];
        var input = cell && cell.querySelector('[data-k]');
        if (!input) { if (raw.trim() !== '') skipped++; return; }
        var res = normalizeFor(input, raw);
        if (res.error) { bad++; return; }
        if (res.offList) offList++;
        var p = input.getAttribute('data-k').split('|');
        setValue(p[0], p[1], res.value);
        done++;
      });
    });
    pasteDone({ done: done, skipped: skipped, bad: bad, offList: offList, overflow: overflow }, 'beyond the last row of this sheet');
  }
  function pasteDone(n, overflowText) {
    recompute();
    var y = window.scrollY;
    renderPage();
    window.scrollTo(0, y);
    updateCounts();
    var msg = 'Pasted ' + n.done + ' cell' + (n.done === 1 ? '' : 's');
    var notes = [];
    if (n.skipped) notes.push(n.skipped + ' on automatic/label columns skipped');
    if (n.bad) notes.push(n.bad + ' not a valid date, number or duration');
    if (n.offList) notes.push(n.offList + ' not in the dropdown list (kept, marked "not in list")');
    if (n.overflow) notes.push(n.overflow + ' ' + overflowText);
    toast(msg + (notes.length ? ' - ' + notes.join('; ') : ''), n.bad || n.overflow ? 'err' : 'ok');
  }

  // ------------------------------------------------------------------ actions
  function download(blob, name) {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
  }
  function fileSafe(s) { return String(s || '').replace(/[^A-Za-z0-9\u0600-\u06FF]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40); }
  function stamp() { var d = new Date(); var p = function (x) { return x < 10 ? '0' + x : x; }; return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()); }
  function pickFile(accept, cb) {
    var input = document.getElementById('file-input');
    input.accept = accept;
    input.value = '';
    input.onchange = function () { if (input.files[0]) cb(input.files[0]); };
    input.click();
  }
  var busy = false;
  var actions = {
    export: async function () {
      if (busy) return;
      busy = true;
      toast('Building the Excel workbook\u2026');
      try {
        var blob = await IO.exportWorkbook(window.BCM_TEMPLATE_B64, INPUTS, function (sheet, addr) { return book.get(sheet, addr); });
        var bu = fileSafe(book.get(S.BUP, 'B7') || book.get(S.BUP, 'B6'));
        download(blob, 'Almarai_BCM_Toolkit_v0.3' + (bu ? '_' + bu : '') + '_' + stamp() + '.xlsx');
        toast('Exported. Excel recalculates all formulas when you open the file.', 'ok');
      } catch (err) {
        console.error(err);
        toast('Export failed: ' + err.message, 'err');
      } finally { busy = false; }
    },
    import: function () {
      pickFile('.xlsx,.xlsm', async function (file) {
        try {
          var res = await IO.importWorkbook(await file.arrayBuffer(), INPUTS);
          var n = 0;
          Object.keys(res.values).forEach(function (s) { n += Object.keys(res.values[s]).length; });
          var known = Object.keys(res.values).length;
          if (!known) throw new Error('No toolkit sheets found in this file.');
          if (!confirm('Replace the data in this browser with ' + n + ' values from "' + file.name + '"?' +
            (res.missingSheets.length ? '\n\nSheets not found in the file (left empty): ' + res.missingSheets.join(', ') : ''))) return;
          // Durations typed in Excel as "12", "12h" or "2d" are stored in the form Excel reads.
          Object.keys(res.values).forEach(function (sh) {
            Object.keys(res.values[sh]).forEach(function (a) {
              var d = normDuration(sh, a, res.values[sh][a]);
              if (d && !d.error) res.values[sh][a] = d.value;
            });
          });
          state = freshState();
          // Defaults (risk assumption map, engine lists) stay for sheets the file lacks.
          Object.keys(res.values).forEach(function (sh) { state.values[sh] = res.values[sh]; });
          state.importedFrom = file.name;
          save();
          recompute();
          renderNav();
          renderPage();
          toast('Imported ' + n + ' values from ' + file.name, 'ok');
        } catch (err) {
          console.error(err);
          toast('Import failed: ' + err.message, 'err');
        }
      });
    },
    gapcsv: function () {
      var bu = fileSafe(book.get(S.BUP, 'B7') || book.get(S.BUP, 'B6'));
      download(gapCsv(), 'Almarai_BCM_Gap_Report' + (bu ? '_' + bu : '') + '_' + stamp() + '.csv');
    },
    backup: function () {
      download(new Blob([JSON.stringify(state, null, 1)], { type: 'application/json' }), 'BCM_Toolkit_backup_' + stamp() + '.json');
    },
    restore: function () {
      pickFile('.json,application/json', function (file) {
        file.text().then(function (txt) {
          var s = JSON.parse(txt);
          if (!s || s.app !== 'bcm-toolkit' || !s.values) throw new Error('Not a BCM Toolkit backup file.');
          if (!confirm('Replace the data in this browser with the backup "' + file.name + '"?')) return;
          s.ui = s.ui || { rows: {} }; s.ui.rows = s.ui.rows || {};
          prune(s.values);
          state = s;
          save();
          recompute();
          renderNav();
          renderPage();
          toast('Backup restored', 'ok');
        }).catch(function (err) { toast('Restore failed: ' + err.message, 'err'); });
      });
    },
    reset: function () {
      if (!confirm('Clear ALL data in this browser and start from the blank toolkit? Export or back up first if you need it.')) return;
      state = freshState();
      save();
      recompute();
      renderNav();
      renderPage();
      toast('Started a blank toolkit');
    },
    menu: function () { document.body.classList.toggle('nav-open'); },
    template: function () {
      var bin = atob(window.BCM_TEMPLATE_B64);
      var bytes = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      download(new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), window.BCM_TEMPLATE_NAME);
    }
  };

  // ------------------------------------------------------------------ boot
  function route() {
    var h = (location.hash || '').slice(1);
    var m = /^bia-(\d+)$/.exec(h);
    if (m) return;
    go(h || 'dash');
  }
  document.addEventListener('DOMContentLoaded', function () {
    recompute();
    var page = document.getElementById('page');
    page.addEventListener('input', onInput);
    page.addEventListener('change', onInput);
    page.addEventListener('focusin', onFocus);
    page.addEventListener('paste', onPaste);
    page.addEventListener('mousedown', function (e) { if (e.target.tagName === 'SELECT') onFocus(e); });
    document.addEventListener('click', onClick);
    window.addEventListener('hashchange', route);
    renderNav();
    route();
    setSaved(state.updated ? 'Saved in this browser' : 'Not saved yet');
  });

  window.BCM_APP = { getState: function () { return state; }, getCalc: function () { return calc; }, val: val, actions: actions };
})();
