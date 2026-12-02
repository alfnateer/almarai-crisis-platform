/*
 * Automatic gap analysis.
 *
 * gaps(val, todayIso) runs every rule of the catalogue below over the toolkit and returns
 * { gaps, areas }. Each gap names its area, severity, ISO 22301 clause, the record and the
 * cell to fix, how to fix it, and (for findings that need a corrective action) the CAPA
 * row to raise. areas holds, per area, how many checks ran and how many failed, weighted
 * by severity, which gives the readiness score of the area; the overall score is the
 * average of the areas.
 *
 * Severity: Critical 4, High 3, Medium 2, Low 1. Cell level: red for required entries and
 * Critical / High findings, amber otherwise (the colours used on the pages and in Excel).
 * val(sheet, addr) returns what the site shows (inputs, calculated values or labels).
 */
(function (root) {
  'use strict';

  var SCHEMA = root.BCM_SCHEMA || (typeof require !== 'undefined' ? require('./schema.js') : null);
  var ENGINE = root.BCM_ENGINE || (typeof require !== 'undefined' ? require('./engine.js') : null);
  var S = SCHEMA.S, BIA = SCHEMA.BIA;

  var AREAS = [
    { id: 'ctx', title: 'Context & Scope', clause: '4' },
    { id: 'bia', title: 'Business Impact Analysis', clause: '8.2.2' },
    { id: 'risk', title: 'Dependencies & Risk', clause: '8.2.3' },
    { id: 'str', title: 'Strategies & Requirements', clause: '8.3' },
    { id: 'dr', title: 'IT Disaster Recovery', clause: '8.3 / 8.4' },
    { id: 'ex', title: 'Response & Exercising', clause: '8.4 / 8.5' },
    { id: 'capa', title: 'Corrective Action', clause: '10.1' }
  ];
  var WEIGHT = { Critical: 4, High: 3, Medium: 2, Low: 1 };
  var SEV_ORDER = ['Critical', 'High', 'Medium', 'Low'];
  var BY_PRIORITY = { 1: 'Critical', 2: 'High', 3: 'Medium', 4: 'Low' };
  var TARGET_DAYS = { Critical: 14, High: 30, Medium: 60, Low: 90 };

  var RA_ROWS = range(5, 61), SS_ROWS = range(5, 64), REQ_ROWS = range(5, 304), DEP_ROWS = range(5, 209),
    DR_ROWS = range(5, 204), RR_ROWS = range(5, 104), CAPA_ROWS = range(6, 105), PS_ROWS = range(5, 49), PROC_ROWS = range(5, 211);
  var FLAG_COLS = ['J', 'K', 'L', 'M', 'N', 'O'];

  // Required entries once a row is in use (key column filled) - the same rules as the
  // red conditional formatting in the template (tools/fix_template.py).
  var REQUIRED = [
    { area: 'ctx', page: 'ps', sheet: S.PS, rows: PS_ROWS, key: 'E', id: 'B', cols: ['C', 'D', 'G', 'H', 'I'] },
    { area: 'ctx', page: 'proc', sheet: S.PROC, rows: PROC_ROWS, key: 'B', id: 'B', cols: ['D', 'E', 'H', 'I'] },
    { area: 'bia', page: 'bia', sheet: S.BIA, rows: range(1, BIA.blocks).map(BIA.top), key: 'E', id: 'B', cols: ['V', 'AC', 'AF'] },
    { area: 'risk', page: 'dep', sheet: S.DEP, rows: DEP_ROWS, key: 'I', id: 'B', cols: ['C', 'F', 'K', 'L'] },
    { area: 'risk', page: 'ra', sheet: S.RA, rows: RA_ROWS, key: 'G', id: 'B', cols: ['C', 'D', 'E', 'I', 'J', 'K', 'M'] },
    { area: 'str', page: 'ss', sheet: S.SS, rows: SS_ROWS, key: 'B', id: 'C', cols: ['H', 'I', 'P', 'Q', 'R'] },
    { area: 'str', page: 'req', sheet: S.REQ, rows: REQ_ROWS, key: 'F', id: 'B', cols: ['C', 'E', 'K', 'L'] },
    { area: 'dr', page: 'dr', sheet: S.DR, rows: DR_ROWS, key: 'E', id: 'B', cols: ['C', 'D', 'G', 'H', 'I', 'J', 'K', 'M'] },
    { area: 'ex', page: 'rr', sheet: S.RR, rows: RR_ROWS, key: 'C', id: 'B', cols: ['E', 'F', 'L'] },
    { area: 'capa', page: 'capa', sheet: S.CAPA, rows: CAPA_ROWS, key: 'F', id: 'B', cols: ['C', 'D', 'E', 'G', 'K', 'L', 'M'] }
  ];
  var BIA_LABELS = { V: 'BU Critical (Y/N)', AC: 'RTO', AE: 'RPO (hours)', AF: 'Assessment Date' };

  function range(a, b) { var o = []; for (var i = a; i <= b; i++) o.push(i); return o; }
  function eq(a, b) { return String(a).trim().toLowerCase() === String(b).trim().toLowerCase(); }
  function hours(h) { return h >= 24 && h % 24 === 0 ? (h / 24) + ' day' + (h === 24 ? '' : 's') : h + ' h'; }

  function label(sheet, col) {
    var def = SCHEMA.sheets.filter(function (d) { return d.sheet === sheet && d.cols; })[0];
    var c = def ? def.cols.filter(function (x) { return x.c === col; })[0] : null;
    return c ? c.label : (BIA_LABELS[col] || col);
  }

  function gaps(val, todayIso) {
    var today = ENGINE.serial(todayIso);
    var out = [], tally = {};
    AREAS.forEach(function (a) { tally[a.id] = { tested: 0, failed: 0, wTested: 0, wFailed: 0, count: {} }; });
    // check(area, severity, ok, gap): one test; a failed test records the gap.
    function check(area, severity, ok, gap) {
      var t = tally[area];
      t.tested++; t.wTested += WEIGHT[severity];
      if (ok) return;
      t.failed++; t.wFailed += WEIGHT[severity]; t.count[severity] = (t.count[severity] || 0) + 1;
      gap.area = area;
      gap.severity = severity;
      gap.level = gap.level || (severity === 'Critical' || severity === 'High' ? 'red' : 'amber');
      gap.clause = gap.clause || AREAS.filter(function (a) { return a.id === area; })[0].clause;
      if (gap.capa) {
        gap.capa.severity = gap.capa.severity || severity;
        gap.capa.finding = gap.capa.finding || (gap.ref + ': ' + gap.title);
        gap.capa.target = ENGINE.isoFromSerial(today + (TARGET_DAYS[gap.capa.severity] || 60));
        gap.capa.key = gap.capa.ref + '|' + gap.capa.finding;
      }
      out.push(gap);
    }
    function v(sheet, addr) { var x = val(sheet, addr); return x === undefined || x === null ? '' : x; }
    function date(sheet, addr) { return ENGINE.serial(v(sheet, addr)); }
    function riskRow(id) { for (var i = 0; i < RA_ROWS.length; i++) if (id !== '' && eq(v(S.RA, 'B' + RA_ROWS[i]), id)) return RA_ROWS[i]; return null; }
    function riskSeverity(id, fallback) { var r = riskRow(id); return (r && BY_PRIORITY[v(S.RA, 'Q' + r)]) || fallback || 'Medium'; }
    function ssRow(id) { for (var i = 0; i < SS_ROWS.length; i++) if (id !== '' && eq(v(S.SS, 'C' + SS_ROWS[i]), id)) return SS_ROWS[i]; return null; }

    // ---- Completeness: required entries in rows that are in use -----------------------
    REQUIRED.forEach(function (r) {
      r.rows.forEach(function (row) {
        if (v(r.sheet, r.key + row) === '') return;
        var ref = v(r.sheet, r.id + row) || ('row ' + row);
        r.cols.forEach(function (c) {
          var sev = r.area === 'bia' && c === 'AC' ? 'High' : 'Medium';
          check(r.area, sev, v(r.sheet, c + row) !== '', {
            rule: 'required', page: r.page, sheet: r.sheet, addr: c + row, ref: ref, level: 'red',
            title: label(r.sheet, c) + ' is empty', fix: 'Fill ' + label(r.sheet, c) + ' for ' + ref + '.' });
        });
      });
    });

    // ---- Context & scope ----------------------------------------------------------------
    var identity = range(5, 14).filter(function (r) { return v(S.BUP, 'B' + r) === ''; });
    check('ctx', 'Medium', identity.length === 0, { rule: 'bup.identity', page: 'bup', sheet: S.BUP, addr: 'B' + identity[0], ref: '03. Business Unit Profile',
      title: 'Organization identity incomplete (' + identity.length + ' of 10 fields empty)', fix: 'Complete Section 1 of the Business Unit Profile.', clause: '4.1' });
    var scope = range(71, 76).filter(function (r) { return v(S.BUP, 'B' + r) === ''; });
    check('ctx', 'High', scope.length < 6, { rule: 'bup.scope', page: 'bup', sheet: S.BUP, addr: 'B71', ref: '03. Business Unit Profile',
      title: 'BCMS scope not defined', fix: 'Describe the scope in Section 7 of the Business Unit Profile.', clause: '4.3' });
    var approved = v(S.BUP, 'B125') !== '' && v(S.BUP, 'C125') !== '';
    check('ctx', 'Medium', approved, { rule: 'bup.approval', page: 'bup', sheet: S.BUP, addr: 'B125', ref: '03. Business Unit Profile',
      title: 'Business Unit Profile not approved', fix: 'Record the approver name and date in Section 11.', clause: '5.1' });
    var nextReview = date(S.BUP, 'D127');
    if (nextReview !== null) {
      check('ctx', 'Medium', nextReview >= today, { rule: 'bup.review', page: 'bup', sheet: S.BUP, addr: 'B127', ref: '03. Business Unit Profile',
        title: 'Business Unit Profile review overdue (due ' + v(S.BUP, 'D127') + ')', fix: 'Review the profile and update the Completed Date.', clause: '9.3',
        capa: { type: 'Other', ref: '03. Business Unit Profile', owner: v(S.BUP, 'B117') } });
    }
    var products = PS_ROWS.filter(function (r) { return v(S.PS, 'E' + r) !== ''; });
    var inScope = products.filter(function (r) { return v(S.PS, 'I' + r) === 'Yes'; });
    check('ctx', 'Critical', products.length > 0, { rule: 'ps.none', page: 'ps', sheet: S.PS, addr: 'E5', ref: '04. Products & Services',
      title: 'No products or services listed', fix: 'List the products and services of the business unit.', clause: '4.3' });
    if (products.length) {
      check('ctx', 'Critical', inScope.length > 0, { rule: 'ps.scope', page: 'ps', sheet: S.PS, addr: 'I' + products[0], ref: '04. Products & Services',
        title: 'No product or service is in scope', fix: 'Set In Scope = Yes for the products and services the BCMS covers.', clause: '4.3' });
    }
    check('ctx', 'High', inScope.length <= BIA.blocks, { rule: 'ps.capacity', page: 'ps', sheet: S.PS, addr: 'I' + inScope[BIA.blocks], ref: '04. Products & Services',
      title: inScope.length + ' products / services in scope but the BIA sheet holds ' + BIA.blocks, fix: 'Reduce the scope or split it over two toolkits.', clause: '8.2.2' });
    inScope.forEach(function (r) {
      var id = v(S.PS, 'B' + r);
      var hasProc = PROC_ROWS.some(function (q) { return eq(v(S.PROC, 'B' + q), id); });
      check('ctx', 'Low', hasProc, { rule: 'ps.process', page: 'proc', sheet: S.PROC, addr: 'B5', ref: id,
        title: 'No process / activity recorded for ' + v(S.PS, 'E' + r), fix: 'Add its activities in 05. Processes & Activities.', clause: '8.2.2' });
    });

    // ---- Business impact analysis ---------------------------------------------------------
    range(1, BIA.blocks).forEach(function (k) {
      var t = BIA.top(k), id = v(S.BIA, 'B' + t);
      if (id === '' || v(S.BIA, 'E' + t) === '') return;
      var name = v(S.BIA, 'E' + t), ref = id + ' ' + name;
      var scored = range(t, t + 6).some(function (r) { return BIA.scoreCols.some(function (c) { return v(S.BIA, c + r) !== ''; }); });
      check('bia', 'High', scored, { rule: 'bia.scores', page: 'bia', sheet: S.BIA, addr: 'J' + t, ref: ref,
        title: 'Impact not scored', fix: 'Score each impact type 1-5 over the nine horizons.' });
      var mtpd = v(S.BIA, 'AA' + t), rto = v(S.BIA, 'AD' + t), corp = v(S.BIA, 'AB' + t), critical = v(S.BIA, 'W' + t) === 'Yes';
      if (scored) {
        check('bia', 'Low', typeof mtpd === 'number', { rule: 'bia.mtpd', page: 'bia', sheet: S.BIA, addr: 'J' + t, ref: ref,
          title: 'No MTPD: no impact reaches 4 within a month', fix: 'Confirm the scores - a product with no high impact within a month may not need to be in scope.' });
      }
      if (v(S.BIA, 'AC' + t) !== '') {
        check('bia', 'High', typeof rto === 'number', { rule: 'bia.rto_format', page: 'bia', sheet: S.BIA, addr: 'AC' + t, ref: ref,
          title: 'RTO "' + v(S.BIA, 'AC' + t) + '" is not a duration', fix: 'Enter the RTO as a duration, e.g. 12, 12 hours, 2 days or 1 week.' });
      }
      if (typeof rto === 'number' && typeof mtpd === 'number') {
        check('bia', 'High', rto < mtpd, { rule: 'bia.rto_mtpd', page: 'bia', sheet: S.BIA, addr: 'AC' + t, ref: ref,
          title: 'RTO (' + hours(rto) + ') is not shorter than MTPD (' + hours(mtpd) + ')', fix: 'Set an RTO below the MTPD, with a buffer.' });
      }
      if (typeof rto === 'number' && typeof corp === 'number') {
        check('bia', 'High', rto <= corp, { rule: 'bia.rto_corp', page: 'bia', sheet: S.BIA, addr: 'AC' + t, ref: ref,
          title: 'RTO (' + hours(rto) + ') exceeds the corporate MTPD (' + hours(corp) + ')', fix: 'Shorten the RTO or agree a different corporate MTPD in 04. Products & Services.',
          capa: { type: 'BIA', ref: id } });
      }
      if (typeof mtpd === 'number' && typeof corp === 'number') {
        check('bia', 'Medium', mtpd <= corp, { rule: 'bia.mtpd_corp', page: 'bia', sheet: S.BIA, addr: 'J' + t, ref: ref,
          title: 'BU MTPD (' + hours(mtpd) + ') is longer than the corporate MTPD (' + hours(corp) + ')', fix: 'Review the impact scores with the corporate BIA owner.' });
      }
      if (critical) {
        check('bia', 'Medium', v(S.BIA, 'AE' + t) !== '', { rule: 'bia.rpo', page: 'bia', sheet: S.BIA, addr: 'AE' + t, ref: ref, level: 'red',
          title: 'RPO not set for a critical product / service', fix: 'Set the RPO (hours of data that may be lost).' });
      }
      var until = date(S.BIA, 'AG' + t);
      if (until !== null) {
        check('bia', 'Medium', until >= today, { rule: 'bia.review', page: 'bia', sheet: S.BIA, addr: 'AF' + t, ref: ref,
          title: 'BIA review overdue (valid until ' + v(S.BIA, 'AG' + t) + ')', fix: 'Review the BIA and update the Assessment Date.',
          capa: { type: 'BIA', ref: id } });
      }
      var deps = DEP_ROWS.filter(function (r) { return eq(v(S.DEP, 'C' + r), id) && v(S.DEP, 'I' + r) !== ''; });
      check('bia', critical ? 'High' : 'Medium', deps.length > 0, { rule: 'bia.deps', page: 'dep', sheet: S.DEP, addr: 'C' + (DEP_ROWS.filter(function (r) { return v(S.DEP, 'I' + r) === ''; })[0] || 5), ref: ref,
        title: 'No dependencies registered', fix: 'Register the people, ICT, 3rd parties and facilities it depends on in 08. Dependency Register.', clause: '8.2.2',
        capa: critical ? { type: 'BIA', ref: id } : null });
      if (critical) {
        var noRisk = v(S.BIA, 'AH' + t) === 'Not Created', noSs = v(S.BIA, 'AI' + t) === 'Not Created', noRr = v(S.BIA, 'AJ' + t) === 'Not Created';
        check('bia', 'High', !noRisk, { rule: 'bia.risk', page: 'ra', sheet: S.BIA, addr: 'AH' + t, ref: ref,
          title: 'Critical product / service has no risk assessment', fix: 'Assess the risks to its dependencies in 10. Risk Assessment.', clause: '8.2.3', capa: { type: 'BIA', ref: id } });
        if (!noRisk) {
          check('bia', 'High', !noSs, { rule: 'bia.strategy', page: 'ss', sheet: S.BIA, addr: 'AI' + t, ref: ref,
            title: 'Critical product / service has no continuity strategy', fix: 'Define a strategy for its risks in 11. Strategies & Solutions.', clause: '8.3', capa: { type: 'BIA', ref: id } });
        }
        if (!noSs) {
          check('bia', 'Medium', !noRr, { rule: 'bia.plan', page: 'rr', sheet: S.BIA, addr: 'AJ' + t, ref: ref,
            title: 'Critical product / service has no response & recovery plan', fix: 'Add the plan in 14. Recovery & Response.', clause: '8.4', capa: { type: 'BIA', ref: id } });
        }
      }
    });

    // ---- Dependencies & risk ---------------------------------------------------------------
    DEP_ROWS.forEach(function (r) {
      var id = v(S.DEP, 'B' + r);
      if (id === '' || v(S.DEP, 'I' + r) === '') return;
      var ref = id + ' ' + v(S.DEP, 'I' + r);
      if (v(S.DEP, 'K' + r) === 'Yes') {
        check('risk', 'Medium', false, { rule: 'dep.spof', page: 'dep', sheet: S.DEP, addr: 'K' + r, ref: ref,
          title: 'Single point of failure (' + v(S.DEP, 'D' + r) + ')', fix: 'Add redundancy or a workaround and record it as a strategy.',
          capa: { type: 'Dependency', ref: id, owner: v(S.DEP, 'L' + r), finding: id + ': single point of failure - ' + v(S.DEP, 'I' + r) + ' (' + v(S.DEP, 'D' + r) + ')' } });
      }
      // Covered by a risk assessment for the same BU, division and dependency category?
      var bia = v(S.DEP, 'C' + r), cat = v(S.DEP, 'F' + r), bu = '', div = '';
      range(1, BIA.blocks).forEach(function (k) { var t = BIA.top(k); if (eq(v(S.BIA, 'B' + t), bia)) { bu = v(S.BIA, 'C' + t); div = v(S.BIA, 'D' + t); } });
      if (cat !== '' && bu !== '') {
        var covered = RA_ROWS.some(function (q) {
          return v(S.RA, 'G' + q) !== '' && eq(v(S.RA, 'C' + q), bu) && (v(S.RA, 'D' + q) === '' || eq(v(S.RA, 'D' + q), div)) && eq(v(S.RA, 'E' + q), cat);
        });
        check('risk', 'High', covered, { rule: 'dep.risk', page: 'ra', sheet: S.DEP, addr: 'F' + r, ref: ref,
          title: cat + ' dependency of ' + bu + ' / ' + div + ' has no risk assessment', fix: 'Assess a ' + cat + ' risk for ' + bu + ' / ' + div + ' in 10. Risk Assessment.', clause: '8.2.3',
          capa: { type: 'Dependency', ref: id } });
      }
    });
    RA_ROWS.forEach(function (r) {
      var id = v(S.RA, 'B' + r);
      if (id === '') return;
      var ref = id + ' ' + v(S.RA, 'G' + r), rating = v(S.RA, 'P' + r);
      check('risk', 'Medium', v(S.RA, 'F' + r) !== '', { rule: 'ra.scope', page: 'ra', sheet: S.RA, addr: 'D' + r, ref: ref,
        title: 'Not linked to any in-scope product / service', fix: 'Check BU, Division and Dependency category - they must match a BIA with that dependency interrupted.' });
      if (rating === 'Critical' || rating === 'Significant') {
        check('risk', rating === 'Critical' ? 'Critical' : 'High', v(S.RA, 'S' + r) !== 'Not Created', { rule: 'ra.strategy', page: 'ss', sheet: S.RA, addr: 'S' + r, ref: ref,
          title: rating + ' risk has no continuity strategy', fix: 'Add a strategy for ' + id + ' in 11. Strategies & Solutions.', clause: '8.3',
          capa: { type: 'Risk', ref: id, riskId: id, finding: id + ': ' + rating + ' risk "' + v(S.RA, 'G' + r) + '" has no continuity strategy (11. Strategies & Solutions)' } });
      }
    });

    // ---- Strategies & requirements -------------------------------------------------------------
    SS_ROWS.forEach(function (r) {
      var ssId = v(S.SS, 'C' + r);
      if (ssId === '') return;
      var riskId = v(S.SS, 'B' + r), sev = riskSeverity(riskId), ref = ssId + ' (' + riskId + ')';
      FLAG_COLS.forEach(function (c) {
        if (v(S.SS, c + r) !== 'Yes') return;
        var cat = v(S.SS, c + '4'), total = 0, ready = 0;
        REQ_ROWS.forEach(function (q) {
          if (eq(v(S.REQ, 'C' + q), ssId) && eq(v(S.REQ, 'E' + q), cat)) { total++; if (v(S.REQ, 'L' + q) === 'Ready') ready++; }
        });
        check('str', sev === 'Low' ? 'Medium' : 'High', total > 0, { rule: 'ss.req', page: 'ss', sheet: S.SS, addr: c + r, ref: ref, level: 'red',
          title: cat + ' = Yes but no ' + cat + ' requirement captured', fix: 'Add the ' + cat + ' requirement for ' + ssId + ' in 12. Requirements Register.',
          capa: { type: 'Risk', ref: riskId, riskId: riskId, ssId: ssId, owner: v(S.SS, 'P' + r), severity: sev,
            finding: ssId + ': ' + cat + ' requirement flagged Yes but not captured in 12. Requirements Register' } });
        if (total > 0) {
          check('str', 'Low', ready === total, { rule: 'ss.ready', page: 'req', sheet: S.SS, addr: c + r, ref: ref,
            title: cat + ' requirements ' + ready + ' of ' + total + ' Ready', fix: 'Complete the open requirements in 12. Requirements Register.' });
        }
      });
      var st = v(S.SS, 'T' + r);
      check('str', sev, st !== 'Overdue', { rule: 'ss.overdue', page: 'ss', sheet: S.SS, addr: 'R' + r, ref: ref,
        title: 'Strategy implementation overdue (due ' + v(S.SS, 'R' + r) + ')', fix: 'Complete the strategy or re-plan the due date with the owner.',
        capa: { type: 'Risk', ref: riskId, riskId: riskId, ssId: ssId, owner: v(S.SS, 'P' + r), finding: ssId + ': strategy implementation overdue (due ' + v(S.SS, 'R' + r) + ')' } });
      var start = date(S.SS, 'Q' + r), due = date(S.SS, 'R' + r), done = date(S.SS, 'S' + r);
      if (start !== null && due !== null) {
        check('str', 'Medium', due >= start, { rule: 'ss.dates', page: 'ss', sheet: S.SS, addr: 'R' + r, ref: ref, title: 'Due date is before the start date', fix: 'Correct the dates.' });
      }
      if (start !== null && done !== null) {
        check('str', 'Medium', done >= start, { rule: 'ss.done', page: 'ss', sheet: S.SS, addr: 'S' + r, ref: ref, title: 'Completion date is before the start date', fix: 'Correct the dates.' });
      }
      if (v(S.SS, 'H' + r) !== '' && !/^do nothing/i.test(v(S.SS, 'H' + r))) {
        check('str', sev === 'Critical' || sev === 'High' ? 'High' : 'Medium', v(S.SS, 'V' + r) !== 'Not Created', { rule: 'ss.plan', page: 'rr', sheet: S.SS, addr: 'V' + r, ref: ref,
          title: 'No response & recovery plan for this strategy', fix: 'Add a plan for ' + ssId + ' in 14. Recovery & Response.', clause: '8.4',
          capa: { type: 'Risk', ref: riskId, riskId: riskId, ssId: ssId, owner: v(S.SS, 'P' + r), finding: ssId + ': no response & recovery plan (14. Recovery & Response)' } });
      }
      check('str', 'Medium', v(S.SS, 'U' + r) !== 'DUPLICATE', { rule: 'ss.dup', page: 'ss', sheet: S.SS, addr: 'U' + r, ref: ref,
        title: 'Duplicate risk / strategy mapping', fix: 'Merge the duplicate rows.' });
    });

    // ---- IT disaster recovery ---------------------------------------------------------------------
    var drSystems = DR_ROWS.map(function (r) { return String(v(S.DR, 'E' + r)).trim().toLowerCase(); }).filter(Boolean);
    DEP_ROWS.forEach(function (r) {
      var id = v(S.DEP, 'B' + r), sys = v(S.DEP, 'H' + r);
      if (id === '' || v(S.DEP, 'F' + r) !== 'ICT' || sys === '') return;
      var critical = range(1, BIA.blocks).some(function (k) { var t = BIA.top(k); return eq(v(S.BIA, 'B' + t), v(S.DEP, 'C' + r)) && v(S.BIA, 'W' + t) === 'Yes'; });
      check('dr', critical ? 'High' : 'Medium', drSystems.indexOf(String(sys).trim().toLowerCase()) >= 0, { rule: 'dr.missing', page: 'dr', sheet: S.DEP, addr: 'H' + r,
        ref: id + ' ' + sys, title: 'ICT dependency ' + sys + ' has no IT DR record' + (critical ? ' (critical product / service)' : ''),
        fix: 'Add ' + sys + ' with its required and capable RTO / RPO in 13. IT DR Register.',
        capa: { type: 'Dependency', ref: id, owner: v(S.DEP, 'L' + r), finding: id + ': ICT dependency ' + sys + ' has no IT DR record (13. IT DR Register)' } });
    });
    // Status findings (empty targets and test date are already reported as required entries).
    var DR_STATUS = { 'GAP - no DR': 'Critical', 'Retest Required': 'High', 'Test Overdue': 'Medium', 'Not Tested': 'High' };
    DR_ROWS.forEach(function (r) {
      var id = v(S.DR, 'B' + r), sys = v(S.DR, 'E' + r);
      if (id === '' || sys === '') return;
      var ref = id + ' ' + sys, st = v(S.DR, 'Q' + r);
      var tested = v(S.DR, 'M' + r) !== '';
      Object.keys(DR_STATUS).forEach(function (s) {
        if (s === 'Not Tested' && !tested) return;
        check('dr', DR_STATUS[s], st !== s, { rule: 'dr.status', page: 'dr', sheet: S.DR, addr: { 'GAP - no DR': 'K', 'Retest Required': 'O', 'Test Overdue': 'M', 'Not Tested': 'O' }[s] + r, ref: ref,
          title: { 'GAP - no DR': 'No DR arrangement', 'Retest Required': 'DR test not passed - retest required', 'Test Overdue': 'DR test overdue (next due ' + v(S.DR, 'P' + r) + ')',
            'Not Tested': 'DR test result not recorded' }[s],
          fix: { 'GAP - no DR': 'Agree a DR strategy for ' + sys + '.', 'Retest Required': 'Fix the test findings and re-test.', 'Test Overdue': 'Run the DR test.',
            'Not Tested': 'Record the result of the last DR test.' }[s],
          capa: { type: 'IT DR', ref: id, finding: id + ' ' + sys + ': ' + s } });
      });
      [['S', 'RTO', 'G', 'I'], ['T', 'RPO', 'H', 'J']].forEach(function (x) {
        var comp = v(S.DR, x[0] + r);
        if (comp === '' || comp === 'Not Assessed') return;
        check('dr', 'High', /Complied$/.test(comp) && !/Not Complied$/.test(comp), { rule: 'dr.' + x[1].toLowerCase(), page: 'dr', sheet: S.DR, addr: x[3] + r, ref: ref,
          title: 'DR ' + x[1] + ' capability (' + v(S.DR, x[3] + r) + ' h) does not meet the required ' + x[1] + ' (' + v(S.DR, x[2] + r) + ' h)',
          fix: 'Improve the DR solution or agree the targets with the business.',
          capa: { type: 'IT DR', ref: id, finding: id + ' ' + sys + ': ' + x[1] + ' not complied (capable ' + v(S.DR, x[3] + r) + ' h, required ' + v(S.DR, x[2] + r) + ' h)' } });
      });
    });

    // ---- Response & exercising ------------------------------------------------------------------------
    var capaRefs = CAPA_ROWS.map(function (q) { return String(v(S.CAPA, 'D' + q)) + ' ' + String(v(S.CAPA, 'W' + q)); }).join(' ');
    RR_ROWS.forEach(function (r) {
      var id = v(S.RR, 'B' + r);
      if (id === '') return;
      var ssId = v(S.RR, 'C' + r), ssr = ssRow(ssId), riskId = ssr ? v(S.SS, 'B' + ssr) : '', st = v(S.RR, 'P' + r), ref = id + ' (' + ssId + ')';
      var capa = function (finding) { return { type: 'Recovery Plan', ref: id, rrId: id, ssId: ssId, riskId: riskId, finding: finding }; };
      check('ex', 'High', st !== 'Failed', { rule: 'rr.failed', page: 'rr', sheet: S.RR, addr: 'N' + r, ref: ref, title: 'Exercise failed', fix: 'Raise a CAPA, fix the plan and re-exercise.', capa: capa(id + ': exercise failed') });
      check('ex', 'Medium', st !== 'Overdue', { rule: 'rr.overdue', page: 'rr', sheet: S.RR, addr: 'L' + r, ref: ref,
        title: 'Planned exercise (' + v(S.RR, 'L' + r) + ') not carried out', fix: 'Run the exercise or re-plan it.', capa: capa(id + ': planned exercise (' + v(S.RR, 'L' + r) + ') not carried out') });
      if (v(S.RR, 'N' + r) === 'Pass with Findings') {
        check('ex', 'Medium', capaRefs.indexOf(id) >= 0, { rule: 'rr.findings', page: 'capa', sheet: S.RR, addr: 'N' + r, ref: ref,
          title: 'Exercise passed with findings but no CAPA references it', fix: 'Raise CAPAs for the exercise findings.', capa: capa(id + ': exercise findings to be addressed') });
      }
      var next = date(S.RR, 'O' + r);
      if (next !== null) {
        check('ex', 'Medium', next >= today, { rule: 'rr.next', page: 'rr', sheet: S.RR, addr: 'M' + r, ref: ref,
          title: 'Next exercise was due ' + v(S.RR, 'O' + r), fix: 'Plan and run the next exercise.', capa: capa(id + ': next exercise due ' + v(S.RR, 'O' + r) + ' not carried out') });
      }
      check('ex', 'Low', v(S.RR, 'Q' + r) !== 'DUPLICATE', { rule: 'rr.dup', page: 'rr', sheet: S.RR, addr: 'C' + r, ref: ref, title: 'Duplicate plan for the same strategy', fix: 'Merge the duplicate plans.' });
    });

    // ---- Corrective action ----------------------------------------------------------------------------------
    CAPA_ROWS.forEach(function (r) {
      var id = v(S.CAPA, 'B' + r);
      if (id === '' || v(S.CAPA, 'F' + r) === '') return;
      var ref = id + ' ' + v(S.CAPA, 'D' + r), st = v(S.CAPA, 'M' + r), sev = v(S.CAPA, 'G' + r);
      check('capa', sev === 'Critical' || sev === 'High' ? 'High' : 'Medium', v(S.CAPA, 'T' + r) !== 'Overdue', { rule: 'capa.overdue', page: 'capa', sheet: S.CAPA, addr: 'L' + r, ref: ref,
        title: 'CAPA overdue (target ' + v(S.CAPA, 'L' + r) + ')', fix: 'Complete the action or agree a new target date.' });
      if (st === 'Closed') {
        var miss = [['R', 'closure date'], ['P', 'verification date'], ['Q', 'effectiveness'], ['N', 'evidence']].filter(function (x) { return v(S.CAPA, x[0] + r) === ''; });
        check('capa', 'Medium', miss.length === 0, { rule: 'capa.closure', page: 'capa', sheet: S.CAPA, addr: (miss[0] || ['R'])[0] + r, ref: ref, level: 'red',
          title: 'Closed without ' + miss.map(function (x) { return x[1]; }).join(', '), fix: 'Record the verification, effectiveness, evidence and closure date - or reopen the CAPA.' });
        check('capa', 'High', v(S.CAPA, 'Q' + r) !== 'Ineffective', { rule: 'capa.ineffective', page: 'capa', sheet: S.CAPA, addr: 'Q' + r, ref: ref,
          title: 'Closed although the action was ineffective', fix: 'Reopen the CAPA and define a new corrective action.' });
      }
      // Root cause is due 14 days after the finding (a CAPA raised today is not a gap yet).
      var raised = date(S.CAPA, 'E' + r);
      if (st !== 'Closed' && st !== 'Cancelled' && (sev === 'Critical' || sev === 'High') && (raised === null || today - raised > 14)) {
        check('capa', 'Medium', v(S.CAPA, 'I' + r) !== '' && v(S.CAPA, 'J' + r) !== '', { rule: 'capa.rca', page: 'capa', sheet: S.CAPA, addr: (v(S.CAPA, 'I' + r) === '' ? 'I' : 'J') + r, ref: ref,
          title: sev + ' finding without root cause or corrective action after 14 days', fix: 'Record the root cause and the corrective action.' });
      }
      var found = date(S.CAPA, 'E' + r), target = date(S.CAPA, 'L' + r);
      if (found !== null && target !== null) {
        check('capa', 'Low', target >= found, { rule: 'capa.dates', page: 'capa', sheet: S.CAPA, addr: 'L' + r, ref: ref, title: 'Target date is before the finding date', fix: 'Correct the dates.' });
      }
    });

    out.sort(function (a, b) {
      return SEV_ORDER.indexOf(a.severity) - SEV_ORDER.indexOf(b.severity) ||
        AREAS.map(function (x) { return x.id; }).indexOf(a.area) - AREAS.map(function (x) { return x.id; }).indexOf(b.area);
    });
    var areas = AREAS.map(function (a) {
      var t = tally[a.id];
      return { id: a.id, title: a.title, clause: a.clause, tested: t.tested, failed: t.failed, count: t.count,
        score: t.wTested ? Math.round(100 * (1 - t.wFailed / t.wTested)) : null };
    });
    // Overall readiness: the average of the areas that have something to check, so a
    // register with many rows (e.g. CAPA) does not outweigh the others.
    var scored = areas.filter(function (a) { return a.score !== null; });
    var overall = scored.length ? Math.round(scored.reduce(function (n, a) { return n + a.score; }, 0) / scored.length) : null;
    return { gaps: out, areas: areas, score: overall };
  }

  // Suggested CAPA rows: gaps that need a corrective action and are not raised yet
  // (same Source Ref and Finding already in 16. CAPA Register).
  function newFindings(list, val) {
    var have = {};
    CAPA_ROWS.forEach(function (r) { have[val(S.CAPA, 'D' + r) + '|' + val(S.CAPA, 'F' + r)] = true; });
    var seen = {};
    return list.filter(function (g) {
      if (!g.capa || have[g.capa.key] || seen[g.capa.key]) return false;
      seen[g.capa.key] = true;
      return true;
    }).map(function (g) { return g.capa; });
  }

  var CHECKS = { gaps: gaps, newFindings: newFindings, AREAS: AREAS, REQUIRED: REQUIRED, SEVERITIES: SEV_ORDER };
  if (typeof module !== 'undefined' && module.exports) module.exports = CHECKS;
  else root.BCM_CHECKS = CHECKS;
})(this);
