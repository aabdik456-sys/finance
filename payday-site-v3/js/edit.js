/**
 * edit.js – the editing screens. Each form builds a list of changes; you review them; only then does write.js save
 * (backup first). In demo mode the same screens work but nothing is saved.
 */
(function (root) {
  'use strict';
  var ctx, E = null, stage = 'form', dlg;
  var C = root.FMCharts, esc = C.esc, gbp = C.gbp;
  var $ = function (id) { return document.getElementById(id); };
  var REASONS = ['Savings', 'Car Fund', 'Investments', 'Car', 'Home', 'Health', 'Family', 'Gifts', 'Travel', 'Fees / fines', 'Repairs', 'Technology', 'Other'];

  /* ---------- small helpers ---------- */
  function num(id) { var el = $(id); if (!el) return null; var t = String(el.value).trim().replace(/[£,\s]/g, ''); if (t === '') return null; var n = Number(t); return isFinite(n) ? n : NaN; }
  function r2(n) { return Math.round(n * 100) / 100; }
  function serial(iso) { var p = String(iso).split('-'); return p.length === 3 ? (Date.UTC(+p[0], +p[1] - 1, +p[2]) - Date.UTC(1899, 11, 30)) / 86400000 : null; }
  function todayISO() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
  function isoFromSerial(n) { return typeof n === 'number' ? new Date(Math.round((n - 25569) * 86400000)).toISOString().slice(0, 10) : ''; }
  function field(id, label, value, o) {
    o = o || {};
    return '<label for="' + id + '">' + esc(label) + '</label><input id="' + id + '" type="' + (o.type || 'number') + '"' + (o.type === 'text' || o.type === 'date' ? '' : ' step="' + (o.step || '0.01') + '" inputmode="decimal"') + ' value="' + esc(value == null ? '' : value) + '" autocomplete="off">' + (o.hint ? '<p class="hint">' + esc(o.hint) + '</p>' : '');
  }
  function select(id, label, opts, cur) {
    return '<label for="' + id + '">' + esc(label) + '</label><select id="' + id + '">' + opts.map(function (o) { return '<option' + (o === cur ? ' selected' : '') + '>' + esc(o) + '</option>'; }).join('') + '</select>';
  }
  function cell(sheet, addr, newVal, oldVal, label, shownOld, shownNew) {
    return { sheet: sheet, address: addr, values: [[newVal]], before: [[oldVal === undefined ? '' : oldVal]], label: label, show: [shownOld, shownNew] };
  }
  function money(n) { return n === '' || n == null ? 'empty' : gbp(n); }
  function bad(m) { return { error: m }; }

  /* ---------- the dialog engine ---------- */
  function toast(t) { var el = $('toast'); el.textContent = t; el.classList.add('on'); clearTimeout(toast.t); toast.t = setTimeout(function () { el.classList.remove('on'); }, 6000); }
  function msg(t, level) { var m = $('edMsg'); m.textContent = t || ''; m.className = 'edmsg' + (level ? ' ' + level : ''); }
  function open(spec) {
    E = spec; stage = 'form';
    $('edTitle').textContent = spec.title;
    $('edBody').innerHTML = (spec.intro ? '<p class="hint" style="margin:0 0 4px">' + esc(spec.intro) + '</p>' : '') + (spec.body || '');
    $('edPreview').innerHTML = ''; msg(''); setButtons();
    if (!dlg.open) dlg.showModal();
    if (spec.live) { $('edBody').oninput = spec.live; spec.live(); } else $('edBody').oninput = null;
    var first = $('edBody').querySelector('input,select'); if (first) first.focus();
  }
  function setButtons() {
    $('edGo').textContent = stage === 'form' ? 'Review changes' : 'Save to workbook'; $('edGo').disabled = false;
    $('edBack').hidden = stage === 'form' || !E.body; $('edBody').hidden = stage !== 'form' && !!E.body;
  }
  function preview(changes) {
    stage = 'preview'; E.pending = changes;
    var items = changes.filter(function (c) { return !c.ensureSheet; });
    var extra = changes.filter(function (c) { return c.ensureSheet; }).map(function (c) { return '<li><b>New sheet “' + esc(c.ensureSheet) + '”</b><span>Created to hold these settings so your phone and laptop agree.</span></li>'; }).join('');
    $('edPreview').innerHTML = '<h3 class="sec" style="margin-top:6px">Review before saving</h3><ul class="prev">' + extra + items.map(function (c) {
      return '<li><b>' + esc(c.label) + '</b><span>' + esc(c.show ? c.show[0] + ' → ' + c.show[1] : '') + '</span></li>';
    }).join('') + '</ul><p class="hint">' + (ctx.S.mode === 'demo' ? 'This is demo data, so Save will not change anything.' : 'A dated backup copy of your workbook is saved to your OneDrive first, and each change is recorded on an App Log sheet.') + '</p>';
    msg(''); setButtons();
  }
  async function go() {
    if (!E) return;
    if (stage === 'form') {
      var r = E.build ? E.build() : { changes: E.fixed };
      if (r.error) return msg(r.error, 'bad');
      if (!r.changes.length) return msg('Nothing has changed yet.', 'bad');
      return preview(r.changes);
    }
    if (ctx.S.mode === 'demo') return msg('Demo data: nothing was saved. With your own workbook this would be written after a backup.', 'info');
    $('edGo').disabled = true; $('edBack').hidden = true; msg('Starting…', 'info');
    try {
      var out = await FMWrite.commit(FMAuth.graph, ctx.S.raw.meta, E.pending, function (t) { msg(t + '…', 'info'); });
      dlg.close(); E = null;
      toast('Saved. Backup copy: ' + out.backup + (out.tidy ? '' : ' (could not tidy old backups)'));
      await ctx.reload();
    } catch (e) { msg(e.message || String(e), 'bad'); $('edGo').disabled = false; setButtons(); }
  }
  /** Open the review step straight away (used by the inline plan editor). */
  function review(title, changes) { open({ title: title, body: '' }); preview(changes); }

  /* ---------- edits ---------- */
  function editPot(key) {
    var h = ctx.S.view.holdings.items.filter(function (x) { return x.key === key; })[0]; if (!h || !h.row) return toast('That balance can’t be edited here.');
    open({ title: 'Update ' + h.name, intro: 'Type the balance you see in the app. The date next to it is calculated by your workbook.', body: field('f1', 'Balance (£)', h.balance),
      build: function () { var n = num('f1'); if (n === null || isNaN(n)) return bad('Enter the balance as a number.'); if (n === h.balance) return { changes: [] };
        return { changes: [cell('Budget', 'D' + h.row, r2(n), h.balance, h.name + ' balance', gbp(h.balance), gbp(n))] }; } });
  }
  function editStmt(acct) {
    var v = ctx.S.view, P = v.period, col = { Checking: 'O', Monzo: 'P', Halifax: 'Q' }[acct]; if (!col) return;
    var cur = P.v['Close ' + acct]; cur = (typeof cur === 'number') ? cur : '';
    open({ title: acct + ' statement balance', intro: 'The closing balance on your bank statement for ' + P.label.replace(' - ', ' – ') + '. It is used to check the period reconciles. Leave it empty to remove it.', body: field('f1', 'Closing balance (£)', cur),
      build: function () { var n = num('f1'); if (isNaN(n)) return bad('Enter a number, or leave it empty.'); var nv = n === null ? '' : r2(n); if (nv === cur) return { changes: [] };
        return { changes: [cell('Budget', col + (133 + P.i), nv, cur, acct + ' statement balance, ' + P.short, money(cur), money(nv))] }; } });
  }
  function editGate() {
    var g = ctx.S.view.goals.gatehouse, a = g.accounts[0]; if (!a) return toast('No Gatehouse row found in the investment accounts table on your Goals sheet.');
    var raw = ctx.FM.objs(ctx.S.raw.invest)[a.row - 22] || {};
    open({ title: 'Update Gatehouse', intro: 'Type the balance now. Growth is worked out as the balance less everything you have paid in.',
      body: field('f1', 'Balance now (£)', a.value) + field('f2', 'As at', todayISO(), { type: 'date' }) + field('f3', 'Paid in (+) or taken out (−) since the last update (£)', 0, { hint: 'For example 300 for a deposit, or -200 for a withdrawal. Leave 0 if none.' }) + '<p class="sumline" id="gl"></p>',
      live: function () { var b = num('f1'), n = num('f3') || 0; $('gl').textContent = (b === null || isNaN(b) || isNaN(n)) ? '' : 'Paid in would be ' + gbp(a.contributed + n) + ', so growth so far is ' + gbp(b - (a.contributed + n)) + '.'; },
      build: function () {
        var b = num('f1'), n = num('f3') || 0, d = serial($('f2').value);
        if (b === null || isNaN(b) || isNaN(n)) return bad('Enter the balance and any deposit as numbers.'); if (!d) return bad('Choose the date.');
        var ch = [cell('Goals', 'F' + a.row, r2(b), a.value, 'Gatehouse balance', gbp(a.value), gbp(b))];
        if (n) ch.push(cell('Goals', 'E' + a.row, r2(a.contributed + n), a.contributed, 'Gatehouse paid in', gbp(a.contributed), gbp(a.contributed + n)));
        var od = raw['Last updated']; ch.push(cell('Goals', 'I' + a.row, d, od === undefined ? '' : od, 'Gatehouse last updated', od ? C.dmy(new Date(Math.round((od - 25569) * 86400000))) : 'empty', C.dmy(new Date(Math.round((d - 25569) * 86400000)))));
        return { changes: ch }; } });
  }
  function editBills() {
    var rows = ctx.FM.objs(ctx.S.raw.bills).filter(function (b) { return b['Bill']; });
    var body = '<div class="tw"><table class="plain"><thead><tr><th>Bill</th><th class="num">Planned (£)</th><th>Active</th></tr></thead><tbody>' + rows.map(function (b, i) {
      return '<tr><td>' + esc(b['Bill']) + '<span class="sm">' + esc(b['Paid from']) + '</span></td><td class="num"><input id="bp' + i + '" type="number" step="0.01" inputmode="decimal" value="' + esc(b['Planned amount']) + '" style="width:100px;text-align:right"></td><td><select id="ba' + i + '"><option' + (/^y/i.test(b['Active']) ? ' selected' : '') + '>Yes</option><option' + (/^y/i.test(b['Active']) ? '' : ' selected') + '>No</option></select></td></tr>';
    }).join('') + '</tbody></table></div>';
    open({ title: 'Edit fixed bills', intro: 'Change what a bill is planned at, or switch it off. New bills are added on the Budget sheet in Excel.', body: body,
      build: function () { var ch = [];
        for (var i = 0; i < rows.length; i++) { var b = rows[i], p = num('bp' + i), a = $('ba' + i).value, row = 87 + b._i;
          if (p === null || isNaN(p)) return bad('Check the planned amount for ' + b['Bill'] + '.');
          if (!ctx.FMWrite.same(p, b['Planned amount'])) ch.push(cell('Budget', 'E' + row, r2(p), b['Planned amount'], b['Bill'] + ' planned amount', money(+b['Planned amount']), gbp(p)));
          if (a !== (/^y/i.test(b['Active']) ? 'Yes' : 'No')) ch.push(cell('Budget', 'F' + row, a, b['Active'], b['Bill'] + ' active', String(b['Active'] || 'empty'), a)); }
        return { changes: ch }; } });
  }
  function editGoal(name) {
    var g = ctx.S.view.goals.items.filter(function (x) { return x.name === name; })[0]; if (!g) return;
    var custom = g.row >= 9, body = field('f1', 'Target (£)', g.target) + (g.monthlyRow ? field('f2', 'Monthly target (£)', g.monthly == null ? '' : g.monthly) : '') + (custom ? field('f3', 'Saved so far (£)', g.current) : '');
    open({ title: 'Edit ' + g.name, intro: 'The ring updates in your workbook as soon as you save.', body: body + '<div class="bigring" style="width:120px;margin-top:14px" id="gr"></div>',
      live: function () { var t = num('f1'), cur = custom ? num('f3') : g.current; if (t > 0 && !isNaN(cur)) { var p = Math.min(1, cur / t); $('gr').innerHTML = C.ring({ pct: p, color: 'var(--acc-checking)', label: 'Progress', tip: [g.name, C.pct(p)] }) + '<b style="font-size:22px">' + C.pct(p) + '</b>'; } },
      build: function () { var t = num('f1'), ch = []; if (t === null || isNaN(t) || t < 0) return bad('Enter the target as a number.');
        if (!ctx.FMWrite.same(t, g.target)) ch.push(cell('Goals', 'C' + g.row, r2(t), g.target, g.name + ' target', gbp(g.target), gbp(t)));
        if (g.monthlyRow) { var m = num('f2'); if (isNaN(m)) return bad('Enter the monthly target as a number, or leave it empty.'); var mv = m === null ? '' : r2(m), mo = g.monthly == null ? '' : g.monthly; if (!ctx.FMWrite.same(mv, mo)) ch.push(cell('Goals', 'C' + g.monthlyRow, mv, mo, g.name + ' monthly target', money(mo), money(mv))); }
        if (custom) { var c = num('f3'); if (c === null || isNaN(c)) return bad('Enter the amount saved so far.'); if (!ctx.FMWrite.same(c, g.current)) ch.push(cell('Goals', 'D' + g.row, r2(c), g.current, g.name + ' saved so far', gbp(g.current), gbp(c))); }
        return { changes: ch }; } });
  }
  function newGoal() {
    var row = ctx.S.view.goals.freeGoalRow; if (!row) return toast('Your Goals sheet has no free goal rows. Clear one in Excel first.');
    open({ title: 'Add a goal', intro: 'This adds a goal you type the balance for. It counts towards the combined total.', body: field('f1', 'Goal name', '', { type: 'text' }) + field('f2', 'Target (£)', '') + field('f3', 'Saved so far (£)', 0),
      build: function () { var nm = $('f1').value.trim(), t = num('f2'), c = num('f3') || 0; if (!nm) return bad('Give the goal a name.'); if (t === null || isNaN(t) || t <= 0 || isNaN(c)) return bad('Enter a target above zero and the amount saved so far.');
        return { changes: [{ sheet: 'Goals', address: 'B' + row + ':D' + row, values: [[nm, r2(t), r2(c)]], before: [['', '', '']], label: 'New goal “' + nm + '”', show: ['empty', gbp(c) + ' of ' + gbp(t)] }] }; } });
  }
  function editRules() {
    var S = ctx.S, st = S.model.settings, cfg = S.model.cfg, hasSheet = !!S.raw.appCfg;
    open({ title: 'Budget rules', intro: 'The first four are your workbook’s settings. The rest live on a small “App Settings” sheet, so your phone and laptop use the same values.',
      body: field('f1', 'Monzo allowance (£)', st.monzoAllow) + field('f2', 'Monzo amber limit (£)', st.monzoAmber) + field('f3', 'Savings green from (£)', st.savGreen) + field('f4', 'Savings amber from (£)', st.savAmber) +
        field('f5', 'Halifax cap (£)', cfg.halifaxCap, { step: '1' }) + field('f6', 'Cap check starts on', cfg.capStart, { type: 'date' }) + field('f7', 'Gatehouse yearly rate (%)', +(cfg.gatehouseRate * 100).toFixed(3), { step: '0.05' }) + field('f8', 'Planned monthly transfer to Gatehouse (£)', cfg.gatehouseMonthly, { step: '10' }),
      build: function () {
        var v = [1, 2, 3, 4, 5, 7, 8].map(function (i) { return num('f' + i); }), d = serial($('f6').value);
        if (v.some(function (x) { return x === null || isNaN(x) || x < 0; }) || !d) return bad('Every box needs a number (and a date for the cap check).');
        var ch = [], nm = [['setMonzoAllow', 'Monzo allowance', st.monzoAllow, v[0]], ['setMonzoAmber', 'Monzo amber limit', st.monzoAmber, v[1]], ['setSavGreen', 'Savings green from', st.savGreen, v[2]], ['setSavAmber', 'Savings amber from', st.savAmber, v[3]]];
        nm.forEach(function (x) { if (!ctx.FMWrite.same(x[2], x[3])) ch.push({ name: x[0], values: [[r2(x[3])]], before: [[x[2]]], label: x[1], show: [gbp(x[2]), gbp(x[3])] }); });
        var app = [['Halifax cap', cfg.halifaxCap, r2(v[4]), gbp], ['Cap check starts', serial(cfg.capStart), d, function (n) { return C.dmy(new Date(Math.round((n - 25569) * 86400000))); }], ['Gatehouse yearly rate', cfg.gatehouseRate, r2(v[5]) / 100, function (n) { return (n * 100).toFixed(2).replace(/\.?0+$/, '') + '%'; }], ['Planned monthly transfer to Gatehouse', cfg.gatehouseMonthly, r2(v[6]), gbp]];
        var anyApp = app.some(function (x) { return !ctx.FMWrite.same(x[1], x[2]); });
        if (anyApp && !hasSheet) {
          ch.push({ ensureSheet: 'App Settings', header: ['Setting', 'Value', 'Note'], label: 'App Settings sheet' });
          ch.push({ sheet: 'App Settings', address: 'A2:C5', values: app.map(function (x, i) { return [x[0], x[2], ['Flag Halifax when it closes above this twice in a row', 'The check counts period closes from this date', 'Used for the Gatehouse projection', 'Used for the Gatehouse projection'][i]]; }), allowMissing: true, label: 'App settings', show: ['not set', app.map(function (x) { return x[0] + ' ' + x[3](x[2]); }).join(', ')] });
        } else if (anyApp) app.forEach(function (x, i) { if (!ctx.FMWrite.same(x[1], x[2])) ch.push({ sheet: 'App Settings', address: 'B' + (2 + i), values: [[x[2]]], before: [[x[1]]], label: x[0], show: [x[3](x[1]), x[3](x[2])] }); });
        return { changes: ch }; } });
  }
  function addUnexp() {
    var n = ctx.S.raw.unexpected.rows.length, row = 7 + n; if (row > 206) return toast('The Unexpected Costs table is full. Clear old rows in Excel first.');
    open({ title: 'Add an unexpected cost', intro: 'Use this for a cost or transfer that needs explaining. Your workbook then looks for the matching bank row.',
      body: field('f1', 'Date', todayISO(), { type: 'date' }) + field('f2', 'Description', '', { type: 'text' }) + field('f3', 'Amount (£)', '') + select('f4', 'Account', ['Checking', 'Monzo', 'Halifax'], 'Checking') + select('f5', 'Reason', REASONS, 'Other') + field('f6', 'Notes (optional)', '', { type: 'text' }),
      build: function () { var d = serial($('f1').value), ds = $('f2').value.trim(), a = num('f3'); if (!d || !ds) return bad('Add a date and a description.'); if (a === null || isNaN(a) || a === 0) return bad('Enter the amount as a number.');
        var acct = $('f4').value, why = $('f5').value;
        return { changes: [{ sheet: 'Unexpected Costs', address: 'A' + row + ':F' + row, values: [[d, ds, r2(a), acct, why, $('f6').value.trim()]], before: [['', '', '', '', '', '']], label: 'New unexpected cost “' + ds + '”', show: ['empty', gbp(a) + ' · ' + acct + ' · ' + why] }] }; } });
  }
  function reviewUnexp(row, action) {
    var u = ctx.S.view.unexpected.filter(function (x) { return x.row === row; })[0]; if (!u) return;
    var val = action === 'confirm' ? 'Confirm match' : 'Not in statement';
    review((action === 'confirm' ? 'Confirm match for ' : 'Mark not in statement: ') + u.desc, [cell('Unexpected Costs', 'G' + row, val, '', u.desc + ': manual match', 'automatic', val)]);
  }

  /* ---------- the plan editor on the Budget tab ---------- */
  function planHtml(v) {
    var P = v.period, r = P.v;
    function n(k) { return typeof r[k] === 'number' ? r[k] : ''; }
    return '<section class="card" id="plan"><h2>Plan this period</h2><p class="sub">How ' + esc(P.label.replace(' - ', ' – ')) + ' take-home pay is split. The chart moves as you type, and nothing is saved until you review and confirm.</p>' +
      '<div class="pe"><div class="pe-f">' +
      field('pe0', 'Take-home pay (£)', n('Take-home pay')) + field('pe1', 'To Checking (£)', n('Plan Checking')) + field('pe2', 'To Monzo (£)', n('Plan Monzo')) + field('pe3', 'To Halifax (£)', n('Plan Halifax')) + field('pe4', 'Monzo allowance (£)', n('Monzo allowance'), { hint: 'What you allow yourself to spend from Monzo this period.' }) +
      '</div><div class="pe-c"><div class="donut-wrap" id="peD"></div><div id="peU" class="pe-u"></div><ul class="rows" id="peL"></ul></div></div>' +
      '<div class="row left"><button class="btn primary" id="peGo">Review changes</button><button class="btn" id="peReset">Reset</button></div></section>';
  }
  var PLAN = [['pe1', 'Checking', 'var(--acc-checking)', 'Plan Checking', 'H'], ['pe2', 'Monzo', 'var(--acc-monzo)', 'Plan Monzo', 'I'], ['pe3', 'Halifax', 'var(--acc-halifax)', 'Plan Halifax', 'J']];
  function wirePlan() {
    var box = $('plan'); if (!box) return;
    var v = ctx.S.view, r = v.period.v;
    function paint() {
      var take = num('pe0'), items = PLAN.map(function (p) { var x = num(p[0]); return { name: p[1], value: x > 0 ? x : 0, color: p[2] }; });
      var sum = items.reduce(function (s, i) { return s + i.value; }, 0), un = take == null || isNaN(take) ? null : r2(take - sum);
      $('peD').innerHTML = C.donut({ items: items, label: 'Planned split of pay' }) + '<div class="donut-center"><b>' + (take > 0 ? C.gbp0(take) : '–') + '</b><span>take-home</span></div>';
      $('peU').innerHTML = un === null ? '' : (Math.abs(un) < 0.005 ? '<span class="pill ok" data-i="✓">Fully allocated</span>' : un > 0 ? '<span class="pill warn" data-i="▲">' + gbp(un) + ' not allocated</span>' : '<span class="pill bad" data-i="✕">Over-allocated by ' + gbp(-un) + '</span>');
      $('peL').innerHTML = items.map(function (i) { return '<li><span class="dot" style="background:' + i.color + '"></span><span>' + i.name + '</span><span class="amt">' + gbp(i.value) + '</span></li>'; }).join('');
    }
    box.oninput = paint; paint();
    $('peReset').onclick = function () { [['pe0', 'Take-home pay'], ['pe1', 'Plan Checking'], ['pe2', 'Plan Monzo'], ['pe3', 'Plan Halifax'], ['pe4', 'Monzo allowance']].forEach(function (k) { $(k[0]).value = typeof r[k[1]] === 'number' ? r[k[1]] : ''; }); paint(); };
    $('peGo').onclick = function () {
      var row = 133 + v.period.i, spec = [['pe0', 'Take-home pay', 'G', 'Take-home pay'], ['pe1', 'To Checking', 'H', 'Plan Checking'], ['pe2', 'To Monzo', 'I', 'Plan Monzo'], ['pe3', 'To Halifax', 'J', 'Plan Halifax'], ['pe4', 'Monzo allowance', 'K', 'Monzo allowance']], ch = [];
      for (var i = 0; i < spec.length; i++) {
        var nv = num(spec[i][0]), old = typeof r[spec[i][3]] === 'number' ? r[spec[i][3]] : '';
        if (isNaN(nv) || (nv !== null && nv < 0)) return toast('Check the ' + spec[i][1].toLowerCase() + ' box. It needs a number.');
        var val = nv === null ? '' : r2(nv); if (ctx.FMWrite.same(val, old)) continue;
        ch.push(cell('Budget', spec[i][2] + row, val, old, spec[i][1] + ', ' + v.period.short, money(old), money(val)));
      }
      if (!ch.length) return toast('Nothing has changed yet.');
      review('Save plan for ' + v.period.short, ch);
    };
  }

  /* ---------- wiring ---------- */
  function init(c) {
    ctx = c; dlg = $('editor');
    $('edGo').onclick = go;
    $('edBack').onclick = function () { stage = 'form'; $('edPreview').innerHTML = ''; msg(''); setButtons(); };
    $('edCancel').onclick = function () { dlg.close(); E = null; };
    dlg.addEventListener('cancel', function () { E = null; });
    document.addEventListener('click', function (e) {
      var b = e.target.closest && e.target.closest('[data-edit]'); if (!b) return;
      e.preventDefault(); e.stopPropagation();
      var a = b.getAttribute('data-edit'), i = a.indexOf(':'), k = i < 0 ? a : a.slice(0, i), arg = i < 0 ? '' : a.slice(i + 1);
      ({ pot: editPot, stmt: editStmt, gate: editGate, bills: editBills, goal: editGoal, goalnew: newGoal, rules: editRules, unexp: addUnexp,
        unxc: function (x) { reviewUnexp(+x, 'confirm'); }, unxr: function (x) { reviewUnexp(+x, 'reject'); } }[k] || function () {})(arg);
    }, true);
  }
  root.FMEdit = { init: init, planHtml: planHtml, wirePlan: wirePlan, openRules: editRules };
})(window);
