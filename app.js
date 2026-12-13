/**
 * app.js – turns the model into the dashboard and wires up the controls.
 * Read-only in v1: it never writes to your workbook.
 */
(function () {
  'use strict';
  var C = FMCharts, esc = C.esc, gbp = C.gbp, gbp0 = C.gbp0, pct = C.pct;
  var $ = function (id) { return document.getElementById(id); };
  var app = $('app');
  var S = { raw: null, model: null, idx: 0, view: null, mode: 'live', loadedAt: null, tx: { acct: 'All', kind: 'All', q: '', limit: 30 } };
  var ACCT_VAR = { Checking: 'var(--acc-checking)', Monzo: 'var(--acc-monzo)', Halifax: 'var(--acc-halifax)', Gatehouse: 'var(--acc-gatehouse)' };
  var CAT_VARS = ['var(--cat-1)', 'var(--cat-2)', 'var(--cat-3)', 'var(--cat-4)', 'var(--cat-5)'];
  var ICON = { ok: '✓', warn: '▲', bad: '✕', pending: '…', info: 'i' };

  function pill(level, text) { return '<span class="pill ' + level + '" data-i="' + ICON[level] + '">' + esc(text) + '</span>'; }
  function periodName(p) { return p.label.replace(' - ', ' – '); }

  /* ================= screens ================= */
  function gate(msg, canSign) {
    $('bar').hidden = true;
    app.innerHTML = '<section class="gate"><h1>Payday</h1><p>' + esc(msg || 'Your money, by payday period. It reads your own Excel workbook on OneDrive and keeps nothing on a server.') + '</p>' +
      '<div class="row">' + (canSign ? '<button class="btn primary" id="signin">Sign in with Microsoft</button>' : '') +
      '<button class="btn" id="demo">Explore with demo data</button><button class="btn" id="conn">Connection settings</button></div></section>';
    if (canSign) $('signin').onclick = function () { FMAuth.signIn(); };
    $('demo').onclick = function () { start('demo'); };
    $('conn').onclick = openSettings;
  }
  function loading(text) {
    app.innerHTML = '<div class="skeleton" style="height:340px"></div><div class="grid"><div class="skeleton c4"></div><div class="skeleton c4"></div><div class="skeleton c4"></div></div>' +
      '<p class="faint" role="status">' + esc(text || 'Loading…') + '</p>';
  }
  function fail(e) {
    $('bar').hidden = true;
    app.innerHTML = '<section class="err"><h2>Couldn’t read your workbook</h2><p>' + esc(e && e.message ? e.message : String(e)) + '</p>' +
      '<div class="row" style="display:flex;gap:10px;margin-top:14px;flex-wrap:wrap"><button class="btn primary" id="retry">Try again</button><button class="btn" id="demo2">Use demo data</button><button class="btn" id="conn2">Connection settings</button></div></section>';
    $('retry').onclick = function () { start(S.mode); }; $('demo2').onclick = function () { start('demo'); }; $('conn2').onclick = openSettings;
  }

  /* ================= load ================= */
  async function start(mode) {
    S.mode = mode; loading(mode === 'demo' ? 'Building the demo…' : 'Signing in…');
    try {
      var raw;
      if (mode === 'demo') raw = FMDemo.make(new Date());
      else {
        if (!window.msal) throw new Error('The Microsoft sign-in library did not load. Check your connection and refresh.');
        if (!FMAuth.who()) { var ok = await FMAuth.init(); if (!ok) return gate(null, true); }
        raw = await FMWorkbook.load(FMAuth.graph, FMConfig.workbookPath(), function (t) { loading(t + '…'); });
      }
      ingest(raw);
    } catch (e) { fail(e); }
  }
  function ingest(raw) {
    S.raw = raw; S.loadedAt = new Date(); S.model = FM.build(raw, FMConfig.app()); S.idx = S.model.currentIndex;
    $('bar').hidden = false; $('fileName').textContent = (raw.meta && raw.meta.demo) ? 'demo data' : '';
    fillPeriods(); render();
  }
  function fillPeriods() {
    var m = S.model;
    $('period').innerHTML = m.periods.map(function (p, i) {
      var tag = p.state === 'CURRENT' ? ' · now' : (p.state === 'FUTURE' ? ' · planned' : '');
      return '<option value="' + i + '">' + esc(periodName(p) + tag) + '</option>';
    }).join('');
  }
  function select(i) {
    i = Math.max(0, Math.min(S.model.periods.length - 1, i)); S.idx = i; S.tx.limit = 30; render(); window.scrollTo({ top: 0 });
  }

  /* ================= render ================= */
  function render() {
    var v = S.view = FM.view(S.model, S.idx), m = S.model;
    $('period').value = String(S.idx); $('prev').disabled = S.idx <= 0; $('next').disabled = S.idx >= m.periods.length - 1;
    var cap = S.raw.meta && S.raw.meta.capacity;
    if (cap) Object.keys(cap).forEach(function (k) { if (cap[k].cap && cap[k].used / cap[k].cap >= 0.8) v.alerts.unshift({ level: 'warn', text: k + ' sheet is ' + Math.round(cap[k].used / cap[k].cap * 100) + '% full (' + cap[k].used + ' of ' + cap[k].cap + ' rows). Extend the table in Excel before it fills.' }); });
    if (v.alerts.length > 1) v.alerts = v.alerts.filter(function (a) { return a.level !== 'ok'; });
    function page() {
      C.CW.i = 0;
      return hero(v) + '<div class="grid">' + v.accounts.map(acctCard).join('') + '</div>' +
      '<div class="grid">' + paySplit(v) + categories(v) + alertsCard(v) + '</div>' +
      '<div class="grid">' + burnCard(v) + largestCard(v) + '</div>' +
      goalsCard(v) +
      '<div class="grid">' + trendCards(v) + '</div>' +
      txCard(v) +
      '<div class="foot"><span>' + esc(S.raw.meta && S.raw.meta.demo ? 'Demo data, nothing is real.' : 'Read from ' + (S.raw.meta && S.raw.meta.file || 'your workbook') + ' at ' + S.loadedAt.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }) + (S.raw.meta && S.raw.meta.ms ? ' in ' + (S.raw.meta.ms / 1000).toFixed(1) + 's' : '')) + '</span>' +
      '<span>' + (S.mode === 'demo' ? '<button id="exitDemo">Leave demo</button>' : '<button id="signout">Sign out' + (FMAuth.who() ? ' (' + esc(FMAuth.who()) + ')' : '') + '</button>') + '</span></div>';
    }
    C.CW.w = []; app.innerHTML = page();
    C.CW.w = Array.prototype.map.call(app.querySelectorAll('svg.chart'), function (e) { return e.getBoundingClientRect().width || 0; });
    app.innerHTML = page();
    wire();
  }
  var rzT, rzW = window.innerWidth;
  window.addEventListener('resize', function () { clearTimeout(rzT); rzT = setTimeout(function () { if (S.model && S.raw && window.innerWidth !== rzW) { rzW = window.innerWidth; render(); } }, 250); });

  /* ---------- hero: the pace dial ---------- */
  function monzoPill(m) { return m.status === 'GREEN' ? pill('ok', 'Within allowance') : m.status === 'AMBER' ? pill('warn', 'Over allowance, under limit') : pill('bad', 'Over the limit'); }
  function hero(v) {
    var m = v.monzo, p = v.pace, P = v.period, st = P.state;
    var centerBig = m.status === 'GREEN' ? gbp0(Math.max(0, m.remaining)) : gbp0(m.over), centerLab = m.status === 'GREEN' ? 'left of ' + gbp0(m.allowance) : 'over the ' + gbp0(m.allowance) + ' allowance';
    var verdict, line;
    if (st === 'FUTURE') { verdict = 'This period hasn’t started.'; line = 'Planned allowance ' + gbp0(m.allowance) + '.'; }
    else if (st !== 'CURRENT') { verdict = m.status === 'GREEN' ? 'Closed within the allowance.' : (m.status === 'AMBER' ? 'Closed slightly over the allowance.' : 'Closed over the limit.'); line = 'Spent ' + gbp(m.spent) + ' of ' + gbp0(m.allowance) + '.'; }
    else {
      verdict = m.status === 'RED' ? 'You’re ' + gbp0(m.over) + ' over your limit.' : m.status === 'AMBER' ? 'Over the allowance, still under the limit.' :
        p.verdict === 'fast' ? 'Spending is ahead of the calendar.' : p.verdict === 'slow' ? 'You’re spending slower than the calendar.' : 'Right on pace.';
      line = pct(p.spendPct) + ' of the allowance used, ' + pct(p.timePct) + ' of the period gone (day ' + p.elapsed + ' of ' + p.total + ').';
    }
    var sv = v.savings, svLevel = { GREEN: 'ok', AMBER: 'warn', RED: 'bad', PENDING: 'pending' }[sv.status];
    var svLabel = { GREEN: 'Target met', AMBER: 'Close to target', RED: 'Below target', PENDING: 'Waiting for Halifax statement' }[sv.status];
    var svNote = sv.pending ? (sv.soFar != null ? gbp(sv.soFar) + ' has gone into Halifax so far. The result is confirmed once Halifax is reconciled.' : 'Confirmed once Halifax is reconciled.') : 'Halifax grew by ' + gbp(sv.increase) + ' against the ' + gbp0(sv.target) + ' target.';
    var inc = v.income, alloc = /OVER/i.test(inc.status) ? pill('bad', 'Over-allocated') : (inc.unallocated && Math.abs(inc.unallocated) > 0.005 ? pill('warn', gbp(inc.unallocated) + ' unallocated') : pill('ok', 'Fully allocated'));
    return '<section class="card hero" aria-label="Spending pace">' +
      '<div><div class="dial-wrap">' + C.dial({ timePct: p.timePct, spendPct: p.spendPct, status: m.status, showNotch: st === 'CURRENT', label: 'Pace dial: ' + pct(p.spendPct) + ' of allowance used, ' + pct(p.timePct) + ' of period elapsed',
        timeText: 'Day ' + p.elapsed + ' of ' + p.total, spendText: gbp(m.spent) + ' of ' + gbp0(m.allowance) + ' (' + pct(p.spendPct) + ')' }) +
      '<div class="dial-center"><span class="big">' + centerBig + '</span><span class="lab">' + esc(centerLab) + '</span></div></div>' +
      '<div class="legend"><span><i style="background:' + (m.status === 'GREEN' ? 'var(--ok)' : m.status === 'AMBER' ? 'var(--warn)' : 'var(--bad)') + '"></i>Allowance spent</span><span><i style="background:var(--ink-faint)"></i>Time gone</span>' + (st === 'CURRENT' ? '<span><i style="background:var(--ink);width:3px;height:12px;border-radius:2px"></i>Even pace</span>' : '') + '</div></div>' +
      '<div class="facts"><div><p class="verdict">' + esc(verdict) + '</p><p class="muted">' + esc(line) + '</p><p style="margin-top:10px">' + monzoPill(m) + '</p></div>' +
      '<div class="fact"><span class="k">Safe to spend a day</span><span class="v">' + (st === 'CURRENT' ? gbp(m.safeDaily) : '–') + '</span><span class="n">' + (st === 'CURRENT' ? 'Remaining allowance over the ' + p.remaining + ' days left, including today.' : 'Shown for the current period.') + '</span></div>' +
      '<div class="fact"><span class="k">Personal spending</span><span class="v">' + gbp(m.spent) + '</span><span class="n">Averaging ' + gbp(m.avgDaily) + ' a day' + (st === 'CURRENT' ? ', heading for ' + gbp0(m.projected) : '') + '. Bank debits of ' + gbp(m.gross) + ' include ' + gbp(m.potMoves) + ' moved to pots.</span></div>' +
      '<div class="fact"><span class="k">Take-home pay</span><span class="v">' + gbp(inc.takeHome) + '</span><span class="n">' + (inc.payday ? 'Paid ' + C.dmy(inc.payday) + '. ' : '') + alloc + '</span></div>' +
      '<div class="fact"><span class="k">Savings this period</span><span class="v">' + pill(svLevel, svLabel) + '</span><span class="n">' + esc(svNote) + '</span></div></div></section>';
  }

  /* ---------- accounts ---------- */
  function acctCard(a) {
    var closed = S.view.period.state !== 'CURRENT' && S.view.period.state !== 'FUTURE', pill_;
    if (a.state === 'ok') pill_ = pill('ok', 'Reconciled');
    else if (a.state === 'bad') pill_ = pill('bad', 'Out by ' + gbp(Math.abs(a.diff || 0)));
    else if (a.state === 'warn') pill_ = pill('warn', a.reviewRows ? a.reviewRows + ' to review' : 'Needs review');
    else pill_ = pill('pending', closed ? 'Not reconciled' : 'Period in progress');
    var bal = a.latest != null ? a.latest : a.expected;
    return '<section class="card acct c4"><div class="top"><span class="dot" style="background:' + ACCT_VAR[a.name] + '"></span><span class="nm">' + a.name + '</span><span class="role">' + a.role + '</span></div>' +
      '<div class="bal">' + gbp(bal) + '</div><div class="asat">' + (a.asAt ? 'as at ' + C.dmy(a.asAt) : '') + (a.source ? ' · ' + esc(a.source.split(' (')[0].toLowerCase()) : '') + '</div>' +
      '<dl class="kv"><dt>Opening</dt><dd>' + gbp(a.opening) + '</dd><dt>Expected at close</dt><dd>' + gbp(a.expected) + '</dd><dt>Bank statement</dt><dd>' + (a.actual != null ? gbp(a.actual) : 'not added') + '</dd><dt>Difference</dt><dd>' + (a.diff != null ? gbp(a.diff) : '–') + '</dd></dl>' +
      '<div class="st">' + pill_ + '</div></section>';
  }

  /* ---------- pay split ---------- */
  function paySplit(v) {
    var items = v.accounts.map(function (a) { return { name: a.name, value: a.planned || 0, color: ACCT_VAR[a.name], funded: a.funded, planned: a.planned, fs: a.fundStatus }; });
    var rows = items.map(function (i) {
      var diff = i.funded != null && i.planned != null ? i.funded - i.planned : null;
      var txt = diff == null ? '' : (Math.abs(diff) < 0.005 ? 'Funded' : (diff > 0 ? gbp(diff) + ' above plan' : gbp(-diff) + ' still to move'));
      return '<li><span class="dot" style="background:' + i.color + '"></span><span>' + i.name + '<span class="faint"> ' + esc(txt) + '</span></span><span class="amt">' + gbp(i.planned) + '</span></li>';
    }).join('');
    return '<section class="card c4"><h2>Where the pay goes</h2><p class="sub">Your plan for ' + gbp(v.income.takeHome) + ' take-home, and what has actually moved in.</p>' +
      '<div class="split"><div class="donut-wrap">' + C.donut({ items: items, label: 'Planned split of pay' }) + '<div class="donut-center"><b>' + gbp0(v.income.takeHome) + '</b><span>take-home</span></div></div><ul class="rows">' + rows + '</ul></div></section>';
  }

  /* ---------- categories ---------- */
  function categories(v) {
    var cats = v.categories;
    if (!cats.length) return '<section class="card c4"><h2>Where spending went</h2><p class="sub">Personal Monzo spending by category.</p><div class="empty">No personal spending recorded for this period yet.</div></section>';
    var items = cats.map(function (c, i) { return { name: c.name, value: c.amount, color: c.name === 'Other' && c.merged ? 'var(--cat-other)' : CAT_VARS[i % 5] }; });
    var rows = items.map(function (i, k) { return '<li><span class="dot" style="background:' + i.color + '"></span><span>' + esc(i.name) + '</span><span class="amt">' + gbp(i.value) + ' <span class="share">' + pct(cats[k].pct) + '</span></span></li>'; }).join('');
    return '<section class="card c4"><h2>Where spending went</h2><p class="sub">Personal Monzo spending by category, after refunds.</p>' +
      '<div class="split"><div class="donut-wrap">' + C.donut({ items: items, label: 'Spending by category' }) + '<div class="donut-center"><b>' + gbp0(v.categoryTotal) + '</b><span>spent</span></div></div><ul class="rows">' + rows + '</ul></div></section>';
  }

  function alertsCard(v) {
    return '<section class="card c4"><h2>What needs attention</h2><p class="sub">Checks run on every refresh.</p><ul class="alerts">' +
      v.alerts.map(function (a) { return '<li>' + pill(a.level, { ok: 'Clear', warn: 'Check', bad: 'Fix', info: 'Note', pending: 'Wait' }[a.level]) + '<span>' + esc(a.text) + '</span></li>'; }).join('') + '</ul></section>';
  }

  /* ---------- through the period ---------- */
  function burnCard(v) {
    var b = v.burn, st = v.period.state;
    var body = st === 'FUTURE' ? '<div class="empty">This period hasn’t started.</div>' : C.burn({ cum: b.cum, total: b.total, allowance: b.allowance, amber: b.amber, label: 'Cumulative personal spending through the period', color: 'var(--acc-monzo)' });
    return '<section class="card c7"><h2>Spending through the period</h2><p class="sub">The line is what you have spent so far. The dotted diagonal is an even pace to the allowance.</p>' + body + '</section>';
  }
  function largestCard(v) {
    var li = v.largest.map(function (l) { return '<li><span>' + esc(l.desc) + '</span><span class="a">' + gbp(l.amount) + '</span><span class="s">' + C.dm(l.date) + ' · ' + esc(l.category || 'Other') + '</span></li>'; }).join('');
    return '<section class="card c5"><h2>Largest purchases</h2><p class="sub">Personal spending only. Transfers and bills are left out.</p>' + (li ? '<ul class="big-list">' + li + '</ul>' : '<div class="empty">Nothing yet.</div>') + '</section>';
  }

  /* ---------- goals ---------- */
  function goalsCard(v) {
    var G = v.goals, cap = v.cap, cfg = S.model.cfg;
    var colorOf = { halifax: 'var(--acc-halifax)', gatehouse: 'var(--acc-gatehouse)', invest: 'var(--acc-invest)', other: 'var(--acc-other)' };
    var rings = G.items.map(function (g) {
      return '<div class="goal"><div class="rw">' + C.ring({ pct: g.pct, color: colorOf[g.color], label: g.name + ' progress ' + pct(g.pct), tip: [g.name, gbp(g.current) + ' of ' + gbp0(g.target), g.remaining ? gbp(g.remaining) + ' to go' : 'Target reached'] }) + '<b>' + pct(g.pct) + '</b></div>' +
        '<div class="t">' + esc(g.name) + '</div><div class="a">' + gbp0(g.current) + ' of ' + gbp0(g.target) + '</div>' +
        '<span class="tag">' + (g.over ? gbp0(g.over) + ' above target · ' : '') + esc(g.source) + '</span></div>';
    }).join('');
    var comb = '<div class="goal combined"><div class="rw">' + C.ring({ pct: G.combined.pct, color: 'var(--acc-checking)', label: 'Combined progress ' + pct(G.combined.pct), tip: ['All goals', gbp(G.combined.current) + ' of ' + gbp0(G.combined.target), gbp(G.combined.remaining) + ' to go'] }) + '<b>' + pct(G.combined.pct) + '</b></div><div class="t">All goals</div><div class="a">' + gbp0(G.combined.current) + ' of ' + gbp0(G.combined.target) + '</div><span class="tag">Overshoot on one goal is not counted</span></div>';
    var capLine;
    if (cap.flagged) capLine = pill('bad', 'Cap breached') + '<span>Halifax has closed above the ' + gbp0(cap.cap) + ' cap for ' + cap.consecutive + ' periods in a row. Move ' + gbp(cap.over) + ' out, for example to Gatehouse.</span>';
    else if (cap.over > 0) capLine = pill(cap.counting ? 'warn' : 'info', cap.counting ? 'Over the cap' : 'Over the cap, not counted yet') + '<span>Halifax holds ' + gbp(cap.balance) + ', which is ' + gbp(cap.over) + ' over the ' + gbp0(cap.cap) + ' cap. ' + (cap.counting ? 'It is flagged if it closes over for two periods running.' : 'The two-period check starts on ' + cap.startLabel + '.') + '</span>';
    else capLine = pill('ok', 'Under the cap') + '<span>Halifax holds ' + gbp(cap.balance) + ', ' + gbp(cap.cap - cap.balance) + ' under its ' + gbp0(cap.cap) + ' cap.</span>';
    var gh = G.gatehouse, ghText;
    if (gh.monthsToGoal === 0) ghText = 'Goal reached.';
    else if (gh.monthsToGoal) ghText = 'At ' + (gh.rate * 100).toFixed(2).replace(/\.?0+$/, '') + '% a year' + (gh.monthly ? ' with ' + gbp0(gh.monthly) + ' a month' : '') + ', the ' + gbp0(gh.goalTarget) + ' goal is about ' + gh.monthsToGoal + ' months away.';
    else ghText = 'Not reached within three years at ' + (gh.rate * 100).toFixed(2).replace(/\.?0+$/, '') + '% a year' + (gh.monthly ? ' with ' + gbp0(gh.monthly) + ' a month' : '') + '. Set a planned monthly transfer in Settings to see the date.';
    return '<section class="card"><h2>Goals</h2><p class="sub">Savings follows Halifax, the car fund follows Gatehouse, and investments are typed into your workbook.</p><div class="goalrow">' + rings + comb + '</div>' +
      '<div class="note-strip">' + capLine + '</div>' +
      '<div style="margin-top:22px"><h2 style="font-size:16px">Gatehouse</h2><p class="sub">' + gbp(gh.balance) + ' held' + (gh.contributed ? ', of which ' + gbp(gh.contributed) + ' was paid in, so growth so far is ' + gbp(gh.growth) : '') + '. ' + esc(ghText) + '</p>' +
      C.projection({ values: gh.projection, goal: gh.goalTarget, label: 'Projected Gatehouse balance over three years' }) + '</div></section>';
  }

  /* ---------- trends ---------- */
  function trendCards(v) {
    var T = v.trend, set = S.model.settings, onlyOne = T.length < 2;
    var hint = onlyOne ? '<p class="faint" style="margin-top:8px;font-size:13px">History builds up as each payday period closes.</p>' : '';
    var key = '<div class="chart-key"><span><i style="background:var(--ok)"></i>Within allowance</span><span><i style="background:var(--warn)"></i>Over, under the limit</span><span><i style="background:var(--bad)"></i>Over the limit</span></div>';
    var s1 = '<section class="card c6"><h2>Monzo spending by period</h2><p class="sub">Each bar is a period’s personal spending. The dashed line is the allowance, the dotted line the limit.</p>' +
      C.spendBars({ data: T.map(function (t) { return { label: t.label, spent: t.spent, allowance: t.allowance, status: t.status, current: t.current }; }), allowance: set.monzoAllow, amber: set.monzoAmber, label: 'Personal Monzo spending per payday period' }) + key + hint + '</section>';
    var s2 = '<section class="card c6"><h2>Over or under your Monzo allocation</h2><p class="sub">How far each closed period landed from the amount you planned to put into Monzo.</p>' +
      (T.filter(function (t) { return !t.current; }).length ? C.varianceBars({ data: T.filter(function (t) { return !t.current; }).map(function (t) { return { label: t.label, diff: Math.round((t.spent - t.planMonzo) * 100) / 100, plan: t.planMonzo, spent: t.spent, current: t.current }; }), label: 'Spending compared with the planned Monzo allocation' }) : '<div class="empty">Shows once a period has closed.</div>') +
      '<div class="chart-key"><span><i style="background:var(--ok)"></i>Under allocation</span><span><i style="background:var(--bad)"></i>Over allocation</span></div>' + hint + '</section>';
    var s3 = '<section class="card c12"><h2>Savings into Halifax by period</h2><p class="sub">Money moved into Halifax each period against the ' + gbp0(set.savGreen) + ' target. The workbook confirms the result once Halifax is reconciled; until then bars are grey.</p>' +
      C.savingsBars({ data: T.map(function (t) { return { label: t.label, saved: t.savedIn, status: /GREEN|AMBER|RED/.test(t.savingsStatus) ? t.savingsStatus : 'PENDING', current: t.current }; }), target: set.savGreen, label: 'Money moved into Halifax per period' }) +
      '<div class="chart-key"><span><i style="background:var(--ok)"></i>Target met</span><span><i style="background:var(--warn)"></i>Close</span><span><i style="background:var(--bad)"></i>Below</span><span><i style="background:var(--ink-faint)"></i>Waiting for statement</span></div></section>';
    return s1 + s2 + s3;
  }

  /* ---------- transactions ---------- */
  var KINDS = [['All', 'Everything'], ['spend', 'Personal spending'], ['xfer', 'Transfers'], ['bill', 'Bills'], ['review', 'Needs review']];
  function matchKind(r, k) {
    if (k === 'spend') return r.type === 'Personal spending';
    if (k === 'xfer') return /transfer/i.test(r.type) || !!r.transfer;
    if (k === 'bill') return /bill|fixed/i.test(r.type);
    if (k === 'review') return !!r.review && r.review !== 'None';
    return true;
  }
  function txCard(v) {
    return '<section class="card" id="txcard"><h2>Transactions</h2><p class="sub">Every row from your three bank ledgers that falls in this payday period.</p>' +
      '<div class="filters" id="filters">' + ['All', 'Checking', 'Monzo', 'Halifax'].map(function (a) { return '<button class="chip" data-a="' + a + '" aria-pressed="' + (S.tx.acct === a) + '">' + (a === 'All' ? 'All accounts' : a) + '</button>'; }).join('') +
      '<span class="faint">|</span>' + KINDS.map(function (k) { return '<button class="chip" data-k="' + k[0] + '" aria-pressed="' + (S.tx.kind === k[0]) + '">' + k[1] + '</button>'; }).join('') +
      '<label class="sr" for="q">Search transactions</label><input class="search" id="q" type="search" placeholder="Search description" value="' + esc(S.tx.q) + '"></div><div id="txbody">' + txBody(v) + '</div></section>';
  }
  function txBody(v) {
    var q = S.tx.q.trim().toLowerCase();
    var rows = v.txns.filter(function (r) { return (S.tx.acct === 'All' || r.account === S.tx.acct) && matchKind(r, S.tx.kind) && (!q || (r.desc + ' ' + r.category + ' ' + r.type).toLowerCase().indexOf(q) >= 0); });
    if (!rows.length) return '<div class="empty">No transactions match. ' + (v.txns.length ? 'Try clearing a filter.' : 'Paste this period’s bank CSV into the workbook to see them here.') + '</div>';
    var shown = rows.slice(0, S.tx.limit);
    var html = '<div class="tw"><table class="tx"><thead><tr><th>Date</th><th>Description</th><th>Account</th><th>Type</th><th class="num">Money in</th><th class="num">Money out</th></tr></thead><tbody>' +
      shown.map(function (r) {
        var badges = (r.transfer ? '<span class="badge">↔ ' + esc(r.transfer) + '</span>' : '') + (r.review && r.review !== 'None' ? '<span class="badge rev">review</span>' : '') + (r.unexpected && r.unexpected !== 'None' ? '<span class="badge">' + esc(r.unexpected.toLowerCase()) + '</span>' : '');
        var amt = r.inn ? '<span class="in">+' + gbp(r.inn) + '</span>' : '<span class="out">-' + gbp(r.out) + '</span>';
        return '<tr><td class="d">' + C.dmy(r.date) + '</td><td>' + esc(r.desc || '(no description)') + badges + '</td><td><span class="dot" style="background:' + ACCT_VAR[r.account] + ';margin-right:7px"></span>' + r.account + '</td>' +
          '<td class="cat">' + esc(r.type) + (r.category && r.category !== 'n/a' ? '<span class="sm">' + esc(r.category) + '</span>' : '') + '</td><td class="num in dsk">' + (r.inn ? gbp(r.inn) : '') + '</td><td class="num out dsk">' + (r.out ? gbp(r.out) : '') + '</td><td class="amt mob">' + amt + '</td></tr>';
      }).join('') + '</tbody></table></div><p class="faint" style="margin-top:10px;font-size:13px">Showing ' + shown.length + ' of ' + rows.length + '.</p>' +
      (rows.length > shown.length ? '<div class="more"><button class="btn" id="more">Show more</button></div>' : '');
    return html;
  }

  /* ================= events ================= */
  function wire() {
    var f = $('filters');
    f.onclick = function (e) {
      var b = e.target.closest('.chip'); if (!b) return;
      if (b.dataset.a) S.tx.acct = b.dataset.a; if (b.dataset.k) S.tx.kind = b.dataset.k; S.tx.limit = 30; refreshTx();
    };
    $('q').oninput = function (e) { S.tx.q = e.target.value; S.tx.limit = 30; refreshTx(true); };
    var so = $('signout'); if (so) so.onclick = function () { FMAuth.signOut(); };
    var ed = $('exitDemo'); if (ed) ed.onclick = function () { gate(null, true); };
    bindMore();
  }
  function bindMore() { var m = $('more'); if (m) m.onclick = function () { S.tx.limit += 40; refreshTx(true); }; }
  function refreshTx(keepFilters) {
    $('txbody').innerHTML = txBody(S.view); bindMore();
    if (!keepFilters) { /* chips need their pressed state redrawn */ }
    document.querySelectorAll('#filters .chip').forEach(function (b) { b.setAttribute('aria-pressed', String(b.dataset.a ? S.tx.acct === b.dataset.a : S.tx.kind === b.dataset.k)); });
  }

  /* tooltip */
  var tipEl = $('tip');
  function showTip(el, x, y) {
    var t = el.getAttribute('data-tip'); if (!t) return;
    var L = t.split('|'); tipEl.innerHTML = '<b>' + esc(L[0]) + '</b>' + L.slice(1).map(esc).join('<br>');
    tipEl.style.opacity = 1; var w = tipEl.offsetWidth, h = tipEl.offsetHeight;
    tipEl.style.left = Math.max(8, Math.min(window.innerWidth - w - 8, x + 14)) + 'px'; tipEl.style.top = Math.max(8, Math.min(window.innerHeight - h - 8, y - h - 10)) + 'px';
  }
  document.addEventListener('pointermove', function (e) { var el = e.target.closest && e.target.closest('[data-tip]'); if (el) showTip(el, e.clientX, e.clientY); else tipEl.style.opacity = 0; });
  document.addEventListener('click', function (e) { var el = e.target.closest && e.target.closest('[data-tip]'); if (el && e.pointerType !== 'mouse') showTip(el, e.clientX, e.clientY); else if (!el) tipEl.style.opacity = 0; });

  $('period').onchange = function () { select(+this.value); };
  $('prev').onclick = function () { select(S.idx - 1); };
  $('next').onclick = function () { select(S.idx + 1); };
  $('refresh').onclick = function () { start(S.mode); };
  document.addEventListener('keydown', function (e) { if (e.target.matches('input,select,textarea')) return; if (e.key === 'ArrowLeft' && S.model) select(S.idx - 1); if (e.key === 'ArrowRight' && S.model) select(S.idx + 1); });

  /* settings */
  function openSettings() {
    var a = FMConfig.app();
    $('sPath').value = FMConfig.workbookPath(); $('sClient').value = FMConfig.clientId(); $('sCap').value = a.halifaxCap; $('sCapStart').value = a.capStart;
    $('sRate').value = +(a.gatehouseRate * 100).toFixed(3); $('sMonthly').value = a.gatehouseMonthly; $('settings').showModal();
  }
  $('gear').onclick = openSettings;
  $('sCancel').onclick = function () { $('settings').close(); };
  $('settingsForm').onsubmit = function (e) {
    e.preventDefault();
    var changedConn = $('sPath').value.trim() !== FMConfig.workbookPath() || $('sClient').value.trim() !== FMConfig.clientId();
    FMConfig.setConnection($('sClient').value.trim(), $('sPath').value.trim().replace(/^\/+/, ''));
    FMConfig.saveApp({ halifaxCap: +$('sCap').value || 0, capStart: $('sCapStart').value || '2026-12-28', gatehouseRate: (+$('sRate').value || 0) / 100, gatehouseMonthly: +$('sMonthly').value || 0 });
    $('settings').close();
    if (changedConn) location.reload(); else if (S.raw) { S.model = FM.build(S.raw, FMConfig.app()); render(); }
  };

  /* ================= boot ================= */
  if (/[#&]demo\b/.test(location.hash)) start('demo');
  else start('live');
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(function () {});
})();
