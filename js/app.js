/**
 * app.js – turns the model into the app: five tabs, a balance strip that is always on screen, and drill-down screens.
 * Read-only in this version: it never writes to your workbook.
 */
(function () {
  'use strict';
  var C = FMCharts, esc = C.esc, gbp = C.gbp, gbp0 = C.gbp0, pct = C.pct;
  var $ = function (id) { return document.getElementById(id); };
  var app = $('app');
  var TABS = ['overview', 'accounts', 'goals', 'budget', 'transactions'];
  var S = { raw: null, model: null, idx: 0, view: null, mode: 'live', loadedAt: null, tab: 'overview', sub: '', txFixed: null, tx: { acct: 'All', kind: 'All', q: '', limit: 30, scope: 'period' } };
  var ACCT_VAR = { Checking: 'var(--acc-checking)', Monzo: 'var(--acc-monzo)', Halifax: 'var(--acc-halifax)', Gatehouse: 'var(--acc-gatehouse)' };
  var CAT_VARS = ['var(--cat-1)', 'var(--cat-2)', 'var(--cat-3)', 'var(--cat-4)', 'var(--cat-5)'];
  var ICON = { ok: '✓', warn: '▲', bad: '✕', pending: '…', info: 'i' };

  function pill(level, text) { return '<span class="pill ' + level + '" data-i="' + ICON[level] + '">' + esc(text) + '</span>'; }
  function periodName(p) { return p.label.replace(' - ', ' – '); }
  function span(html, cls) { return html.replace('card c4', 'card ' + cls); }
  function colorOf(key) { var h = S.view && S.view.holdings.items.filter(function (x) { return x.key === key || x.name === key; })[0]; return h ? h.color : (ACCT_VAR[key] || 'var(--ink-faint)'); }

  /* ================= routing: #overview, #accounts/Checking, #goals/Savings … (a leading demo/ keeps demo mode) ================= */
  function parseHash() {
    var p = location.hash.replace(/^#\/?/, '').split('/').filter(Boolean);
    if (p[0] === 'demo') p.shift();
    var tab = TABS.indexOf(p[0]) >= 0 ? p[0] : 'overview', sub = '';
    try { sub = p[1] ? decodeURIComponent(p[1]) : ''; } catch (e) { sub = ''; }
    return { tab: tab, sub: sub };
  }
  function href(go) { var i = go.indexOf('/'), t = i < 0 ? go : go.slice(0, i), s = i < 0 ? '' : go.slice(i + 1); return '#' + (S.mode === 'demo' ? 'demo/' : '') + t + (s ? '/' + encodeURIComponent(s) : ''); }
  document.addEventListener('click', function (e) {
    var g = e.target.closest && e.target.closest('[data-go]'); if (!g) return;
    e.preventDefault(); var h = href(g.getAttribute('data-go')); if (location.hash === h) onRoute(); else location.hash = h;
  });
  document.addEventListener('keydown', function (e) {
    if (e.key !== 'Enter') return; var g = e.target.closest && e.target.closest('[data-go][tabindex]'); if (g) g.click();
  });
  window.addEventListener('hashchange', function () { if (S.model) onRoute(); });
  function onRoute() { render(); window.scrollTo({ top: 0 }); }

  /* ================= states ================= */
  function chrome(on) { $('bar').hidden = !on; $('tabs').hidden = !on; }
  function gate(msg, canSign) {
    chrome(false);
    app.innerHTML = '<section class="gate"><h1>Payday</h1><p>' + esc(msg || 'Your money, by payday period. It reads your own Excel workbook on OneDrive and keeps nothing on a server.') + '</p>' +
      '<div class="row">' + (canSign ? '<button class="btn primary" id="signin">Sign in with Microsoft</button>' : '') +
      '<button class="btn" id="demo">Explore with demo data</button><button class="btn" id="conn">Connection settings</button></div></section>';
    if (canSign) $('signin').onclick = function () { FMAuth.signIn(); };
    $('demo').onclick = function () { location.hash = 'demo'; start('demo'); };
    $('conn').onclick = openSettings;
  }
  function loading(text) {
    app.innerHTML = '<div class="skeleton" style="height:340px"></div><div class="grid"><div class="skeleton c4"></div><div class="skeleton c4"></div><div class="skeleton c4"></div></div>' +
      '<p class="faint" role="status">' + esc(text || 'Loading…') + '</p>';
  }
  function fail(e) {
    chrome(false);
    app.innerHTML = '<section class="err"><h2>Couldn’t read your workbook</h2><p>' + esc(e && e.message ? e.message : String(e)) + '</p>' +
      '<div class="row" style="display:flex;gap:10px;margin-top:14px;flex-wrap:wrap"><button class="btn primary" id="retry">Try again</button><button class="btn" id="demo2">Use demo data</button><button class="btn" id="conn2">Connection settings</button></div></section>';
    $('retry').onclick = function () { start(S.mode); }; $('demo2').onclick = function () { location.hash = 'demo'; start('demo'); }; $('conn2').onclick = openSettings;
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
  function cfgNow(raw) { return Object.assign({}, FMConfig.app(), (raw && raw.appCfg) || {}); }
  function ingest(raw) {
    var keep = S.model ? S.idx : null;
    S.raw = raw; S.loadedAt = new Date(); S.model = FM.build(raw, cfgNow(raw)); S.idx = keep !== null && keep < S.model.periods.length ? keep : S.model.currentIndex;
    $('fileName').textContent = (raw.meta && raw.meta.demo) ? 'demo data' : '';
    render();
  }
  function select(i) { i = Math.max(0, Math.min(S.model.periods.length - 1, i)); S.idx = i; S.tx.limit = 30; render(); }

  /* ================= render ================= */
  var PAGES = {};
  function render() {
    var r = parseHash(); S.tab = r.tab; S.sub = r.sub;
    var v = S.view = FM.view(S.model, S.idx);
    var cap = S.raw.meta && S.raw.meta.capacity;
    if (cap) Object.keys(cap).forEach(function (k) { if (cap[k].cap && cap[k].used / cap[k].cap >= 0.8) v.alerts.unshift({ level: 'warn', text: k + ' sheet is ' + Math.round(cap[k].used / cap[k].cap * 100) + '% full (' + cap[k].used + ' of ' + cap[k].cap + ' rows). Extend the table in Excel before it fills.' }); });
    if (v.alerts.length > 1) v.alerts = v.alerts.filter(function (a) { return a.level !== 'ok'; });
    chrome(true); $('lockNow').hidden = !FMLock.status().enabled;
    paintStrip(v); paintTabs();
    function page() { C.CW.i = 0; return PAGES[S.tab](v) + footer(); }
    C.CW.w = []; app.innerHTML = page();
    C.CW.w = Array.prototype.map.call(app.querySelectorAll('svg.chart'), function (e) { return e.getBoundingClientRect().width || 0; });
    app.innerHTML = page();
    wire(); hdr();
  }
  function hdr() { document.documentElement.style.setProperty('--hdr', $('bar').offsetHeight + 'px'); }
  var rzT, rzW = window.innerWidth;
  window.addEventListener('resize', function () { clearTimeout(rzT); rzT = setTimeout(function () { if (S.model && S.raw) { hdr(); if (window.innerWidth !== rzW) { rzW = window.innerWidth; render(); } } }, 250); });

  function paintStrip(v) {
    var H = v.holdings;
    $('strip').innerHTML = '<button class="hold total" data-go="accounts" title="All accounts"><span class="n">Total held</span><span class="b">' + gbp(H.total) + '</span></button>' +
      H.items.map(function (h) {
        return '<button class="hold' + (S.tab === 'accounts' && S.sub === h.key ? ' on' : '') + '" data-go="accounts/' + esc(h.key) + '" title="' + esc(h.name + (h.unconfirmed ? ' (calculated, not confirmed by a statement)' : '')) + '">' +
          '<span class="n"><span class="dot" style="background:' + h.color + '"></span>' + esc(h.name) + (h.unconfirmed ? ' ~' : '') + '</span><span class="b">' + gbp(h.balance) + '</span></button>';
      }).join('');
  }
  function paintTabs() {
    Array.prototype.forEach.call(document.querySelectorAll('#tabs a'), function (a) {
      var t = a.getAttribute('data-tab'); a.setAttribute('href', href(t)); a.setAttribute('data-go', t);
      if (t === S.tab) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
    });
  }
  function footer() {
    return '<div class="foot"><span>' + esc(S.raw.meta && S.raw.meta.demo ? 'Demo data, nothing is real.' : 'Read from ' + (S.raw.meta && S.raw.meta.file || 'your workbook') + ' at ' + S.loadedAt.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' }) + (S.raw.meta && S.raw.meta.ms ? ' in ' + (S.raw.meta.ms / 1000).toFixed(1) + 's' : '')) + '</span>' +
      '<span>' + (S.mode === 'demo' ? '<button id="exitDemo">Leave demo</button>' : '<button id="signout">Sign out' + (FMAuth.who() ? ' (' + esc(FMAuth.who()) + ')' : '') + '</button>') + '</span></div>';
  }
  function pbar() {
    var m = S.model, opts = m.periods.map(function (p, i) {
      var tag = p.state === 'CURRENT' ? ' · now' : (p.state === 'FUTURE' ? ' · planned' : '');
      return '<option value="' + i + '"' + (i === S.idx ? ' selected' : '') + '>' + esc(periodName(p) + tag) + '</option>';
    }).join('');
    return '<div class="pbar"><button class="ib" id="prev" aria-label="Previous period" title="Previous period"' + (S.idx <= 0 ? ' disabled' : '') + '>‹</button><label class="sr" for="period">Payday period</label><select id="period">' + opts + '</select>' +
      '<button class="ib" id="next" aria-label="Next period" title="Next period"' + (S.idx >= m.periods.length - 1 ? ' disabled' : '') + '>›</button></div>';
  }
  function title(t, right) { return '<div class="ptitle"><h1>' + esc(t) + '</h1>' + (right || '') + '</div>'; }
  function back(go, text) { return '<a class="back" href="' + href(go) + '" data-go="' + go + '">‹ ' + esc(text) + '</a>'; }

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


  /* ================= Overview ================= */
  PAGES.overview = function (v) {
    return title('Overview', pbar()) + hero(v) +
      '<div class="grid">' + paySplit(v) + categories(v) + alertsCard(v) + '</div>' +
      '<div class="grid">' + burnCard(v) + largestCard(v) + '</div>' +
      '<section class="card"><h2>Goals</h2><p class="sub">Tap a goal for its history and projection.</p><div class="goalrow">' + goalTiles(v, true) + '</div>' + capStrip(v) + '</section>';
  };

  /* ================= Accounts ================= */
  PAGES.accounts = function (v) { return S.sub ? accountDetail(v, S.sub) : accountsList(v); };

  function accountsList(v) {
    var H = v.holdings;
    var items = H.items.filter(function (h) { return h.balance > 0; }).map(function (h) { return { name: h.name, value: h.balance, color: h.color }; });
    var rows = H.items.map(function (h) {
      return '<div class="hrow link" data-go="accounts/' + esc(h.key) + '" tabindex="0" role="link"><span class="dot" style="background:' + h.color + '"></span><span>' + esc(h.name) + ' <span class="r">' + esc(h.role) + (h.unconfirmed ? ' · calculated' : '') + '</span></span><span class="a">' + gbp(h.balance) + '</span><span class="s">' + pct(h.share) + '</span></div>';
    }).join('');
    var recon = v.accounts.map(function (a) { return acctCard(a); }).join('');
    return title('Accounts', pbar()) +
      '<section class="card"><h2>All accounts</h2><p class="sub">The latest balance of every account, the same list as the All accounts table in your workbook, with Gatehouse added.</p>' +
      '<div class="hbig"><div><div class="donut-wrap">' + C.donut({ items: items, label: 'Where your money sits' }) + '<div class="donut-center"><b>' + gbp0(H.total) + '</b><span>total held</span></div></div></div><div>' + rows + '</div></div></section>' +
      '<div><h2 class="sec" style="margin-top:6px">Reconciliation for this period</h2><p class="muted" style="font-size:13.5px">Opening plus money in, less money out, checked against the bank statement balance.</p></div>' +
      '<div class="grid">' + recon + '</div>' + unexpectedCard(v);
  }
  function acctCard(a) {
    var closed = S.view.period.state !== 'CURRENT' && S.view.period.state !== 'FUTURE', pill_;
    if (a.state === 'ok') pill_ = pill('ok', 'Reconciled');
    else if (a.state === 'bad') pill_ = pill('bad', 'Out by ' + gbp(Math.abs(a.diff || 0)));
    else if (a.state === 'warn') pill_ = pill('warn', a.reviewRows ? a.reviewRows + ' to review' : 'Needs review');
    else pill_ = pill('pending', closed ? 'Not reconciled' : 'Period in progress');
    return '<section class="card acct c4 link" data-go="accounts/' + a.name + '" tabindex="0" role="link" aria-label="' + a.name + ' details"><div class="top"><span class="dot" style="background:' + colorOf(a.name) + '"></span><span class="nm">' + a.name + '</span><span class="role">' + a.role + '</span></div>' +
      '<dl class="kv"><dt>Opening</dt><dd>' + gbp(a.opening) + '</dd><dt>Expected at close</dt><dd>' + gbp(a.expected) + '</dd><dt>Bank statement</dt><dd>' + (a.actual != null ? gbp(a.actual) : 'not added') + '</dd><dt>Difference</dt><dd>' + (a.diff != null ? gbp(a.diff) : '–') + '</dd></dl>' +
      '<div class="st">' + pill_ + '</div></section>';
  }
  function unexpectedCard(v) {
    var U = v.unexpected, n = { Matched: 0, 'Needs review': 0, Unmatched: 0 }; U.forEach(function (u) { n[u.status]++; });
    var body = U.length ? '<div class="tw"><table class="plain"><thead><tr><th>Date</th><th>Description</th><th>Account</th><th>Reason</th><th class="num">Amount</th><th>Status</th></tr></thead><tbody>' +
      U.map(function (u) { return '<tr><td>' + (u.date ? C.dmy(u.date) : '') + '</td><td>' + esc(u.desc) + (u.bank ? '<span class="sm">Bank: ' + esc(u.bank) + '</span>' : '') + '</td><td>' + esc(u.account) + '</td><td>' + esc(u.reason) + '</td><td class="num">' + (u.amount == null ? '' : gbp(u.amount)) + '</td><td>' + pill(u.status === 'Matched' ? 'ok' : (u.status === 'Needs review' ? 'warn' : 'info'), u.status) + (u.status === 'Needs review' ? '<div class="ubtns"><button class="btn small" data-edit="unxc:' + u.row + '">Confirm match</button><button class="btn small" data-edit="unxr:' + u.row + '">Not in statement</button></div>' : '') + '</td></tr>'; }).join('') + '</tbody></table></div>'
      : '<div class="empty">No unexpected costs recorded. Entries made on the Unexpected Costs sheet appear here with their match status.</div>';
    return '<section class="card"><h2>Unexpected costs</h2><div class="actions" style="margin:0 0 10px"><button class="btn small primary" data-edit="unexp">Add an unexpected cost</button></div><p class="sub">Costs and transfers you have explained, and whether each has been matched to a bank row.</p>' +
      (U.length ? '<div class="filters">' + pill('ok', n.Matched + ' matched') + pill('warn', n['Needs review'] + ' to review') + pill('info', n.Unmatched + ' unmatched') + '</div>' : '') + body + '</section>';
  }

  function accountDetail(v, key) {
    var h = v.holdings.items.filter(function (x) { return x.key === key; })[0];
    if (!h) return back('accounts', 'All accounts') + '<div class="empty">That account isn’t in your workbook’s account list.</div>';
    var a = v.accounts.filter(function (x) { return x.name === key; })[0];
    var head = back('accounts', 'All accounts') +
      '<section class="card"><div class="dhead"><div><div class="nm"><span class="dot" style="background:' + h.color + '"></span>' + esc(h.name) + '<span class="faint" style="font:400 14px var(--font-ui)">' + esc(h.role) + '</span></div>' +
      '<div class="bal">' + gbp(h.balance) + '</div><div class="asat">' + (h.asAt ? 'as at ' + C.dmy(h.asAt) : 'no date recorded') + (h.source ? ' · ' + esc(h.source.split(' (')[0].toLowerCase()) : '') + '</div></div>' +
      '<div>' + (h.unconfirmed ? pill('info', 'Calculated, not confirmed by a statement') : '') + '</div></div></section>';
    var out = head;
    if (a) {
      var closed = v.period.state !== 'CURRENT' && v.period.state !== 'FUTURE';
      var st = a.state === 'ok' ? pill('ok', 'Reconciled') : a.state === 'bad' ? pill('bad', 'Out by ' + gbp(Math.abs(a.diff || 0))) : a.state === 'warn' ? pill('warn', a.reviewRows ? a.reviewRows + ' to review' : 'Needs review') : pill('pending', closed ? 'Not reconciled' : 'Period in progress');
      var fund = a.planned != null ? '<div class="stat"><div class="k">Planned in this period</div><div class="v">' + gbp(a.planned) + '</div><div class="n">' + (a.funded != null ? gbp(a.funded) + ' has moved in' : '') + '</div></div>' : '';
      var extra = '';
      if (key === 'Monzo') extra = '<div class="stat"><div class="k">Personal spending</div><div class="v">' + gbp(v.monzo.spent) + '</div><div class="n">of ' + gbp0(v.monzo.allowance) + ' allowance · ' + monzoPill(v.monzo) + '</div></div>';
      out += '<section class="card"><h2>' + esc(periodName(v.period)) + '</h2><p class="sub">Reconciliation for the period selected below.</p>' + pbar() +
        '<div class="stats" style="margin-top:14px"><div class="stat"><div class="k">Opening</div><div class="v">' + gbp(a.opening) + '</div></div><div class="stat"><div class="k">Expected at close</div><div class="v">' + gbp(a.expected) + '</div></div>' +
        '<div class="stat"><div class="k">Bank statement</div><div class="v">' + (a.actual != null ? gbp(a.actual) : 'not added') + '</div></div><div class="stat"><div class="k">Difference</div><div class="v">' + (a.diff != null ? gbp(a.diff) : '–') + '</div><div class="n">' + st + '</div></div>' + fund + extra + '</div><div class="actions"><button class="btn small" data-edit="stmt:' + key + '">' + (a.actual != null && typeof v.period.v['Close ' + key] === 'number' ? 'Edit' : 'Add') + ' statement balance</button></div></section>';
      if (key === 'Halifax') out += '<section class="card"><h2>Halifax cap</h2>' + capStrip(v, true) + '</section>';
      out += txCard(v, key);
    } else if (h.kind === 'gate') {
      out += gatehouseCard(v);
    } else {
      out += '<section class="card"><h2>' + esc(h.name) + '</h2><p class="sub">This balance is typed into the All accounts table in your workbook. Update it here after checking the Monzo app. It is not counted in any goal.</p>' +
        '<div class="stats"><div class="stat"><div class="k">Balance</div><div class="v">' + gbp(h.balance) + '</div><div class="n">' + (h.asAt ? 'as at ' + C.dmy(h.asAt) : '') + '</div></div><div class="stat"><div class="k">Share of total held</div><div class="v">' + pct(h.share) + '</div></div></div>' + (h.row ? '<div class="actions"><button class="btn small primary" data-edit="pot:' + esc(h.key) + '">Update balance</button></div>' : '') + '</section>';
    }
    return out;
  }
  function gatehouseCard(v) {
    var gh = v.goals.gatehouse, rate = (gh.rate * 100).toFixed(2).replace(/\.?0+$/, '');
    var ghText;
    if (gh.monthsToGoal === 0) ghText = 'The ' + gbp0(gh.goalTarget) + ' goal is reached.';
    else if (gh.monthsToGoal) ghText = 'At ' + rate + '% a year' + (gh.monthly ? ' with ' + gbp0(gh.monthly) + ' a month' : '') + ', the ' + gbp0(gh.goalTarget) + ' goal is about ' + gh.monthsToGoal + ' months away.';
    else ghText = 'Not reached within three years at ' + rate + '% a year' + (gh.monthly ? ' with ' + gbp0(gh.monthly) + ' a month' : '') + '. A planned monthly transfer in Settings shows the date.';
    var accts = gh.accounts.length ? '<div class="tw" style="margin-top:16px"><table class="plain"><thead><tr><th>Account</th><th class="num">Paid in</th><th class="num">Current value</th><th class="num">Growth</th><th>Updated</th></tr></thead><tbody>' +
      gh.accounts.map(function (x) { return '<tr><td>' + esc(x.name) + '</td><td class="num">' + gbp(x.contributed) + '</td><td class="num">' + gbp(x.value) + '</td><td class="num">' + gbp(x.value - x.contributed) + '</td><td>' + (x.asAt ? C.dmy(x.asAt) : '–') + '</td></tr>'; }).join('') + '</tbody></table></div>' : '';
    return '<section class="card"><h2>Gatehouse</h2><p class="sub">Growth is the balance less what you paid in. Update the value on the Goals sheet, in the investment accounts table.</p>' +
      '<div class="stats"><div class="stat"><div class="k">Balance</div><div class="v">' + gbp(gh.balance) + '</div></div><div class="stat"><div class="k">Paid in</div><div class="v">' + gbp(gh.contributed) + '</div></div>' +
      '<div class="stat"><div class="k">Growth so far</div><div class="v">' + gbp(gh.growth) + '</div></div><div class="stat"><div class="k">Yearly rate</div><div class="v">' + rate + '%</div><div class="n">' + (gh.monthly ? gbp0(gh.monthly) + ' planned a month' : 'no planned transfer') + '</div></div></div>' +
      '<p class="sumline">' + esc(ghText) + '</p><div class="actions"><button class="btn small primary" data-edit="gate">Update Gatehouse</button></div>' + C.projection({ values: gh.projection, goal: gh.goalTarget, label: 'Projected Gatehouse balance over three years' }) + accts + '</section>';
  }

  /* ================= Goals ================= */
  var COLOR_OF_GOAL = { halifax: 'var(--acc-halifax)', gatehouse: 'var(--acc-gatehouse)', invest: 'var(--acc-invest)', other: 'var(--acc-other)' };
  function goalTiles(v, withCombined) {
    var G = v.goals;
    var rings = G.items.map(function (g) {
      return '<div class="goal link" data-go="goals/' + esc(g.name) + '" tabindex="0" role="link" aria-label="' + esc(g.name) + ' details"><div class="rw">' + C.ring({ pct: g.pct, color: COLOR_OF_GOAL[g.color], label: g.name + ' progress ' + pct(g.pct), tip: [g.name, gbp(g.current) + ' of ' + gbp0(g.target), g.remaining ? gbp(g.remaining) + ' to go' : 'Target reached'] }) + '<b>' + pct(g.pct) + '</b></div>' +
        '<div class="t">' + esc(g.name) + '</div><div class="a">' + gbp0(g.current) + ' of ' + gbp0(g.target) + '</div>' +
        '<span class="tag">' + (g.over ? gbp0(g.over) + ' above target · ' : '') + esc(g.source) + '</span></div>';
    }).join('');
    var comb = '<div class="goal combined"><div class="rw">' + C.ring({ pct: G.combined.pct, color: 'var(--acc-checking)', label: 'Combined progress ' + pct(G.combined.pct), tip: ['All goals', gbp(G.combined.current) + ' of ' + gbp0(G.combined.target), gbp(G.combined.remaining) + ' to go'] }) + '<b>' + pct(G.combined.pct) + '</b></div><div class="t">All goals</div><div class="a">' + gbp0(G.combined.current) + ' of ' + gbp0(G.combined.target) + '</div><span class="tag">Overshoot on one goal is not counted</span></div>';
    return rings + (withCombined ? comb : '');
  }
  function capStrip(v, bare) {
    var cap = v.cap, line;
    if (cap.flagged) line = pill('bad', 'Cap breached') + '<span>Halifax has closed above the ' + gbp0(cap.cap) + ' cap for ' + cap.consecutive + ' periods in a row. Move ' + gbp(cap.over) + ' out, for example to Gatehouse.</span>';
    else if (cap.over > 0) line = pill(cap.counting ? 'warn' : 'info', cap.counting ? 'Over the cap' : 'Over the cap, not counted yet') + '<span>Halifax holds ' + gbp(cap.balance) + ', which is ' + gbp(cap.over) + ' over the ' + gbp0(cap.cap) + ' cap. ' + (cap.counting ? 'It is flagged if it closes over for two periods running.' : 'The two-period check starts on ' + cap.startLabel + '.') + '</span>';
    else line = pill('ok', 'Under the cap') + '<span>Halifax holds ' + gbp(cap.balance) + ', ' + gbp(cap.cap - cap.balance) + ' under its ' + gbp0(cap.cap) + ' cap.</span>';
    return '<div class="note-strip"' + (bare ? ' style="margin-top:4px"' : '') + '>' + line + '</div>';
  }
  PAGES.goals = function (v) { return S.sub ? goalDetail(v, S.sub) : goalsList(v); };
  function goalsList(v) {
    var G = v.goals;
    var monthly = G.items.filter(function (g) { return g.monthly; }).map(function (g) { return g.name + ' ' + gbp0(g.monthly) + ' a month'; });
    return title('Goals') +
      '<section class="card"><h2>Progress</h2><p class="sub">Savings follows Halifax, the car fund follows Gatehouse, and investments are typed into your workbook. Tap a goal for its history.</p><div class="goalrow">' + goalTiles(v, true) + '</div>' + capStrip(v) +
      (monthly.length ? '<p class="muted" style="margin-top:12px;font-size:13.5px">Monthly targets: ' + esc(monthly.join(' · ')) + '.</p>' : '') + '<div class="actions">' + (G.freeGoalRow ? '<button class="btn small" data-edit="goalnew">Add a goal</button>' : '') + '<button class="btn small" data-edit="rules">Budget rules</button></div></section>' + gatehouseCard(v);
  }
  function goalDetail(v, name) {
    var g = v.goals.items.filter(function (x) { return x.name.toLowerCase() === name.toLowerCase(); })[0];
    if (!g) return back('goals', 'All goals') + '<div class="empty">No goal called “' + esc(name) + '” in your Goals sheet.</div>';
    var gh = v.goals.gatehouse, isCar = /car/i.test(g.name), isSav = /^savings$/i.test(g.name), isInv = /invest/i.test(g.name);
    var line;
    if (g.remaining <= 0) line = 'Target reached' + (g.over ? ', ' + gbp0(g.over) + ' above it.' : '.');
    else if (isCar && gh.monthsToGoal) line = 'At ' + (gh.rate * 100).toFixed(2).replace(/\.?0+$/, '') + '% a year' + (gh.monthly ? ' with ' + gbp0(gh.monthly) + ' a month' : '') + ', about ' + gh.monthsToGoal + ' months to go.';
    else if (g.monthly) line = 'At the ' + gbp0(g.monthly) + ' a month target, about ' + Math.ceil(g.remaining / g.monthly) + ' months to go' + (isCar ? ' (before interest).' : '.');
    else line = gbp(g.remaining) + ' to go.';
    var head = back('goals', 'All goals') + '<section class="card"><div class="gdetail"><div class="bigring">' + C.ring({ pct: g.pct, color: COLOR_OF_GOAL[g.color], label: g.name + ' progress ' + pct(g.pct), tip: [g.name, gbp(g.current) + ' of ' + gbp0(g.target)] }) + '<b>' + pct(g.pct) + '</b></div>' +
      '<div><h2 style="font-size:22px">' + esc(g.name) + '</h2><p class="sub" style="margin-bottom:12px">' + esc(g.source) + '</p><div class="stats"><div class="stat"><div class="k">Saved so far</div><div class="v">' + gbp(g.current) + '</div></div><div class="stat"><div class="k">Target</div><div class="v">' + gbp0(g.target) + '</div></div>' +
      '<div class="stat"><div class="k">' + (g.over ? 'Above target' : 'Still to go') + '</div><div class="v">' + gbp(g.over || g.remaining) + '</div></div>' + (g.monthly ? '<div class="stat"><div class="k">Monthly target</div><div class="v">' + gbp0(g.monthly) + '</div></div>' : '') + '</div><p class="sumline">' + esc(line) + '</p><div class="actions"><button class="btn small primary" data-edit="goal:' + esc(g.name) + '">Edit goal</button></div></div></div></section>';
    var body = '';
    if (isSav) { var sv = v.savings; body += '<section class="card"><h2>This period</h2><p class="sub">Savings into Halifax for ' + esc(periodName(v.period)) + '.</p><div class="stats"><div class="stat"><div class="k">Moved in so far</div><div class="v">' + (sv.soFar != null ? gbp(sv.soFar) : '–') + '</div></div><div class="stat"><div class="k">Result</div><div class="v" style="font-size:16px">' + (sv.status === 'PENDING' ? pill('pending', 'Waiting for Halifax statement') : pill({ GREEN: 'ok', AMBER: 'warn', RED: 'bad' }[sv.status], { GREEN: 'Target met', AMBER: 'Close to target', RED: 'Below target' }[sv.status])) + '</div></div></div>' + capStrip(v) + '</section>'; }
    if (isCar) body += gatehouseCard(v);
    if (isInv) body += '<section class="card"><h2>Investment accounts</h2><p class="sub">Typed into the Goals sheet. Gatehouse is counted under the car fund, so it is not listed here.</p>' + (v.goals.investAccounts.length ? '<div class="tw"><table class="plain"><thead><tr><th>Account</th><th>Type</th><th class="num">Paid in</th><th class="num">Value</th></tr></thead><tbody>' + v.goals.investAccounts.map(function (x) { return '<tr><td>' + esc(x.name) + '</td><td>' + esc(x.type) + '</td><td class="num">' + gbp(x.contributed) + '</td><td class="num">' + gbp(x.value) + '</td></tr>'; }).join('') + '</tbody></table></div>' : '<div class="empty">No investment accounts yet. This goal is on hold until you add one in the workbook.</div>') + '</section>';
    var H = g.history;
    if (H.length) {
      var tgt = g.monthly || Math.max.apply(null, H.map(function (h) { return h.contribution || 0; })) || 1;
      var data = H.map(function (h) { var c = h.contribution == null ? 0 : h.contribution; return { label: h.start ? C.dm(h.start).split(' ')[1] + ' ' + String(h.start.getUTCFullYear()).slice(2) : h.label, saved: c, status: g.monthly ? (c >= g.monthly ? 'GREEN' : (c >= g.monthly * 2 / 3 ? 'AMBER' : 'RED')) : 'PENDING', current: false }; });
      body += '<section class="card"><h2>Contribution history</h2><p class="sub">What you put in each period' + (g.monthly ? ' against the ' + gbp0(g.monthly) + ' monthly target' : '') + '. Typed into the period history on the Goals sheet.</p>' + C.savingsBars({ data: data, target: tgt, label: g.name + ' contributions per period' }) +
        '<div class="tw" style="margin-top:14px"><table class="plain"><thead><tr><th>Period</th><th class="num">Opening</th><th class="num">Closing</th><th class="num">Contribution</th></tr></thead><tbody>' +
        H.slice().reverse().map(function (h) { return '<tr><td>' + esc(h.label.split(' - ')[0]) + '</td><td class="num">' + (h.opening != null ? gbp(h.opening) : '–') + '</td><td class="num">' + (h.closing != null ? gbp(h.closing) : '–') + '</td><td class="num">' + (h.contribution != null ? gbp(h.contribution) : '–') + '</td></tr>'; }).join('') + '</tbody></table></div></section>';
    } else if (!isInv) {
      body += '<section class="card"><h2>Contribution history</h2><div class="empty">History builds as you type each period’s closing balance into the period history on the Goals sheet.</div></section>';
    }
    return head + body;
  }

  /* ================= Budget ================= */
  PAGES.budget = function (v) {
    return title('Budget', pbar()) + FMEdit.planHtml(v) + '<div class="grid">' + span(paySplit(v), 'c6') + span(categories(v), 'c6') + '</div>' + billsCard(v) + '<div class="grid">' + trendCards(v) + '</div>';
  };
  function billsCard(v) {
    var B = v.bills.filter(function (b) { return b['Bill']; });
    var tot = B.filter(function (b) { return /^y/i.test(String(b['Active'])); }).reduce(function (s, b) { return s + (+b['Planned amount'] || 0); }, 0);
    if (!B.length) return '<section class="card"><h2>Fixed bills</h2><div class="empty">No bills listed in the Bills table yet.</div></section>';
    return '<section class="card"><h2>Fixed bills</h2><p class="sub">Planned monthly bills from your workbook. Active bills add up to ' + gbp(tot) + ' a period.</p><div class="actions" style="margin:-4px 0 12px"><button class="btn small" data-edit="bills">Edit bills</button><button class="btn small" data-edit="rules">Budget rules</button></div><div class="tw"><table class="plain"><thead><tr><th>Bill</th><th>Paid from</th><th class="num">Planned</th><th class="num">This period</th><th>Active</th></tr></thead><tbody>' +
      B.map(function (b) { var act = /^y/i.test(String(b['Active'])), ac = b['Actual this period']; return '<tr' + (act ? '' : ' style="opacity:.55"') + '><td>' + esc(b['Bill']) + '</td><td>' + esc(b['Paid from']) + '</td><td class="num">' + gbp(+b['Planned amount'] || 0) + '</td><td class="num">' + (ac === '' || ac == null ? '–' : gbp(+ac)) + '</td><td>' + (act ? 'Yes' : 'No') + '</td></tr>'; }).join('') + '</tbody></table></div></section>';
  }

  /* ================= Transactions ================= */
  PAGES.transactions = function (v) { return title('Transactions', pbar()) + txCard(v, null); };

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
  function txCard(v, fixed) {
    S.txFixed = fixed || null;
    var scopeChips = [['period', 'This period'], ['all', 'All time']].map(function (s) { return '<button class="chip" data-s="' + s[0] + '" aria-pressed="' + (S.tx.scope === s[0]) + '">' + s[1] + '</button>'; }).join('');
    var acctChips = fixed ? '' : ['All', 'Checking', 'Monzo', 'Halifax'].map(function (a) { return '<button class="chip" data-a="' + a + '" aria-pressed="' + (S.tx.acct === a) + '">' + (a === 'All' ? 'All accounts' : a) + '</button>'; }).join('') + '<span class="faint">|</span>';
    return '<section class="card" id="txcard"><h2>' + (fixed ? fixed + ' transactions' : 'Transactions') + '</h2><p class="sub">Every row from your bank CSV imports' + (fixed ? ' for ' + fixed : '') + '. Imports are still done in Excel.</p>' +
      '<div class="filters" id="filters">' + scopeChips + '<span class="faint">|</span>' + acctChips + KINDS.map(function (k) { return '<button class="chip" data-k="' + k[0] + '" aria-pressed="' + (S.tx.kind === k[0]) + '">' + k[1] + '</button>'; }).join('') +
      '<label class="sr" for="q">Search transactions</label><input class="search" id="q" type="search" placeholder="Search description" value="' + esc(S.tx.q) + '"></div><div id="txbody">' + txBody(v) + '</div></section>';
  }
  function txBody(v) {
    var q = S.tx.q.trim().toLowerCase(), fixed = S.txFixed, acct = fixed || S.tx.acct;
    var base = S.tx.scope === 'all' ? S.model.ledger.slice().sort(function (a, b) { return (b.date - a.date) || (a.idx - b.idx); }) : v.txns;
    var rows = base.filter(function (r) { return (acct === 'All' || r.account === acct) && matchKind(r, S.tx.kind) && (!q || (r.desc + ' ' + r.category + ' ' + r.type).toLowerCase().indexOf(q) >= 0); });
    if (!rows.length) return '<div class="empty">No transactions match. ' + (base.length ? 'Try clearing a filter.' : 'Paste the bank CSV into the workbook to see them here.') + '</div>';
    var shown = rows.slice(0, S.tx.limit);
    return '<div class="tw"><table class="tx"><thead><tr><th>Date</th><th>Description</th>' + (fixed ? '' : '<th>Account</th>') + '<th>Type</th><th class="num">Money in</th><th class="num">Money out</th></tr></thead><tbody>' +
      shown.map(function (r) {
        var badges = (r.transfer ? '<span class="badge">↔ ' + esc(r.transfer) + '</span>' : '') + (r.review && r.review !== 'None' ? '<span class="badge rev">review</span>' : '') + (r.unexpected && r.unexpected !== 'None' ? '<span class="badge">' + esc(r.unexpected.toLowerCase()) + '</span>' : '');
        var amt = r.inn ? '<span class="in">+' + gbp(r.inn) + '</span>' : '<span class="out">-' + gbp(r.out) + '</span>';
        return '<tr><td class="d">' + C.dmy(r.date) + '</td><td>' + esc(r.desc || '(no description)') + badges + '</td>' + (fixed ? '' : '<td><span class="dot" style="background:' + colorOf(r.account) + ';margin-right:7px"></span>' + r.account + '</td>') +
          '<td class="cat">' + esc(r.type) + (r.category && r.category !== 'n/a' ? '<span class="sm">' + esc(r.category) + '</span>' : '') + '</td><td class="num in dsk">' + (r.inn ? gbp(r.inn) : '') + '</td><td class="num out dsk">' + (r.out ? gbp(r.out) : '') + '</td><td class="amt mob">' + amt + '</td></tr>';
      }).join('') + '</tbody></table></div><p class="faint" style="margin-top:10px;font-size:13px">Showing ' + shown.length + ' of ' + rows.length + '.</p>' +
      (rows.length > shown.length ? '<div class="more"><button class="btn" id="more">Show more</button></div>' : '');
  }

  /* ================= events ================= */
  function wire() {
    var f = $('filters');
    if (f) {
      f.onclick = function (e) {
        var b = e.target.closest('.chip'); if (!b) return;
        if (b.dataset.s) S.tx.scope = b.dataset.s; if (b.dataset.a) S.tx.acct = b.dataset.a; if (b.dataset.k) S.tx.kind = b.dataset.k; S.tx.limit = 30; refreshTx();
      };
      $('q').oninput = function (e) { S.tx.q = e.target.value; S.tx.limit = 30; refreshTx(); };
    }
    var ps = $('period'); if (ps) { ps.onchange = function () { select(+this.value); }; $('prev').onclick = function () { select(S.idx - 1); }; $('next').onclick = function () { select(S.idx + 1); }; }
    var so = $('signout'); if (so) so.onclick = function () { FMAuth.signOut(); };
    var ed = $('exitDemo'); if (ed) ed.onclick = function () { S.model = null; S.raw = null; location.hash = ''; gate(null, true); };
    bindMore(); FMEdit.wirePlan();
  }
  function bindMore() { var m = $('more'); if (m) m.onclick = function () { S.tx.limit += 40; refreshTx(); }; }
  function refreshTx() {
    $('txbody').innerHTML = txBody(S.view); bindMore();
    document.querySelectorAll('#filters .chip').forEach(function (b) { b.setAttribute('aria-pressed', String(b.dataset.s ? S.tx.scope === b.dataset.s : b.dataset.a ? S.tx.acct === b.dataset.a : S.tx.kind === b.dataset.k)); });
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

  $('refresh').onclick = function () { start(S.mode); };
  $('lockNow').onclick = function () { FMLock.lockNow(); };
  document.addEventListener('keydown', function (e) {
    if (e.target.matches && e.target.matches('input,select,textarea')) return;
    if (!S.model || !$('period')) return;
    if (e.key === 'ArrowLeft') select(S.idx - 1); if (e.key === 'ArrowRight') select(S.idx + 1);
  });

  /* settings */
  function lockText() {
    var st = FMLock.status();
    $('lockState').textContent = st.enabled ? 'Lock is on' + (st.biometric ? ' with ' + FMLock.label() : '') + (st.pin ? (st.biometric ? ' and a backup PIN.' : ' with a PIN.') : '.') : 'Lock is off. Turn it on to ask for ' + FMLock.label() + ' when you open the app.';
    $('lkOff').hidden = !st.enabled; $('lockNow').hidden = !st.enabled;
  }
  function openSettings() {
    $('sPath').value = FMConfig.workbookPath(); $('sClient').value = FMConfig.clientId(); $('sRules').disabled = !S.model; $('lkPinNew').value = ''; lockText(); $('settings').showModal();
  }
  $('gear').onclick = openSettings;
  $('sRules').onclick = function () { $('settings').close(); FMEdit.openRules(); };
  $('sCancel').onclick = function () { $('settings').close(); };
  $('lkOn').onclick = async function () {
    try {
      if (!(await FMLock.supported())) { $('lockState').textContent = 'This device does not offer ' + FMLock.label() + ' to web apps. Use a backup PIN instead.'; return; }
      await FMLock.enableBiometric(); lockText();
    } catch (e) { $('lockState').textContent = e && e.name === 'NotAllowedError' ? 'Cancelled, so nothing was turned on.' : 'Could not turn it on: ' + (e.message || e); }
  };
  $('lkPinBtn').onclick = async function () {
    var p = $('lkPinNew').value.trim();
    if (!/^\d{4,8}$/.test(p)) { $('lockState').textContent = 'A PIN is 4 to 8 digits.'; return; }
    await FMLock.setPin(p); $('lkPinNew').value = ''; lockText();
  };
  $('lkOff').onclick = function () { FMLock.disable(); lockText(); };
  $('settingsForm').onsubmit = function (e) {
    e.preventDefault();
    var changedConn = $('sPath').value.trim() !== FMConfig.workbookPath() || $('sClient').value.trim() !== FMConfig.clientId();
    FMConfig.setConnection($('sClient').value.trim(), $('sPath').value.trim().replace(/^\/+/, ''));
    $('settings').close();
    if (changedConn) location.reload(); else if (S.raw) { S.model = FM.build(S.raw, cfgNow(S.raw)); render(); }
  };

  FMEdit.init({ S: S, FM: FM, FMWrite: FMWrite, reload: function () { return start(S.mode); } });

  /* ================= boot ================= */
  FMLock.guard(function () { if (/^#demo\b/.test(location.hash)) start('demo'); else start('live'); });
  if ('serviceWorker' in navigator && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(function () {});
})();
