/**
 * model.js – pure logic. Turns the raw table reads from the workbook into the numbers the dashboard shows.
 * No DOM, no network: it runs in the browser and in Node (tests/).
 *
 * RAW shape (produced by workbook.js or demo.js):
 *   periods, ledgers.{Checking,Monzo,Halifax}, unexpected, goals, invest, bills : { headers:[], rows:[[]] }
 *   balances : [[account, type, balance, asAt, source], ...]
 *   settings : { monzoAllow, monzoAmber, savGreen, savAmber, tol }
 */
(function (root) {
  'use strict';
  var DAY = 86400000;

  /* ---------- small helpers ---------- */
  function serialToDate(n) { return new Date(Math.round((n - 25569) * DAY)); }          // Excel serial -> UTC midnight
  function toDate(v) {
    if (v instanceof Date) return isNaN(v) ? null : v;
    if (typeof v === 'number' && v > 20000) return serialToDate(v);
    if (typeof v === 'string') {
      var m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
      m = v.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    }
    return null;
  }
  function key(d) { return d ? d.toISOString().slice(0, 10) : ''; }
  function num(v) { if (typeof v === 'number') return v; if (v === '' || v == null) return null; var n = +v; return isFinite(n) ? n : null; }
  function n0(v) { var n = num(v); return n === null ? 0 : n; }
  function r2(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }
  function objs(t) {
    if (!t || !t.headers) return [];
    return t.rows.map(function (r, n) { var o = {}; t.headers.forEach(function (h, i) { o[h] = r[i] === undefined ? '' : r[i]; }); Object.defineProperty(o, '_i', { value: n }); return o; });
  }
  var SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function shortLabel(d) { return SHORT[d.getUTCMonth()] + ' ' + String(d.getUTCFullYear()).slice(2); }

  var DEFAULTS = { monzoAllow: 435, monzoAmber: 500, savGreen: 1500, savAmber: 1300, tol: 0.01 };
  var CFG_DEFAULTS = { halifaxCap: 10300, capStart: '2026-12-28', gatehouseRate: 0.02, gatehouseMonthly: 0, today: null };

  /* ---------- status rules (same as Logic.gs) ---------- */
  function monzoStatus(spent, allow, amber) { var v = r2(spent); return v <= allow ? 'GREEN' : (v <= amber ? 'AMBER' : 'RED'); }
  function savingsStatus(inc, green, amber) {
    if (inc === null || inc === undefined || inc === '' || isNaN(+inc)) return 'PENDING';
    var v = r2(+inc); return v >= green ? 'GREEN' : (v >= amber ? 'AMBER' : 'RED');
  }
  /** Map the workbook's reconciliation wording to one of four display states. */
  function reconState(text) {
    var t = String(text || '').toUpperCase();
    if (/^RECONCILED/.test(t)) return 'ok';
    if (/DIFF|UNRESOLVED|MISMATCH/.test(t)) return 'bad';
    if (/REVIEW|ADJUST/.test(t)) return 'warn';
    return 'pending';
  }

  /* ---------- build ---------- */
  function build(raw, cfgIn) {
    var cfg = Object.assign({}, CFG_DEFAULTS, cfgIn || {});
    var st = Object.assign({}, DEFAULTS, raw.settings || {});
    var now = new Date();   // the viewer's local calendar day, as a UTC-midnight date so it compares with workbook dates
    var todayUTC = (cfg.today && toDate(cfg.today)) || new Date(Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()));

    var periods = objs(raw.periods).filter(function (r) { return r['Period']; }).map(function (r, i) {
      var s = toDate(r['Start']), e = toDate(r['End']);
      return { i: i, label: String(r['Period']), short: s ? shortLabel(s) : '', start: s, end: e, state: String(r['State'] || '').toUpperCase(), v: r };
    });
    var cur = periods.findIndex(function (p) { return p.state === 'CURRENT'; });
    if (cur < 0) { for (var k = periods.length - 1; k >= 0; k--) if (periods[k].state !== 'FUTURE') { cur = k; break; } }
    if (cur < 0) cur = 0;

    var ledger = [];
    ['Checking', 'Monzo', 'Halifax'].forEach(function (acct) {
      objs(raw.ledgers && raw.ledgers[acct]).forEach(function (r, idx) {
        var d = toDate(r['Clean date']); if (!d) return;
        ledger.push({
          account: acct, idx: idx, date: d, desc: String(r['Description used'] || ''), type: String(r['Final type'] || ''),
          category: String(r['Final category'] || ''), inn: n0(r['Paid in']), out: n0(r['Paid out']), signed: n0(r['Signed amount']),
          periodStart: key(toDate(r['Payday period'])), transfer: String(r['Transfer match'] || ''), review: String(r['Review'] || ''),
          unexpected: String(r['Unexpected'] || ''), personal: n0(r['Personal spend']), fixed: n0(r['Fixed cost'])
        });
      });
    });

    var balances = {};
    (raw.balances || []).forEach(function (b, bi) { if (b[0]) balances[String(b[0])] = { row: 41 + bi, balance: num(b[2]), asAt: toDate(b[3]), source: String(b[4] || ''), type: String(b[1] || '') }; });

    return { periods: periods, currentIndex: cur, ledger: ledger, balances: balances, settings: st, cfg: cfg, today: todayUTC, raw: raw };
  }

  /* ---------- the view for one period ---------- */
  var ACC = [
    { name: 'Checking', p: 'Chk', plan: 'Plan Checking', role: 'Bills' },
    { name: 'Monzo', p: 'Mon', plan: 'Plan Monzo', role: 'Spending' },
    { name: 'Halifax', p: 'Hal', plan: 'Plan Halifax', role: 'Savings' }
  ];

  function view(model, idx) {
    var P = model.periods[idx]; if (!P) return null;
    var v = P.v, st = model.settings, cfg = model.cfg;
    var total = Math.round((P.end - P.start) / DAY) + 1;
    var elapsed = P.state === 'FUTURE' ? 0 : (P.state === 'CURRENT'
      ? Math.max(1, Math.min(total, Math.round((model.today - P.start) / DAY) + 1)) : total);
    var remaining = P.state === 'CURRENT' ? Math.max(0, total - elapsed + 1) : 0;

    /* Monzo pace */
    var allow = n0(v['Monzo allowance']) || st.monzoAllow;
    var spent = r2(n0(v['Monzo personal spend']));
    var monzo = {
      allowance: allow, spent: spent, remaining: r2(allow - spent), over: r2(Math.max(0, spent - allow)),
      pctUsed: allow ? spent / allow : 0, status: monzoStatus(spent, allow, st.monzoAmber),
      gross: r2(n0(v['Monzo gross out'])), potMoves: r2(n0(v['Monzo pot transfers'])),
      avgDaily: elapsed ? r2(spent / elapsed) : 0,
      safeDaily: remaining ? r2(Math.max(0, allow - spent) / remaining) : 0,
      projected: elapsed ? r2(spent / elapsed * total) : 0, amberLimit: st.monzoAmber
    };
    var timePct = total ? elapsed / total : 0;
    var gap = monzo.pctUsed - timePct;
    var pace = { total: total, elapsed: elapsed, remaining: remaining, timePct: timePct, spendPct: monzo.pctUsed, gap: gap,
      verdict: P.state !== 'CURRENT' ? 'closed' : (gap > 0.05 ? 'fast' : (gap < -0.05 ? 'slow' : 'even')) };

    /* income & allocation */
    var income = { takeHome: num(v['Take-home pay']), received: num(v['Income received']), payday: toDate(v['Actual payday']),
      unallocated: num(v['Unallocated']), status: String(v['Allocation status'] || ''), planned: num(v['Total planned']) };

    /* accounts */
    var accounts = ACC.map(function (a) {
      var b = model.balances[a.name] || {};
      return {
        name: a.name, role: a.role,
        opening: num(v[a.p + ' opening']), expected: num(v[a.p + ' expected close']), actual: num(v[a.p + ' actual close']),
        diff: num(v[a.p + ' difference']), statusText: String(v[a.p + ' status'] || ''), state: reconState(v[a.p + ' status']),
        reviewRows: n0(v[a.p + ' review rows']), count: n0(v[a.p + ' transactions']),
        planned: num(v[a.plan]), funded: num(v[a.p + ' net funding']), fundStatus: String(v[a.p + ' funding status'] || ''),
        latest: b.balance === undefined ? null : b.balance, asAt: b.asAt || null, source: b.source || ''
      };
    });

    /* savings (as the workbook measures it today: Halifax change) */
    var inc = v['Savings increase'];
    var savings = {
      increase: num(inc), pending: num(inc) === null, status: String(v['Savings status'] || savingsStatus(num(inc), st.savGreen, st.savAmber)),
      soFar: num(v['Savings so far']), target: st.savGreen, amber: st.savAmber, halifaxChange: num(v['Halifax change'])
    };
    if (!/GREEN|AMBER|RED/.test(savings.status)) savings.status = 'PENDING';

    /* categories & daily burn from the Monzo ledger */
    var mz = model.ledger.filter(function (r) { return r.account === 'Monzo' && r.periodStart === key(P.start); });
    var spend = mz.filter(function (r) { return r.type === 'Personal spending' && r.personal !== 0; });
    var catMap = {}; spend.forEach(function (r) { var c = r.category && r.category !== 'n/a' ? r.category : 'Other'; catMap[c] = r2((catMap[c] || 0) + r.personal); });
    var cats = Object.keys(catMap).map(function (k) { return { name: k, amount: catMap[k] }; }).filter(function (c) { return c.amount !== 0; })
      .sort(function (a, b) { return b.amount - a.amount; });
    var catTotal = r2(cats.reduce(function (s, c) { return s + c.amount; }, 0));
    var top = cats.slice(0, 5), rest = cats.slice(5);
    if (rest.length) top.push({ name: 'Other', amount: r2(rest.reduce(function (s, c) { return s + c.amount; }, 0)), merged: rest.length });
    top.forEach(function (c) { c.pct = catTotal ? c.amount / catTotal : 0; });
    var largest = spend.slice().sort(function (a, b) { return b.personal - a.personal; }).slice(0, 5)
      .map(function (r) { return { desc: r.desc, date: r.date, amount: r.personal, category: r.category }; });
    var perDay = new Array(total).fill(0);
    spend.forEach(function (r) { var di = Math.round((r.date - P.start) / DAY); if (di >= 0 && di < total) perDay[di] += r.personal; });
    var cum = [], run = 0;
    for (var d = 0; d < Math.max(elapsed, 1); d++) { run += perDay[d]; cum.push(r2(run)); }
    var burn = { cum: cum, total: total, elapsed: elapsed, allowance: allow, amber: st.monzoAmber };

    /* trend across periods already started */
    var trend = model.periods.filter(function (p) { return p.state !== 'FUTURE'; }).map(function (p) {
      var pv = p.v, sp = r2(n0(pv['Monzo personal spend'])), al = n0(pv['Monzo allowance']) || st.monzoAllow;
      return { i: p.i, label: p.short, spent: sp, allowance: al, planMonzo: n0(pv['Plan Monzo']), status: monzoStatus(sp, al, st.monzoAmber),
        savedIn: n0(pv['Hal net funding']), planHalifax: n0(pv['Plan Halifax']), savingsInc: num(pv['Savings increase']),
        savingsStatus: String(pv['Savings status'] || ''), current: p.i === idx };
    });

    /* transactions in this period */
    var txns = model.ledger.filter(function (r) { return r.periodStart === key(P.start); })
      .sort(function (a, b) { return (b.date - a.date) || (a.idx - b.idx); });

    /* goals & Halifax cap */
    var goals = goalsView(model);
    var cap = capView(model);
    var holdings = holdingsView(model, goals);
    var unexpected = objs(model.raw.unexpected).filter(function (r) { return r['Description'] || r['Amount']; }).map(function (r) {
      var st0 = String(r['Matching status'] || r['Auto status'] || '');
      return { row: 7 + r._i, date: toDate(r['Date']), desc: String(r['Description'] || ''), amount: num(r['Amount']), account: String(r['Account'] || ''), reason: String(r['Category or reason'] || ''),
        status: /matched/i.test(st0) && !/un|needs/i.test(st0) ? 'Matched' : (/needs/i.test(st0) ? 'Needs review' : 'Unmatched'), bank: String(r['Bank description'] || '') };
    });

    /* alerts */
    var alerts = [];
    var os = income.status.toUpperCase();
    if (/OVER/.test(os)) alerts.push({ level: 'bad', text: 'Pay is over-allocated by ' + Math.abs(income.unallocated || 0).toFixed(2) + '. Reduce a planned allocation.' });
    else if (income.unallocated && Math.abs(income.unallocated) > 0.005) alerts.push({ level: 'warn', text: '£' + income.unallocated.toFixed(2) + ' of take-home pay is not allocated yet.' });
    accounts.forEach(function (a) {
      if (a.state === 'bad') alerts.push({ level: 'bad', text: a.name + ' is out by £' + Math.abs(a.diff || 0).toFixed(2) + ' against the bank balance.' });
      else if (a.reviewRows > 0) alerts.push({ level: 'warn', text: a.name + ': ' + a.reviewRows + ' transaction' + (a.reviewRows > 1 ? 's' : '') + ' need review.' });
      else if (a.state === 'pending' && P.state !== 'FUTURE') alerts.push({ level: 'info', text: a.name + ' is not reconciled yet. Add the closing statement balance when the period ends.' });
    });
    if (monzo.status === 'RED') alerts.push({ level: 'bad', text: 'Monzo spending is £' + monzo.over.toFixed(2) + ' over the £' + allow + ' allowance and past the £' + st.monzoAmber + ' limit.' });
    else if (monzo.status === 'AMBER') alerts.push({ level: 'warn', text: 'Monzo spending is £' + monzo.over.toFixed(2) + ' over the allowance, still under the £' + st.monzoAmber + ' limit.' });
    else if (pace.verdict === 'fast') alerts.push({ level: 'warn', text: 'Spending is running ahead of the calendar: ' + Math.round(monzo.pctUsed * 100) + '% of the allowance used, ' + Math.round(timePct * 100) + '% of the period gone.' });
    if (cap.flagged) alerts.push({ level: 'bad', text: 'Halifax has been above the £' + cfg.halifaxCap.toLocaleString('en-GB') + ' cap for ' + cap.consecutive + ' period closes in a row. Move the excess out.' });
    else if (cap.over > 0) alerts.push({ level: cap.counting ? 'warn' : 'info', text: 'Halifax is £' + cap.over.toLocaleString('en-GB', { minimumFractionDigits: 2 }) + ' over its £' + cfg.halifaxCap.toLocaleString('en-GB') + ' cap. ' + (cap.counting ? 'Counting period closes above the cap.' : 'The two-period check starts on ' + cap.startLabel + '.') });
    var un = objs(model.raw.unexpected).filter(function (r) { return /Needs review|Unmatched/i.test(String(r['Matching status'] || '')); }).length;
    if (un) alerts.push({ level: 'warn', text: un + ' unexpected cost' + (un > 1 ? 's' : '') + ' not matched to a bank row yet.' });
    if (!alerts.length) alerts.push({ level: 'ok', text: 'Nothing needs attention.' });

    return { index: idx, period: P, pace: pace, monzo: monzo, income: income, accounts: accounts, savings: savings,
      categories: top, categoryTotal: catTotal, largest: largest, burn: burn, trend: trend, txns: txns, goals: goals, cap: cap,
      alerts: alerts, bills: objs(model.raw.bills), holdings: holdings, unexpected: unexpected };
  }

  /* ---------- goals ---------- */
  function goalsView(model) {
    var cfg = model.cfg, allGoalRows = objs(model.raw.goals), rows = allGoalRows.filter(function (r) { return r['Goal']; });
    var inv = objs(model.raw.invest).filter(function (r) { return r['Account']; });
    var gate = inv.filter(function (r) { return /gatehouse/i.test(r['Account']); });
    var others = inv.filter(function (r) { return !/gatehouse/i.test(r['Account']); });
    var halifaxNow = (model.balances.Halifax || {}).balance;
    var gateNow = gate.reduce(function (s, r) { return s + n0(r['Current value']); }, 0);
    var gateIn = gate.reduce(function (s, r) { return s + n0(r['Contributed to date']); }, 0);
    var monthly = {}, monthlyRow = {}; objs(model.raw.monthly).forEach(function (r) { var k = String(r['Goal'] || '').trim(); if (k) { monthly[k.toLowerCase()] = num(r['Monthly target']); monthlyRow[k.toLowerCase()] = 16 + r._i; } });
    var gateAsAt = null; gate.forEach(function (r) { var d = toDate(r['Last updated']); if (d && (!gateAsAt || d > gateAsAt)) gateAsAt = d; });
    var hist = objs(model.raw.goalHistory).filter(function (r) { return r['Period']; });
    function histFor(prefix) {
      return hist.map(function (r) {
        var cl = num(r[prefix + ' closing']), co = num(r[prefix + ' contribution']);
        return { label: String(r['Period']), start: toDate(r['Period start']), state: String(r['State'] || ''), opening: num(r[prefix + ' opening']), closing: cl, contribution: co };
      }).filter(function (h) { return h.closing !== null || (h.contribution !== null && h.contribution !== 0); });
    }
    var items = rows.map(function (r) {
      var name = String(r['Goal']), target = n0(r['Target']), cur, src, manual = false, color;
      if (/^savings$/i.test(name)) { cur = halifaxNow == null ? 0 : halifaxNow; src = 'Halifax balance'; color = 'halifax'; }
      else if (/car/i.test(name)) { cur = gateNow; src = 'Gatehouse balance'; color = 'gatehouse'; }
      else if (/invest/i.test(name)) { cur = others.reduce(function (s, x) { return s + n0(x['Current value']); }, 0); src = 'Typed in (investment accounts)'; manual = true; color = 'invest'; }
      else { cur = n0(r['Current balance']); src = 'Typed in'; manual = true; color = 'other'; }
      var cappedCur = Math.min(cur, target || cur);
      var mk = monthly[name.toLowerCase()], pre = /^savings$/i.test(name) ? 'Savings' : /car/i.test(name) ? 'Car Fund' : /invest/i.test(name) ? 'Investments' : null;
      return { name: name, row: 6 + r._i, monthlyRow: monthlyRow[name.toLowerCase()] || null, target: target, monthly: mk === undefined ? null : mk, history: pre ? histFor(pre) : [], current: r2(cur), remaining: r2(Math.max(0, target - cur)), over: r2(Math.max(0, cur - target)),
        pct: target ? Math.min(1, cur / target) : 0, source: src, manual: manual, color: color, counted: cappedCur };
    });
    var T = items.reduce(function (s, g) { return s + g.target; }, 0), C = items.reduce(function (s, g) { return s + g.counted; }, 0);
    var combined = { target: T, current: r2(C), remaining: r2(Math.max(0, T - C)), pct: T ? C / T : 0 };
    var car = items.filter(function (g) { return /car/i.test(g.name); })[0];
    var gatehouse = { balance: r2(gateNow), contributed: r2(gateIn), growth: r2(gateNow - gateIn), rate: cfg.gatehouseRate, monthly: cfg.gatehouseMonthly,
      goalTarget: car ? car.target : 0, projection: [], monthsToGoal: null, asAt: gateAsAt, accounts: gate.map(function (r) { return { row: 22 + r._i, name: String(r['Account']), contributed: n0(r['Contributed to date']), value: n0(r['Current value']), asAt: toDate(r['Last updated']) }; }) };
    var b = gateNow, mr = Math.pow(1 + cfg.gatehouseRate, 1 / 12) - 1;
    for (var m = 0; m <= 36; m++) {
      gatehouse.projection.push(r2(b));
      if (gatehouse.monthsToGoal === null && gatehouse.goalTarget && b >= gatehouse.goalTarget) gatehouse.monthsToGoal = m;
      b = b * (1 + mr) + cfg.gatehouseMonthly;
    }
    var investAccounts = others.map(function (r) { return { name: String(r['Account']), type: String(r['Type'] || ''), contributed: n0(r['Contributed to date']), value: n0(r['Current value']) }; });
    var freeGoalRow = null; allGoalRows.forEach(function (r) { if (!freeGoalRow && r._i >= 3 && !r['Goal']) freeGoalRow = 6 + r._i; });
    return { items: items, combined: combined, gatehouse: gatehouse, investAccounts: investAccounts, freeGoalRow: freeGoalRow };
  }

  /* ---------- every account in one list (the sheet's All accounts table, plus Gatehouse) ---------- */
  function holdingsView(model, goals) {
    var B = model.balances, list = [];
    [['Checking', 'Bills account', 'var(--acc-checking)'], ['Monzo', 'Spending account', 'var(--acc-monzo)'], ['Halifax', 'Savings account', 'var(--acc-halifax)']].forEach(function (a) {
      var b = B[a[0]]; if (!b) return;
      list.push({ key: a[0], name: a[0], role: a[1], balance: b.balance == null ? 0 : b.balance, asAt: b.asAt, source: b.source, color: a[2], kind: 'main', unconfirmed: /calculated/i.test(b.source) });
    });
    var g = goals.gatehouse;
    list.push({ key: 'Gatehouse', name: 'Gatehouse', role: 'Savings account', balance: g.balance, asAt: g.asAt, source: 'Goals sheet', color: 'var(--acc-gatehouse)', kind: 'gate', unconfirmed: false });
    var potColors = ['var(--acc-other)', 'var(--acc-invest)', 'var(--cat-other)'], pi = 0;
    Object.keys(B).forEach(function (k) {
      var b = B[k]; if (['Checking', 'Monzo', 'Halifax'].indexOf(k) >= 0) return;
      if (/goal account/i.test(b.type) || b.balance === null) return;
      var pot = /pot/i.test(b.type);
      if (!pot && !b.balance) return;
      list.push({ key: k, row: b.row, name: k.replace(/\s*pot\s*\(Monzo\)\s*$/i, '').replace(/\s*\(Monzo\)\s*$/i, ''), role: pot ? 'Monzo pot' : (b.type || 'Other'), balance: b.balance, asAt: b.asAt, source: b.source, color: potColors[Math.min(pi++, 2)], kind: pot ? 'pot' : 'other', unconfirmed: false });
    });
    var total = r2(list.reduce(function (s, h) { return s + h.balance; }, 0));
    list.forEach(function (h) { h.share = total ? h.balance / total : 0; });
    return { items: list, total: total };
  }

  /* ---------- Halifax cap: flagged after two consecutive reconciled period closes above the cap ---------- */
  function capView(model) {
    var cfg = model.cfg, capStart = toDate(cfg.capStart);
    var bal = (model.balances.Halifax || {}).balance; if (bal == null) bal = 0;
    var consecutive = 0;
    for (var i = model.periods.length - 1; i >= 0; i--) {
      var p = model.periods[i]; if (p.state === 'FUTURE') continue;
      if (capStart && p.start < capStart) break;
      var closed = reconState(p.v['Hal status']) === 'ok', c = num(p.v['Hal actual close']);
      if (!closed || c === null) { if (p.state === 'CURRENT') continue; break; }
      if (c > cfg.halifaxCap) consecutive++; else break;
    }
    var counting = !!capStart && model.today >= capStart;
    return { cap: cfg.halifaxCap, balance: bal, over: r2(Math.max(0, bal - cfg.halifaxCap)), consecutive: consecutive, flagged: consecutive >= 2,
      counting: counting, startLabel: capStart ? ('0' + capStart.getUTCDate()).slice(-2) + '/' + ('0' + (capStart.getUTCMonth() + 1)).slice(-2) + '/' + capStart.getUTCFullYear() : '' };
  }

  var api = { build: build, view: view, toDate: toDate, key: key, monzoStatus: monzoStatus, savingsStatus: savingsStatus, reconState: reconState, r2: r2, objs: objs };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.FM = api;
})(typeof window !== 'undefined' ? window : globalThis);
