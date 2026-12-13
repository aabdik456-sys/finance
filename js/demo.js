/**
 * demo.js – made-up numbers in the same shape as your workbook, so the dashboard can be explored without signing in.
 * Nothing here is real data.
 */
(function (root) {
  'use strict';
  var DAY = 86400000;
  function serial(d) { return Math.round(d.getTime() / DAY) + 25569; }
  function utc(y, m, d) { return new Date(Date.UTC(y, m, d)); }
  function lab(s, e) {
    var M = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    return s.getUTCDate() + ' ' + M[s.getUTCMonth()] + ' ' + s.getUTCFullYear() + ' - ' + e.getUTCDate() + ' ' + M[e.getUTCMonth()] + ' ' + e.getUTCFullYear();
  }

  function make(today) {
    var now = today || new Date();
    var ty = now.getFullYear(), tm = now.getMonth(), td = now.getDate();
    var curStart = td >= 28 ? utc(ty, tm, 28) : utc(ty, tm - 1, 28);
    var H = ['Period', 'Start', 'End', 'State', 'Actual payday', 'Take-home pay', 'Plan Checking', 'Plan Monzo', 'Plan Halifax', 'Monzo allowance',
      'Total planned', 'Unallocated', 'Allocation status', 'Income received',
      'Chk opening', 'Chk expected close', 'Chk actual close', 'Chk difference', 'Chk status', 'Chk review rows', 'Chk transactions', 'Chk net funding', 'Chk funding status',
      'Mon opening', 'Mon expected close', 'Mon actual close', 'Mon difference', 'Mon status', 'Mon review rows', 'Mon transactions', 'Mon net funding', 'Mon funding status',
      'Hal opening', 'Hal expected close', 'Hal actual close', 'Hal difference', 'Hal status', 'Hal review rows', 'Hal transactions', 'Hal net funding', 'Hal funding status',
      'Monzo gross out', 'Monzo personal spend', 'Monzo pot transfers', 'Savings increase', 'Savings status', 'Savings so far', 'Halifax change'];
    var spent = [412.4, 389.1, 468.75, 431.2, 521.3, 398.6, 441.9];
    var saved = [1500, 1500, 1300, 1500, 1100, 1500, 1450];
    var halOpen = 3200;
    var rows = [];
    var elapsed0 = Math.max(1, Math.round((utc(ty, tm, td) - curStart) / DAY) + 1);
    var PL = [[0,31.2],[1,6.8],[1,8.4],[2,22.5],[3,14],[4,18.6],[5,19.9],[6,34],[7,12.2],[8,24.3],[9,4.5],[10,11.99],[11,9.7],[12,15.4]];
    var curSpend = Math.round(PL.filter(function (x) { return x[0] < elapsed0; }).reduce(function (t, x) { return t + x[1]; }, 0) * 100) / 100;
    for (var k = -7; k <= 4; k++) {
      var s = utc(curStart.getUTCFullYear(), curStart.getUTCMonth() + k, 28), e = utc(s.getUTCFullYear(), s.getUTCMonth() + 1, 27);
      var state = k < 0 ? 'CLOSED' : (k === 0 ? 'CURRENT' : 'FUTURE'), idx = k + 7, past = k < 0;
      var sp = past ? spent[idx] : (k === 0 ? curSpend : 0), sv = past ? saved[idx] : (k === 0 ? 1500 : 0);
      var hOpen = past ? halOpen : 0; if (past) halOpen += sv;
      var hClose = past ? halOpen : (k === 0 ? halOpen + 1500 : null);
      var curOpen = k === 0 ? halOpen : hOpen;
      var inc = past ? sv : null;
      var sstat = past ? (sv >= 1500 ? 'GREEN' : (sv >= 1300 ? 'AMBER' : 'RED')) : 'PENDING';
      rows.push([lab(s, e), serial(s), serial(e), state, serial(utc(s.getUTCFullYear(), s.getUTCMonth(), 27)), 2379.99, 445, 434.99, 1500, 435,
        2379.99, 0, 'FULLY ALLOCATED', 2379.99,
        past ? 600 : 445.52, past ? 445 : 445.52, past ? 445 : 445.52, past ? 0 : 0, past ? 'RECONCILED' : 'IN PROGRESS', 0, past ? 14 : 5, 445, 'FUNDED',
        past ? 20 : 12.13, past ? 30 : 301.2, past ? 30 : null, past ? 0 : null, past ? 'RECONCILED' : 'REVIEW', past ? 0 : 1, past ? 52 : 19, 434.99, 'FUNDED',
        curOpen, hClose, past ? hClose : (k === 0 ? hClose : null), past ? 0 : (k === 0 ? 0 : null), past ? 'RECONCILED' : 'IN PROGRESS', 0, 1, past ? sv : (k === 0 ? 1500 : 0), 'FUNDED',
        sp ? sp + 14 : 0, sp, sp ? 9.5 : 0, past ? inc : 'PENDING', sstat, past ? sv : (k === 0 ? 1500 : null), past ? inc : 'PENDING']);
    }
    var cs = serial(curStart);
    var histRows = rows.filter(function (r) { return r[3] === 'CLOSED'; }).map(function (r, i) { var open = 3200 + saved.slice(0, i).reduce(function (a, b) { return a + b; }, 0); return [r[0], r[1], 'CLOSED', open, open + saved[i], saved[i], 3000 + i * 300 - 1500, 3000 + i * 300 - 1200, 300]; });
    function d(off) { return serial(new Date(curStart.getTime() + off * DAY)); }
    var LH = ['Date', 'Review', 'Final type', 'Final category', 'Description used', 'Clean date', 'Signed amount', 'Paid in', 'Paid out', 'Payday period', 'Unexpected', 'Transfer match', 'Duplicate check', 'Personal spend', 'Fixed cost'];
    var elapsed = Math.max(1, Math.round((utc(ty, tm, td) - curStart) / DAY) + 1);
    var plan = [
      [0, 'Tesco', 'Groceries', 31.2], [1, 'Pret a Manger', 'Coffee and drinks', 6.8], [1, 'TfL', 'Transport', 8.4], [2, 'Nando’s', 'Eating out', 22.5],
      [3, 'Cineworld', 'Entertainment', 14.0], [4, 'Lidl', 'Groceries', 18.6], [5, 'Deliveroo', 'Eating out', 19.9], [6, 'Uniqlo', 'Shopping', 34.0],
      [7, 'TfL', 'Transport', 12.2], [8, 'Sainsbury’s', 'Groceries', 24.3], [9, 'Costa', 'Coffee and drinks', 4.5], [10, 'Spotify', 'Subscriptions', 11.99],
      [11, 'Boots', 'Personal care', 9.7], [12, 'Lidl', 'Groceries', 15.4]
    ].filter(function (x) { return x[0] < elapsed; });
    var mz = plan.map(function (x) { return [serial(new Date(curStart.getTime() + x[0] * DAY)), '', 'Personal spending', x[2], x[1], d(x[0]), -x[3], 0, x[3], cs, '', '', '', x[3], 0]; });
    mz.push([d(0), '', 'Internal transfer', 'n/a', 'From Checking', d(0), 434.99, 434.99, 0, cs, '', 'Checking', '', 0, 0]);
    var ck = [[d(0), '', 'Bill / fixed cost', 'Bills', 'Rent', d(0), -200, 0, 200, cs, '', '', '', 0, 200],
      [d(0), '', 'Internal transfer', 'n/a', 'To Halifax', d(0), -1500, 0, 1500, cs, '', 'Halifax', '', 0, 0],
      [d(1), '', 'Bill / fixed cost', 'Bills', 'Gym', d(1), -40, 0, 40, cs, '', '', '', 0, 40]];
    var hl = [[d(0), '', 'Internal transfer', 'n/a', 'From Checking', d(0), 1500, 1500, 0, cs, '', 'Checking', '', 0, 0]];
    return {
      periods: { headers: H, rows: rows },
      ledgers: { Checking: { headers: LH, rows: ck }, Monzo: { headers: LH, rows: mz }, Halifax: { headers: LH, rows: hl } },
      unexpected: { headers: ['Date', 'Description', 'Amount', 'Account', 'Category or reason', 'Matching status'], rows: [] },
      goals: { headers: ['Goal', 'Target', 'Current balance'], rows: [['Savings', 10000, 0], ['Car Fund', 10000, 0], ['Investments', 20000, 0]] },
      invest: { headers: ['Account', 'Type', 'Halal', 'Contributed to date', 'Current value', 'Last updated'], rows: [['Gatehouse savings account', 'Other', 'Yes', 4000, 4112.4, cs]] },
      bills: { headers: ['Bill', 'Paid from', 'Planned amount', 'Active'], rows: [['Rent', 'Checking', 200, 'Yes'], ['Gym', 'Checking', 40, 'Yes']] },
      balances: [['Checking', 'Bills account', 445.52, cs, ''], ['Monzo', 'Spending account', 301.2, cs, ''], ['Halifax', 'Savings account', halOpen + 1500, cs, ''], ['Savings Challenge pot (Monzo)', 'Monzo pot', 412.30, cs, 'Typed'], ['Round Up pot (Monzo)', 'Monzo pot', 96.15, cs, 'Typed'], ['Car Fund', 'Goal account', 0, '', ''], ['Investments', 'Goal account', 0, '', '']],
      monthly: { headers: ['Goal', 'Monthly target'], rows: [['Savings', 1500], ['Car Fund', 300], ['Investments', '']] },
      goalHistory: { headers: ['Period', 'Period start', 'State', 'Savings opening', 'Savings closing', 'Savings contribution', 'Car Fund opening', 'Car Fund closing', 'Car Fund contribution'], rows: histRows },
      settings: { monzoAllow: 435, monzoAmber: 500, savGreen: 1500, savAmber: 1300, tol: 0.01 },
      meta: { file: 'Demo data', demo: true, capacity: { Checking: { used: 3, cap: 800 }, Monzo: { used: mz.length, cap: 2000 }, Halifax: { used: 1, cap: 400 } } }
    };
  }
  root.FMDemo = { make: make };
})(window);
