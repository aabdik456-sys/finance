/**
 * workbook.js – reads your tracker from OneDrive (read-only in v1) and returns the RAW shape model.js expects.
 * It finds the last real row of each ledger first and reads only those rows, because the ledgers are
 * pre-filled with formulas far below the data and reading all of them is slow.
 */
(function (root) {
  'use strict';
  var enc = encodeURIComponent;

  /** Table layout. If you move a table in Excel, change its address here. */
  var LAYOUT = {
    periods:  { sheet: 'Budget', range: 'B132:CS192' },
    ledgers: {
      Checking: { sheet: 'Checking', probe: 'A', first: 7, last: 806,  lastCol: 'AJ', headerRow: 6 },
      Monzo:    { sheet: 'Monzo',    probe: 'B', first: 7, last: 2006, lastCol: 'AP', headerRow: 6 },
      Halifax:  { sheet: 'Halifax',  probe: 'A', first: 7, last: 406,  lastCol: 'AJ', headerRow: 6 }
    },
    unexpected: { sheet: 'Unexpected Costs', probe: 'A', first: 7, last: 206, lastCol: 'S', headerRow: 6 },
    goals:    { sheet: 'Goals', range: 'B5:H10' },
    invest:   { sheet: 'Goals', range: 'B21:I29' },
    bills:    { sheet: 'Budget', range: 'B86:I101' },
    balances: { sheet: 'Budget', range: 'B41:F48' },
    monthly:  { sheet: 'Goals', range: 'B15:C18' },
    goalHistory: { sheet: 'Goals', range: 'B36:Q96' },
    names: { monzoAllow: 'setMonzoAllow', monzoAmber: 'setMonzoAmber', savGreen: 'setSavGreen', savAmber: 'setSavAmber', tol: 'setTol' }
  };

  function a1(sheet, range) { return "/worksheets('" + sheet.replace(/'/g, "''") + "')/range(address='" + range + "')?$select=values"; }
  function asTable(values) { return { headers: values[0].map(String), rows: values.slice(1) }; }
  function isoFromSerial(n) { return typeof n === 'number' ? new Date(Math.round((n - 25569) * 86400000)).toISOString().slice(0, 10) : null; }
  /** Settings kept in the workbook's "App Settings" sheet so the phone and laptop agree. Null when the sheet doesn't exist yet. */
  function parseAppCfg(v) {
    if (!v) return null; var o = {};
    if (typeof v[0][1] === 'number') o.halifaxCap = v[0][1];
    var d = isoFromSerial(v[1] && v[1][1]); if (d) o.capStart = d;
    if (typeof v[2][1] === 'number') o.gatehouseRate = v[2][1];
    if (typeof v[3][1] === 'number') o.gatehouseMonthly = v[3][1];
    return o;
  }
  function filled(v) { return v !== '' && v !== null && v !== undefined; }

  async function findFile(g, path) {
    try { return await g('GET', '/me/drive/root:/' + path.split('/').map(enc).join('/') + '?$select=id,name,size,lastModifiedDateTime'); }
    catch (e) {
      var q = path.split('/').pop().replace(/\.xlsx$/i, '');
      var s = await g('GET', "/me/drive/root/search(q='" + enc(q) + "')?$select=id,name,size,lastModifiedDateTime");
      var hit = (s.value || []).filter(function (x) { return /\.xlsx$/i.test(x.name); })[0];
      if (!hit) throw new Error('Could not find "' + path + '" in OneDrive. Open Connection settings and check the file name.');
      return hit;
    }
  }

  /** Last row (1-based count from `first`) that has a value in the probe column. */
  async function lastDataRow(read, spec) {
    var r = await read(a1(spec.sheet, spec.probe + spec.first + ':' + spec.probe + spec.last));
    var last = 0; r.values.forEach(function (row, i) { if (filled(row[0])) last = i + 1; });
    return last;
  }

  async function ledger(read, spec) {
    var n = await lastDataRow(read, spec);
    var end = n ? spec.first + n - 1 : spec.headerRow;
    var r = await read(a1(spec.sheet, 'A' + spec.headerRow + ':' + spec.lastCol + end));
    return { table: asTable(r.values), used: n, capacity: spec.last - spec.first + 1 };
  }

  /** Main entry. Returns RAW plus meta (timings, capacity, file name). */
  async function load(g, path, onStep) {
    var t0 = performance.now(), step = onStep || function () {};
    step('Finding your workbook');
    var file = await findFile(g, path);
    var base = '/me/drive/items/' + file.id + '/workbook';
    var sid = null;
    try { sid = (await g('POST', base + '/createSession', { persistChanges: false })).id; } catch (e) { sid = null; }
    var read = function (p) { return g('GET', base + p, undefined, sid).then(function (j) { return j; }); };

    async function pool(jobs, size) {
      var out = new Array(jobs.length), next = 0;
      async function worker() { while (next < jobs.length) { var i = next++; out[i] = await jobs[i](); } }
      await Promise.all(Array.from({ length: size }, worker));
      return out;
    }
    try {
      step('Reading your accounts');
      var L = LAYOUT, namesList = Object.keys(L.names);
      var res = await pool([
        function () { return read(a1(L.periods.sheet, L.periods.range)); },
        function () { return ledger(read, L.ledgers.Checking); },
        function () { return ledger(read, L.ledgers.Monzo); },
        function () { return ledger(read, L.ledgers.Halifax); },
        function () { return ledger(read, L.unexpected); },
        function () { return read(a1(L.goals.sheet, L.goals.range)); },
        function () { return read(a1(L.invest.sheet, L.invest.range)); },
        function () { return read(a1(L.bills.sheet, L.bills.range)); },
        function () { return read(a1(L.balances.sheet, L.balances.range)); },
        function () { return read(a1(L.monthly.sheet, L.monthly.range)); },
        function () { return read(a1(L.goalHistory.sheet, L.goalHistory.range)); },
        function () { return read(a1('App Settings', 'A2:B5')).then(function (r) { return r.values; }, function () { return null; }); }
      ].concat(namesList.map(function (k) {
        return function () { return read('/names/' + L.names[k] + '/range?$select=values').then(function (r) { return r.values[0][0]; }, function () { return null; }); };
      })), 4);

      var settings = {};
      namesList.forEach(function (k, i) { var v = res[12 + i]; if (typeof v === 'number') settings[k] = v; });
      var raw = {
        periods: asTable(res[0].values),
        ledgers: { Checking: res[1].table, Monzo: res[2].table, Halifax: res[3].table },
        unexpected: res[4].table, goals: asTable(res[5].values), invest: asTable(res[6].values), bills: asTable(res[7].values),
        balances: res[8].values, monthly: asTable(res[9].values), goalHistory: asTable(res[10].values), settings: settings, appCfg: parseAppCfg(res[11]),
        meta: { id: file.id, file: file.name, modified: file.lastModifiedDateTime, ms: Math.round(performance.now() - t0), session: !!sid,
          capacity: { Checking: { used: res[1].used, cap: res[1].capacity }, Monzo: { used: res[2].used, cap: res[2].capacity }, Halifax: { used: res[3].used, cap: res[3].capacity } } }
      };
      return raw;
    } finally {
      if (sid) { g('POST', base + '/closeSession', {}, sid).catch(function () {}); }
    }
  }

  root.FMWorkbook = { load: load, LAYOUT: LAYOUT };
})(window);
