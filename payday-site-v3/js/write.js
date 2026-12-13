/**
 * write.js – the only code that changes your workbook. Every save goes through the same steps:
 *   1. save a dated backup copy of the whole file in the "Payday backups" folder of your OneDrive;
 *   2. check each cell is still what you saw and is not a formula;
 *   3. write the new values;
 *   4. record what changed on an "App Log" sheet.
 * If any check fails, nothing is written.
 */
(function (root) {
  'use strict';
  var enc = encodeURIComponent, KEEP = 10, FOLDER = 'Payday backups';
  var XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  function pad(n) { return ('0' + n).slice(-2); }
  function stamp(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + '_' + pad(d.getHours()) + pad(d.getMinutes()); }
  function same(a, b) {
    if ((a === '' || a == null) && (b === '' || b == null)) return true;
    if (typeof a === 'number' || typeof b === 'number') return Math.abs(Number(a) - Number(b)) < 1e-9;
    return String(a) === String(b);
  }
  function sheetRef(s) { return "'" + s.replace(/'/g, "''") + "'"; }
  function rangePath(c) { return "/worksheets('" + c.sheet.replace(/'/g, "''") + "')/range(address='" + c.address + "')"; }
  function cellPath(c) { return c.name ? '/names/' + enc(c.name) + '/range' : rangePath(c); }
  function where(c) { return c.name ? 'name ' + c.name : c.sheet + '!' + c.address; }

  async function backup(meta, onStep) {
    onStep('Saving a backup copy');
    var dl = await FMAuth.fetchRaw('/me/drive/items/' + meta.id + '/content');
    if (!dl.ok) throw new Error('Could not read the workbook to back it up (' + dl.status + '). Nothing was changed.');
    var blob = await dl.blob();
    if (blob.size > 3.9e6) throw new Error('The workbook is over 4 MB, which is too big for a quick backup. Nothing was changed.');
    var base = String(meta.file || 'Finance_Tracker').replace(/\.xlsx$/i, '');
    var name = base + '_before_' + stamp(new Date()) + '.xlsx';
    var up = await FMAuth.fetchRaw('/me/drive/root:/' + enc(FOLDER) + '/' + enc(name) + ':/content?@microsoft.graph.conflictBehavior=rename', { method: 'PUT', headers: { 'Content-Type': XLSX }, body: blob });
    if (!up.ok) throw new Error('Could not save the backup copy (' + up.status + '). Nothing was changed.');
    return { name: name, base: base };
  }

  async function prune(g, base) {
    try {
      var r = await g('GET', '/me/drive/root:/' + enc(FOLDER) + ':/children?$select=id,name&$top=200');
      var mine = (r.value || []).filter(function (f) { return f.name.indexOf(base + '_before_') === 0; }).sort(function (a, b) { return a.name < b.name ? 1 : -1; });
      for (var i = KEEP; i < mine.length; i++) await g('DELETE', '/me/drive/items/' + mine[i].id);
      return true;
    } catch (e) { return false; }
  }

  async function ensureSheet(g, base, sid, name, header) {
    try { await g('GET', base + "/worksheets('" + name + "')?$select=id", undefined, sid); return false; }
    catch (e) {
      if (e.status && e.status !== 404) throw e;
      await g('POST', base + '/worksheets/add', { name: name }, sid);
      if (header) await g('PATCH', base + "/worksheets('" + name + "')/range(address='A1:" + String.fromCharCode(64 + header.length) + "1')", { values: [header] }, sid);
      return true;
    }
  }

  async function appendLog(g, base, sid, rows) {
    await ensureSheet(g, base, sid, 'App Log', ['When', 'What changed', 'Where', 'Before', 'After', 'Backup copy']);
    var u = await g('GET', base + "/worksheets('App Log')/usedRange(valuesOnly=true)?$select=rowCount", undefined, sid);
    var n = (u.rowCount || 1) + 1;
    await g('PATCH', base + "/worksheets('App Log')/range(address='A" + n + ':F' + (n + rows.length - 1) + "')", { values: rows }, sid);
  }

  /**
   * changes: [{ sheet, address, values:[[..]], before:[[..]], label, show:[beforeText, afterText] }]
   *        or { name, values:[[v]], before:[[v]], ... } for a named setting
   *        or { ensureSheet:'App Settings', header:[...], label } to create a sheet first
   * Returns { backup, tidy }.
   */
  async function commit(g, meta, changes, onStep) {
    onStep = onStep || function () {};
    var bk = await backup(meta, onStep);
    var base = '/me/drive/items/' + meta.id + '/workbook';
    onStep('Checking the cells');
    var sid = (await g('POST', base + '/createSession', { persistChanges: true })).id;
    try {
      for (var i = 0; i < changes.length; i++) {
        var c = changes[i]; if (c.ensureSheet) continue;
        var cur;
        try { cur = await g('GET', base + cellPath(c) + '?$select=values,formulas', undefined, sid); }
        catch (e) { if (c.allowMissing) continue; throw e; }
        for (var r = 0; r < cur.values.length; r++) for (var k = 0; k < cur.values[r].length; k++) {
          var f = cur.formulas && cur.formulas[r] && cur.formulas[r][k];
          if (typeof f === 'string' && f.charAt(0) === '=') throw new Error('“' + c.label + '” is calculated by a formula in your workbook (' + where(c) + '), so I won’t overwrite it. Nothing was changed.');
          if (c.before && !same(cur.values[r][k], c.before[r] && c.before[r][k])) throw new Error('“' + c.label + '” was changed in Excel after this screen loaded (' + where(c) + '). Refresh the app and try again. Nothing was changed.');
        }
      }
      onStep('Writing your changes');
      for (var j = 0; j < changes.length; j++) {
        var w = changes[j];
        if (w.ensureSheet) { await ensureSheet(g, base, sid, w.ensureSheet, w.header); continue; }
        await g('PATCH', base + cellPath(w), { values: w.values }, sid);
      }
      onStep('Recording it in the App Log');
      var when = new Date().toLocaleString('en-GB'), logRows = changes.filter(function (c) { return !c.ensureSheet; }).map(function (c) {
        return [when, c.label, where(c), c.show ? c.show[0] : '', c.show ? c.show[1] : '', bk.name];
      });
      try { if (logRows.length) await appendLog(g, base, sid, logRows); } catch (e) { /* the change itself is saved; the log is a bonus */ }
    } finally {
      g('POST', base + '/closeSession', {}, sid).catch(function () {});
    }
    var tidy = await prune(g, bk.base);
    return { backup: bk.name, tidy: tidy };
  }

  root.FMWrite = { commit: commit, same: same };
})(window);
