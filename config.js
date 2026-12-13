/**
 * config.js – the few settings the app needs before it can talk to OneDrive.
 * The client ID is an identifier, not a secret. Everything that is your data stays in your workbook.
 */
(function (root) {
  'use strict';
  var DEFAULT_CLIENT_ID = '4a73fb5a-14a7-4cb3-9f41-51735c872e17';
  var DEFAULT_PATH = 'Finance_Tracker_AA.xlsx';

  function get(k, d) { try { var v = localStorage.getItem(k); return v === null ? d : v; } catch (e) { return d; } }
  function set(k, v) { try { localStorage.setItem(k, v); } catch (e) { /* private mode: setting lasts for this visit only */ } }

  var cfg = {
    scopes: ['User.Read', 'Files.ReadWrite'],
    authority: 'https://login.microsoftonline.com/consumers',
    graph: 'https://graph.microsoft.com/v1.0',
    clientId: function () { return get('fm_client', DEFAULT_CLIENT_ID); },
    workbookPath: function () { return get('fm_path', DEFAULT_PATH); },
    setConnection: function (clientId, path) { set('fm_client', clientId); set('fm_path', path); },
    /** The address registered in the Microsoft app: the site root, always ending in a slash. */
    redirectUri: function () {
      var p = location.pathname.replace(/index\.html$/, '');
      if (!/\/$/.test(p)) p += '/';
      return location.origin + p;
    },
    /** App settings kept on this device until they move into the workbook. */
    app: function () {
      var d = { halifaxCap: 10300, capStart: '2026-12-28', gatehouseRate: 0.02, gatehouseMonthly: 0 };
      try { return Object.assign(d, JSON.parse(get('fm_app', '{}'))); } catch (e) { return d; }
    },
    saveApp: function (o) { set('fm_app', JSON.stringify(o)); },
    get: get, set: set
  };
  root.FMConfig = cfg;
})(window);
