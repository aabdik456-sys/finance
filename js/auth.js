/**
 * auth.js – Microsoft sign-in (MSAL redirect flow, which works in an installed phone app) and one Graph call helper.
 * Tokens are kept by MSAL in this browser only. Nothing is sent anywhere except Microsoft.
 */
(function (root) {
  'use strict';
  var msal = null, account = null;

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  /** Create the MSAL client and finish any sign-in redirect in progress. Returns true when signed in. */
  async function init() {
    msal = new root.msal.PublicClientApplication({
      auth: { clientId: FMConfig.clientId(), authority: FMConfig.authority, redirectUri: FMConfig.redirectUri(), navigateToLoginRequestUrl: false },
      cache: { cacheLocation: 'localStorage' }
    });
    await msal.initialize();
    var res = await msal.handleRedirectPromise();
    account = (res && res.account) || msal.getAllAccounts()[0] || null;
    if (account) msal.setActiveAccount(account);
    return !!account;
  }

  function signIn() { return msal.loginRedirect({ scopes: FMConfig.scopes, prompt: 'select_account' }); }
  function signOut() { return msal.logoutRedirect({ account: account, postLogoutRedirectUri: FMConfig.redirectUri() }); }
  function who() { return account ? (account.username || account.name || '') : ''; }

  async function token() {
    try { return (await msal.acquireTokenSilent({ scopes: FMConfig.scopes, account: account })).accessToken; }
    catch (e) { await msal.acquireTokenRedirect({ scopes: FMConfig.scopes, account: account }); throw new Error('Signing in again…'); }
  }

  /** One Graph call. Retries throttling (429/503/504). Throws an Error with a readable message. */
  async function graph(method, path, body, session) {
    for (var attempt = 0; attempt < 4; attempt++) {
      var h = { Authorization: 'Bearer ' + (await token()) };
      if (body !== undefined) h['Content-Type'] = 'application/json';
      if (session) h['workbook-session-id'] = session;
      var res = await fetch(path.indexOf('http') === 0 ? path : FMConfig.graph + path, { method: method, headers: h, body: body === undefined ? undefined : JSON.stringify(body) });
      if (res.status === 429 || res.status === 503 || res.status === 504) { await sleep(((+res.headers.get('Retry-After')) || 2 * (attempt + 1)) * 1000); continue; }
      var text = await res.text(), json = null;
      try { json = text ? JSON.parse(text) : null; } catch (e) { /* non-JSON body */ }
      if (!res.ok) {
        var msg = json && json.error ? json.error.code + ': ' + json.error.message : text.slice(0, 160);
        var err = new Error('Microsoft returned ' + res.status + ' – ' + msg); err.status = res.status; throw err;
      }
      return json;
    }
    throw new Error('Microsoft is rate-limiting requests. Wait a minute and refresh.');
  }

  /** A raw authorised fetch for file downloads and uploads (backups). */
  async function fetchRaw(url, init) {
    init = init || {}; init.headers = Object.assign({ Authorization: 'Bearer ' + (await token()) }, init.headers || {});
    return fetch(url.indexOf('http') === 0 ? url : FMConfig.graph + url, init);
  }

  root.FMAuth = { fetchRaw: fetchRaw, init: init, signIn: signIn, signOut: signOut, who: who, graph: graph };
})(window);
