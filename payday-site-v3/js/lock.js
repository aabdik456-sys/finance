/**
 * lock.js – screen lock for this device: Face ID / fingerprint (the browser's built-in passkey check) with an optional PIN backup.
 * It only decides whether the screen is shown. It is a convenience layer on top of your Microsoft sign-in, not a replacement for it,
 * and nothing about it (not your face, not your fingerprint) ever leaves the device.
 */
(function (root) {
  'use strict';
  var KEY = 'fm_lock', IDLE_MS = 5 * 60 * 1000, AWAY_MS = 60 * 1000;
  var el = null, onOpen = null, idleT = null, hiddenAt = 0, fails = 0, waitUntil = 0;

  function load() { try { return JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) { return null; } }
  function save(o) { try { localStorage.setItem(KEY, JSON.stringify(o)); } catch (e) { /* private mode */ } }
  function b64(buf) { var s = ''; new Uint8Array(buf).forEach(function (b) { s += String.fromCharCode(b); }); return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''); }
  function unb64(s) { s = s.replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; var bin = atob(s), u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  function rnd(n) { return crypto.getRandomValues(new Uint8Array(n)); }
  function hex(buf) { return Array.prototype.map.call(new Uint8Array(buf), function (b) { return ('0' + b.toString(16)).slice(-2); }).join(''); }

  function label() { var ua = navigator.userAgent || ''; return /iPhone|iPad/.test(ua) ? 'Face ID' : (/Android/.test(ua) ? 'fingerprint or face unlock' : 'fingerprint'); }
  async function supported() {
    try { return !!(window.PublicKeyCredential && PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable && await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable()); }
    catch (e) { return false; }
  }
  function status() { var s = load(); return { enabled: !!(s && (s.cred || s.pin)), biometric: !!(s && s.cred), pin: !!(s && s.pin) }; }

  async function enableBiometric() {
    var cred = await navigator.credentials.create({ publicKey: {
      rp: { name: 'Payday', id: location.hostname }, user: { id: rnd(16), name: 'payday-lock', displayName: 'Payday' }, challenge: rnd(32),
      pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
      authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000, attestation: 'none' } });
    var s = load() || {}; s.cred = b64(cred.rawId); save(s);
  }
  async function checkBiometric() {
    var s = load(); if (!s || !s.cred) throw new Error('No biometric lock is set up on this device.');
    await navigator.credentials.get({ publicKey: { challenge: rnd(32), rpId: location.hostname, userVerification: 'required', timeout: 60000,
      allowCredentials: [{ type: 'public-key', id: unb64(s.cred), transports: ['internal'] }] } });
  }
  async function derive(pin, salt) {
    var k = await crypto.subtle.importKey('raw', new TextEncoder().encode(pin), 'PBKDF2', false, ['deriveBits']);
    return hex(await crypto.subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-256', salt: salt, iterations: 150000 }, k, 256));
  }
  async function setPin(pin) { var salt = rnd(16), s = load() || {}; s.pin = { salt: hex(salt), hash: await derive(pin, salt) }; save(s); }
  async function checkPin(pin) {
    var s = load(); if (!s || !s.pin) return false;
    var salt = new Uint8Array(s.pin.salt.match(/../g).map(function (h) { return parseInt(h, 16); }));
    return (await derive(pin, salt)) === s.pin.hash;
  }
  function removePin() { var s = load() || {}; delete s.pin; save(s); }
  function disable() { try { localStorage.removeItem(KEY); } catch (e) { /* ignore */ } unlockUI(); }

  /* ---- overlay ---- */
  function build() {
    el = document.createElement('div'); el.id = 'lock'; el.hidden = true; el.setAttribute('role', 'dialog'); el.setAttribute('aria-label', 'Payday is locked');
    el.innerHTML = '<div class="lockbox"><svg viewBox="0 0 24 24" width="40" height="40" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="5" y="10.5" width="14" height="9.5" rx="2.5"/><path d="M8.5 10.5V8a3.5 3.5 0 0 1 7 0v2.5"/></svg>' +
      '<h1>Payday is locked</h1><p class="lk-msg" id="lkMsg" role="status"></p>' +
      '<button class="btn primary" id="lkBio" hidden></button>' +
      '<form id="lkPinForm" hidden><label class="sr" for="lkPin">PIN</label><input id="lkPin" type="password" inputmode="numeric" autocomplete="off" placeholder="PIN" maxlength="12"><button class="btn" type="submit">Unlock with PIN</button></form></div>';
    document.body.appendChild(el);
    el.querySelector('#lkBio').onclick = tryBio;
    el.querySelector('#lkPinForm').onsubmit = async function (e) {
      e.preventDefault(); var inp = el.querySelector('#lkPin'), v = inp.value.trim();
      if (Date.now() < waitUntil) return msg('Too many tries. Wait ' + Math.ceil((waitUntil - Date.now()) / 1000) + ' seconds.');
      if (await checkPin(v)) { fails = 0; inp.value = ''; unlockUI(); }
      else { fails++; inp.value = ''; if (fails >= 5) { waitUntil = Date.now() + 30000; fails = 0; msg('Too many tries. Wait 30 seconds.'); } else msg('That PIN is not right.'); }
    };
  }
  function msg(t) { var m = el && el.querySelector('#lkMsg'); if (m) m.textContent = t || ''; }
  async function tryBio() {
    msg(''); try { await checkBiometric(); unlockUI(); } catch (e) { msg(e && e.name === 'NotAllowedError' ? 'Not recognised, or cancelled. Try again.' : (e.message || 'Could not check.')); }
  }
  function lockUI(auto) {
    var st = status(); if (!st.enabled) return false;
    if (!el) build();
    document.body.classList.add('locked'); el.hidden = false;
    var bio = el.querySelector('#lkBio'), pf = el.querySelector('#lkPinForm');
    bio.hidden = !st.biometric; bio.textContent = 'Unlock with ' + label(); pf.hidden = !st.pin; msg('');
    if (st.biometric && auto) setTimeout(tryBio, 150);   // some phones only allow this from a tap, in which case the button is there
    return true;
  }
  function unlockUI() {
    if (el) el.hidden = true; document.body.classList.remove('locked');
    var cb = onOpen; onOpen = null; if (cb) cb(); bump();
  }
  function bump() { clearTimeout(idleT); if (status().enabled) idleT = setTimeout(function () { lockUI(false); }, IDLE_MS); }

  /** Call once at start. `proceed` runs straight away if no lock is set, or after a successful unlock. */
  function guard(proceed) {
    if (!status().enabled) { proceed(); arm(); return; }
    onOpen = proceed; lockUI(true); arm();
  }
  var armed = false;
  function arm() {
    if (armed) return; armed = true;
    ['pointerdown', 'keydown', 'scroll'].forEach(function (ev) { document.addEventListener(ev, function () { if (!document.body.classList.contains('locked')) bump(); }, { passive: true }); });
    document.addEventListener('visibilitychange', function () {
      if (document.hidden) hiddenAt = Date.now();
      else if (hiddenAt && Date.now() - hiddenAt > AWAY_MS && status().enabled) lockUI(true);
    });
  }
  function lockNow() { if (status().enabled) lockUI(false); }

  root.FMLock = { supported: supported, status: status, enableBiometric: enableBiometric, setPin: setPin, removePin: removePin, disable: disable, guard: guard, lockNow: lockNow, label: label };
})(window);
