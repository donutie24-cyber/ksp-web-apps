// Shared client library for login / session / logging against the Apps Script API.
(function () {
  var SKEY = 'ksp_session_v1';

  function apiUrl() {
    try { var u = localStorage.getItem('ksp_api_url'); if (u) return u; } catch (e) {}
    return window.KSP_API_URL || '';
  }

  async function call(action, payload) {
    var url = apiUrl();
    if (!url) throw new Error('NO_API');
    var body = Object.assign({ action: action }, payload || {});
    // text/plain avoids a CORS preflight, which Apps Script cannot answer
    var r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(body) });
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return await r.json();
  }

  function getSession() {
    try {
      var s = JSON.parse(sessionStorage.getItem(SKEY) || 'null');
      if (s && s.exp > Date.now()) return s;
    } catch (e) {}
    return null;
  }

  async function login(username, password) {
    var res = await call('login', { username: username, password: password });
    if (res.ok) sessionStorage.setItem(SKEY, JSON.stringify({ token: res.token, user: res.user, exp: Date.now() + res.ttl * 1000 }));
    return res;
  }

  async function logout() {
    var s = getSession();
    try { if (s) await call('logout', { token: s.token }); } catch (e) {}
    sessionStorage.removeItem(SKEY);
  }

  function canUse(session, app) {
    var a = (session.user.allowed_apps || []);
    return a.indexOf('all') >= 0 || a.indexOf(app) >= 0;
  }

  // Returns {mode:'open'} when no API is configured, {mode:'auth', session} when logged in, or null after redirecting to login.
  function requireLogin(app, loginPath) {
    if (!apiUrl()) return { mode: 'open' };
    var s = getSession();
    if (!s || !canUse(s, app)) {
      location.href = loginPath + '?next=' + encodeURIComponent(location.pathname);
      return null;
    }
    return { mode: 'auth', session: s };
  }

  function log(app, event, detail) {
    var s = getSession();
    if (!s || !apiUrl()) return;
    call('log', { token: s.token, app: app, event: event, detail: detail || '' }).catch(function () {});
  }

  window.KSPAuth = { apiUrl: apiUrl, call: call, getSession: getSession, login: login, logout: logout, requireLogin: requireLogin, canUse: canUse, log: log };
})();
