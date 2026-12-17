/**
 * Sherpa Auth — Shared MSAL authentication helper for CORE tools
 * 
 * Deploy to: chicophilly.github.io/bellweather-tools/lib/sherpa-auth.js
 * 
 * Loaded by any CORE tool that needs to call Microsoft Graph API.
 * Provides a single sign-in experience shared across tools via localStorage.
 *
 * USAGE:
 *   <script src="https://alcdn.msauth.net/browser/2.38.0/js/msal-browser.min.js"></script>
 *   <script src="https://chicophilly.github.io/bellweather-tools/lib/sherpa-auth.js"></script>
 *   
 *   await SherpaAuth.init();               // call once on page load
 *   if (!SherpaAuth.isSignedIn()) {
 *     await SherpaAuth.signIn();           // redirects for sign-in
 *   }
 *   const token = await SherpaAuth.getToken();
 *   // ... use token for Graph API calls
 *
 * API:
 *   SherpaAuth.init()           — Handle redirect promise, restore session. Await before using.
 *   SherpaAuth.isSignedIn()     — boolean. Is there a valid account?
 *   SherpaAuth.signIn()         — Trigger loginRedirect. Page will reload after.
 *   SherpaAuth.signOut()        — Trigger logoutRedirect.
 *   SherpaAuth.getToken()       — Returns access token string. Acquires silently or via popup.
 *   SherpaAuth.getToken(scopes) — Same, for other scopes on the same sign-in, e.g. SharePoint REST:
 *                                 SherpaAuth.getToken(SherpaAuth.SHAREPOINT_SCOPES)
 *   SherpaAuth.graph(url, opts) — Convenience wrapper: fetch(url) with auth header. Returns JSON.
 *   SherpaAuth.getAccount()     — Returns the current account object (name, email, etc).
 *   SherpaAuth.getIdToken()     — ID token (identity only), for tools that call our Azure Functions
 *                                 instead of SharePoint (Sales Photos).
 *   SherpaAuth.showGate(opts)   — Full-screen sign-in screen, the one design every tool shares.
 *                                 opts: { tool: 'FBA Matrix', version: CORE_VERSION }
 *                                 Optional scopes: ['openid','profile'] signs in for identity only
 *                                 (Sales Photos: phones not enrolled in device management can't get
 *                                 SharePoint tokens).
 *   SherpaAuth.hideGate()       — Remove it.
 *
 * SIGN-IN SCREEN (chosen 2026-12-17, Byron: option B in black, prototypes/sign-in.html):
 *   await SherpaAuth.init();
 *   if (!SherpaAuth.isSignedIn()) { SherpaAuth.showGate({ tool: 'FBA Matrix', version: CORE_VERSION }); return; }
 * The screen's button runs signIn(). It shows "You're signed out." after signOut(), and
 * "Couldn't sign in." when the last redirect came back with an error. A tool adds no sign-in
 * markup or CSS of its own.
 */

(function(global) {
  'use strict';

  // ─────────────────────────────────────────────────────────────────────────
  // CONFIG — update here if Azure App Registration changes
  // ─────────────────────────────────────────────────────────────────────────
  const CONFIG = {
    clientId: '84b37f0e-b149-4089-9bdc-fc654715db23',
    tenantId: 'ff0e3f46-615a-4a22-8a80-4bb83d627785',
    scopes:   ['Files.ReadWrite.All', 'Sites.ReadWrite.All'],
    // SharePoint REST (_api) tools: People Analyzer, Team Members, CP Process Scoring, Scout Board.
    // Same app and same sign-in; MSAL fetches this token silently from the one session.
    sharepointScopes: ['https://bellweather.sharepoint.com/AllSites.Manage'],
    graphBase: 'https://graph.microsoft.com/v1.0',
  };

  // ─────────────────────────────────────────────────────────────────────────
  // STATE
  // ─────────────────────────────────────────────────────────────────────────
  let msalApp = null;
  let initialized = false;
  let lastError = null;   // error from the last sign-in redirect, shown on the sign-in screen

  // ─────────────────────────────────────────────────────────────────────────
  // INIT
  // Must be called before any other method. Handles redirect return, loads account.
  // ─────────────────────────────────────────────────────────────────────────
  async function init() {
    if (initialized) return;
    if (typeof msal === 'undefined') {
      throw new Error('SherpaAuth: msal-browser library not loaded. Include ' +
        '<script src="https://alcdn.msauth.net/browser/2.38.0/js/msal-browser.min.js"></script> ' +
        'before sherpa-auth.js');
    }

    msalApp = new msal.PublicClientApplication({
      auth: {
        clientId: CONFIG.clientId,
        authority: `https://login.microsoftonline.com/${CONFIG.tenantId}`,
        redirectUri: window.location.origin + window.location.pathname,
      },
      cache: {
        // localStorage (was sessionStorage until 2026-11-29, Byron's call): one sign-in covers every tab and
        // survives a browser restart, shared by every tool on bellweatherllc.github.io that uses this app
        // (Project Pipeline and Levels of Development already did). The Microsoft session stays on the
        // computer until Sign out, so shared computers should sign out when done.
        cacheLocation: 'localStorage',
      },
    });

    try {
      await msalApp.handleRedirectPromise();
    } catch (e) {
      console.error('SherpaAuth: redirect handling failed', e);
      lastError = e;
    }
    initialized = true;
  }

  // ─────────────────────────────────────────────────────────────────────────
  // SIGN-IN STATE
  // ─────────────────────────────────────────────────────────────────────────
  function ensureInit() {
    if (!initialized) {
      throw new Error('SherpaAuth: call await SherpaAuth.init() before using other methods');
    }
  }

  function isSignedIn() {
    ensureInit();
    return msalApp.getAllAccounts().length > 0;
  }

  function getAccount() {
    ensureInit();
    return msalApp.getAllAccounts()[0] || null;
  }

  // signIn() asks for the Graph scopes; signIn({ scopes }) for others (e.g. identity only).
  function signIn(opts) {
    ensureInit();
    const o = opts || {};
    const req = { scopes: (Array.isArray(o.scopes) && o.scopes.length) ? o.scopes : CONFIG.scopes };
    if (o.prompt) req.prompt = o.prompt;
    return msalApp.loginRedirect(req);
  }

  function signOut() {
    ensureInit();
    try { sessionStorage.setItem(SIGNED_OUT_KEY, '1'); } catch (e) { /* private mode: the screen just shows its normal line */ }
    return msalApp.logoutRedirect({ postLogoutRedirectUri: window.location.href });
  }

  // ─────────────────────────────────────────────────────────────────────────
  // TOKEN ACQUISITION
  // ─────────────────────────────────────────────────────────────────────────
  // One in-flight request per scope set: MSAL misbehaves under concurrent acquireTokenSilent calls,
  // and a popup fallback must never open twice.
  const tokenInFlight = {};
  async function getToken(scopes) {
    ensureInit();
    const account = msalApp.getAllAccounts()[0];
    if (!account) throw new Error('SherpaAuth: not signed in');
    const want = (Array.isArray(scopes) && scopes.length) ? scopes : CONFIG.scopes;
    const key = want.join(' ');
    if (tokenInFlight[key]) return tokenInFlight[key];
    tokenInFlight[key] = (async () => {
      try {
        const result = await msalApp.acquireTokenSilent({ scopes: want, account });
        return result.accessToken;
      } catch (silentErr) {
        // Silent acquisition failed (e.g. expired refresh token, or consent needed). Fall back to popup.
        const result = await msalApp.acquireTokenPopup({ scopes: want, account });
        return result.accessToken;
      }
    })();
    try { return await tokenInFlight[key]; } finally { delete tokenInFlight[key]; }
  }

  // ID token for our own Azure Functions (they verify it server-side). Refreshed when it has
  // under 5 minutes left. Throws if the session needs a fresh sign-in; the caller shows the gate.
  const ID_SCOPES = ['openid', 'profile'];
  async function getIdToken() {
    ensureInit();
    const account = msalApp.getAllAccounts()[0];
    if (!account) throw new Error('SherpaAuth: not signed in');
    let r = await msalApp.acquireTokenSilent({ scopes: ID_SCOPES, account });
    if (!r.idToken || (((r.idTokenClaims || {}).exp || 0) * 1000) < Date.now() + 5 * 60e3) {
      r = await msalApp.acquireTokenSilent({ scopes: ID_SCOPES, account, forceRefresh: true });
    }
    return r.idToken;
  }

  // ─────────────────────────────────────────────────────────────────────────
  // GRAPH API WRAPPER
  // Convenience: authenticated fetch against Graph, returns JSON by default.
  // Pass {raw: true} to get the raw Response (for blob downloads).
  // ─────────────────────────────────────────────────────────────────────────
  async function graph(url, opts = {}) {
    const token = await getToken();
    const headers = {
      Authorization: `Bearer ${token}`,
      ...(opts.raw ? {} : { 'Content-Type': 'application/json' }),
      ...(opts.headers || {}),
    };
    const fetchOpts = { ...opts, headers };
    delete fetchOpts.raw;
    const response = await fetch(url, fetchOpts);
    if (!response.ok) {
      let errBody = {};
      try { errBody = await response.json(); } catch {}
      const err = new Error(errBody.error?.message || `Graph API error: HTTP ${response.status}`);
      err.status = response.status; // lets callers distinguish e.g. 404 (not found) from other failures
      throw err;
    }
    return opts.raw ? response : response.json();
  }

  // ─────────────────────────────────────────────────────────────────────────
  // SIGN-IN SCREEN — one design for every tool: Limestone black, Linen monogram,
  // Swear Display tool name, one line, one Cotton button, red version.
  // Fonts get their own family names so they never clash with a tool's own @font-face.
  // ─────────────────────────────────────────────────────────────────────────
  const SIGNED_OUT_KEY = 'sherpa-signed-out';
  const ASSET_BASE = 'https://bellweatherllc.github.io/tools/';
  const GATE_CSS = `
@font-face{font-family:'SherpaGate Swear';src:url('${ASSET_BASE}fonts/SwearDisplay-Regular.woff2') format('woff2');font-weight:400;font-display:swap;}
@font-face{font-family:'SherpaGate Norms';src:url('${ASSET_BASE}fonts/TT_Norms_Pro_Regular.woff2') format('woff2');font-weight:400;font-display:swap;}
@font-face{font-family:'SherpaGate Norms';src:url('${ASSET_BASE}fonts/TT_Norms_Pro_Medium.woff2') format('woff2');font-weight:500;font-display:swap;}
#sherpa-gate{position:fixed;inset:0;z-index:2147483000;display:flex;overflow:auto;background:#282828;color:#F6F2EE;font:400 14px/1.5 'SherpaGate Norms',system-ui,sans-serif;-webkit-font-smoothing:antialiased;}
#sherpa-gate .sg-col{width:440px;max-width:calc(100% - 48px);margin:auto;padding:48px 0;text-align:center;}
#sherpa-gate .sg-mono{display:block;height:44px;width:auto;margin:0 auto;}
#sherpa-gate .sg-name{font:400 30px/1.15 'SherpaGate Swear',Georgia,serif;margin:18px 0 8px;color:#F6F2EE;}
#sherpa-gate .sg-line{margin:0 0 24px;color:rgba(246,242,238,.7);}
#sherpa-gate .sg-btn{display:block;width:100%;max-width:300px;margin:0 auto;height:42px;padding:0 20px;border:0;border-radius:4px;background:#F6F2EE;color:#282828;font:500 14px 'SherpaGate Norms',system-ui,sans-serif;cursor:pointer;}
#sherpa-gate .sg-btn:hover{background:#E5E1D8;}
#sherpa-gate .sg-btn:focus-visible{outline:2px solid #E5E1D8;outline-offset:3px;}
#sherpa-gate .sg-btn[disabled]{opacity:.7;cursor:default;}
#sherpa-gate .sg-note{margin:14px 0 0;min-height:1.2em;font-size:13px;color:#ffb4a8;}
#sherpa-gate .sg-ver{display:block;margin-top:18px;color:#ef4444;font:500 12px 'SherpaGate Norms',system-ui,sans-serif;}
`;

  function gateEsc(v) {
    return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  function showGate(opts) {
    const o = opts || {};
    if (!document.getElementById('sherpa-gate-css')) {
      const st = document.createElement('style');
      st.id = 'sherpa-gate-css';
      st.textContent = GATE_CSS;
      document.head.appendChild(st);
    }
    let signedOut = false;
    try { signedOut = sessionStorage.getItem(SIGNED_OUT_KEY) === '1'; sessionStorage.removeItem(SIGNED_OUT_KEY); } catch (e) { /* ignore */ }
    const failed = !!lastError;
    lastError = null;
    clearStaleInteraction();
    const line = signedOut ? 'You\u2019re signed out.' : 'Sign in with your Bellweather Microsoft account.';

    hideGate();
    const el = document.createElement('div');
    el.id = 'sherpa-gate';
    el.setAttribute('role', 'dialog');
    el.setAttribute('aria-modal', 'true');
    el.setAttribute('aria-labelledby', 'sherpa-gate-name');
    el.innerHTML =
      '<div class="sg-col">' +
        '<img class="sg-mono" src="' + ASSET_BASE + 'logos/Monogram-Linen.svg" alt="Bellweather">' +
        '<div class="sg-name" id="sherpa-gate-name">' + gateEsc(o.tool || document.title) + '</div>' +
        '<p class="sg-line">' + line + '</p>' +
        '<button type="button" class="sg-btn">' + (failed ? 'Try again' : 'Sign in with Microsoft') + '</button>' +
        '<p class="sg-note" role="alert">' + (failed ? 'Couldn\u2019t sign in. Microsoft didn\u2019t finish the sign-in.' : '') + '</p>' +
        (o.version != null && o.version !== '' ? '<span class="sg-ver">v' + gateEsc(String(o.version).replace(/^v/, '')) + '</span>' : '') +
      '</div>';
    document.body.appendChild(el);

    const btn = el.querySelector('.sg-btn');
    const note = el.querySelector('.sg-note');
    btn.addEventListener('click', async () => {
      btn.disabled = true;
      btn.textContent = 'Opening Microsoft\u2026';
      note.textContent = '';
      try {
        if (!initialized) await init();
        await signIn({ scopes: o.scopes });   // navigates away; the page reloads signed in
      } catch (e) {
        console.error('SherpaAuth: sign-in failed', e);
        btn.disabled = false;
        btn.textContent = 'Try again';
        note.textContent = 'Couldn\u2019t sign in. ' + ((e && (e.errorMessage || e.message)) || 'Please try again.');
      }
    });
    return el;
  }

  // MSAL can strand its "interaction in progress" flag in storage when a redirect doesn't return
  // cleanly (e.g. sign-out landing on Microsoft's generic page). In localStorage it survives closed
  // tabs and blocks every later sign-in with interaction_in_progress. At the sign-in screen nothing
  // can be in progress, so any such flag is stale. (Pipeline v957 found this; now shared.)
  function clearStaleInteraction() {
    [localStorage, sessionStorage].forEach(st => {
      try {
        for (let i = st.length - 1; i >= 0; i--) {
          const k = st.key(i);
          if (k && k.toLowerCase().indexOf('interaction.status') > -1) st.removeItem(k);
        }
      } catch (e) { /* storage unavailable */ }
    });
  }

  function hideGate() {
    const el = document.getElementById('sherpa-gate');
    if (el) el.remove();
  }

  // ─────────────────────────────────────────────────────────────────────────
  // EXPOSE
  // ─────────────────────────────────────────────────────────────────────────
  global.SherpaAuth = {
    init,
    isSignedIn,
    getAccount,
    signIn,
    signOut,
    getToken,
    getIdToken,
    graph,
    showGate,
    hideGate,
    // Exposed so callers can build Graph URLs without hardcoding the base
    GRAPH_BASE: CONFIG.graphBase,
    SCOPES: CONFIG.scopes,
    SHAREPOINT_SCOPES: CONFIG.sharepointScopes,
  };

})(window);
