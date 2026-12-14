const { app } = require('@azure/functions');

// Per-person Trello connection for Intake & Estimating's request card (Byron, 2026-12-14):
// a card should be created by whoever is signed in, not always by the shared TRELLO_TOKEN.
// Trello credits a card to the token that creates it, so each person authorizes once.
//
// - The person's Trello token is kept ONLY in their own browser (localStorage). It is sent to
//   this function, or to createLodRequestCard, per request, and never stored here or in SharePoint.
// - Every call must carry the person's Microsoft sign-in (same check as hubspotSearch): Graph /me
//   proves the token is real, and its tenant and app must be Bellweather's.
// - TRELLO_API_KEY (an app setting) builds the authorize link. Trello treats the key as a public
//   identifier, but it still never lives in this repo.
//
// POST { action:'authorizeUrl', returnUrl }  → { url }
// POST { action:'me', userToken }             → { username, fullName }
// POST { action:'revoke', userToken }         → { ok:true }

const TENANT_ID = 'ff0e3f46-615a-4a22-8a80-4bb83d627785'; // public identifiers, same as lib/sherpa-auth.js
const CLIENT_ID = '84b37f0e-b149-4089-9bdc-fc654715db23';
const RETURN_ORIGIN = 'https://bellweatherllc.github.io';
const TOKEN_RE = /^[A-Za-z0-9]{32,128}$/;

function jwtClaims(token) {
  try { return JSON.parse(Buffer.from(token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8')); }
  catch (e) { return null; }
}
async function verifyCaller(request) {
  const m = (request.headers.get('authorization') || '').match(/^Bearer\s+(.+)$/i);
  if (!m) return 'Missing sign-in token';
  const claims = jwtClaims(m[1].trim());
  if (!claims) return 'Unreadable sign-in token';
  if (claims.tid !== TENANT_ID) return 'Wrong tenant';
  if ((claims.appid || claims.azp) !== CLIENT_ID) return 'Wrong app';
  const me = await fetch('https://graph.microsoft.com/v1.0/me?$select=id', { headers: { Authorization: `Bearer ${m[1].trim()}` } });
  return me.ok ? null : 'Sign-in token rejected';
}

app.http('trelloConnect', {
  methods: ['POST'],
  authLevel: 'anonymous', // gated by verifyCaller(), plus CORS to the GitHub Pages origin
  handler: async (request, context) => {
    const headers = { 'Cache-Control': 'no-store' };
    const denied = await verifyCaller(request).catch(() => 'Could not verify sign-in');
    if (denied) return { status: 401, headers, jsonBody: { error: denied } };
    let body; try { body = await request.json(); } catch (e) { return { status: 400, headers, jsonBody: { error: 'Invalid JSON body' } }; }
    const key = process.env.TRELLO_API_KEY;
    if (!key) return { status: 500, headers, jsonBody: { error: 'Server not configured' } };
    const action = String(body.action || '');

    if (action === 'authorizeUrl') {
      const returnUrl = String(body.returnUrl || '');
      if (!returnUrl.startsWith(RETURN_ORIGIN + '/') && !/^http:\/\/localhost(:\d+)?\//.test(returnUrl)) return { status: 400, headers, jsonBody: { error: 'Bad return URL' } };
      const url = 'https://trello.com/1/authorize?' + new URLSearchParams({
        key, name: 'Bellweather CORE', scope: 'read,write', expiration: 'never', response_type: 'token', callback_method: 'fragment', return_url: returnUrl,
      }).toString();
      return { status: 200, headers, jsonBody: { url } };
    }

    const userToken = String(body.userToken || '');
    if (!TOKEN_RE.test(userToken)) return { status: 400, headers, jsonBody: { error: 'Bad Trello token' } };
    try {
      if (action === 'me') {
        const r = await fetch(`https://api.trello.com/1/members/me?${new URLSearchParams({ key, token: userToken, fields: 'username,fullName' })}`);
        if (r.status === 401) return { status: 401, headers, jsonBody: { error: 'trello_token_invalid' } };
        if (!r.ok) throw new Error('Trello ' + r.status);
        const j = await r.json();
        return { status: 200, headers, jsonBody: { username: j.username || '', fullName: j.fullName || '' } };
      }
      if (action === 'revoke') {
        const r = await fetch(`https://api.trello.com/1/tokens/${userToken}?${new URLSearchParams({ key, token: userToken })}`, { method: 'DELETE' });
        return { status: 200, headers, jsonBody: { ok: r.ok || r.status === 401 } };
      }
      return { status: 400, headers, jsonBody: { error: 'Unknown action' } };
    } catch (e) {
      context.error('trelloConnect failed:', e.message);
      return { status: 502, headers, jsonBody: { error: 'Trello unavailable' } };
    }
  },
});
