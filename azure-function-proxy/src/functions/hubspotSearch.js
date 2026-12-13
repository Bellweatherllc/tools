const { app } = require('@azure/functions');

// HubSpot contact search for Intake & Estimating's client search box.
//
// The HubSpot private-app token lives only in Function App Settings
// (HUBSPOT_TOKEN — a private app with the crm.objects.contacts.read scope),
// never in the browser or this public repo.
//
// Unlike the Trello functions, this one returns client personal data, so CORS
// alone isn't enough (CORS only stops browsers, not curl). The caller must send
// its own Microsoft sign-in token (the same delegated Graph token every CORE tool
// already holds via SherpaAuth) as `Authorization: Bearer …`. We prove it's real
// by calling Graph /me with it — Graph rejects a forged or expired token — and
// then require its tenant (tid) and app (appid/azp) to be Bellweather's. Only
// then does HubSpot get searched.
//
// Request:  POST { q: "smith" }
// Response: { results: [{ id, firstName, lastName, name, email, phone, address, url }] }

const TENANT_ID = 'ff0e3f46-615a-4a22-8a80-4bb83d627785'; // public identifiers, same as lib/sherpa-auth.js
const CLIENT_ID = '84b37f0e-b149-4089-9bdc-fc654715db23';

function jwtClaims(token) {
  try {
    const part = token.split('.')[1];
    return JSON.parse(Buffer.from(part.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8'));
  } catch (e) { return null; }
}

async function verifyCaller(request) {
  const auth = request.headers.get('authorization') || '';
  const m = auth.match(/^Bearer\s+(.+)$/i);
  if (!m) return 'Missing sign-in token';
  const token = m[1].trim();
  const claims = jwtClaims(token);
  if (!claims) return 'Unreadable sign-in token';
  if (claims.tid !== TENANT_ID) return 'Wrong tenant';
  if ((claims.appid || claims.azp) !== CLIENT_ID) return 'Wrong app';
  // Graph validates the signature and expiry; a tampered tid/appid fails here.
  const me = await fetch('https://graph.microsoft.com/v1.0/me?$select=id', { headers: { Authorization: `Bearer ${token}` } });
  if (!me.ok) return 'Sign-in token rejected';
  return null;
}

app.http('hubspotSearch', {
  methods: ['POST'],
  authLevel: 'anonymous', // gated by verifyCaller() above, plus CORS to the GitHub Pages origin
  handler: async (request, context) => {
    const denied = await verifyCaller(request).catch(() => 'Could not verify sign-in');
    if (denied) return { status: 401, jsonBody: { error: denied } };

    let body;
    try { body = await request.json(); } catch (e) { return { status: 400, jsonBody: { error: 'Invalid JSON body' } }; }
    const q = (body.q || '').toString().trim().slice(0, 100);
    if (q.length < 2) return { status: 200, jsonBody: { results: [] } };

    const token = process.env.HUBSPOT_TOKEN;
    if (!token) {
      context.error('HubSpot app setting missing (HUBSPOT_TOKEN).');
      return { status: 500, jsonBody: { error: 'Server not configured' } };
    }

    try {
      const res = await fetch('https://api.hubapi.com/crm/v3/objects/contacts/search', {
        method: 'POST',
        headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
        body: JSON.stringify({
          query: q, // HubSpot's default text search: name, email, phone, company
          limit: 15,
          properties: ['firstname', 'lastname', 'email', 'phone', 'address', 'city', 'state', 'zip'],
          sorts: [{ propertyName: 'lastmodifieddate', direction: 'DESCENDING' }],
        }),
      });
      if (!res.ok) throw new Error('HubSpot search failed: ' + res.status);
      const data = await res.json();
      const portal = process.env.HUBSPOT_PORTAL_ID || '';
      const results = (data.results || []).map(r => {
        const p = r.properties || {};
        const first = (p.firstname || '').trim(), last = (p.lastname || '').trim();
        const street = (p.address || '').trim();
        const cityLine = [p.city, [p.state, p.zip].filter(Boolean).join(' ')].map(x => (x || '').trim()).filter(Boolean).join(', ');
        return {
          id: String(r.id),
          firstName: first, lastName: last,
          name: [first, last].filter(Boolean).join(' ') || (p.email || ''),
          email: p.email || '', phone: p.phone || '',
          address: [street, cityLine].filter(Boolean).join(', '),
          url: portal ? `https://app.hubspot.com/contacts/${portal}/record/0-1/${r.id}` : '',
        };
      });
      return { status: 200, jsonBody: { results } };
    } catch (e) {
      context.error(e);
      return { status: 502, jsonBody: { error: 'HubSpot search failed' } };
    }
  },
});
