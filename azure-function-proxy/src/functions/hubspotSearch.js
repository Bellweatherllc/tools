const { app } = require('@azure/functions');

// HubSpot for Intake & Estimating's Intake page.
//
// The HubSpot service key lives only in Function App Settings (HUBSPOT_TOKEN),
// never in the browser or this public repo. Scopes it needs:
//   crm.objects.contacts.read   search + read a contact
//   crm.objects.contacts.write  the one-time write-back at Confirm
//   crm.objects.owners.read     "my contacts" (Contact Owner) and note authors
//   notes read                  the contact's timeline notes
// HUBSPOT_PORTAL_ID (optional) builds the "Open in HubSpot" links.
//
// This returns client personal data, so CORS alone isn't enough (CORS only stops
// browsers, not curl). The caller must send its own Microsoft sign-in token (the
// delegated Graph token every CORE tool already holds via SherpaAuth) as
// `Authorization: Bearer …`. We prove it's real by calling Graph /me with it —
// Graph rejects a forged or expired token — and require its tenant (tid) and app
// (appid/azp) to be Bellweather's. Admin-only things ("All contacts", writing a
// field an admin added) are checked here too, against CORE_TeamMembers and
// CORE_IntakeFields, read with the caller's own token — never trusted from the page.
//
// POST body, by action (no action = search, so older pages keep working):
//   { action:'search',  q, scope:'mine'|'all' } → { results:[…], scope, owner }
//   { action:'contact', id, extra:[prop…] }    → { contact, notes, notesError }
//   { action:'update',  id, properties:{…} }    → { ok, updated:[…] }
//   { action:'options' }                        → { options:{ prop:[{value,label}] } }

const TENANT_ID = 'ff0e3f46-615a-4a22-8a80-4bb83d627785'; // public identifiers, same as lib/sherpa-auth.js
const CLIENT_ID = '84b37f0e-b149-4089-9bdc-fc654715db23';
const BWC = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:';
const HS = 'https://api.hubapi.com';

// Contact fields the Intake page reads and may write back at Confirm.
const BASE_PROPS = [
  'firstname', 'lastname', 'email', 'phone', 'mobilephone',
  'address', 'city', 'state', 'zip', 'project_address_',
  'estimated_home_value', 'source', 'source_of_lead__other_details',
  'referral_name', 'gtms_estimated_project_size',
];
const READ_ONLY_PROPS = ['hs_additional_emails', 'hubspot_owner_id']; // read, never written
const OPTION_PROPS = ['source', 'gtms_estimated_project_size'];
const PROP_NAME = /^[a-z0-9_]{1,100}$/;

function jwtClaims(token) {
  try {
    const part = token.split('.')[1];
    return JSON.parse(Buffer.from(part.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8'));
  } catch (e) { return null; }
}

// → { error } or { token, me:{ name, emails:[…] } }
async function verifyCaller(request) {
  const auth = request.headers.get('authorization') || '';
  const m = auth.match(/^Bearer\s+(.+)$/i);
  if (!m) return { error: 'Missing sign-in token' };
  const token = m[1].trim();
  const claims = jwtClaims(token);
  if (!claims) return { error: 'Unreadable sign-in token' };
  if (claims.tid !== TENANT_ID) return { error: 'Wrong tenant' };
  if ((claims.appid || claims.azp) !== CLIENT_ID) return { error: 'Wrong app' };
  // Graph validates the signature and expiry; a tampered tid/appid fails here.
  const res = await fetch('https://graph.microsoft.com/v1.0/me?$select=id,displayName,mail,userPrincipalName', { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) return { error: 'Sign-in token rejected' };
  const me = await res.json();
  const emails = [me.mail, me.userPrincipalName].map(x => String(x || '').trim().toLowerCase()).filter(Boolean);
  return { token, me: { name: me.displayName || '', emails } };
}

async function graphGet(token, url) {
  const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) { const e = new Error('Graph ' + res.status); e.status = res.status; throw e; }
  return res.json();
}

// Same match Intake & Estimating's fetchCurrentUser() makes: an email column, then the name.
async function isAdmin(caller) {
  const data = await graphGet(caller.token, `${BWC}/lists/CORE_TeamMembers/items?$expand=fields&$select=id,fields&$top=500`);
  const rows = (data.value || []).map(r => r.fields || {});
  const me = caller.me.name.trim().toLowerCase();
  const hit = rows.find(f => [f.WorkEmail, f.email].filter(Boolean).join(';').toLowerCase().split(/[;,]/).map(x => x.trim()).some(x => caller.me.emails.includes(x)))
    || rows.find(f => { const n = String(f.EmployeeName || f.Title || '').trim().toLowerCase(); return n && n === me; });
  return !!hit && String(hit.PipelineRole || '').trim().toLowerCase() === 'admin';
}

// HubSpot properties admins linked to their own intake fields (CORE_IntakeFields.HubSpotProperty).
async function addedProps(caller) {
  try {
    const data = await graphGet(caller.token, `${BWC}/lists/CORE_IntakeFields/items?$expand=fields&$select=id,fields&$top=200`);
    return (data.value || []).map(r => String((r.fields || {}).HubSpotProperty || '').trim()).filter(p => PROP_NAME.test(p));
  } catch (e) { return []; } // no list yet = no added fields
}

async function hs(path, opts = {}) {
  const res = await fetch(HS + path, {
    ...opts,
    headers: { Authorization: `Bearer ${process.env.HUBSPOT_TOKEN}`, 'Content-Type': 'application/json', ...(opts.headers || {}) },
  });
  const text = await res.text();
  let data = null; try { data = text ? JSON.parse(text) : null; } catch (e) { /* not JSON */ }
  if (!res.ok) {
    const e = new Error(`HubSpot ${res.status}` + (data && data.message ? ` — ${data.message}` : ''));
    e.status = res.status; throw e;
  }
  return data;
}

// Every owner once per call: "my contacts", note authors and result owner names all come from it.
async function ownersList() {
  const out = []; let after = '';
  for (let i = 0; i < 10; i++) {
    const d = await hs(`/crm/v3/owners/?limit=500&archived=false${after ? '&after=' + encodeURIComponent(after) : ''}`);
    out.push(...(d.results || []));
    after = d.paging && d.paging.next && d.paging.next.after;
    if (!after) break;
  }
  return out;
}
const ownerName = o => o ? ([o.firstName, o.lastName].filter(Boolean).join(' ') || o.email || '') : '';

function contactUrl(id) {
  const portal = process.env.HUBSPOT_PORTAL_ID || '';
  return portal ? `https://app.hubspot.com/contacts/${portal}/record/0-1/${id}` : '';
}

// Note bodies are HTML; the page stores and shows plain text.
function noteText(html) {
  return String(html || '')
    .replace(/<\s*br\s*\/?>/gi, '\n')
    .replace(/<\/\s*(p|div|li|h[1-6])\s*>/gi, '\n')
    .replace(/<\s*li[^>]*>/gi, '• ')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'")
    .replace(/&#(\d+);/g, (m, n) => String.fromCodePoint(Number(n)))
    .replace(/&amp;/g, '&')
    .replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

async function doSearch(caller, body) {
  const q = (body.q || '').toString().trim().slice(0, 100);
  const owners = await ownersList();
  let scope = body.scope === 'all' ? 'all' : 'mine';
  if (scope === 'all' && !(await isAdmin(caller))) scope = 'mine'; // only admins search everyone
  const mine = owners.find(o => caller.me.emails.includes(String(o.email || '').toLowerCase()));
  const owner = mine ? { id: String(mine.id), name: ownerName(mine) } : null;
  if (q.length < 2) return { results: [], scope, owner };
  if (scope === 'mine' && !owner) return { results: [], scope, owner, error: 'no_owner' };
  const req = {
    query: q, // HubSpot's default text search: name, email, phone, company
    limit: 15,
    properties: ['firstname', 'lastname', 'email', 'phone', 'address', 'city', 'state', 'zip', 'hubspot_owner_id'],
    sorts: [{ propertyName: 'lastmodifieddate', direction: 'DESCENDING' }],
  };
  if (scope === 'mine') req.filterGroups = [{ filters: [{ propertyName: 'hubspot_owner_id', operator: 'EQ', value: owner.id }] }];
  const data = await hs('/crm/v3/objects/contacts/search', { method: 'POST', body: JSON.stringify(req) });
  const byId = new Map(owners.map(o => [String(o.id), o]));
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
      ownerName: ownerName(byId.get(String(p.hubspot_owner_id || ''))),
      url: contactUrl(r.id),
    };
  });
  return { results, scope, owner };
}

async function doContact(caller, body) {
  const id = String(body.id || '');
  if (!/^\d+$/.test(id)) return { status: 400, error: 'Bad contact id' };
  const extra = (Array.isArray(body.extra) ? body.extra : []).map(String).filter(p => PROP_NAME.test(p)).slice(0, 40);
  const props = [...new Set([...BASE_PROPS, ...READ_ONLY_PROPS, ...extra])];
  const c = await hs(`/crm/v3/objects/contacts/${id}?properties=${props.map(encodeURIComponent).join(',')}`);
  const owners = await ownersList();
  const byId = new Map(owners.map(o => [String(o.id), o]));
  const byUser = new Map(owners.filter(o => o.userId != null).map(o => [String(o.userId), o]));
  const p = c.properties || {};
  const own = byId.get(String(p.hubspot_owner_id || ''));
  const contact = {
    id, url: contactUrl(id),
    properties: Object.fromEntries(props.map(k => [k, p[k] == null ? '' : String(p[k])])),
    owner: own ? { id: String(own.id), name: ownerName(own), email: own.email || '' } : null,
  };
  let notes = [], notesError = '';
  try {
    const assoc = await hs(`/crm/v4/objects/contacts/${id}/associations/notes?limit=100`);
    const ids = (assoc.results || []).map(r => String(r.toObjectId)).filter(Boolean);
    if (ids.length) {
      const d = await hs('/crm/v3/objects/notes/batch/read', { method: 'POST', body: JSON.stringify({
        inputs: ids.map(x => ({ id: x })),
        properties: ['hs_note_body', 'hs_timestamp', 'hubspot_owner_id', 'hs_created_by'],
      }) });
      notes = (d.results || []).map(n => {
        const np = n.properties || {};
        const who = byUser.get(String(np.hs_created_by || '')) || byId.get(String(np.hubspot_owner_id || ''));
        return { id: String(n.id), at: np.hs_timestamp || n.createdAt || '', author: ownerName(who) || 'HubSpot', text: noteText(np.hs_note_body) };
      }).filter(n => n.text).sort((a, b) => String(a.at).localeCompare(String(b.at)));
    }
  } catch (e) { notesError = e.status === 403 ? 'The HubSpot key can’t read notes yet (missing permission).' : 'Couldn’t read HubSpot notes.'; }
  return { contact, notes, notesError };
}

async function doUpdate(caller, body) {
  const id = String(body.id || '');
  if (!/^\d+$/.test(id)) return { status: 400, error: 'Bad contact id' };
  const allowed = new Set([...BASE_PROPS, ...(await addedProps(caller))]);
  const props = {};
  Object.entries(body.properties || {}).forEach(([k, v]) => { if (allowed.has(k)) props[k] = v == null ? '' : String(v).slice(0, 5000); });
  const updated = Object.keys(props);
  if (!updated.length) return { ok: true, updated };
  await hs(`/crm/v3/objects/contacts/${id}`, { method: 'PATCH', body: JSON.stringify({ properties: props }) });
  return { ok: true, updated };
}

// Live dropdown choices. Needs the schema-read permission; without it the page uses its own copy.
async function doOptions() {
  const options = {};
  for (const name of OPTION_PROPS) {
    try {
      const d = await hs(`/crm/v3/properties/contacts/${name}`);
      options[name] = (d.options || []).filter(o => !o.hidden).map(o => ({ value: o.value, label: o.label }));
    } catch (e) { /* page falls back */ }
  }
  return { options };
}

app.http('hubspotSearch', {
  methods: ['POST'],
  authLevel: 'anonymous', // gated by verifyCaller() above, plus CORS to the GitHub Pages origin
  handler: async (request, context) => {
    const caller = await verifyCaller(request).catch(() => ({ error: 'Could not verify sign-in' }));
    if (caller.error) return { status: 401, jsonBody: { error: caller.error } };

    let body;
    try { body = await request.json(); } catch (e) { return { status: 400, jsonBody: { error: 'Invalid JSON body' } }; }

    if (!process.env.HUBSPOT_TOKEN) {
      context.error('HubSpot app setting missing (HUBSPOT_TOKEN).');
      return { status: 500, jsonBody: { error: 'Server not configured' } };
    }

    const action = body.action || 'search';
    try {
      let out;
      if (action === 'search') out = await doSearch(caller, body);
      else if (action === 'contact') out = await doContact(caller, body);
      else if (action === 'update') out = await doUpdate(caller, body);
      else if (action === 'options') out = await doOptions();
      else return { status: 400, jsonBody: { error: 'Unknown action' } };
      if (out.status) return { status: out.status, jsonBody: { error: out.error } };
      return { status: 200, jsonBody: out };
    } catch (e) {
      context.error(e);
      const perm = e.status === 403 ? ' (the HubSpot key is missing a permission)' : '';
      return { status: 502, jsonBody: { error: `HubSpot ${action} failed${perm}` } };
    }
  },
});
