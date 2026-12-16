const { app } = require('@azure/functions');
const crypto = require('crypto');

// Sales Photos (sales-photos.html, Byron 2026-12-15): a salesperson adds photos to a project from their phone.
// Phones that aren't enrolled in company device management can't get a SharePoint/Graph token (Conditional Access
// "Set up your device to get access"). So the phone signs in with Microsoft for IDENTITY ONLY (openid/profile, no file
// or site access) and sends its ID token here. This function checks who it is and does the SharePoint work with its own
// app-only access.
//
// Security:
// - The caller is proven by a Microsoft ID token: RS256 signature checked against Microsoft's published keys, issued by
//   our tenant, for the CORE app (aud = the public clientId), not expired. Then the email must be on CORE_TeamMembers.
//   CORS is not access control.
// - Three things only: list projects (name, address, stage, salesperson), count a project's photos, add a photo.
//   Never reads or returns anything else, never deletes or overwrites (a same-name file is renamed by SharePoint).
// - Notes (Byron 2026-12-15): a note or a pasted Voice Memos transcript is posted to the project's Messages thread
//   (CORE_ProjectMessages, the list lib/project-thread.js reads), as the signed-in person, Stage 'phone'. Plain text,
//   20,000 characters at most. Needs the same write grant on CORE_ProjectMessages.
// - Gallery (Byron 2026-12-15): list a project's photos and videos with fresh thumbnail links, delete one (SharePoint keeps
//   it in the site Recycle Bin), and reorder them (SortOrder 0,1,2…, the column Projects Manager reads). Each checks the
//   item's ProjectId is the project asked for, so nothing on another project can be touched.
// - Video: too big to pass through here, so 'start' makes a Graph upload session and hands the phone its one-time upload
//   link (the phone PUTs straight to SharePoint, no token); 'tag' then sets ProjectId on that new file, only if it's a video
//   under 3 hours old with no project yet.
// - A photo is what its first bytes say (JPEG, PNG, WebP, HEIC), 30 MB at most, into CORE_SalesPictures, tagged ProjectId.
// - Writing needs this app's write grant on CORE_SalesPictures (Lists.SelectedOperations.Selected, write role on that
//   list only). Without it, an upload answers 403 not_allowed.
//
// App settings (Function App > Configuration), never in code — the same app registration as clientView:
//   CLIENT_VIEW_TENANT_ID, CLIENT_VIEW_CLIENT_ID, CLIENT_VIEW_CLIENT_SECRET

const TENANT = 'ff0e3f46-615a-4a22-8a80-4bb83d627785';   // public identifiers (same as lib/sherpa-auth.js)
const CORE_APP = '84b37f0e-b149-4089-9bdc-fc654715db23';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const LISTS = GRAPH + '/sites/bellweather.sharepoint.com:/sites/BWCore:/lists';
const MAX_BYTES = 30 * 1024 * 1024;

// ── who is calling: verify the Microsoft ID token ──
let _keys = null;
async function signingKeys(force) {
  if (!force && _keys && _keys.at > Date.now() - 6 * 3600e3) return _keys.list;
  const r = await fetch(`https://login.microsoftonline.com/${TENANT}/discovery/v2.0/keys`);
  if (!r.ok) throw Object.assign(new Error('keys ' + r.status), { status: 502 });
  _keys = { at: Date.now(), list: (await r.json()).keys || [] };
  return _keys.list;
}
const b64u = s => Buffer.from(String(s).replace(/-/g, '+').replace(/_/g, '/'), 'base64');
async function caller(request) {
  const no = () => Object.assign(new Error('unauthorized'), { status: 401 });
  const m = /^Bearer\s+([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)\.([A-Za-z0-9_-]+)$/.exec(request.headers.get('authorization') || '');
  if (!m) throw no();
  let head, claims; try { head = JSON.parse(b64u(m[1]).toString('utf8')); claims = JSON.parse(b64u(m[2]).toString('utf8')); } catch (e) { throw no(); }
  if (head.alg !== 'RS256' || !head.kid) throw no();
  let jwk = (await signingKeys()).find(k => k.kid === head.kid);
  if (!jwk) jwk = (await signingKeys(true)).find(k => k.kid === head.kid);   // Microsoft rotates keys
  if (!jwk) throw no();
  const key = crypto.createPublicKey({ key: { kty: jwk.kty, n: jwk.n, e: jwk.e }, format: 'jwk' });
  if (!crypto.verify('RSA-SHA256', Buffer.from(m[1] + '.' + m[2]), key, b64u(m[3]))) throw no();
  const now = Date.now() / 1000;
  if (claims.aud !== CORE_APP || claims.tid !== TENANT || claims.iss !== `https://login.microsoftonline.com/${TENANT}/v2.0`) throw no();
  if (!(claims.exp > now - 60) || (claims.nbf && claims.nbf > now + 300)) throw no();
  // a sign-in address (UPN) is often not the mail address (jwilhite@ signs in, joey@ gets mail): keep every one the token carries
  const ids = [claims.preferred_username, claims.email, claims.upn].map(v => String(v || '').trim().toLowerCase()).filter((v, i, a) => v && a.indexOf(v) === i);
  if (!ids.length) throw no();
  return { email: ids[0], ids, name: String(claims.name || '') };
}

// ── app-only Graph (same pattern as clientView) ──
let _tok = null;
async function appToken() {
  if (_tok && _tok.exp > Date.now() + 60000) return _tok.value;
  const t = process.env.CLIENT_VIEW_TENANT_ID, id = process.env.CLIENT_VIEW_CLIENT_ID, secret = process.env.CLIENT_VIEW_CLIENT_SECRET;
  if (!t || !id || !secret) throw Object.assign(new Error('not configured'), { status: 503 });
  const r = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(t)}/oauth2/v2.0/token`, {
    method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: id, client_secret: secret, grant_type: 'client_credentials', scope: 'https://graph.microsoft.com/.default' }),
  });
  if (!r.ok) throw Object.assign(new Error('token ' + r.status), { status: 502 });
  const j = await r.json();
  _tok = { value: j.access_token, exp: Date.now() + (Number(j.expires_in) || 3000) * 1000 };
  return _tok.value;
}
async function gErr(r) {
  const t = await r.text().catch(() => ''); let c = ''; try { c = JSON.parse(t).error.code || ''; } catch (_) {}
  return Object.assign(new Error('graph ' + r.status + ' ' + c + ' ' + t.slice(0, 300)), { status: r.status === 401 || r.status === 403 ? 403 : r.status === 404 ? 404 : r.status === 409 || r.status === 423 ? r.status : 502 });
}
async function g(url, opts = {}) {
  const r = await fetch(url, { ...opts, headers: { Authorization: 'Bearer ' + await appToken(), ...(opts.headers || {}) } });
  if (!r.ok) throw await gErr(r);
  return r.status === 204 ? {} : r.json();
}
async function gAll(url, headers) { let out = [], next = url, n = 0; while (next && n++ < 20) { const j = await g(next, { headers }); out = out.concat(j.value || []); next = j['@odata.nextLink'] || null; } return out; }

// ── cached reads (a few minutes; SharePoint stays the source) ──
const cache = {};
async function cached(key, ms, fn) { const c = cache[key]; if (c && c.at > Date.now() - ms) return c.v; const v = await fn(); cache[key] = { at: Date.now(), v }; return v; }
const team = () => cached('team', 10 * 60e3, async () => {
  // the column labeled WorkEmail is internally 'email' (Pipeline v961); it may hold several addresses split by ; or ,
  const rows = await gAll(`${LISTS}/CORE_TeamMembers/items?$expand=fields($select=Title,EmployeeName,email)&$select=id,fields&$top=999`);
  const byEmail = new Map(), byName = new Map();
  rows.forEach(r => { const f = r.fields || {}; const n = f.EmployeeName || f.Title || '';
    String(f.email || '').toLowerCase().split(/[;,\s]+/).map(x => x.trim()).filter(x => x.includes('@')).forEach(e => byEmail.set(e, n));
    if (n) byName.set(n.trim().toLowerCase(), n); });
  return { byEmail, byName };
});
const projects = () => cached('projects', 3 * 60e3, async () => {
  const rows = await gAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=ClientName,Title,ProjectName,Address,PipelineStage,Status,SalesPerson)&$select=id,fields&$top=999`);
  return rows.map(it => { const f = it.fields || {}; return { id: String(it.id), client: f.ClientName || '', title: f.Title || '', name: f.ProjectName || f.ClientName || f.Title || ('Project #' + it.id),
    address: f.Address || '', stage: f.PipelineStage || f.Status || 'Lead', sales: f.SalesPerson || '' }; });
});
const picCols = () => cached('piccol', 60 * 60e3, async () => {   // same runtime column discovery as Projects Manager / I&E
  const names = ((await g(`${LISTS}/CORE_SalesPictures/columns?$select=name`)).value || []).map(c => c.name);
  const pid = names.find(n => /^project.?id$/i.test(n)) || names.find(n => /project/i.test(n) && /id/i.test(n));
  if (!pid) throw Object.assign(new Error('Sales Pictures has no ProjectId column'), { status: 500 });
  return { pid, sort: names.find(n => /^sort.?order$/i.test(n)) || null };
});
const VIDEO_EXT = /^(mov|mp4|m4v|3gp|webm)$/i;
async function pool(items, n, fn) { const out = []; let i = 0; await Promise.all(Array.from({ length: Math.min(n, items.length) }, async () => { while (i < items.length) { const k = i++; out[k] = await fn(items[k]); } })); return out; }
async function projectItems(pid, cols) {
  return gAll(`${LISTS}/CORE_SalesPictures/items?$filter=fields/${cols.pid} eq '${pid}'&$select=id,createdDateTime&$expand=fields($select=${cols.pid}${cols.sort ? ',' + cols.sort : ''}),driveItem($select=id,name,file,video)&$top=999`,
    { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' });
}
const picDrive = () => cached('drive', 24 * 3600e3, async () => `${GRAPH}/drives/${(await g(`${LISTS}/CORE_SalesPictures/drive?$select=id`)).id}`);

/* a picture is what its first bytes say it is, whatever the phone claims */
function picType(b) {
  if (b.length < 16) return null;
  if (b[0] === 0xFF && b[1] === 0xD8 && b[2] === 0xFF) return 'jpg';
  if (b[0] === 0x89 && b.toString('latin1', 1, 4) === 'PNG') return 'png';
  if (b.toString('latin1', 0, 4) === 'RIFF' && b.toString('latin1', 8, 12) === 'WEBP') return 'webp';
  if (b.toString('latin1', 4, 8) === 'ftyp' && /^(heic|heix|hevc|heim|heis|mif1|msf1)$/.test(b.toString('latin1', 8, 12))) return 'heic';
  return null;
}
const ID = /^\d{1,9}$/;
const safeName = (s, ext) => {
  const base = String(s || '').replace(/\.[A-Za-z0-9]{2,5}$/, '').replace(/[\\/:*?"<>|#%\u0000-\u001f]+/g, '-').replace(/^[.\s~-]+|[.\s]+$/g, '').slice(0, 100);
  return (base || 'Photo ' + new Date().toISOString().slice(0, 16).replace(/[T:]/g, ' ')) + '.' + ext;
};

app.http('salesPhotos', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous', // gated by caller() (Microsoft ID token + Team Members), plus CORS to the GitHub Pages origin
  handler: async (request, context) => {
    const headers = { 'Cache-Control': 'no-store', 'X-Robots-Tag': 'noindex, nofollow' };
    const out = (status, jsonBody) => ({ status, headers, jsonBody });
    const op = request.query.get('op') || '';
    try {
      const who = await caller(request);
      const roster = await team();
      const hit = who.ids.find(e => roster.byEmail.has(e));
      // same tiers as the Pipeline: an email that matches, else the exact Microsoft display name (the token is already ours)
      const teamName = hit ? roster.byEmail.get(hit) : roster.byName.get(who.name.trim().toLowerCase());
      if (teamName === undefined) return out(403, { error: 'not_team', signedInAs: who.ids.join(', ') });

      if (op === 'projects' && request.method === 'GET') {
        return out(200, { me: { email: who.email, name: who.name, teamName }, projects: await projects() });
      }
      const pid = String(request.query.get('project') || '');
      if (!ID.test(pid) || !(await projects()).some(p => p.id === pid)) {
        cache.projects = null;   // a project made in the last few minutes
        if (!ID.test(pid) || !(await projects()).some(p => p.id === pid)) return out(404, { error: 'no_project' });
      }
      const cols = op === 'note' ? null : await picCols();
      const col = cols && cols.pid;

      if (op === 'count' && request.method === 'GET') {
        const rows = await gAll(`${LISTS}/CORE_SalesPictures/items?$filter=fields/${col} eq '${pid}'&$select=id&$top=999`, { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' });
        return out(200, { count: rows.length });
      }

      if (op === 'upload' && request.method === 'POST') {
        const buf = Buffer.from(await request.arrayBuffer());
        if (buf.length > MAX_BYTES) return out(413, { error: 'too_big' });
        const ext = picType(buf);
        if (!ext) return out(415, { error: 'not_a_picture' });
        const name = safeName(request.query.get('name'), ext);
        const drive = await picDrive();
        const it = await g(`${drive}/root:/${encodeURIComponent(name)}:/content?@microsoft.graph.conflictBehavior=rename`,
          { method: 'PUT', headers: { 'Content-Type': ext === 'jpg' ? 'image/jpeg' : 'image/' + ext }, body: buf });
        for (let a = 0; ; a++) {   // the new file's list item can take a moment to exist
          try { await g(`${drive}/items/${it.id}/listItem/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ [col]: pid }) }); break; }
          catch (e) { if (a < 3 && [404, 409, 423].includes(e.status)) { await new Promise(r => setTimeout(r, 800 * (a + 1))); continue; } throw e; }
        }
        context.log(`salesPhotos: ${who.email} added ${it.name} to project ${pid}`);
        return out(200, { ok: true, name: it.name });
      }
      if (op === 'list' && request.method === 'GET') {
        const rows = await projectItems(pid, cols);
        const drive = await picDrive();
        const list = await pool(rows, 6, async r => {
          const d = r.driveItem || {}, f = r.fields || {};
          const video = !!d.video || /^video\//.test((d.file || {}).mimeType || '') || VIDEO_EXT.test((String(d.name || '').match(/\.([^.]+)$/) || [])[1] || '');
          let thumb = null; try { const t = await g(`${drive}/items/${d.id}/thumbnails?$select=medium`); thumb = (((t.value || [])[0] || {}).medium || {}).url || null; } catch (e) {}
          const so = cols.sort ? Number(f[cols.sort]) : NaN;
          return { id: String(r.id), name: d.name || '', video, thumb, sort: Number.isFinite(so) ? so : null, at: r.createdDateTime || '' };
        });
        list.sort((a, b) => ((a.sort == null) - (b.sort == null)) || (a.sort - b.sort) || String(a.at).localeCompare(String(b.at)));
        return out(200, { items: list, canReorder: !!cols.sort });
      }
      if (op === 'delete' && request.method === 'POST') {
        const id = String(request.query.get('item') || '');
        if (!ID.test(id)) return out(400, { error: 'bad_request' });
        let it; try { it = await g(`${LISTS}/CORE_SalesPictures/items/${id}?$select=id&$expand=fields($select=${col})`); } catch (e) { if (e.status === 404) return out(404, { error: 'gone' }); throw e; }
        if (String((it.fields || {})[col] || '') !== pid) return out(404, { error: 'gone' });
        await g(`${LISTS}/CORE_SalesPictures/items/${id}`, { method: 'DELETE' });
        context.log(`salesPhotos: ${who.email} deleted item ${id} from project ${pid}`);
        return out(200, { ok: true });
      }
      if (op === 'order' && request.method === 'POST') {
        if (!cols.sort) return out(409, { error: 'no_sort' });
        let body; try { body = await request.json(); } catch (e) { return out(400, { error: 'bad_request' }); }
        const ids = Array.isArray(body && body.ids) ? body.ids.map(String) : [];
        const mine = new Set((await projectItems(pid, cols)).map(r => String(r.id)));
        if (!ids.length || ids.length > 999 || new Set(ids).size !== ids.length || ids.some(x => !mine.has(x))) return out(409, { error: 'changed' });
        await pool(ids.map((x, i) => [x, i]), 4, ([x, i]) => g(`${LISTS}/CORE_SalesPictures/items/${x}/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ [cols.sort]: i }) }));
        return out(200, { ok: true });
      }
      if (op === 'start' && request.method === 'POST') {
        const ext = ((String(request.query.get('name') || '').match(/\.([A-Za-z0-9]{2,5})$/) || [])[1] || '').toLowerCase();
        if (!VIDEO_EXT.test(ext)) return out(415, { error: 'not_a_video' });
        const size = Number(request.query.get('size') || 0);
        if (!(size > 0) || size > 4 * 1024 ** 3) return out(413, { error: 'too_big' });
        const name = safeName(request.query.get('name'), ext);
        const s2 = await g(`${await picDrive()}/root:/${encodeURIComponent(name)}:/createUploadSession`, { method: 'POST', headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }) });
        return out(200, { uploadUrl: s2.uploadUrl });
      }
      if (op === 'tag' && request.method === 'POST') {
        const id = String(request.query.get('item') || '');
        if (!/^[A-Za-z0-9!_-]{1,120}$/.test(id)) return out(400, { error: 'bad_request' });
        const drive = await picDrive();
        let d; try { d = await g(`${drive}/items/${id}?$select=id,name,createdDateTime&$expand=listItem($select=id;$expand=fields($select=${col}))`); } catch (e) { if (e.status === 404) return out(404, { error: 'gone' }); throw e; }
        const ext = ((String(d.name || '').match(/\.([^.]+)$/) || [])[1] || '');
        const have = String((((d.listItem || {}).fields) || {})[col] || '');
        if (have === pid) return out(200, { ok: true });
        if (have || !VIDEO_EXT.test(ext) || !(Date.now() - new Date(d.createdDateTime).getTime() < 3 * 3600e3)) return out(409, { error: 'not_yours' });
        for (let a = 0; ; a++) {
          try { await g(`${drive}/items/${id}/listItem/fields`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ [col]: pid }) }); break; }
          catch (e) { if (a < 3 && [404, 409, 423].includes(e.status)) { await new Promise(r => setTimeout(r, 800 * (a + 1))); continue; } throw e; }
        }
        context.log(`salesPhotos: ${who.email} added video ${d.name} to project ${pid}`);
        return out(200, { ok: true });
      }
      if (op === 'note' && request.method === 'POST') {
        let body; try { body = await request.json(); } catch (e) { return out(400, { error: 'bad_request' }); }
        const text = String((body && body.text) || '').replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim();
        if (!text) return out(400, { error: 'empty' });
        if (text.length > 20000) return out(413, { error: 'too_long' });
        const it = await g(`${LISTS}/CORE_ProjectMessages/items`, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ fields: {
          Title: text.replace(/\s+/g, ' ').slice(0, 80), ProjectId: pid, Body: text, AuthorName: who.name || teamName || who.email, AuthorEmail: who.email, Stage: 'phone' } }) });
        context.log(`salesPhotos: ${who.email} posted note ${it.id} on project ${pid}`);
        return out(200, { ok: true });
      }
      return out(400, { error: 'bad_request' });
    } catch (e) {
      context.log('salesPhotos ' + op + ': ' + (e.message || e));
      if (e.status === 401) return out(401, { error: 'sign_in' });
      if (e.status === 403) return out(403, { error: 'not_allowed' });
      if (e.status === 503) return out(503, { error: 'not_configured' });
      return out(502, { error: 'failed' });
    }
  },
});
