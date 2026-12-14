const { app } = require('@azure/functions');

// Client selections link: a client opens https://bellweatherllc.github.io/tools/selections/client.html#k=<code>
// with no Microsoft sign-in. The page sends the code here; this function checks it and returns that ONE job's
// selections, read with this function's own app-only Graph access (Sites.Selected, read, BWCore only).
//
// Security:
// - The code is checked HERE, on the server. CORS is not access control.
// - A code maps to exactly one job. Codes are rows in CORE_SelectionDesignDocs (Job '_links', Collection 'clientLinks',
//   DocId = the code, Data {job, active}). Turning a link off in the Design screen deletes the row; the code stops working at once.
// - Choice descriptions are cut to spec lines and public links (safeDesc); BuilderTrend notes never leave.
// - Only what the client view shows leaves here: selections, choices, allowances, project settings, mood boards,
//   confirmed meeting recaps, picture thumbnails (Kind Image only). Never internal notes, builder costs, quotes,
//   schedules, other jobs, or anything on the shared library. Contacts: Designer 1 and PM names from the Pipeline, emails from Team Members.
//   Upcoming meetings: date and title only (never the agenda or notes).
// - Graph thumbnail links expire (about an hour); they are fetched fresh on every request and never stored.
// - Edit client view (Design v28): a selection a designer hid (DesignData.clientHidden) or one in a hidden room (portal settings
//   hiddenRooms, room keys) is dropped HERE, with its choices, allowance and pictures, so it never reaches the client.
//   The cover photo (portal settings cover.fileId) and room pictures (roomPics {roomKey: [ids]}, renderings and room photos) are sent
//   only if each is a picture in this job's files, and never for a hidden room.
// - Options (Byron, 2026-12-03): an option leaves here only once it is chosen (ChoiceStatus Selected, or the selection's approval names
//   it) or the designer ticked "Show client" on it (DesignData.clientShow). Other options, and their pictures, never reach the client.
// - Prices (Byron, 2026-12-03): settings.clientPrice 'none' means no money leaves here: option prices (PriceCents, eachCents), selection
//   totals, allowance amounts and the prices in meeting recaps are removed. 'delta' (over/under only) and 'full' send prices as before.
//
// - Comments (designer feedback step 9, 2026-12-14): only Audience Client comments on selections the client can see, never Internal
//   notes, never removed ones, and no email addresses. The client may post (op 'comment') and edit a client post for 10 minutes
//   (op 'edit'); nothing else is written. Writes need this app's write grant on CORE_SelectionComments (Lists.SelectedOperations.Selected,
//   write role on that list only). Without it, a post answers 403 not_allowed and the page says comments aren't open yet.
// - Pictures on comments (Byron, 2026-12-14): a client post may carry up to 6 pictures (JPEG, PNG or WebP, 5 MB each; the page shrinks
//   them first). They go to the CORE_SelectionCommentFiles library under the job's folder, tagged Job and CommentId, and the comment's
//   Files column lists them. Pictures leave here only as fresh thumbnail links, and only on comments the client may see. Writing them
//   needs the same write grant on CORE_SelectionCommentFiles.
//
// App settings (Function App > Configuration), never in code:
//   CLIENT_VIEW_TENANT_ID, CLIENT_VIEW_CLIENT_ID, CLIENT_VIEW_CLIENT_SECRET

const GRAPH = 'https://graph.microsoft.com/v1.0';
const LISTS = GRAPH + '/sites/bellweather.sharepoint.com:/sites/BWCore:/lists';
const SEL = {
  S: 'Title,Job,Category,Location,SelectionTotalCents,AllowanceLookupId,DesignKey,DesignStatus,DesignData',
  C: 'Title,Job,SelectionLookupId,Description,PriceCents,ChoiceStatus,DesignKey,DesignData',
  A: 'Title,Job,AllowanceCents',
  D: 'Title,Job,Collection,DocId,Data',
};
const CODE = /^[A-Za-z0-9_-]{32,64}$/;
const CLIENT_DOCS = new Set(['portal', 'boards', 'meetings']);
const TEAM_ONLY_ITEM = ['followUp', 'basis', 'calc', 'deps'];  // never shown to clients (team notes, follow-ups, quantity calculators, Design v68 dependency links)
const TEAM_ONLY_SETTINGS = ['pipelineUrl', 'targetBudgetCents', 'hiddenRooms', 'cover'];
// the same room key as design.html roomKey(): mood boards, room notes and hidden rooms are keyed by it
const roomKey = r => 'r-' + (String(r || 'room').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 80) || 'room');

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
async function g(url) {
  const r = await fetch(url, { headers: { Authorization: 'Bearer ' + await appToken() } });
  if (!r.ok) throw Object.assign(new Error('graph ' + r.status), { status: r.status === 404 ? 404 : 502 });
  return r.json();
}
/* a failed write keeps Graph's own status and error code (e.g. 400 invalidRequest) for the log and a short reference for the page */
async function gErr(r) { const t = await Promise.resolve().then(() => r.text()).catch(() => ''); let c = ''; try { c = JSON.parse(t).error.code || ''; } catch (_) {}
  return Object.assign(new Error('graph ' + r.status + ' ' + c + ' ' + t.slice(0, 300)), { status: r.status === 403 || r.status === 401 ? 403 : r.status === 404 ? 404 : 502, ref: r.status + (c ? '-' + String(c).replace(/[^A-Za-z0-9]/g, '').slice(0, 40) : '') }); }
async function gw(url, method, body) {
  const r = await fetch(url, { method, headers: { Authorization: 'Bearer ' + await appToken(), 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  if (!r.ok) throw await gErr(r);
  return r.status === 204 ? {} : r.json();
}
const CM_SEL = 'Job,SelectionLookupId,PostedBy,PostedAt,Body,CommentSource,Audience,PostedByRole,ReplyToId,Files,EditedAt,RemovedAt';
const EDIT_MS = 10 * 60 * 1000;
/* The project's ClientName ("Jane & John Smith", "Smith, Jane and John", "Jane Smith / John Doe") as one entry per person, so the
   client taps their name instead of typing it (Byron, 2026-12-14). A first name alone takes the shared last name. At most four. */
function clientNames(raw) {
  let s = String(raw || '').replace(/\s+/g, ' ').trim(); if (!s) return [];
  const c = s.split(',');
  const sep = /\s*(?:&|\+|\/|;|,|\band\b)\s*/i;
  if (c.length === 2 && !/\s/.test(c[0].trim()) && c[1].trim() && c[1].split(sep).every(x => !/\s/.test(x.trim()))) s = c[1].trim() + ' ' + c[0].trim();   // "Smith, Jane and John"
  const parts = s.split(sep).map(x => x.trim()).filter(Boolean);
  if (parts.length < 2) return [s.slice(0, 80)];
  const w = parts[parts.length - 1].split(' '), sur = w.length > 1 ? w[w.length - 1] : '';
  return [...new Set(parts.map(x => (x.includes(' ') || !sur ? x : x + ' ' + sur).slice(0, 80)))].slice(0, 4);
}
const projectOf = async job => (await gAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=JobCode,ClientName)&$top=999`).catch(() => []))
  .find(r => String(r.fields.JobCode || '').trim().toUpperCase() === job.trim().toUpperCase());
const PIC_LIB = `${LISTS}/CORE_SelectionCommentFiles/drive`;
/* pictures are written and read by the library's drive id (/drives/{id}/root:/folder/file:/content): a second ':/path:' inside the
   path-addressed site (sites/host:/sites/BWCore:/...) isn't one Graph reliably parses */
let _picDrive = null;
const picDrive = async () => _picDrive || (_picDrive = `${GRAPH}/drives/${(await g(`${PIC_LIB}?$select=id`)).id}`);
const filesOf = f => { const a = parseJ(f.Files); return (Array.isArray(a) ? a : []).filter(x => x && /^[A-Za-z0-9!_-]{1,120}$/.test(String(x.i || ''))).slice(0, 6).map(x => ({ id: String(x.i), name: String(x.n || 'picture').slice(0, 120) })); };
const cmOut = r => { const f = r.fields || {}; return { id: String(r.id), sel: String(f.SelectionLookupId), by: f.PostedBy || '', at: f.PostedAt || '', body: f.Body || '',
  role: f.PostedByRole || '', src: f.CommentSource || 'BuilderTrend', reply: f.ReplyToId || null, edited: f.EditedAt || null, files: filesOf(f) }; };
async function gput(url, buf, type) {
  const r = await fetch(url, { method: 'PUT', headers: { Authorization: 'Bearer ' + await appToken(), 'Content-Type': type }, body: buf });
  if (!r.ok) throw await gErr(r);
  return r.json();
}
/* a picture is what its first bytes say it is, whatever the page claims */
const picType = b => b.length > 12 && b[0] === 0xFF && b[1] === 0xD8 && b[2] === 0xFF ? 'image/jpeg' : b.length > 12 && b[0] === 0x89 && b.toString('latin1', 1, 4) === 'PNG' ? 'image/png'
  : b.length > 12 && b.toString('latin1', 0, 4) === 'RIFF' && b.toString('latin1', 8, 12) === 'WEBP' ? 'image/webp' : null;
const EXT = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp' };
const clientCm = f => f && f.Audience === 'Client' && !f.RemovedAt;
async function gAll(url) { let out = [], next = url, n = 0; while (next && n++ < 20) { const j = await g(next); out = out.concat(j.value || []); next = j['@odata.nextLink'] || null; } return out; }
const enc = v => encodeURIComponent(String(v).replace(/'/g, "''"));
const byJob = (list, job, sel) => gAll(`${LISTS}/${list}/items?$filter=fields/Job eq '${enc(job)}'&$expand=fields($select=${sel})&$top=999`);
/* Selections budget (2026-12-08; the same rules as lib/selections-budget.js, which Design and Sales use): totals only, worked out here
   from every selection and option, so the client's three numbers match Sales even though the client sees only some options.
   The overage rule is CORE_SelectionDesignDocs Job '_config' / config / overageRule (edited in the Admin panel). Direct cost only. */
const RULE0 = { graceBelowPct: 2, bands: [{ fromPct: 2, ratePct: 20 }, { fromPct: 6, ratePct: 30 }, { fromPct: 10, ratePct: 40 }], talkFromPct: 10 };
function cleanRule(r) {
  r = r && typeof r === 'object' ? r : {}; const n = v => { if (v == null || v === '') return null; const x = Number(v); return Number.isFinite(x) ? x : null; };
  const bands = (Array.isArray(r.bands) ? r.bands : RULE0.bands).map(b => ({ fromPct: n(b && b.fromPct), ratePct: n(b && b.ratePct) })).filter(b => b.fromPct != null && b.ratePct != null && b.fromPct >= 0 && b.ratePct >= 0).sort((a, b) => a.fromPct - b.fromPct);
  const g = n(r.graceBelowPct), t = n(r.talkFromPct);
  return { graceBelowPct: g != null && g >= 0 ? g : RULE0.graceBelowPct, bands, talkFromPct: t != null && t >= 0 ? t : null };
}
function budgetOf(S, C, A, rule) {
  const pj = x => { try { const v = JSON.parse(x || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; } };
  const alw = new Map(A.map(a => [String(a.id), a])), chBy = new Map();
  for (const c of C) { if (c.fields.ChoiceStatus === 'Removed') continue; const k = String(c.fields.SelectionLookupId); if (!chBy.has(k)) chBy.set(k, []); chBy.get(k).push(c); }
  const t = { allow: 0, n: 0, apprN: 0, apprAllow: 0, apprSpend: 0, apprDiff: 0, openN: 0, openAllow: 0, pricedOpenN: 0, unpricedN: 0, lo: 0, hi: 0 };
  for (const s of S) {
    const f = s.fields, dd = pj(f.DesignData); if (f.DesignStatus === 'removed' || (dd.allowanceType && dd.allowanceType !== 'amount')) continue;
    const live = chBy.get(String(s.id)) || [], key = c => c.fields.DesignKey || ('sp-' + c.id), sel = live.filter(c => c.fields.ChoiceStatus === 'Selected');
    const ap = (dd.approval && dd.approval.optionId) || (sel.length ? key(sel[0]) : null), ds = f.DesignStatus || (sel.length ? 'selected' : 'open');
    const ch = ap ? live.find(c => key(c) === ap) : null, also = ch && dd.approval && Array.isArray(dd.approval.also) ? dd.approval.also.map(id => live.find(c => key(c) === id)).filter(Boolean) : [];
    const a0 = f.AllowanceLookupId != null && alw.get(String(f.AllowanceLookupId)), a = Math.round(Number(a0 && a0.fields.AllowanceCents) || 0);
    const price = ch && ch.fields.PriceCents != null ? [ch].concat(also).reduce((x, c) => x + (Number(c.fields.PriceCents) || 0), 0) : null;
    t.n++; t.allow += a;
    // approved as on Sales: a chosen option with a price
    if ((ds === 'selected' || ds === 'decided') && price != null && price > 0) { t.apprN++; t.apprAllow += a; t.apprSpend += price; t.apprDiff += price - a; t.lo += price - a; t.hi += price - a; continue; }
    t.openN++; t.openAllow += a;
    const ps = live.map(c => Number(c.fields.PriceCents)).filter(p => Number.isFinite(p) && p > 0).sort((x, y) => x - y);
    if (ps.length) { t.pricedOpenN++; t.lo += ps[0] - a; t.hi += ps[ps.length - 1] - a; } else t.unpricedN++;
  }
  t.left = t.allow - t.apprSpend; t.rule = rule; return t;
}
const parseJ = s => { try { const v = JSON.parse(s || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; } };
const strip = (json, keys) => { const o = parseJ(json); for (const k of keys) delete o[k]; return JSON.stringify(o); };
/* BuilderTrend descriptions carry internal notes (pricing sources, quotes, people's names). Clients get only spec lines
   (Manufacturer, Model, Finish, Size and the like, with no $ amounts) and public product links; everything else is dropped. */
const SAFE_KEYS = /^(manufacturer|mfr|maker|brand|model|model #|model number|sku|finish|color|colour|size|dimensions?|style|material|type|series|collection|lead time|link|product page|spec sheet)$/i;
function safeDesc(d) {
  const out = [];
  for (const raw of String(d || '').split('\n')) {
    const l = raw.replace(/^[•◦\s-]+/, '').trim(); const m = l.match(/^([A-Za-z][A-Za-z /#&-]{1,28}?)\s*:\s*(.{1,120})$/);
    if (m && SAFE_KEYS.test(m[1].trim()) && !/\$|quote|pricing|price|allowance|@/i.test(m[2])) { const v = m[2].trim(); if (!/https?:/i.test(v) || /^https:\/\//i.test(v) && !/sharepoint|buildertrend|onedrive|1drv/i.test(v)) out.push(m[1].trim() + ': ' + v.split(/[?#]/)[0]); }
  }
  return [...new Set(out)].join('\n');
}
async function pool(items, n, fn) { const out = []; let i = 0; await Promise.all(Array.from({ length: Math.min(n, items.length) }, async () => { while (i < items.length) { const k = i++; out[k] = await fn(items[k]); } })); return out; }

/* The client's two writes. The selection must be one the client can see; a reply must answer a client-facing comment on this job. */
async function cmWrite(op, body, job, headers, context) {
  const bad = e => ({ status: 400, headers, jsonBody: { error: e } });
  const text = String(body.body || '').trim();
  const pics = op === 'comment' && Array.isArray(body.pics) ? body.pics : [];
  if (pics.length > 6) return bad('too_many_pictures');
  const bufs = [];
  for (const p of pics) { const b = Buffer.from(String((p && p.data) || ''), 'base64'), t = picType(b); if (!t || b.length > 5 * 1024 * 1024) return bad('bad_picture'); bufs.push({ b, t }); }
  if ((!text && !bufs.length) || text.length > 4000) return bad('bad_body');
  try {
    if (op === 'edit') {
      const id = String(body.id || ''); if (!/^\d{1,12}$/.test(id)) return bad('bad_id');
      const it = await g(`${LISTS}/CORE_SelectionComments/items/${id}?$expand=fields($select=${CM_SEL})`);
      const f = it.fields || {};
      if (f.Job !== job || !clientCm(f) || f.PostedByRole !== 'Client' || f.CommentSource !== 'CORE') return { status: 404, headers, jsonBody: { error: 'not_found' } };
      if (!(Date.now() - new Date(f.PostedAt).getTime() < EDIT_MS)) return { status: 409, headers, jsonBody: { error: 'too_late' } };
      const at = new Date().toISOString();
      await gw(`${LISTS}/CORE_SelectionComments/items/${id}/fields`, 'PATCH', { Body: text, EditedAt: at });
      return { status: 200, headers, jsonBody: { ok: true, row: cmOut({ id, fields: { ...f, Body: text, EditedAt: at } }) } };
    }
    const name = String(body.name || '').trim().replace(/\s+/g, ' ').slice(0, 80);
    if (!name) return bad('no_name');
    const pr = await projectOf(job), names = clientNames(pr && pr.fields.ClientName);
    if (names.length && !names.includes(name)) return bad('bad_name');   // with names on the project, the post is under one of them
    const selId = String(body.sel || ''); if (!/^\d{1,12}$/.test(selId)) return bad('bad_sel');
    const [S, D] = await Promise.all([byJob('CORE_Selections', job, 'Job,Location,DesignStatus,DesignData'), byJob('CORE_SelectionDesignDocs', job, SEL.D)]);
    const setRow = D.find(d => d.fields.Collection === 'portal' && d.fields.DocId === 'settings');
    const hidden = new Set((parseJ(setRow && setRow.fields.Data).hiddenRooms || []).map(String));
    const s = S.find(x => String(x.id) === selId);
    if (!s || s.fields.DesignStatus === 'removed' || parseJ(s.fields.DesignData).clientHidden || hidden.has(roomKey(s.fields.Location || 'Unassigned'))) return { status: 404, headers, jsonBody: { error: 'not_found' } };
    let reply = null;
    if (body.reply != null && body.reply !== '') {
      reply = String(body.reply); if (!/^\d{1,12}$/.test(reply)) return bad('bad_reply');
      const q = await g(`${LISTS}/CORE_SelectionComments/items/${reply}?$expand=fields($select=${CM_SEL})`).catch(() => null);
      if (!q || !q.fields || q.fields.Job !== job || !clientCm(q.fields)) return bad('bad_reply');
    }
    const at = new Date().toISOString(), stamp = at.replace(/[^0-9]/g, '').slice(0, 14), folder = String(job).replace(/[^A-Za-z0-9 _-]/g, '_').slice(0, 60) || 'job';
    const files = [];
    for (let i = 0; i < bufs.length; i++) try {
      const fname = `${stamp}-client-${i + 1}.${EXT[bufs[i].t]}`;
      const it = await gput(`${await picDrive()}/root:/${encodeURIComponent(folder)}/${fname}:/content?@microsoft.graph.conflictBehavior=rename`, bufs[i].b, bufs[i].t);
      files.push({ i: String(it.id), n: fname });
    } catch (e) { e.step = 'picture'; throw e; }
    const fields = { Title: (name + ' (client)').slice(0, 255), Job: job, SelectionLookupId: selId, PostedBy: name, PostedAt: at, Body: text,
      CommentSource: 'CORE', Audience: 'Client', PostedByRole: 'Client', PostedByEmail: '' };
    if (reply) fields.ReplyToId = reply;
    if (files.length) fields.Files = JSON.stringify(files);
    const r = await gw(`${LISTS}/CORE_SelectionComments/items`, 'POST', { fields }).catch(e => { e.step = 'save'; throw e; });
    for (const f of files) await gw(`${await picDrive()}/items/${f.i}/listItem/fields`, 'PATCH', { Job: job, CommentId: String(r.id) }).catch(() => {});   // tags help a person find them; the comment works without
    context.log(`clientView: ${job} comment`);
    return { status: 200, headers, jsonBody: { ok: true, row: cmOut({ id: r.id, fields }) } };
  } catch (e) {
    context.error('clientView comment failed:', e.step || '', e.message);
    if (e.status === 403) return { status: 403, headers, jsonBody: { error: 'not_allowed' } };
    if (e.status === 404) return { status: 404, headers, jsonBody: { error: (body.pics || []).length ? 'pictures_not_ready' : 'not_found' } };
    return { status: 502, headers, jsonBody: { error: 'unavailable', ref: [e.step, e.ref].filter(Boolean).join('-') || undefined } };
  }
}

app.http('clientView', {
  methods: ['POST'],
  authLevel: 'anonymous', // the link code in the body is the access check (below); CORS only limits which pages may call
  handler: async (request, context) => {
    const headers = { 'Cache-Control': 'no-store', 'X-Robots-Tag': 'noindex, nofollow' };
    let body; try { body = await request.json(); } catch (e) { return { status: 400, headers, jsonBody: { error: 'bad_request' } }; }
    const code = String((body && body.k) || '');
    if (!CODE.test(code)) return { status: 404, headers, jsonBody: { error: 'not_found' } };
    try {
      const links = await byJob('CORE_SelectionDesignDocs', '_links', SEL.D);
      const row = links.find(r => r.fields && r.fields.Collection === 'clientLinks' && r.fields.DocId === code);
      const link = row && parseJ(row.fields.Data);
      if (!link || !link.job || link.active === false) return { status: 404, headers, jsonBody: { error: 'not_found' } };
      const job = String(link.job);
      const op = String(body.op || '');
      if (op === 'comment' || op === 'edit') return await cmWrite(op, body, job, headers, context);
      const [S, C, A, D, P, F, CFG, CM] = await Promise.all([
        byJob('CORE_Selections', job, SEL.S), byJob('CORE_SelectionChoices', job, SEL.C), byJob('CORE_SelectionAllowances', job, SEL.A),
        byJob('CORE_SelectionDesignDocs', job, SEL.D),
        gAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=Title,JobCode,ProjectName,GanttData,DesignerName,PMName,Address,ClientName)&$top=999`).catch(() => []),
        gAll(`${LISTS}/CORE_SelectionFiles/items?$filter=fields/Job eq '${enc(job)}'&$expand=fields($select=Job,SelectionLookupId,ChoiceLookupId,Kind,FileLeafRef),driveItem($select=id,name)&$top=999`).catch(() => []),
        byJob('CORE_SelectionDesignDocs', '_config', SEL.D).catch(() => []),
        byJob('CORE_SelectionComments', job, CM_SEL).catch(() => []),   // before Selections Setup v17: no Audience column, so none sent
      ]);
      const setRow = D.find(d => d.fields.Collection === 'portal' && d.fields.DocId === 'settings');
      const settings = parseJ(setRow && setRow.fields.Data);
      const hiddenRooms = new Set((Array.isArray(settings.hiddenRooms) ? settings.hiddenRooms : []).map(String));
      const shown = s => !parseJ(s.fields.DesignData).clientHidden && !hiddenRooms.has(roomKey(s.fields.Location || 'Unassigned'));
      const sels = S.filter(s => s.fields.DesignStatus !== 'removed' && shown(s)).map(s => ({ id: s.id, fields: { ...s.fields, DesignData: strip(s.fields.DesignData, TEAM_ONLY_ITEM) } }));
      const selIds = new Set(sels.map(s => String(s.id)));
      const allowIds = new Set(sels.map(s => s.fields.AllowanceLookupId).filter(v => v != null).map(String));
      const coverId = settings.cover && settings.cover.fileId != null ? String(settings.cover.fileId) : '';
      const today = new Date().toISOString().slice(0, 10);
      const docs = D.filter(d => CLIENT_DOCS.has(d.fields.Collection)).map(d => {
        if (d.fields.Collection === 'portal') { const o = parseJ(d.fields.Data); for (const k of TEAM_ONLY_SETTINGS) delete o[k];
          for (const m of ['roomNotes', 'roomPics']) if (o[m] && typeof o[m] === 'object') for (const k of Object.keys(o[m])) if (hiddenRooms.has(k)) delete o[m][k];
          return { id: d.id, fields: { ...d.fields, Data: JSON.stringify(o) } }; }
        if (d.fields.Collection === 'boards' && hiddenRooms.has(String(d.fields.DocId))) return null;   // a hidden room's mood board
        if (d.fields.Collection !== 'meetings') return { id: d.id, fields: d.fields };
        const m = parseJ(d.fields.Data);
        if (m.confirmed) return { id: d.id, fields: d.fields };                                   // a confirmed recap, as the client initialled it
        if (m.date && m.date >= today) return { id: d.id, fields: { ...d.fields, Data: JSON.stringify({ date: m.date, title: m.title || '' }) } };   // the next meeting: date and title only
        return null;
      }).filter(Boolean);
      const pr = P.find(r => String(r.fields.JobCode || '').trim().toUpperCase() === job.trim().toUpperCase());
      const project = pr ? { ProjectName: pr.fields.ProjectName || '', GanttData: pr.fields.GanttData || '', Address: pr.fields.Address || '' } : null;   // the address the client already sees on the cover, from Projects Manager
      let contacts = [];
      if (pr) {
        const team = await gAll(`${LISTS}/CORE_TeamMembers/items?$expand=fields($select=Title,EmployeeName,email)&$top=999`).then(r => r.map(x => x.fields || {})).catch(() => []);
        const nz = x => String(x || '').trim().replace(/\s+/g, ' ').toLowerCase();
        const mail = n => { const t = team.find(f => nz(f.EmployeeName || f.Title) === nz(n)); return t ? String(t.email || '').split(/[;,]/)[0].trim() : ''; };
        contacts = [['Your designer', pr.fields.DesignerName], ['Your project manager', pr.fields.PMName]].map(([role, n]) => ({ role, name: String(n || '').trim(), email: mail(n) })).filter(c => c.name);
      }
      const isPic = x => x.fields && (x.fields.Kind === 'Image' || (!x.fields.Kind && /\.(jpe?g|png|gif|webp|heic)$/i.test(x.fields.FileLeafRef || '')));
      const selDD = new Map(sels.map(s => [String(s.id), parseJ(s.fields.DesignData)]));
      const showC = c => { if (c.fields.ChoiceStatus === 'Selected') return true; if (c.fields.ChoiceStatus === 'Removed') return false; const key = c.fields.DesignKey || ('sp-' + c.id), a = (selDD.get(String(c.fields.SelectionLookupId)) || {}).approval || {};
        return !!parseJ(c.fields.DesignData).clientShow || a.optionId === key || (Array.isArray(a.also) && a.also.includes(key)); };
      const visC = C.filter(c => selIds.has(String(c.fields.SelectionLookupId)) && showC(c)), visCIds = new Set(visC.map(c => String(c.id)));
      const pics = F.filter(x => isPic(x) && selIds.has(String(x.fields.SelectionLookupId || '')) && (x.fields.ChoiceLookupId == null || visCIds.has(String(x.fields.ChoiceLookupId)))).slice(0, 300);
      // wide pictures: the cover and each shown room's pictures, at most 60
      const rp = settings.roomPics && typeof settings.roomPics === 'object' ? settings.roomPics : {};
      const wideIds = [...new Set([coverId, ...Object.entries(rp).filter(([k]) => !hiddenRooms.has(k)).flatMap(([, v]) => Array.isArray(v) ? v.map(String) : [])].filter(Boolean))]
        .filter(id => F.some(x => String(x.id) === id && isPic(x))).slice(0, 60);
      const wideThumb = async id => { for (const sz of ['c1800x1800', 'large']) { try { const t = await g(`${LISTS}/CORE_SelectionFiles/items/${id}/driveItem/thumbnails?$select=${sz}`); const u = t.value && t.value[0] && t.value[0][sz] && t.value[0][sz].url; if (u) return u; } catch (e) {} } return ''; };
      const wide = {};
      (await pool(wideIds, 6, async id => [id, await wideThumb(id)])).forEach(([id, u]) => { if (u) wide[id] = u; });
      const cover = coverId && wide[coverId] ? { id: coverId, thumb: wide[coverId] } : null;
      const files = (await pool(pics, 8, async x => {
        try { const t = await g(`${LISTS}/CORE_SelectionFiles/items/${x.id}/driveItem/thumbnails?$select=c640x640,large,medium`); const s = t.value && t.value[0];
          return { id: x.id, sel: String(x.fields.SelectionLookupId || ''), choice: x.fields.ChoiceLookupId != null ? String(x.fields.ChoiceLookupId) : '', kind: 'Image', name: (x.driveItem && x.driveItem.name) || x.fields.FileLeafRef || '', thumb: (s && ((s.c640x640 && s.c640x640.url) || (s.large && s.large.url) || (s.medium && s.medium.url))) || '' };
        } catch (e) { return null; } })).filter(Boolean);
      context.log(`clientView: ${job} opened`);
      const noMoney = settings.clientPrice === 'none';
      const choices = visC.map(c => ({ id: c.id, fields: { ...c.fields, Description: safeDesc(c.fields.Description), ...(noMoney ? { PriceCents: null, DesignData: strip(c.fields.DesignData, ['eachCents']) } : {}) } }));
      const allows = A.filter(a => allowIds.has(String(a.id))).map(a => noMoney ? { id: a.id, fields: { ...a.fields, AllowanceCents: null } } : a);
      if (noMoney) {
        for (const x of sels) x.fields.SelectionTotalCents = null;
        for (const d of docs) if (d.fields.Collection === 'meetings') { const m = parseJ(d.fields.Data); for (const g of ['decisions', 'elsewhere']) if (m[g] && typeof m[g] === 'object') for (const k of Object.keys(m[g])) if (m[g][k] && typeof m[g][k] === 'object') delete m[g][k].PriceCents; d.fields = { ...d.fields, Data: JSON.stringify(m) }; }
      }
      const ruleRow = CFG.find(r => r.fields && r.fields.Collection === 'config' && r.fields.DocId === 'overageRule');
      const budget = noMoney ? null : budgetOf(S, C, A, cleanRule(ruleRow ? parseJ(ruleRow.fields.Data) : RULE0));
      // Design v103 (designer feedback step 7, D5): the selections budget from Sales, the one team-only setting the client's budget shows
      if (budget && Number(settings.targetBudgetCents) > 0) budget.total = Math.round(Number(settings.targetBudgetCents));
      const clients = pr ? clientNames(pr.fields.ClientName) : [];   // the people who may post: the client's own names, nothing else
      const M = CM.filter(r => clientCm(r.fields) && selIds.has(String(r.fields.SelectionLookupId))).map(cmOut);
      // comment pictures: fresh thumbnail links (small and large), at most 60 a load
      let nPic = 0;
      await pool(M.flatMap(m => m.files).filter(() => nPic++ < 60), 4, async f => { try { const t = await g(`${await picDrive()}/items/${f.id}/thumbnails?$select=c400x400,c1600x1600`); const s = t.value && t.value[0] || {};
        f.thumb = (s.c400x400 && s.c400x400.url) || ''; f.big = (s.c1600x1600 && s.c1600x1600.url) || f.thumb; } catch (e) { f.thumb = ''; f.big = ''; } });
      return { status: 200, headers, jsonBody: { job, S: sels, C: choices, A: allows, D: docs, project, contacts, files, cover, wide, budget, M, clients } };
    } catch (e) {
      context.error('clientView failed:', e.message);
      return { status: e.status === 503 ? 503 : 502, headers, jsonBody: { error: e.status === 503 ? 'not_configured' : 'unavailable' } };
    }
  },
});

module.exports = { clientNames };
