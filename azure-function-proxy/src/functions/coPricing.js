const { app } = require('@azure/functions');
const AnthropicMod = require('@anthropic-ai/sdk');
const Anthropic = AnthropicMod.default || AnthropicMod;

// coPricing — Change Order Estimator (change-order-estimator.html). One endpoint, five actions, picked by `action` in the body:
//   generateEstimate  a PM's description of the change → priced line items, assumptions, exclusions, client scope bullets
//   reviseEstimate    a plain-English instruction ("make it 3 outlets, drop the dumpster") → edits / deletes / adds to the lines
//   extractPrices     a sub quote, supplier invoice or price list (PDF, photo, CSV, text) → unit prices to review
//   materialPrices    the lines' materials → current Home Depot / Lowe's prices (Claude web search, limited to those two sites)
//   laborWages        BLS OEWS median hourly wages, national and for one metro area (no Claude call)
// Nothing is saved here; the page shows the result for the PM to review and saves to SharePoint itself.
//
// Who may call: anyone signed in to Microsoft with access to BWCore. The page sends its own Graph token (Authorization: Bearer …);
// this function asks Graph for the BWCore site with it, and refuses unless that works and the token is from Bellweather's tenant.
// So it is not an open endpoint, even though authLevel is anonymous (CORS also limits the calling pages to the GitHub Pages site).
//
// App settings (Function App > Settings > Environment variables), never in code:
//   ANTHROPIC_API_CO_ESTIMATING_KEY            its own Anthropic key, separate from the Selections key (Byron, 2026-12-02)
//   ANTHROPIC_CO_ESTIMATING_WORKSPACE_ID       only when that key was made outside any Anthropic workspace
//   BLS_API_KEY                                optional; without it BLS allows only a few requests a day
// Cost: generate/revise about 15–30 thousand input tokens each (mostly the cost database); live prices add web searches.

const TENANT = 'ff0e3f46-615a-4a22-8a80-4bb83d627785';   // Bellweather's Microsoft tenant (a public identifier)
const BWCORE = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore?$select=id';
const MODEL = 'claude-opus-5-5';
const BETAS = ['server-side-fallback-2026-07-01'];        // with fallbacks: 'default', a declined request re-runs on a fallback model
const KEY_VAR = 'ANTHROPIC_API_CO_ESTIMATING_KEY', WS_VAR = 'ANTHROPIC_CO_ESTIMATING_WORKSPACE_ID';
const TRADES = ['GC', 'DEM', 'CON', 'MAS', 'MET', 'CAR', 'TMP', 'DOR', 'FIN', 'SPC', 'FP', 'PLB', 'HVC', 'ELC', 'LV', 'SIT', 'OTH'];
const TRADE_NAMES = 'GC General Conditions, DEM Demolition, CON Concrete, MAS Masonry, MET Metals, CAR Carpentry & Casework, TMP Thermal & Moisture Protection, ' +
  'DOR Doors Frames & Hardware, FIN Finishes, SPC Specialties, FP Fire Protection & Alarm, PLB Plumbing, HVC HVAC, ELC Electrical, LV Low Voltage / Technology, SIT Sitework, OTH Other';

class Fail extends Error { constructor(status, code, message) { super(message); this.status = status; this.code = code; } }

/* ---------- who is calling ---------- */
function tokenTenant(tok) { try { return JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString('utf8')).tid || ''; } catch (e) { return ''; } }
async function allowed(request) {
  const h = request.headers.get('authorization') || '', tok = h.startsWith('Bearer ') ? h.slice(7).trim() : '';
  if (!tok || tokenTenant(tok) !== TENANT) return false;
  try { const r = await fetch(BWCORE, { headers: { Authorization: 'Bearer ' + tok } }); return r.ok; } catch (e) { return false; }
}

/* ---------- input clean-up ---------- */
const str = (v, n) => String(v == null ? '' : v).slice(0, n);
const numv = v => { const x = Number(v); return Number.isFinite(x) ? x : 0; };
const arr = (v, n) => Array.isArray(v) ? v.slice(0, n) : [];
const cleanCatalog = c => arr(c, 2000).map(i => ({ id: str(i.id, 60), cat: str(i.cat, 4), unit: str(i.unit, 12), desc: str(i.desc, 200), unit_cost: numv(i.unit_cost) }));
const cleanMissed = m => arr(m, 200).map(q => ({ check: str(q.check, 300), items: arr(q.items, 20).map(x => str(x, 60)) }));
const strList = v => arr(v, 60).map(x => str(x, 500));

/* ---------- Claude ---------- */
const textOf = msg => msg.content.filter(b => b.type === 'text').map(b => b.text).join('');
function checkStop(msg) {
  if (msg.stop_reason === 'refusal') throw new Fail(502, 'refusal', 'Claude declined this request. Reword the description and try again.');
  if (msg.stop_reason === 'max_tokens') throw new Fail(502, 'truncated', 'The answer was cut off because it was too long. Try a smaller change, or split it in two.');
}
async function structured(client, { system, content, schema, effort, maxTokens }) {
  const msg = await client.beta.messages.stream({
    model: MODEL, max_tokens: maxTokens || 32000, betas: BETAS, fallbacks: 'default',
    output_config: { effort, format: { type: 'json_schema', schema } },
    system, messages: [{ role: 'user', content }],
  }).finalMessage();
  checkStop(msg);
  return JSON.parse(textOf(msg));
}

/* ---------- schemas ---------- */
const LINE = {
  type: 'object', additionalProperties: false,
  required: ['item_id', 'description', 'category', 'unit', 'quantity', 'material', 'labor', 'equipment', 'subcontract', 'often_missed', 'reason'],
  properties: {
    item_id: { type: 'string', description: 'The cost database id this line uses, exactly as given. Empty string when nothing in the database fits.' },
    description: { type: 'string', description: 'Line description as it should appear on the estimate. Keep the database wording unless the job needs it more specific.' },
    category: { type: 'string', enum: TRADES },
    unit: { type: 'string', description: 'EA, LF, SF, SY, CY, HR, DAY, LS and so on. The database unit when item_id is set.' },
    quantity: { type: 'number', description: 'Quantity in that unit. Realistic, with waste where trades carry it.' },
    material: { type: 'number', description: 'Only when item_id is empty: material cost per unit, US national average 2026, dollars. 0 when item_id is set.' },
    labor: { type: 'number', description: 'Only when item_id is empty: labor cost per unit, dollars. 0 when item_id is set.' },
    equipment: { type: 'number', description: 'Only when item_id is empty: equipment cost per unit, dollars. 0 when item_id is set.' },
    subcontract: { type: 'number', description: 'Only when item_id is empty: subcontract cost per unit when a sub carries the whole item, dollars. 0 otherwise.' },
    often_missed: { type: 'boolean', description: 'True for items added because they are commonly missed on change orders (patching, protection, permits, cleanup, haul-off…), not because the description named them.' },
    reason: { type: 'string', description: 'One short sentence a PM reads on hover: why this line is here and how the quantity was reached.' },
  },
};
const LISTS = {
  assumptions: { type: 'array', items: { type: 'string' }, description: 'What the price assumes (access, existing conditions, working hours, who supplies what). Short, client-readable.' },
  exclusions: { type: 'array', items: { type: 'string' }, description: 'What is not included and a client might expect. Short, client-readable.' },
  scope_items: { type: 'array', items: { type: 'string' }, description: 'Client-facing scope of work bullets for the change order document. Plain language, no prices, no internal codes.' },
};
const GENERATE_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['title', 'lines', 'assumptions', 'exclusions', 'scope_items'],
  properties: { title: { type: 'string', description: 'Short change order title, e.g. "Add three kitchen outlets".' }, lines: { type: 'array', items: LINE }, ...LISTS },
};
const REVISE_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['edits', 'deletes', 'adds', 'assumptions', 'exclusions', 'scope_items'],
  properties: {
    edits: { type: 'array', items: { type: 'object', additionalProperties: false, required: ['line_id', 'quantity', 'description'], properties: {
      line_id: { type: 'string' }, quantity: { type: 'number', description: 'New quantity; repeat the current one if unchanged.' },
      description: { type: 'string', description: 'New description; empty string if unchanged.' } } } },
    deletes: { type: 'array', items: { type: 'string' }, description: 'line_id of each line to remove.' },
    adds: { type: 'array', items: LINE },
    ...Object.fromEntries(Object.entries(LISTS).map(([k, v]) => [k, { ...v, description: v.description + ' Return the full updated list.' }])),
  },
};
const PRICES_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['vendor', 'document_date', 'warnings', 'items'],
  properties: {
    vendor: { type: 'string', description: 'Company that issued the document. Empty if not shown.' },
    document_date: { type: 'string', description: 'Date of the document as YYYY-MM-DD. Empty if not shown.' },
    warnings: { type: 'array', items: { type: 'string' }, description: 'Anything the estimator should know: prices that include tax or delivery, unclear units, expired quote, pages that could not be read.' },
    items: { type: 'array', items: { type: 'object', additionalProperties: false,
      required: ['description', 'unit', 'unit_cost', 'cost_type', 'category', 'match_id', 'notes'],
      properties: {
        description: { type: 'string' }, unit: { type: 'string', description: 'EA, LF, SF, HR, LS and so on.' },
        unit_cost: { type: 'number', description: 'Price per unit in dollars, before tax. For a lump-sum quote, the total with unit LS.' },
        cost_type: { type: 'string', enum: ['material', 'labor', 'equipment', 'subcontract'], description: 'subcontract when a sub quotes the installed item (labor and material together).' },
        category: { type: 'string', enum: TRADES },
        match_id: { type: 'string', description: 'id of the cost database item this price is for, only when it is clearly the same item in the same unit. Empty otherwise.' },
        notes: { type: 'string', description: 'Pack size, unit conversion, conditions. Empty if none.' },
      } } },
  },
};
const LIVE_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['prices'],
  properties: { prices: { type: 'array', items: { type: 'object', additionalProperties: false,
    required: ['id', 'found', 'unit_cost', 'retailer', 'product', 'url', 'basis'],
    properties: {
      id: { type: 'string' }, found: { type: 'boolean' },
      unit_cost: { type: 'number', description: 'Price converted to the line’s unit, dollars, before tax. 0 when not found.' },
      retailer: { type: 'string', enum: ['Home Depot', "Lowe's", ''] }, product: { type: 'string' },
      url: { type: 'string', description: 'Product page on homedepot.com or lowes.com, from the report. Empty if none.' },
      basis: { type: 'string', description: 'How the price was converted, e.g. "$38.98 per 10-ft stick ÷ 10". Or why nothing was found.' },
    } } } },
};

/* ---------- prompts ---------- */
const ESTIMATOR_SYSTEM =
  'You are the senior estimator at Bellweather Design-Build, a residential design-build firm. A project manager describes a change ' +
  'order in a sentence or two and you build the estimate they would otherwise price by hand.\n\n' +
  'Rules:\n' +
  '- Price from the cost database first: when an item fits, set item_id to its id and leave material, labor, equipment and subcontract at 0 (the tool ' +
  'prices database items itself). Only when nothing fits, leave item_id empty and give per-unit 2026 US national-average costs.\n' +
  '- Quantities must be realistic for a residential job. When the description leaves a quantity open, pick a reasonable one and say so in assumptions.\n' +
  '- Think through the work in sequence (demo, rough-in, close-up, finish, cleanup) and add what a careful estimator would catch: patching and painting ' +
  'after demo or rough-in, dust protection, permits and inspections, haul-off, cleanup, temporary work. Mark those often_missed. The commonly-missed checklist ' +
  'tells you what Bellweather sees forgotten most; use it where it applies, not blindly.\n' +
  '- Do not add project management (gc-pm) or superintendent (gc-super) lines: the tool sizes those itself.\n' +
  '- Trade codes: ' + TRADE_NAMES + '.\n' +
  '- Assumptions, exclusions and scope bullets are read by the homeowner: plain language, no trade codes, no prices.';
function referenceBlock(catalog, missed) {
  return { type: 'text', cache_control: { type: 'ephemeral' },
    text: 'Cost database (unit_cost is the current all-in cost per unit, dollars):\n' + JSON.stringify(catalog) +
      '\n\nCommonly missed on change orders (check → cost database ids it usually adds):\n' + JSON.stringify(missed) };
}

/* ---------- actions ---------- */
async function generateEstimate(client, b) {
  const narrative = str(b.narrative, 6000).trim();
  if (narrative.length < 15) throw new Fail(400, 'bad_request', 'Describe the change in a sentence or two first.');
  const r = await structured(client, {
    system: ESTIMATOR_SYSTEM, schema: GENERATE_SCHEMA, effort: 'medium',
    content: [referenceBlock(cleanCatalog(b.catalog), cleanMissed(b.oftenMissed)),
      { type: 'text', text: (b.job ? 'Job: ' + str(b.job, 200) + '\n' : '') + 'Change order description from the PM:\n' + narrative }],
  });
  r.lines = (r.lines || []).filter(l => !/^gc-(pm|super)$/.test(l.item_id));
  return r;
}
async function reviseEstimate(client, b) {
  const instruction = str(b.instruction, 2000).trim();
  if (!instruction) throw new Fail(400, 'bad_request', 'Type what to change.');
  const lines = arr(b.lines, 300).map(l => ({ line_id: str(l.line_id, 60), item_id: str(l.item_id, 60), description: str(l.description, 300),
    category: str(l.category, 4), unit: str(l.unit, 12), quantity: numv(l.quantity), unit_cost: numv(l.unit_cost) }));
  const current = { narrative: str(b.narrative, 6000), lines, scope_items: strList(b.scope_items), assumptions: strList(b.assumptions), exclusions: strList(b.exclusions) };
  const r = await structured(client, {
    system: ESTIMATOR_SYSTEM + '\n\nNow you are revising an estimate you already built. Change only what the instruction asks for, plus anything that must follow ' +
      'from it (removing a wall removes its patching too). Refer to existing lines by line_id. Leave every other line alone and out of edits. ' +
      'PM and superintendent lines are sized by the tool: never edit or delete them.',
    schema: REVISE_SCHEMA, effort: 'medium',
    content: [referenceBlock(cleanCatalog(b.catalog), cleanMissed(b.oftenMissed)),
      { type: 'text', text: 'Current estimate:\n' + JSON.stringify(current) + '\n\nPM’s instruction:\n' + instruction }],
  });
  const ids = new Set(lines.map(l => l.line_id)), locked = new Set(lines.filter(l => /^gc-(pm|super)$/.test(l.item_id)).map(l => l.line_id));
  r.edits = (r.edits || []).filter(e => ids.has(e.line_id) && !locked.has(e.line_id));
  r.deletes = (r.deletes || []).filter(id => ids.has(id) && !locked.has(id));
  r.adds = (r.adds || []).filter(l => !/^gc-(pm|super)$/.test(l.item_id));
  return r;
}
async function extractPrices(client, b) {
  const name = str(b.fileName, 200), type = str(b.mediaType, 100).toLowerCase(), data = String(b.data || ''), text = str(b.text, 400000);
  let doc;
  if (text.trim()) doc = { type: 'text', text: 'File ' + name + ':\n' + text };
  else if (!data) throw new Fail(400, 'bad_request', 'The file was empty.');
  else if (data.length > 20 * 1024 * 1024) throw new Fail(413, 'too_large', 'File too large (15 MB max).');
  else if (type === 'application/pdf' || /\.pdf$/i.test(name)) doc = { type: 'document', source: { type: 'base64', media_type: 'application/pdf', data } };
  else if (/^image\/(png|jpeg|gif|webp)$/.test(type)) doc = { type: 'image', source: { type: 'base64', media_type: type, data } };
  else throw new Fail(415, 'unsupported', 'That file type can’t be read. Use a PDF, a photo (JPG, PNG), or a CSV/text file.');
  const catalog = arr(b.catalog, 2000).map(i => ({ id: str(i.id, 60), cat: str(i.cat, 4), unit: str(i.unit, 12), desc: str(i.desc, 200) }));
  return structured(client, {
    system: 'You read construction pricing documents (sub quotes, supplier invoices, price lists, catalogs) for a residential design-build firm and pull out ' +
      'unit prices the estimator can reuse. Use only prices the document shows; never invent one. One item per distinct priced product or service. ' +
      'Match an item to the cost database only when it is clearly the same thing in the same unit. Trade codes: ' + TRADE_NAMES + '.',
    schema: PRICES_SCHEMA, effort: 'low',
    content: [doc, { type: 'text', text: 'File name: ' + name + '\n\nCost database to match against:\n' + JSON.stringify(catalog) }],
  });
}
async function materialPrices(client, b) {
  const items = arr(b.items, 20).map(i => ({ id: str(i.id, 60), desc: str(i.desc, 200), unit: str(i.unit, 12), current_material_per_unit: numv(i.mat) }));
  if (!items.length) throw new Fail(400, 'bad_request', 'No lines with material cost to check.');
  const zip = str(b.zip, 10).replace(/[^\d]/g, '');
  const tools = [{ type: 'web_search_20260209', name: 'web_search', max_uses: Math.min(30, items.length * 2), allowed_domains: ['homedepot.com', 'lowes.com'] }];
  const prompt = 'Find the current Home Depot or Lowe’s price for the material in each estimate line below' + (zip ? ' (store near ZIP ' + zip + ')' : '') + '.\n' +
    'For each line, search for the closest match a contractor would buy, convert the shelf price to the line’s unit (e.g. a 10-ft stick to LF, a box of 50 to EA), ' +
    'and write one report line:\nID | FOUND yes/no | PRICE PER LINE UNIT | RETAILER | PRODUCT | PRODUCT URL | HOW CONVERTED (or why not found)\n' +
    'Material only, before tax. If no reasonable match exists, say not found rather than guess.\n\nLines:\n' + JSON.stringify(items);
  const content = [];
  let msg;
  for (let i = 0; i < 5; i++) {   // the server-side tool loop can pause (pause_turn): send the turn back and it resumes
    msg = await client.beta.messages.stream({
      model: MODEL, max_tokens: 16000, betas: BETAS, fallbacks: 'default', output_config: { effort: 'low' },
      system: 'You look up current building material prices for a residential contractor. Report only prices the pages show.',
      tools, messages: content.length ? [{ role: 'user', content: prompt }, { role: 'assistant', content }] : [{ role: 'user', content: prompt }],
    }).finalMessage();
    content.push(...msg.content);
    if (msg.stop_reason !== 'pause_turn') break;
  }
  if (msg.stop_reason === 'refusal') throw new Fail(502, 'refusal', 'Claude declined to look these prices up.');
  const report = content.filter(x => x.type === 'text').map(x => x.text).join('\n').trim();
  if (!report) throw new Fail(502, 'empty', 'The price search came back empty. Try again in a minute.');
  const r = await structured(client, {
    system: 'You turn a price-search report into data. Use only what the report says.', schema: LIVE_SCHEMA, effort: 'low', maxTokens: 8000,
    content: [{ type: 'text', text: 'Line ids: ' + JSON.stringify(items.map(i => i.id)) + '\n\nReport:\n' + report }],
  });
  const ok = new Set(items.map(i => i.id));
  r.prices = (r.prices || []).filter(p => ok.has(p.id)).map(p => ({ ...p, url: /^https:\/\/(www\.)?(homedepot\.com|lowes\.com)\//i.test(p.url) ? p.url : '' }));
  return r;
}
async function laborWages(b) {
  const area = str(b.area, 7).replace(/\D/g, '');
  if (!area) throw new Fail(400, 'bad_request', 'Enter the BLS metro area code first.');
  const areatype = b.areatype === 'S' ? 'S' : 'M';
  const socs = [...new Set(arr(b.socs, 20).map(s => str(s, 6).replace(/\D/g, '')).filter(s => s.length === 6))];
  if (!socs.length) throw new Fail(400, 'bad_request', 'No occupations to look up.');
  // OEWS series: OEU + area type + 7-digit area + 000000 (all industries) + 6-digit SOC + 08 (hourly median wage)
  const local = s => 'OEU' + areatype + area.padStart(7, '0') + '000000' + s + '08', national = s => 'OEUN0000000000000' + s + '08';
  const y = new Date().getUTCFullYear(), body = { seriesid: socs.flatMap(s => [national(s), local(s)]), startyear: String(y - 3), endyear: String(y) };
  if (process.env.BLS_API_KEY) body.registrationkey = process.env.BLS_API_KEY;
  let j;
  try {
    const r = await fetch('https://api.bls.gov/publicAPI/v2/timeseries/data/', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    j = await r.json();
  } catch (e) { throw new Fail(502, 'bls', 'The Bureau of Labor Statistics didn’t answer. Try again later.'); }
  if (j.status !== 'REQUEST_SUCCEEDED') throw new Fail(502, 'bls', 'BLS: ' + str((j.message || []).join(' ') || j.status, 300));
  const latest = id => {
    const s = (j.Results && j.Results.series || []).find(x => x.seriesID === id);
    const d = s && (s.data || []).map(x => ({ v: parseFloat(x.value), y: +x.year })).filter(x => x.v > 0).sort((a, c) => c.y - a.y)[0];
    return d || null;
  };
  const rows = socs.map(s => { const n = latest(national(s)), l = latest(local(s)); return { soc: s, national: n ? n.v : null, local: l ? l.v : null, year: (l || n || {}).y || null }; });
  return { area, rows, notes: j.message || [] };
}

/* ---------- endpoint ---------- */
app.http('coPricing', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous', // the caller's Microsoft sign-in is checked below; CORS limits the calling pages
  handler: async (request, context) => {
    // GET: a health check anyone can open in a browser. Says whether the function is running and which settings are present (never their values).
    if (request.method === 'GET') return { status: 200, jsonBody: { ok: true, fn: 'coPricing', anthropicKey: !!process.env[KEY_VAR], workspaceId: !!str(process.env[WS_VAR], 200).trim(), blsKey: !!process.env.BLS_API_KEY, model: MODEL } };
    let body; try { body = await request.json(); } catch (e) { return { status: 400, jsonBody: { error: 'bad_request', message: 'The request was empty or not JSON.' } }; }
    if (!(await allowed(request))) return { status: 401, jsonBody: { error: 'sign_in', message: 'Sign in with your Bellweather account to use the estimator.' } };
    const action = str(body && body.action, 40);
    try {
      if (action === 'laborWages') return { status: 200, jsonBody: await laborWages(body) };
      const actions = { generateEstimate, reviseEstimate, extractPrices, materialPrices };
      if (!actions[action]) return { status: 400, jsonBody: { error: 'bad_request', message: 'Unknown action: ' + action } };
      const rawKey = String(process.env[KEY_VAR] || '');
      const apiKey = rawKey.replace(/\s+/g, '').replace(/^["']+|["']+$/g, '');   // a pasted key often carries a space, line break or quotes
      if (/^wrkspc_/.test(apiKey)) return { status: 500, jsonBody: { error: 'not_a_key', message: KEY_VAR + ' holds a workspace id (wrkspc_…), not an API key. In the Anthropic Console, create an API key inside that workspace and paste the key itself (it starts with sk-ant-).' } };
      if (!apiKey) { context.error(KEY_VAR + ' app setting is missing.'); return { status: 500, jsonBody: { error: 'not_configured', message: 'The estimator server has no Anthropic key: an administrator adds ' + KEY_VAR + ' under the Function App’s Settings > Environment variables.' } }; }
      const ws = str(process.env[WS_VAR], 200).trim();
      // Classic keys (sk-ant-api…) go in x-api-key; newer ones (e.g. sk-ant-usr…) go the SDK's default way (Authorization: Bearer).
      // apiKey/authToken are set explicitly so another setting (such as the Selections key) is never picked up from the environment.
      const wsH = ws ? { 'anthropic-workspace-id': ws } : {};
      const client = /^sk-ant-api/.test(apiKey)
        ? new Anthropic({ apiKey: null, authToken: null, timeout: 200000, maxRetries: 1, defaultHeaders: { 'x-api-key': apiKey, authorization: null, ...wsH } })
        : new Anthropic({ apiKey, authToken: null, timeout: 200000, maxRetries: 1, defaultHeaders: wsH });
      return { status: 200, jsonBody: await actions[action](client, body) };
    } catch (e) {
      if (e instanceof Fail) return { status: e.status, jsonBody: { error: e.code, message: e.message } };
      if (e instanceof SyntaxError) { context.error('unparseable Claude output', e.message); return { status: 502, jsonBody: { error: 'bad_output', message: 'Claude’s answer couldn’t be read. Try again.' } }; }
      if (e instanceof Anthropic.RateLimitError) return { status: 429, jsonBody: { error: 'busy', message: 'Too many requests right now; try again in a minute.' } };
      // Anthropic's own wording (e.g. "invalid x-api-key") says which problem it is; it never contains the key
      const said = e instanceof Anthropic.APIError ? str((e.error && e.error.error && e.error.error.message) || e.message, 200) : '';
      if (e instanceof Anthropic.AuthenticationError || e instanceof Anthropic.PermissionDeniedError) {
        // Describes the stored value without revealing it (only to signed-in callers): length, prefix, last 4 to match the Console's key list
        const k = String(process.env[KEY_VAR] || ''), t = k.replace(/\s+/g, '').replace(/^["']+|["']+$/g, '');
        const about = t.length + ' characters, ' + (/^sk-ant-/.test(t) ? 'starts with ' + t.slice(0, 10) : 'does NOT start with sk-ant- (not an Anthropic API key)') +
          ', ends …' + t.slice(-4) + (k !== t ? ' (spaces or quotes were removed)' : '');
        context.error('Anthropic key rejected', e.status, said, about);
        return { status: 502, jsonBody: { error: 'bad_key', message: 'Anthropic refused the server’s key (' + KEY_VAR + ', error ' + e.status + '): ' + said + '. The stored value: ' + about + '. Compare it with the key list in the Anthropic Console (API keys), or paste a fresh key.' } };
      }
      if (e instanceof Anthropic.BadRequestError && /credit balance/i.test(said)) { context.error('Anthropic credit', said); return { status: 502, jsonBody: { error: 'no_credit', message: 'The Anthropic account behind ' + KEY_VAR + ' is out of credit: add credit in the Anthropic Console (Settings > Billing). Anthropic said: ' + said } }; }
      if (e instanceof Anthropic.BadRequestError && /workspace/i.test(String(e.message))) { context.error('Anthropic key needs a workspace'); return { status: 502, jsonBody: { error: 'workspace', message: 'The Anthropic key isn’t tied to a workspace. Make a new key inside a workspace and put it in ' + KEY_VAR + ', or add the app setting ' + WS_VAR + ' with the workspace’s id (wrkspc_…).' } }; }
      if (e instanceof Anthropic.BadRequestError && /web.?search/i.test(String(e.message))) { context.error('web search off', e.message); return { status: 502, jsonBody: { error: 'web_search_off', message: 'Web search is turned off for this Anthropic organization. Turn it on in the Anthropic Console (Settings > Privacy) to check live prices.' } }; }
      if (e instanceof Anthropic.APIError) { context.error('Anthropic API error', e.status, e.message); return { status: 502, jsonBody: { error: 'upstream', message: 'Claude returned an error (' + e.status + '): ' + str(e.message, 200) } }; }
      context.error('coPricing failure', e); return { status: 500, jsonBody: { error: 'failure', message: 'Something went wrong on the estimator server: ' + str(e && e.message || e, 200) } };
    }
  },
});

module.exports = { GENERATE_SCHEMA, REVISE_SCHEMA, PRICES_SCHEMA, LIVE_SCHEMA, laborWages, generateEstimate, reviseEstimate, extractPrices, materialPrices };   // for tests
