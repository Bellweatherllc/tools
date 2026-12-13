const { app } = require('@azure/functions');
const AnthropicMod = require('@anthropic-ai/sdk');
const Anthropic = AnthropicMod.default || AnthropicMod;

// scopeAssist — "Ask Claude" under every scope field in the Sales tools (lib/scope-ai.js):
// Scope Summary and Client Profile (Intake & Estimating), DA Scope (DA Writer), Scope Outline
// (Scope Outline Writer), CA Scope (CA Writer), and the same four fields in Projects Manager.
// The page sends the field's current text and a plain-English instruction; Claude returns the
// whole field revised. Nothing is saved here: the page shows the result, the person accepts or
// discards it, and the page's own autosave writes SharePoint.
//
// Who may call: anyone signed in to Microsoft whose token can open the BWCore site (same check
// as coPricing). The page sends its Graph token as Authorization: Bearer ….
//
// App settings (Function App > Settings > Environment variables), never in code:
//   ANTHROPIC_API_SALES_KEY        this function's own Anthropic key (falls back to ANTHROPIC_API_KEY,
//                                  the Scope Letter Tool's key, when unset)
//   ANTHROPIC_SALES_WORKSPACE_ID   only when that key was made outside any Anthropic workspace
//
// Request:  POST { field, label, instruction, html, context: { client, project, address, reference: { label, html } } }
// Response: { html, summary }
// GET: health check (says which settings exist, never their values).

const TENANT = 'ff0e3f46-615a-4a22-8a80-4bb83d627785';   // Bellweather's Microsoft tenant (a public identifier)
const BWCORE = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore?$select=id';
const MODEL = 'claude-opus-5-5';
const BETAS = ['server-side-fallback-2026-07-01'];        // with fallbacks: 'default', a declined request re-runs on a fallback model
const KEY_VARS = ['ANTHROPIC_API_SALES_KEY', 'ANTHROPIC_API_KEY'], WS_VAR = 'ANTHROPIC_SALES_WORKSPACE_ID';

class Fail extends Error { constructor(status, code, message) { super(message); this.status = status; this.code = code; } }
const str = (v, n) => String(v == null ? '' : v).slice(0, n);

/* ---------- who is calling ---------- */
function tokenTenant(tok) { try { return JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString('utf8')).tid || ''; } catch (e) { return ''; } }
async function allowed(request) {
  const h = request.headers.get('authorization') || '', tok = h.startsWith('Bearer ') ? h.slice(7).trim() : '';
  if (!tok || tokenTenant(tok) !== TENANT) return false;
  try { const r = await fetch(BWCORE, { headers: { Authorization: 'Bearer ' + tok } }); return r.ok; } catch (e) { return false; }
}

/* ---------- what each field is ---------- */
const FIELDS = {
  ScopeSummary: 'Scope Summary: the first, short description of what the client wants, written at intake before any design. Client-facing. Usually a few short paragraphs or a bullet list by area of the house.',
  DesignScope: 'DA Scope: the scope the Design Agreement covers, i.e. what Bellweather will design. Client-facing, part of a signed agreement, so it should be clear about what is and is not included.',
  ScopeOutlineText: 'Scope Outline: the working outline of the project that keeps changing through design and selections, usually organized by room or area, then by trade or item. Client-facing.',
  CAScope: 'CA Scope: the scope of the Construction Agreement. Client-facing and contractual: precise inclusions, allowances and exclusions, no vague promises.',
  ClientProfile: 'Client Profile: internal notes about the client (household, priorities, communication style, decision makers, budget comfort). Not client-facing.',
};

const SYSTEM = `You edit text for Bellweather Design-Build, a residential design-build firm (remodels, additions, new homes). A salesperson or designer gives you the current contents of one field in their project tools and an instruction. You return the whole field, revised.

Rules:
- Do what the instruction asks. Leave everything it does not touch as it was, word for word and in the same order.
- When the field is empty, or the instruction gives you pasted notes to work from, write the field from what they gave you.
- Never invent scope, rooms, quantities, products, brands, prices or dates that are not in the field, the instruction or the reference text. When the instruction needs a fact you do not have, put a short bracketed placeholder such as [confirm cabinet line] where it belongs.
- Plain, specific language. No marketing tone, no filler, no closing remarks.
- Output HTML using only <p>, <br>, <b>, <i>, <u>, <ul>, <ol> and <li>, plus <span style="color:#rrggbb"> only to keep colored text the field already had. No headings, tables, links, classes or other attributes. Use <p><b>Area</b></p> followed by a list for section headings.
- summary: one short sentence saying what you changed, for the person to read before they accept it.`;

const SCHEMA = {
  type: 'object', additionalProperties: false, required: ['html', 'summary'],
  properties: {
    html: { type: 'string', description: 'The whole field after the change, as HTML using only the allowed tags.' },
    summary: { type: 'string', description: 'One short sentence: what changed.' },
  },
};

async function editField(client, body) {
  const field = str(body.field, 40), label = str(body.label, 80) || field || 'Scope';
  const instruction = str(body.instruction, 20000).trim();
  if (!instruction) throw new Fail(400, 'bad_request', 'Type what you want Claude to change.');
  const html = str(body.html, 120000);
  const c = body.context || {}, ref = c.reference || {};
  const about = FIELDS[field] || `${label}: a scope-of-work field.`;
  const parts = [
    `Field: ${about}`,
    [c.client && `Client: ${str(c.client, 200)}`, c.project && `Project: ${str(c.project, 300)}`, c.address && `Address: ${str(c.address, 300)}`].filter(Boolean).join('\n'),
    ref.html && `<reference label="${str(ref.label, 80)}">\n${str(ref.html, 120000)}\n</reference>\nThe reference is the previous stage's text, for context only; do not copy it in unless the instruction says to.`,
    `<current_field>\n${html || '(empty)'}\n</current_field>`,
    `<instruction>\n${instruction}\n</instruction>`,
  ].filter(Boolean).join('\n\n');
  const msg = await client.beta.messages.stream({
    model: MODEL, max_tokens: 32000, betas: BETAS, fallbacks: 'default',
    output_config: { effort: 'medium', format: { type: 'json_schema', schema: SCHEMA } },
    system: SYSTEM, messages: [{ role: 'user', content: parts }],
  }).finalMessage();
  if (msg.stop_reason === 'refusal') throw new Fail(502, 'refusal', 'Claude declined this request. Reword the instruction and try again.');
  if (msg.stop_reason === 'max_tokens') throw new Fail(502, 'truncated', 'The answer was cut off because it was too long. Try a smaller change.');
  const out = JSON.parse(msg.content.filter(b => b.type === 'text').map(b => b.text).join(''));
  return { html: str(out.html, 200000), summary: str(out.summary, 500) };
}

function keyInfo() {
  for (const v of KEY_VARS) {
    const raw = String(process.env[v] || ''), key = raw.replace(/\s+/g, '').replace(/^["']+|["']+$/g, '');
    if (key) return { name: v, key };
  }
  return { name: KEY_VARS[0], key: '' };
}

app.http('scopeAssist', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous', // the caller's Microsoft sign-in is checked below; CORS limits the calling pages
  handler: async (request, context) => {
    if (request.method === 'GET') { const k = keyInfo(); return { status: 200, jsonBody: { ok: true, fn: 'scopeAssist', anthropicKey: !!k.key, keySetting: k.key ? k.name : null, workspaceId: !!str(process.env[WS_VAR], 200).trim(), model: MODEL } }; }
    let body; try { body = await request.json(); } catch (e) { return { status: 400, jsonBody: { error: 'bad_request', message: 'The request was empty or not JSON.' } }; }
    if (!(await allowed(request))) return { status: 401, jsonBody: { error: 'sign_in', message: 'Sign in with your Bellweather account to use Claude here.' } };
    const { name: keyVar, key: apiKey } = keyInfo();
    if (!apiKey) { context.error('No Anthropic key app setting.'); return { status: 500, jsonBody: { error: 'not_configured', message: 'The server has no Anthropic key: an administrator adds ' + KEY_VARS[0] + ' under the Function App’s Settings > Environment variables.' } }; }
    if (/^wrkspc_/.test(apiKey)) return { status: 500, jsonBody: { error: 'not_a_key', message: keyVar + ' holds a workspace id (wrkspc_…), not an API key.' } };
    const ws = str(process.env[WS_VAR], 200).trim(), wsH = ws ? { 'anthropic-workspace-id': ws } : {};
    // Classic keys (sk-ant-api…) go in x-api-key; newer ones go the SDK's default way. Set explicitly so no other env key is picked up.
    const client = /^sk-ant-api/.test(apiKey)
      ? new Anthropic({ apiKey: null, authToken: null, timeout: 200000, maxRetries: 1, defaultHeaders: { 'x-api-key': apiKey, authorization: null, ...wsH } })
      : new Anthropic({ apiKey, authToken: null, timeout: 200000, maxRetries: 1, defaultHeaders: wsH });
    try {
      return { status: 200, jsonBody: await editField(client, body || {}) };
    } catch (e) {
      if (e instanceof Fail) return { status: e.status, jsonBody: { error: e.code, message: e.message } };
      if (e instanceof SyntaxError) { context.error('unparseable Claude output', e.message); return { status: 502, jsonBody: { error: 'bad_output', message: 'Claude’s answer couldn’t be read. Try again.' } }; }
      if (e instanceof Anthropic.RateLimitError) return { status: 429, jsonBody: { error: 'busy', message: 'Too many requests right now; try again in a minute.' } };
      const said = e instanceof Anthropic.APIError ? str((e.error && e.error.error && e.error.error.message) || e.message, 200) : '';
      if (e instanceof Anthropic.AuthenticationError || e instanceof Anthropic.PermissionDeniedError) { context.error('Anthropic key rejected', e.status, said); return { status: 502, jsonBody: { error: 'bad_key', message: 'Anthropic refused the server’s key (' + keyVar + '): ' + said } }; }
      if (e instanceof Anthropic.BadRequestError && /credit balance/i.test(said)) return { status: 502, jsonBody: { error: 'no_credit', message: 'The Anthropic account behind ' + keyVar + ' is out of credit.' } };
      if (e instanceof Anthropic.APIError) { context.error('Anthropic API error', e.status, e.message); return { status: 502, jsonBody: { error: 'upstream', message: 'Claude returned an error (' + e.status + '): ' + said } }; }
      context.error('scopeAssist failure', e); return { status: 500, jsonBody: { error: 'failure', message: 'Something went wrong on the server: ' + str(e && e.message || e, 200) } };
    }
  },
});

module.exports = { editField, SCHEMA, FIELDS };   // for tests
