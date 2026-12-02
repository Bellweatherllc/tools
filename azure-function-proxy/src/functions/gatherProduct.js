const { app } = require('@azure/functions');
const dns = require('node:dns').promises;
const net = require('node:net');
const AnthropicMod = require('@anthropic-ai/sdk');
const Anthropic = AnthropicMod.default || AnthropicMod;

// gatherProduct — Design screen, Gather tab (Selections). A designer pastes a product link (or a product page's text); this reads
// the page and asks Claude for the details a selection option needs: name, manufacturer, model, finish, size, price, lead time,
// install notes, spec sheet, pictures. The designer reviews and saves; nothing is saved here.
//
// Who may call: anyone signed in to Microsoft with access to BWCore. The page sends its own Graph token (Authorization: Bearer …);
// this function asks Graph for the BWCore site with it, and refuses unless that works and the token is from Bellweather's tenant.
// So it is not an open endpoint, even though authLevel is anonymous (CORS also limits the calling pages to the GitHub Pages site).
//
// Reading the page: http(s) only, ports 80/443, every address checked (no private, loopback or link-local networks, after each
// redirect, at most 4), 12 s and 3 MB limits. Pictures are fetched the same way and returned as data (the browser can't fetch other
// sites' pictures), at most 4, each at most 4 MB. Many shops block tools that read pages; then the reply says so and the designer
// pastes the page's text instead, which goes through the same extraction.
//
// App settings (Function App > Configuration), never in code: ANTHROPIC_API_KEY (already set for generateOpening).
// Cost: one Claude call per link, about 5–15 thousand input tokens.

const TENANT = 'ff0e3f46-615a-4a22-8a80-4bb83d627785';   // Bellweather's Microsoft tenant (a public identifier)
const BWCORE = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore?$select=id';
const MODEL = 'claude-opus-5-5';
const UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36';
const MAX_PAGE = 3 * 1024 * 1024, MAX_IMG = 4 * 1024 * 1024, MAX_TEXT = 40000;

/* ---------- who is calling ---------- */
function tokenTenant(tok) { try { return JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString('utf8')).tid || ''; } catch (e) { return ''; } }
async function allowed(request) {
  const h = request.headers.get('authorization') || '', tok = h.startsWith('Bearer ') ? h.slice(7).trim() : '';
  if (!tok || tokenTenant(tok) !== TENANT) return false;
  try { const r = await fetch(BWCORE, { headers: { Authorization: 'Bearer ' + tok } }); return r.ok; } catch (e) { return false; }
}

/* ---------- reading another site safely ---------- */
function privateIp(ip) {
  if (net.isIPv4(ip)) {
    const [a, b] = ip.split('.').map(Number);
    return a === 0 || a === 10 || a === 127 || (a === 169 && b === 254) || (a === 172 && b >= 16 && b <= 31) || (a === 192 && b === 168)
      || (a === 100 && b >= 64 && b <= 127) || a >= 224;
  }
  const x = ip.toLowerCase();
  if (x === '::' || x === '::1' || x.startsWith('fc') || x.startsWith('fd') || x.startsWith('fe8') || x.startsWith('fe9') || x.startsWith('fea') || x.startsWith('feb') || x.startsWith('ff')) return true;
  const m = x.match(/^::ffff:(\d+\.\d+\.\d+\.\d+)$/); return m ? privateIp(m[1]) : false;
}
async function checkUrl(raw) {
  let u; try { u = new URL(raw); } catch (e) { throw Object.assign(new Error('That doesn’t look like a web address.'), { code: 'bad_url' }); }
  if (!/^https?:$/.test(u.protocol) || (u.port && !['80', '443'].includes(u.port)) || u.username || u.password) throw Object.assign(new Error('Only ordinary web addresses can be read.'), { code: 'bad_url' });
  const host = u.hostname.replace(/^\[|\]$/g, '');
  const addrs = net.isIP(host) ? [host] : (await dns.lookup(host, { all: true }).catch(() => [])).map(a => a.address);
  if (!addrs.length) throw Object.assign(new Error('That site couldn’t be found.'), { code: 'not_found' });
  if (addrs.some(privateIp)) throw Object.assign(new Error('That address isn’t allowed.'), { code: 'bad_url' });
  return u;
}
async function safeGet(raw, max, accept) {
  let url = raw;
  for (let hop = 0; hop <= 4; hop++) {
    const u = await checkUrl(url);
    const ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 12000);
    let r;
    try { r = await fetch(u, { redirect: 'manual', signal: ctl.signal, headers: { 'User-Agent': UA, Accept: accept, 'Accept-Language': 'en-US,en;q=0.9' } }); }
    catch (e) { clearTimeout(t); throw Object.assign(new Error('The site didn’t answer in time.'), { code: 'timeout' }); }
    if (r.status >= 300 && r.status < 400 && r.headers.get('location')) { clearTimeout(t); url = new URL(r.headers.get('location'), u).toString(); continue; }
    if (!r.ok) { clearTimeout(t); throw Object.assign(new Error('The site refused to show the page to a tool (' + r.status + ').'), { code: r.status === 403 || r.status === 429 || r.status === 401 ? 'blocked' : 'http', status: r.status }); }
    const chunks = []; let n = 0;
    for await (const c of r.body) { n += c.length; if (n > max) { ctl.abort(); clearTimeout(t); throw Object.assign(new Error('The page is too large to read.'), { code: 'too_large' }); } chunks.push(c); }
    clearTimeout(t);
    return { url: u.toString(), type: r.headers.get('content-type') || '', buf: Buffer.concat(chunks) };
  }
  throw Object.assign(new Error('The site sent too many redirects.'), { code: 'http' });
}

/* ---------- what the page says about the product ---------- */
const decode = s => String(s || '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>')
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)));
function pageFacts(html, base) {
  const abs = v => { try { return new URL(decode(v), base).toString(); } catch (e) { return ''; } };
  const meta = {};
  for (const m of html.matchAll(/<meta\s[^>]*>/gi)) {
    const tag = m[0], k = (tag.match(/(?:property|name|itemprop)\s*=\s*["']([^"']+)["']/i) || [])[1], v = (tag.match(/content\s*=\s*["']([^"']*)["']/i) || [])[1];
    if (k && v != null && !meta[k.toLowerCase()]) meta[k.toLowerCase()] = decode(v).trim();
  }
  const products = [];
  const walk = o => { if (!o || typeof o !== 'object') return; if (Array.isArray(o)) return o.forEach(walk);
    const t = [].concat(o['@type'] || []).map(String); if (t.some(x => /product/i.test(x))) products.push(o); if (o['@graph']) walk(o['@graph']); };
  for (const m of html.matchAll(/<script[^>]+type\s*=\s*["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi)) { try { walk(JSON.parse(m[1].trim())); } catch (e) {} }
  const images = [];
  const addImg = v => { for (const x of [].concat(v || [])) { const s = typeof x === 'string' ? x : x && (x.url || x.contentUrl); const a = s && abs(s); if (a && /^https?:/.test(a) && !images.includes(a)) images.push(a); } };
  products.forEach(p => addImg(p.image)); addImg(meta['og:image']); addImg(meta['og:image:secure_url']); addImg(meta['twitter:image']);
  for (const m of html.matchAll(/<img\s[^>]*>/gi)) { if (images.length >= 16) break; const s = (m[0].match(/\s(?:data-src|src)\s*=\s*["']([^"']+)["']/i) || [])[1]; if (s && !/\.svg(\?|$)|sprite|logo|icon|pixel|spacer/i.test(s)) addImg(s); }
  const pdfs = [];
  for (const m of html.matchAll(/<a\s[^>]*href\s*=\s*["']([^"']+\.pdf[^"']*)["'][^>]*>([\s\S]*?)<\/a>/gi)) { if (pdfs.length >= 12) break; const u = abs(m[1]); if (u) pdfs.push({ url: u, text: decode(m[2].replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim().slice(0, 80) }); }
  const title = decode((html.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1] || '').replace(/\s+/g, ' ').trim();
  const text = decode(html.replace(/<(script|style|noscript|svg|template)[\s\S]*?<\/\1>/gi, ' ').replace(/<br\s*\/?>|<\/(p|div|li|tr|h\d|section|dd|dt)>/gi, '\n').replace(/<[^>]+>/g, ' '))
    .replace(/[ \t\r\f\v]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
  return { title, meta, products: products.slice(0, 3), images: images.slice(0, 16), pdfs, text };
}

/* ---------- Claude: the option's fields ---------- */
const SCHEMA = {
  type: 'object', additionalProperties: false,
  required: ['title', 'manufacturer', 'model', 'finish', 'size', 'price', 'priceNote', 'leadTime', 'installNotes', 'specSheetUrl', 'imageUrls', 'summary', 'notFound'],
  properties: {
    title: { type: 'string', description: 'Short option name a designer would use: product name, with finish if it distinguishes it. Empty if no product found.' },
    manufacturer: { type: 'string' }, model: { type: 'string', description: 'Model, SKU or item number as the maker writes it.' },
    finish: { type: 'string', description: 'Finish or colour of the variant shown.' }, size: { type: 'string', description: 'Overall dimensions or size, with units.' },
    price: { type: 'string', description: 'Price per unit as a plain number in US dollars, e.g. 1249.00. Empty if not shown.' },
    priceNote: { type: 'string', description: 'Anything that qualifies the price (sale, per box, per square foot, starting at, trade). Empty if none.' },
    leadTime: { type: 'string', description: 'Lead time or availability, as stated.' },
    installNotes: { type: 'string', description: 'What an installer needs to know: rough-in, mounting, required parts sold separately, electrical. Short.' },
    specSheetUrl: { type: 'string', description: 'The best spec sheet, installation guide or product data PDF from the listed links. Empty if none.' },
    imageUrls: { type: 'array', items: { type: 'string' }, description: 'Up to 4 picture URLs of this product from the listed candidates, best (main product shot) first. No logos or unrelated products.' },
    summary: { type: 'string', description: 'One or two plain sentences describing the product for a designer.' },
    notFound: { type: 'array', items: { type: 'string' }, description: 'Fields from this list the page did not give: manufacturer, model, finish, size, price, leadTime, installNotes, specSheetUrl, imageUrls.' },
  },
};
async function extract(client, src) {
  const facts = { pageAddress: src.url || '', pageTitle: src.title || '', structuredProductData: src.products || [], metaTags: src.meta || {},
    pictureCandidates: src.images || [], pdfLinks: src.pdfs || [] };
  const text = String(src.text || ''), cut = text.length > MAX_TEXT;
  const msg = await client.beta.messages.create({
    model: MODEL, max_tokens: 4000,
    betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default',
    output_config: { effort: 'low', format: { type: 'json_schema', schema: SCHEMA } },
    system: 'You read product pages for an interior design and construction firm and pull out the facts a designer records for one selection option. Use only what the page says; leave a field empty rather than guess. Prices in US dollars. Choose picture and spec sheet URLs only from the candidates given.',
    messages: [{ role: 'user', content: 'Product page facts (JSON):\n' + JSON.stringify(facts) + '\n\nPage text' + (cut ? ' (first ' + MAX_TEXT + ' characters of ' + text.length + ')' : '') + ':\n' + text.slice(0, MAX_TEXT) }],
  });
  if (msg.stop_reason === 'refusal') throw Object.assign(new Error('Claude declined to read this page.'), { code: 'refusal' });
  if (msg.stop_reason === 'max_tokens') throw Object.assign(new Error('The answer was cut off; try again.'), { code: 'truncated' });
  const t = msg.content.filter(b => b.type === 'text').map(b => b.text).join('');
  return JSON.parse(t);
}

app.http('gatherProduct', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous', // the caller's Microsoft sign-in is checked below; CORS limits the calling pages
  handler: async (request, context) => {
    // GET: a health check anyone can open in a browser. Says whether the function is running and whether the Anthropic key is set
    // (never the key itself). Used to tell "not deployed" from "missing key" from "blocked by the browser".
    if (request.method === 'GET') return { status: 200, jsonBody: { ok: true, fn: 'gatherProduct', anthropicKey: !!process.env.ANTHROPIC_API_KEY, model: MODEL } };
    let body; try { body = await request.json(); } catch (e) { return { status: 400, jsonBody: { error: 'bad_request', message: 'The request was empty or not JSON.' } }; }
    if (!(await allowed(request))) return { status: 401, jsonBody: { error: 'sign_in', message: 'Sign in with your Bellweather account to read product pages.' } };
    const apiKey = process.env.ANTHROPIC_API_KEY;
    if (!apiKey) { context.error('ANTHROPIC_API_KEY app setting is missing.'); return { status: 500, jsonBody: { error: 'not_configured', message: 'The Gather server has no Anthropic key: an administrator adds ANTHROPIC_API_KEY under the Function App’s Settings > Environment variables.' } }; }
    const client = new Anthropic({ apiKey, timeout: 90000 });
    const url = String(body.url || '').trim().slice(0, 2000), pasted = String(body.text || '').slice(0, 200000);
    try {
      let src;
      if (url) {
        const page = await safeGet(url, MAX_PAGE, 'text/html,application/xhtml+xml');
        if (!/html|xml|text\/plain/i.test(page.type)) return { status: 200, jsonBody: { error: 'not_a_page', message: 'That link isn’t a web page. If it is a PDF, add it as the spec sheet.' } };
        const facts = pageFacts(page.buf.toString('utf8'), page.url);
        if (facts.text.length < 200 && !facts.products.length) return { status: 200, jsonBody: { error: 'blocked', message: 'The site didn’t show its page to a tool. Copy the page’s text (Ctrl+A, Ctrl+C) and paste it here instead.' } };
        src = Object.assign({ url: page.url }, facts);
      } else if (pasted.trim()) {
        const links = [...pasted.matchAll(/https?:\/\/[^\s<>"')\]]+/g)].map(m => m[0]);
        src = { url: body.pageUrl || '', title: '', products: [], meta: {}, images: links.filter(l => /\.(jpe?g|png|webp)(\?|$)/i.test(l)).slice(0, 8), pdfs: links.filter(l => /\.pdf(\?|$)/i.test(l)).map(u => ({ url: u, text: '' })), text: pasted };
      } else return { status: 400, jsonBody: { error: 'bad_request', message: 'Paste a link or some text.' } };
      const out = await extract(client, src);
      const keep = new Set(src.images), pics = [];
      for (const u of (out.imageUrls || []).filter(x => keep.has(x)).slice(0, 4)) {
        try { const g = await safeGet(u, MAX_IMG, 'image/avif,image/webp,image/png,image/jpeg,image/*'); if (/^image\/(png|jpe?g|webp|gif|avif)/i.test(g.type)) pics.push({ url: u, type: g.type.split(';')[0], data: g.buf.toString('base64') }); }
        catch (e) { context.warn('picture skipped', u, e.code || e.message); }
      }
      return { status: 200, jsonBody: { page: src.url || '', product: out, pictures: pics } };
    } catch (e) {
      if (e && e.code) return { status: 200, jsonBody: { error: e.code, message: e.message } };
      if (e instanceof Anthropic.RateLimitError) return { status: 200, jsonBody: { error: 'busy', message: 'Too many requests right now; try again in a minute.' } };
      if (e instanceof Anthropic.AuthenticationError) { context.error('Anthropic key rejected'); return { status: 502, jsonBody: { error: 'bad_key', message: 'Anthropic refused the server’s key (ANTHROPIC_API_KEY): it may be wrong, expired or out of credit.' } }; }
      if (e instanceof Anthropic.APIError) { context.error('Anthropic API error', e.status, e.message); return { status: 502, jsonBody: { error: 'upstream', message: 'Claude returned an error (' + e.status + '): ' + String(e.message || '').slice(0, 200) } }; }
      context.error('gatherProduct failure', e); return { status: 500, jsonBody: { error: 'failure', message: 'Something went wrong on the Gather server: ' + String(e && e.message || e).slice(0, 200) } };
    }
  },
});

module.exports = { pageFacts, privateIp, SCHEMA };   // for tests
