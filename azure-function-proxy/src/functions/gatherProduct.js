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
// sites' pictures), at most 4, each at most 4 MB.
//
// When a shop refuses this server (many block automated requests), two fallbacks run (Byron, 2026-12-02):
//   1. Claude's web_fetch tool asks for the page from Anthropic's servers, which some shops do serve.
//   2. If that fails too, Claude works out the product from the link (brand, name, model are usually in the address) and uses
//      web_search to find the same product elsewhere, preferring the maker's own page.
// Claude writes a plain report with its sources; this server then reads the best source itself (for pictures, spec sheets and the
// page's product data) and the same schema-checked extraction fills in the option. The reply says how it was found (`via`) and from
// where (`source`), so the designer knows to check. If nothing can be found, the reply says to paste the page's text instead.
//
// App settings (Function App > Settings > Environment variables), never in code: ANTHROPIC_API_KEY_SELECTIONS (the Selections key;
// Byron, 2026-12-02: the only Anthropic key on this Function App); and ANTHROPIC_WORKSPACE_ID only when
// that key was made outside any workspace (Anthropic then asks for the workspace id on every request).
// Documents (Byron, 2026-12-03: "eliminate data entry"): PDFs are gathered from the page's links, links named like documents (any site,
// e.g. a CDN), and PDF addresses inside the page's scripts. When documents are still missing their links, a second Claude call searches
// the maker's site for them (web_search, web_fetch). Every link not seen on the page itself is checked by this server before it is kept:
// it must answer as a PDF. A link that doesn't is dropped, so the page flags that document as "no link found" instead of a bad link.
// Cost: one Claude call per link, about 5–15 thousand input tokens; plus one search call when documents are missing their links.
//
// Layers (Design v71, Byron, 2026-12-04: "populate as much of the basic information as quickly as possible", then more by choice).
// The page sends one request per layer, so the designer keeps working while the slow ones run:
//   {quick:true, url}   no Claude, a second or two: name, maker, model, finish and price from the page's product data, the page's
//                       picture list, and the first picture as data. A shop that refuses says {blocked:true, host}.
//   {url, pageOnly:true, docsLater:true}   Auto Fill: Claude reads that page only. A refused page is {error:'blocked'}: nothing is
//                       searched elsewhere unless asked. No document search and no picture downloads (the picture list comes back).
//   {docs:{manufacturer, model, title, page, documents, specSheetUrl}}   the document search, run in the background afterwards.
//   {url, elsewhere:true}   only when the designer asks (or the shop blocked us): the same product on other sites (fallbacks 1, 2).
//   {pics:[url, …]}     the pictures the designer picks, fetched in parallel (at most 8).
// Callers without these flags get the earlier all-in-one behaviour. Every reply carries `ms`, the time each step took.
//
// Speed (Design v75, Byron, 2026-12-05: "I need it to fly"): pages are read by Claude Haiku 5.5 at low effort with thinking off (the
// fast model; reading facts off a page is easy work), documents are searched by Haiku too, and "Look elsewhere" uses Claude Sonnet 5.5
// (matching the very same product on another site needs more judgment). Opus stays only for the dependency check. The page text sent
// is trimmed to the product (about 16,000 characters, spec lines first). This instance remembers, for a few minutes, a sign-in it has
// already checked and a page it has already fetched (the quick read and Auto Fill fetch the same page), and for 30 minutes a site that
// refused it, so a blocked shop answers at once instead of after a refusal.
// The designer can also send the page itself, for shops that block servers: {html, text, url} is the product page copied in their
// browser (Ctrl+A, Ctrl+C, Ctrl+V), or a PDF's text read in their browser, and is read as the page without fetching anything.

const TENANT = 'ff0e3f46-615a-4a22-8a80-4bb83d627785';   // Bellweather's Microsoft tenant (a public identifier)
const BWCORE = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore?$select=id';
const MODEL = 'claude-opus-5-5';   // the dependency check only
const FAST = 'claude-haiku-5-5';    // reading a page, finding documents (v75)
const LOOK = 'claude-sonnet-5-5';   // the same product on other sites (v75)
const crypto = require('node:crypto');
/* ---------- this instance's short memory (v75): nothing here outlives the instance, nothing is shared ---------- */
const MEMO = { auth: new Map(), pages: new Map(), blocked: new Map() };
const memoGet = (m, k) => { const v = m.get(k); if (!v) return null; if (v.until < Date.now()) { m.delete(k); return null; } return v.val; };
const memoSet = (m, k, val, ms, max) => { m.set(k, { val, until: Date.now() + ms }); if (m.size > (max || 200)) m.delete(m.keys().next().value); };
const UA = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36';
const MAX_PAGE = 3 * 1024 * 1024, MAX_IMG = 4 * 1024 * 1024, MAX_TEXT = 16000, MAX_HTML = 3 * 1024 * 1024;   // v75: 16,000 (was 40,000), the product's part

/* ---------- who is calling ---------- */
function tokenExp(tok) { try { return (JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString('utf8')).exp || 0) * 1000 || Date.now() + 5 * 60000; } catch (e) { return 0; } }
function tokenTenant(tok) { try { return JSON.parse(Buffer.from(tok.split('.')[1], 'base64url').toString('utf8')).tid || ''; } catch (e) { return ''; } }
async function allowed(request) {
  const h = request.headers.get('authorization') || '', tok = h.startsWith('Bearer ') ? h.slice(7).trim() : '';
  if (!tok || tokenTenant(tok) !== TENANT) return false;
  const key = crypto.createHash('sha256').update(tok).digest('hex');   // v75: a token already checked is good for 5 minutes (never past its expiry)
  if (memoGet(MEMO.auth, key)) return true;
  try { const r = await fetch(BWCORE, { headers: { Authorization: 'Bearer ' + tok } }); if (r.ok) memoSet(MEMO.auth, key, true, Math.min(5 * 60000, tokenExp(tok) - Date.now()), 500); return r.ok; } catch (e) { return false; }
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
  /* documents also hide behind links named like documents (often on another host, without ".pdf") and in the page's scripts */
  const DOCW = /spec(ification|s)?\b|install|instruction|manual|guide|warrant|care|maintenance|dimension|drawing|parts (list|diagram|breakdown)|data ?sheet|submittal|cut ?sheet|technical|owner|rough-in (drawing|guide|dimension|spec)/i, NOTDOC = /buying guide|size guide|style guide|gift guide|installation service|get it installed|pro install/i, seenP = new Set(pdfs.map(d => d.url));
  for (const m of html.matchAll(/<a\s[^>]*href\s*=\s*["']([^"'#]+)["'][^>]*>([\s\S]*?)<\/a>/gi)) {
    if (pdfs.length >= 24) break;
    const u = abs(m[1]), t = decode(m[2].replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim();
    if (!u || !/^https?:/.test(u) || seenP.has(u) || t.length < 4 || t.length > 120 || !DOCW.test(t) || NOTDOC.test(t) || /\.(jpe?g|png|webp|gif|svg)(\?|$)/i.test(u)) continue;
    seenP.add(u); pdfs.push({ url: u, text: t.slice(0, 80) });
  }
  for (const m of html.replace(/\\u002[fF]/g, '/').replace(/\\\//g, '/').matchAll(/https?:\/\/[^"'\s<>\\]+?\.pdf(?:\?[^"'\s<>\\]*)?/gi)) {
    if (pdfs.length >= 24) break;
    const u = m[0].replace(/&amp;/g, '&'); if (seenP.has(u)) continue; seenP.add(u);
    let nm = ''; try { nm = decodeURIComponent(new URL(u).pathname.split('/').pop()).replace(/\.pdf$/i, '').replace(/[-_+]+/g, ' ').trim(); } catch (e) {}
    pdfs.push({ url: u, text: (nm || 'PDF').slice(0, 70) + ' (in the page’s scripts)' });
  }
  const links = [], seenL = new Set(), baseHost = (() => { try { return new URL(base).hostname; } catch (e) { return ''; } })();
  for (const m of html.matchAll(/<a\s[^>]*href\s*=\s*["']([^"'#]+)["'][^>]*>([\s\S]*?)<\/a>/gi)) {
    if (links.length >= 80) break;
    const u = abs(m[1]), t = decode(m[2].replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim();
    if (!u || !/^https?:/.test(u) || seenL.has(u) || t.length < 4 || t.length > 120 || /\.pdf(\?|$)/i.test(u)) continue;
    let h = ''; try { h = new URL(u).hostname; } catch (e) {}
    if (h !== baseHost || /^(home|cart|sign in|log ?in|account|help|contact|menu|search|shop all|view all|next|previous|privacy|terms)/i.test(t)) continue;
    seenL.add(u); links.push({ url: u, text: t.slice(0, 100) });
  }
  const title = decode((html.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1] || '').replace(/\s+/g, ' ').trim();
  const text = decode(html.replace(/<(script|style|noscript|svg|template)[\s\S]*?<\/\1>/gi, ' ').replace(/<br\s*\/?>|<\/(p|div|li|tr|h\d|section|dd|dt)>/gi, '\n').replace(/<[^>]+>/g, ' '))
    .replace(/[ \t\r\f\v]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
  return { title, meta, products: products.slice(0, 3), images: images.slice(0, 16), pdfs, links, text };
}

/* ---------- the quick read: the page's own product data, no Claude ---------- */
function quickFacts(f) {
  const p = f.products[0] || {}, m = f.meta, str = v => typeof v === 'string' || typeof v === 'number' ? decode(String(v)).trim() : '';
  const brand = p.brand && (typeof p.brand === 'string' ? p.brand : p.brand.name) || m['product:brand'] || m['og:brand'] || '';
  const offers = [].concat(p.offers || [])[0] || {}, spec = offers.priceSpecification && [].concat(offers.priceSpecification)[0] || {};
  const price = str(offers.price || offers.lowPrice || spec.price || m['product:price:amount'] || m['og:price:amount']).replace(/[^0-9.]/g, '');
  const title = str(p.name) || str(m['og:title']) || f.title.split(/\s[|–—-]\s/)[0].trim();
  return { title: title.slice(0, 140), manufacturer: str(brand).slice(0, 80), model: str(p.sku || p.mpn || p.model).slice(0, 80), finish: str(p.color).slice(0, 80),
    price: /^\d+(\.\d+)?$/.test(price) && +price > 0 ? price : '' };
}
/* v75: the product page, fetched once for the quick read and Auto Fill; a site that refused is not asked again for 30 minutes */
async function getPage(u) {
  const host = hostOf(u), was = memoGet(MEMO.blocked, host);
  if (was) throw Object.assign(new Error(was), { code: 'blocked', remembered: true });
  const hit = memoGet(MEMO.pages, u); if (hit) return hit;
  try { const pg = await safeGet(u, MAX_PAGE, 'text/html,application/xhtml+xml'); memoSet(MEMO.pages, u, pg, 3 * 60000, 30); return pg; }
  catch (e) { if (e.code === 'blocked') memoSet(MEMO.blocked, host, e.message, 30 * 60000); throw e; }
}
/* v75: the product's part of the page. Page text runs to 40,000+ characters of menus and footers; the product is a fraction of it.
   Repeated and very short lines go, then spec-like lines (sizes, finishes, prices, model numbers, what's included) come first. */
const SPECW = /\b(model|sku|item|mfr|manufacturer|brand|finish|colou?r|size|dimension|height|width|depth|length|diameter|weight|inch|in\.|mm|cm|gpm|psi|volt|watt|btu|cfm|price|\$|each|pack|case|sold|include|required|requires|separately|valve|lead|ship|deliver|stock|warrant|install|mount|material|certif|ada|compliance|spec|collection|series)\b/i;
function focusText(text, max) {
  max = max || MAX_TEXT;
  const seen = new Set(), lines = [];
  for (const raw of String(text || '').split('\n')) { const l = raw.trim(); if (l.length < 3) continue; const k = l.toLowerCase(); if (seen.has(k)) continue; seen.add(k); lines.push(l); }
  const all = lines.join('\n'); if (all.length <= max) return all;
  const head = all.slice(0, Math.round(max * 0.35)), rest = lines.filter(l => SPECW.test(l) && !head.includes(l));
  let out = head; for (const l of rest) { if (out.length + l.length + 1 > max) break; out += '\n' + l; }
  return out;
}
/* v75: what the page's own product data already says wins over a read (it is the shop's data, not a reading of it) */
function preferFacts(out, q) {
  if (!q) return out;
  for (const [k, v] of [['title', q.title], ['manufacturer', q.manufacturer], ['model', q.model], ['finish', q.finish], ['price', q.price]]) if (v && !String(out[k] || '').trim()) out[k] = v;
  return out;
}
async function getPic(u) {
  try { const g = await safeGet(u, MAX_IMG, 'image/avif,image/webp,image/png,image/jpeg,image/*'); if (/^image\/(png|jpe?g|webp|gif|avif)/i.test(g.type)) return { url: u, type: g.type.split(';')[0], data: g.buf.toString('base64') }; }
  catch (e) {}
  return null;
}

/* ---------- Claude: the option's fields ---------- */
const SCHEMA = {
  type: 'object', additionalProperties: false,
  required: ['title', 'manufacturer', 'model', 'finish', 'size', 'price', 'priceNote', 'leadTime', 'quantity', 'unit', 'installNotes', 'specSheetUrl', 'documents', 'imageUrls', 'companions', 'summary', 'notFound'],
  properties: {
    title: { type: 'string', description: 'Short option name a designer would use: product name, with finish if it distinguishes it. Empty if no product found.' },
    manufacturer: { type: 'string' }, model: { type: 'string', description: 'Model, SKU or item number as the maker writes it.' },
    finish: { type: 'string', description: 'Finish or colour of the variant shown.' }, size: { type: 'string', description: 'All dimensions the page gives (width, depth, height, diameter, length, weight where useful), with units.' },
    price: { type: 'string', description: 'Price per unit as a plain number in US dollars, e.g. 1249.00. Empty if not shown.' },
    priceNote: { type: 'string', description: 'Anything that qualifies the price (sale, per box, per square foot, starting at, trade). Empty if none.' },
    leadTime: { type: 'string', description: 'Lead time or availability, as stated.' },
    quantity: { type: 'string', description: 'A quantity the page or pasted text gives for this purchase as a plain number: a quantity chosen or entered, a minimum order, or a count included in the price (pack of 4). Empty if none is given; never guess.' },
    unit: { type: 'string', description: 'What one unit is, if not a single item: box, carton, pack of 4, sq ft, linear ft, set, pair. Empty for single items.' },
    companions: { type: 'array', description: 'Other items this product needs or that the page offers to add with it: parts sold separately (rough-in valve, trim, drain, mounting kit, bulbs, canopy, transformer), required accessories, and add-ons or variants the page lets the buyer choose with this product. Not unrelated recommendations.',
      items: { type: 'object', additionalProperties: false, required: ['name', 'model', 'price', 'quantity', 'link', 'listedOn', 'required', 'included', 'note'],
        properties: { name: { type: 'string' }, model: { type: 'string' }, price: { type: 'string', description: 'Plain number in US dollars, or empty.' },
          quantity: { type: 'string', description: 'How many of this add-on the buyer chose, as a plain number; empty if not shown.' },
          link: { type: 'string', description: 'The add-on’s own page, from the page links given; empty if not listed. Never the main product’s link.' },
          listedOn: { type: 'string', description: 'The address of the page where this add-on is listed or named (often the product page itself, or a spec sheet). Empty if unknown.' },
          required: { type: 'boolean', description: 'true if the product needs it to work or install; false if optional.' },
          included: { type: 'boolean', description: 'true if this item is already part of the designer’s selection: chosen in the attachments, in the cart or package shown, or included in the product’s price. false if it is needed or offered but not chosen or included.' }, note: { type: 'string', description: 'Short: why it’s needed, or which choice it is.' } } } },
    installNotes: { type: 'string', description: 'What an installer needs to know: rough-in and mounting, electrical (voltage, wattage, dimmable), water connections, clearances, certifications. Short, but complete.' },
    specSheetUrl: { type: 'string', description: 'The best spec sheet, installation guide or product data PDF from the listed links. Empty if none.' },
    documents: { type: 'array', description: 'Every document the page or attachments mention or link for this product: installation instructions, manuals, spec sheets, rough-in or dimension drawings, warranty, care and maintenance, parts diagrams. Include one even when its link is not available.',
      items: { type: 'object', additionalProperties: false, required: ['name', 'type', 'url'],
        properties: { name: { type: 'string', description: 'As the page names it, e.g. Installation Instructions.' },
          type: { type: 'string', enum: ['Cut sheet', 'Installation', 'Manual', 'Warranty', 'Care and maintenance', 'Drawing', 'Quote', 'Other'], description: 'Cut sheet = spec sheet or product data sheet; Installation = install instructions or rough-in guide; Drawing = dimension or parts drawing.' },
          url: { type: 'string', description: 'Its address, only from the PDF links and page links given; empty if the link is not available (for example, only the name shows in a PDF or screenshot).' } } } },
    imageUrls: { type: 'array', items: { type: 'string' }, description: 'Up to 4 picture URLs of this product from the listed candidates, best (main product shot) first. No logos or unrelated products.' },
    summary: { type: 'string', description: 'One or two plain sentences describing the product for a designer.' },
    notFound: { type: 'array', items: { type: 'string' }, description: 'Fields from this list the page did not give: manufacturer, model, finish, size, price, leadTime, quantity, installNotes, specSheetUrl, imageUrls.' },
  },
};
/* ---------- fallbacks for shops that refuse this server ---------- */
const WEB_TOOLS = [{ type: 'web_fetch_20260209', name: 'web_fetch', max_uses: 4 }, { type: 'web_search_20260209', name: 'web_search', max_uses: 4 }];
const hostOf = u => { try { return new URL(u).hostname.replace(/^www\./, ''); } catch (e) { return ''; } };
async function findElsewhere(client, url, context) {
  const prompt = `Our server could not read this product page; the shop refuses automated requests:\n${url}\n\n` +
    `1. Try web_fetch on that exact address.\n` +
    `2. If that fails or shows no product, work out the product from the address itself (brand, product name, model or SKU are often in it) ` +
    `and use web_search to find the same product: prefer the manufacturer's own product page, then other sellers. Fetch the best page.\n` +
    `3. Then write a plain-text report using only what the pages said, in this shape:\n` +
    `ORIGINAL_PAGE_READ: yes or no\nNAME:\nMANUFACTURER:\nMODEL:\nFINISH:\nSIZE:\nPRICE: US dollars, and which site it is from (prefer the original shop's price)\n` +
    `LEAD_TIME:\nQUANTITY: pack size, minimum order or sold-by unit, if stated\nINSTALL_NOTES:\nCOMPANIONS: items sold separately, required accessories, and add-ons the page offers with this product, one per line as name | model | price | URL | required or optional\n` +
    `SPEC_SHEET: URL\nPICTURES: direct image URLs you saw, one per line\nSOURCES: one URL per line, the page the facts came from first\n` +
    `If you cannot identify the product with confidence, write NOT_FOUND and the reason instead.`;
  const content = [];
  let msg;
  for (let i = 0; i < 4; i++) {   // the server-side tool loop can pause (pause_turn): send the turn back and it resumes
    msg = await client.beta.messages.create({
      model: LOOK, max_tokens: 8000, betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default', output_config: { effort: 'medium' },   // v75: Sonnet (was Opus)
      system: 'You find product information for an interior design and construction firm. Report only what the pages say; never guess a model number, price or size.',
      tools: WEB_TOOLS,
      messages: content.length ? [{ role: 'user', content: prompt }, { role: 'assistant', content }] : [{ role: 'user', content: prompt }],
    });
    content.push(...msg.content);
    if (msg.stop_reason !== 'pause_turn') break;
  }
  if (msg.stop_reason === 'refusal') throw Object.assign(new Error('Claude declined to look this product up.'), { code: 'refusal' });
  const report = content.filter(b => b.type === 'text').map(b => b.text).join('\n').trim();
  const urlsIn = label => { const m = report.match(new RegExp(label + ':([\\s\\S]*?)(?:\\n[A-Z_]{4,}:|$)')); return m ? [...m[1].matchAll(/https?:\/\/[^\s<>"')\]]+/g)].map(x => x[0].replace(/[.,;]+$/, '')) : []; };
  const sources = urlsIn('SOURCES'), readOriginal = /ORIGINAL_PAGE_READ:\s*yes/i.test(report);
  if (!report || (/NOT_FOUND/.test(report) && !sources.length)) {
    context.warn('fallback found nothing', url);
    throw Object.assign(new Error('The shop doesn’t let tools read its page, and the product couldn’t be found elsewhere. Copy the page’s text (Ctrl+A, Ctrl+C) and paste it here instead.'), { code: 'blocked' });
  }
  // read the best source ourselves, for pictures, spec sheets and its product data (makers' pages rarely block)
  let facts = null, source = readOriginal ? url : (sources[0] || url);
  for (const s of sources.slice(0, 3)) {
    if (hostOf(s) === hostOf(url) && !readOriginal) continue;
    try { const pg = await safeGet(s, MAX_PAGE, 'text/html,application/xhtml+xml'); if (/html/i.test(pg.type)) { const f = pageFacts(pg.buf.toString('utf8'), pg.url); if (f.text.length >= 200 || f.products.length) { facts = f; source = pg.url; break; } } }
    catch (e) { context.warn('source not readable', s, e.code || e.message); }
  }
  const reportPics = urlsIn('PICTURES').filter(u => /\.(jpe?g|png|webp|avif)(\?|$)/i.test(u));
  const reportPdfs = [...urlsIn('SPEC_SHEET'), ...urlsIn('SOURCES')].filter(u => /\.pdf(\?|$)/i.test(u)).map(u => ({ url: u, text: 'from the report' }));
  return {
    url: source, via: readOriginal ? 'anthropic_fetch' : 'search',
    title: facts ? facts.title : '', products: facts ? facts.products : [], meta: facts ? facts.meta : {},
    images: [...new Set([...reportPics, ...(facts ? facts.images : [])])].slice(0, 16), pdfs: [...(facts ? facts.pdfs : []), ...reportPdfs],
    text: 'Report from Claude, who read or searched for the product because the shop refused our server:\n' + report + (facts ? '\n\nText of ' + source + ':\n' + facts.text : ''),
  };
}
/* v54 page (2026-12-03): the designer can send a PDF of the product page (Print > Save as PDF) and screenshots with the link.
   They show the choices made in the browser (quantity, finish, add-ons and their quantities), which a link can't carry. */
const MAX_ATT_IMG = 5 * 1024 * 1024, MAX_ATT_PDF = 20 * 1024 * 1024, MAX_ATT_ALL = 24 * 1024 * 1024;   // base64 characters
function attachments(body) {
  const out = [], b64 = v => typeof v === 'string' && /^[A-Za-z0-9+/=\s]+$/.test(v.slice(0, 2000)) ? v.replace(/\s+/g, '') : '';
  let total = 0;
  for (const d of (Array.isArray(body.pdfs) ? body.pdfs : []).slice(0, 2)) {
    const data = b64(d && d.data); if (!data || data.length > MAX_ATT_PDF || total + data.length > MAX_ATT_ALL) throw Object.assign(new Error('The PDF is too large to read (about 15 MB at most). Save the page again with fewer pages, or use screenshots.'), { code: 'too_large' });
    if (!Buffer.from(data.slice(0, 8), 'base64').toString('latin1').startsWith('%PDF')) throw Object.assign(new Error('That file isn’t a PDF Claude can read.'), { code: 'bad_file' });
    total += data.length; out.push({ type: 'document', source: { type: 'base64', media_type: 'application/pdf', data }, title: String(d.name || 'page.pdf').slice(0, 120) });
  }
  for (const im of (Array.isArray(body.images) ? body.images : []).slice(0, 6)) {
    const data = b64(im && im.data), type = String(im && im.type || '').toLowerCase();
    if (!data || !/^image\/(jpeg|png|webp|gif)$/.test(type)) continue;
    if (data.length > MAX_ATT_IMG || total + data.length > MAX_ATT_ALL) throw Object.assign(new Error('The screenshots are too large to read together; use fewer.'), { code: 'too_large' });
    total += data.length; out.push({ type: 'image', source: { type: 'base64', media_type: type, data } });
  }
  return out;
}
const ATT_NOTE = 'The designer attached the PDF(s) and/or screenshot(s) above: they show the product page as the designer saw it, with their choices made. ' +
  'For what was chosen (quantity, finish or colour, size, which add-ons and how many of each, and the prices shown for those choices) the attachments win over the page text. ' +
  'List every add-on or required item shown with the product (e.g. a valve the trim needs, a package’s included items) in companions, with its quantity. ' +
  'Also list any item the attachments or page say the product needs (requires, sold separately, rough-in valve required, must be purchased separately) that is not in the designer’s selection, with included false, so it can be flagged. ' +
  'If a cart or package subtotal is shown, put it in priceNote. Use the page facts and text for anything the attachments do not show.';
/* ---------- documents: check a link, and search the maker's site ---------- */
const DOC_TYPES = ['Cut sheet', 'Installation', 'Manual', 'Warranty', 'Care and maintenance', 'Drawing', 'Quote', 'Other'];
async function probePdf(raw) {   // true only if the address answers as a PDF (first bytes only; same address checks as pages)
  let url = raw;
  try {
    for (let hop = 0; hop <= 4; hop++) {
      const u = await checkUrl(url), ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 8000);
      try {
        const r = await fetch(u, { redirect: 'manual', signal: ctl.signal, headers: { 'User-Agent': UA, Accept: 'application/pdf,*/*', Range: 'bytes=0-2047' } });
        if (r.status >= 300 && r.status < 400 && r.headers.get('location')) { url = new URL(r.headers.get('location'), u).toString(); continue; }
        if (!r.ok) return false;
        if (/application\/(pdf|x-pdf)/i.test(r.headers.get('content-type') || '')) return true;
        for await (const c of r.body) return Buffer.from(c).subarray(0, 5).toString('latin1') === '%PDF-';
        return false;
      } finally { clearTimeout(t); ctl.abort(); }
    }
  } catch (e) {}
  return false;
}
const DOC_TOOLS = [{ type: 'web_search_20260209', name: 'web_search', max_uses: 3 }, { type: 'web_fetch_20260209', name: 'web_fetch', max_uses: 3 }];
async function findDocs(client, p, pageUrl, missing) {
  const prompt = `Find the official documents for this product, so a designer doesn't have to look them up by hand:\n` +
    `Product: ${p.title || ''}\nManufacturer: ${p.manufacturer || ''}\nModel or SKU: ${p.model || ''}\nFinish: ${p.finish || ''}\nProduct page: ${pageUrl || ''}\n` +
    (missing.length ? `Mentioned on the page but without a link: ${missing.join('; ')}\n` : '') +
    `Use web_search, and web_fetch on the manufacturer's product or documents page, to find direct links to the specification sheet, installation instructions, ` +
    `owner's manual or care and maintenance guide, warranty, and dimension, rough-in or parts drawings. Prefer the manufacturer's own site; a large retailer's copy ` +
    `is fine when the maker has none. Only this exact model, or a document its product family shares. Never build or guess an address: list only links you saw.\n` +
    `Answer with one line per document and nothing else, in this shape:\nTYPE | NAME | URL\nTYPE is one of: ${DOC_TYPES.join(', ')} (Cut sheet = spec sheet). If you find none, answer NONE.`;
  const content = []; let msg;
  for (let i = 0; i < 3; i++) {
    msg = await client.beta.messages.create({
      model: FAST, max_tokens: 6000, output_config: { effort: 'low' },   // v75: Haiku (was Opus)
      system: 'You find product documents (spec sheets, installation instructions, manuals, warranties, drawings) for an interior design and construction firm. List only links you actually saw.',
      tools: DOC_TOOLS,
      messages: content.length ? [{ role: 'user', content: prompt }, { role: 'assistant', content }] : [{ role: 'user', content: prompt }],
    });
    content.push(...msg.content);
    if (msg.stop_reason !== 'pause_turn') break;
  }
  const text = content.filter(b => b.type === 'text').map(b => b.text).join('\n');
  const out = [];
  for (const line of text.split('\n')) {
    const m = line.match(/^\s*[-*]?\s*([^|]+?)\s*\|\s*([^|]+?)\s*\|\s*(https:\/\/[^\s<>"')\]]+)/); if (!m) continue;
    const type = DOC_TYPES.find(t => t.toLowerCase() === m[1].trim().toLowerCase()) || 'Other';
    out.push({ type, name: m[2].trim().slice(0, 120), url: m[3].replace(/[.,;]+$/, '') });
  }
  return out.slice(0, 10);
}
/* Every document keeps its link only if the page itself showed it, or this server finds a PDF there. Then, if documents are still
   missing links (or none were found), search the maker's site, check what comes back, and fill the gaps. */
/* Copies of documents (Byron, 2026-12-03: "yes, save copies into files library"): {fetchDoc: url} returns the PDF itself, so the page can
   save it to the files library (a browser can't read another site's PDF). Same address checks as pages; PDFs only; at most 25 MB. */
const DOC_MAX = 25 * 1024 * 1024;
async function fetchDoc(raw) {
  try { return await fetchDoc1(raw); } catch (e) { return e.code === 'bad_url' ? { error: 'blocked', message: 'That address can’t be fetched.' } : { error: 'unreachable', message: 'The document’s site didn’t answer.' }; }
}
async function fetchDoc1(raw) {
  let url = raw;
  for (let hop = 0; hop <= 4; hop++) {
    const u = await checkUrl(url), ctl = new AbortController(), t = setTimeout(() => ctl.abort(), 30000);
    try {
      const r = await fetch(u, { redirect: 'manual', signal: ctl.signal, headers: { 'User-Agent': UA, Accept: 'application/pdf,*/*' } });
      if (r.status >= 300 && r.status < 400 && r.headers.get('location')) { url = new URL(r.headers.get('location'), u).toString(); continue; }
      if (!r.ok) return { error: 'not_found', message: `The document's site answered ${r.status}.` };
      if (Number(r.headers.get('content-length') || 0) > DOC_MAX) return { error: 'too_big', message: 'The document is over 25 MB.' };
      const parts = []; let n = 0;
      for await (const c of r.body) { n += c.length; if (n > DOC_MAX) return { error: 'too_big', message: 'The document is over 25 MB.' }; parts.push(Buffer.from(c)); }
      const buf = Buffer.concat(parts);
      if (buf.slice(0, 5).toString('latin1') !== '%PDF-') return { error: 'not_pdf', message: 'That link doesn’t open a PDF.' };
      let name = ''; const cd = r.headers.get('content-disposition') || '', m = cd.match(/filename\*?=(?:UTF-8'')?"?([^";]+)"?/i);
      try { name = decodeURIComponent((m && m[1]) || new URL(u).pathname.split('/').pop() || ''); } catch (e) {}
      return { doc: { name: name.replace(/[\\/:*?"<>|#%]+/g, ' ').trim().slice(0, 120) || 'document.pdf', bytes: buf.length, data: buf.toString('base64') } };
    } catch (e) { if (e.code === 'blocked_address' || e.code === 'bad_url') return { error: 'blocked', message: 'That address can’t be fetched.' }; return { error: 'unreachable', message: 'The document’s site didn’t answer.' }; }
    finally { clearTimeout(t); ctl.abort(); }
  }
  return { error: 'unreachable', message: 'Too many redirects.' };
}
async function settleDocs(client, out, src, pasted, pageUrl, t0, context, search = true) {
  const known = new Set([...(src.pdfs || []).map(d => d.url), ...(src.links || []).map(l => l.url), ...((String(src.text || '') + ' ' + pasted).match(/https?:\/\/[^\s<>"')\]]+/g) || [])]);
  const ok = new Map(), check = async u => { if (!ok.has(u)) ok.set(u, probePdf(u)); return ok.get(u); };
  let docs = (out.documents || []).map(d => ({ name: String(d.name || '').trim(), type: DOC_TYPES.includes(d.type) ? d.type : 'Other', url: String(d.url || '').trim() })).filter(d => d.name);
  docs = await Promise.all(docs.map(async d => ({ ...d, url: /^https:\/\//.test(d.url) && (known.has(d.url) || await check(d.url)) ? d.url : '' })));
  if (out.specSheetUrl && !known.has(out.specSheetUrl) && !(await check(out.specSheetUrl))) out.specSheetUrl = '';
  out.documentsNote = '';
  const missing = docs.filter(d => !d.url).map(d => d.name), linked = docs.filter(d => d.url).length;
  if (search && (out.manufacturer || out.model) && (missing.length || linked < 2) && Date.now() - t0 < 110000) {
    try {
      const found = await findDocs(client, out, pageUrl, missing), have = new Set(docs.map(d => d.url).concat(out.specSheetUrl || '').filter(Boolean));
      const good = (await Promise.all(found.filter(f => !have.has(f.url)).map(async f => (await check(f.url)) ? f : null))).filter(Boolean);
      let n = 0;
      for (const f of good) {
        if (have.has(f.url)) continue;
        const gap = docs.find(d => !d.url && d.type === f.type) || docs.find(d => !d.url && f.name.toLowerCase().includes(d.name.toLowerCase().split(' ')[0]));
        if (gap) gap.url = f.url; else docs.push(f);
        if (!out.specSheetUrl && f.type === 'Cut sheet') out.specSheetUrl = f.url;
        have.add(f.url); n++;
      }
      const hosts = [...new Set(good.map(f => hostOf(f.url)))];
      out.documentsNote = n ? `${n} document link${n === 1 ? '' : 's'} found by searching ${hosts.slice(0, 2).join(' and ')}, each checked to open as a PDF` : 'Searched the maker’s site for documents; none found with a working link';
    } catch (e) { context.warn('document search failed', e.code || e.message); }
  }
  out.documents = docs;
}
async function extract(client, src, att, need) {
  const facts = { pageAddress: src.url || '', pageTitle: src.title || '', structuredProductData: src.products || [], metaTags: src.meta || {},
    pictureCandidates: src.images || [], pdfLinks: src.pdfs || [], pageLinks: (src.links || []).slice(0, 40) };
  const full = String(src.text || ''), text = focusText(full), cut = text.length < full.length;
  /* v75 (Byron: "go with the fastest model"): Claude Haiku 5.5, low effort, thinking off. If Haiku declines (no server-side
     fallback for Haiku), the same request goes once to Claude Sonnet 5.5 with the refusal fallback on. */
  const req = (fast) => ({
    model: fast ? FAST : LOOK, max_tokens: 6000,
    ...(fast ? { thinking: { type: 'disabled' } } : { betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default' }),
    output_config: { effort: 'low', format: { type: 'json_schema', schema: SCHEMA } },
    system: 'You read product pages for an interior design and construction firm and record everything a designer, the ordering coordinator and the installer need for one selection option. Be thorough: read the whole page, including specification tables, “what’s included”, “sold separately”, “required items”, option pickers and add-on choices. Use only what the page says; leave a field empty rather than guess. Prices in US dollars. Choose picture, spec sheet and add-on links only from the candidates and page links given. List every document link given (PDF links and links named like documents) that belongs to this product in documents, each with its link, so nobody has to copy it by hand.',
    messages: [{ role: 'user', content: [...(att || []), { type: 'text', text: (att && att.length ? ATT_NOTE + '\n\n' : '') + 'Product page facts (JSON):\n' + JSON.stringify(facts) + '\n\nPage text' + (cut ? ' (the product’s part: ' + text.length + ' of ' + full.length + ' characters; menus and repeated lines left out)' : '') + ':\n' + (text || '(none: read the attachments)') + ((need || []).length ? '\n\nThe client will see these details for this product, so fill each one in whenever the page or attachments give it: ' + need.join(', ') + '.' : '') }] }],
  });
  let msg = await client.messages.create(req(true));
  if (msg.stop_reason === 'refusal') msg = await client.beta.messages.create(req(false));
  if (msg.stop_reason === 'refusal') throw Object.assign(new Error('Claude declined to read this page.'), { code: 'refusal' });
  if (msg.stop_reason === 'max_tokens') throw Object.assign(new Error('The answer was cut off; try again.'), { code: 'truncated' });
  const t = msg.content.filter(b => b.type === 'text').map(b => b.text).join('');
  return preferFacts(JSON.parse(t), src.products && src.products.length || Object.keys(src.meta || {}).length ? quickFacts(src) : null);
}

/* ---------- receipt reading (LC v31; Byron, 2026-12-08) ----------
   {receipt: {items: [...]}, images: [...] | pdfs: [...]} — the LC screen sends one receipt (a screenshot or a PDF) and the job's items
   (id, title, model, vendor, finish, room, qty, status, price). Claude reads every purchased line and matches it to an item:
     sure  — the same product beyond doubt (model or SKU matches, or the same product name and finish with nothing else close)
     check — probably this item, but a person should confirm (similar name, missing model, two items could fit, quantity differs)
     none  — no item fits
   Money comes back in dollars; the page converts to integer cents and splits tax and shipping across the lines. Nothing is saved here. */
const RECEIPT_SCHEMA = {
  type: 'object', additionalProperties: false,
  required: ['vendor', 'orderNo', 'date', 'subtotal', 'tax', 'shipping', 'otherCharges', 'discount', 'total', 'lines'],
  properties: {
    vendor: { type: 'string', description: 'The store or supplier, as printed. Empty if not shown.' },
    orderNo: { type: 'string', description: 'Order, invoice or receipt number. Empty if not shown.' },
    date: { type: 'string', description: 'Order or purchase date as YYYY-MM-DD. Empty if not shown.' },
    subtotal: { type: 'number', description: 'Merchandise subtotal before tax and shipping, in US dollars. 0 if not shown.' },
    tax: { type: 'number', description: 'Total sales tax in US dollars. 0 if none.' },
    shipping: { type: 'number', description: 'Shipping, freight and delivery charges in US dollars. 0 if none.' },
    otherCharges: { type: 'number', description: 'Other order-level fees (handling, fuel, environmental) in US dollars. 0 if none.' },
    discount: { type: 'number', description: 'Order-level discounts or credits as a positive number of US dollars. 0 if none. Line discounts go in the line total instead.' },
    total: { type: 'number', description: 'Grand total charged in US dollars. 0 if not shown.' },
    lines: { type: 'array', description: 'Every purchased product line on the receipt, in order.', items: {
      type: 'object', additionalProperties: false, required: ['description', 'model', 'qty', 'lineTotal', 'itemId', 'confidence', 'why'],
      properties: {
        description: { type: 'string', description: 'The line as printed (product name, finish).' },
        model: { type: 'string', description: 'Model, SKU or item number on the line. Empty if none.' },
        qty: { type: 'number', description: 'Quantity bought. 1 if not shown.' },
        lineTotal: { type: 'number', description: 'Extended price for the line (quantity x unit price, after any line discount), before tax and shipping, in US dollars.' },
        itemId: { type: 'string', description: 'The id of the job item this line is for, from the list given. Empty when confidence is none.' },
        confidence: { type: 'string', enum: ['sure', 'check', 'none'] },
        why: { type: 'string', description: 'A few words: what matched (e.g. "model K-2362-8 matches"), or why a person should check (e.g. "two vanities could fit").' } } } } },
};
async function readReceipt(client, body) {
  const att = attachments(body);
  if (!att.length) return { error: 'bad_request', message: 'Add a screenshot or PDF of the receipt.' };
  const c = (v, n) => String(v == null ? '' : v).trim().slice(0, n);
  const items = (Array.isArray(body.receipt.items) ? body.receipt.items : []).slice(0, 600).map(i => ({ id: c(i && i.id, 80), title: c(i && i.title, 160), model: c(i && i.model, 80),
    vendor: c(i && i.vendor, 80), finish: c(i && i.finish, 80), room: c(i && i.room, 80), qty: c(i && i.qty, 20), status: c(i && i.status, 40), price: c(i && i.price, 20) })).filter(i => i.id);
  const ids = new Set(items.map(i => i.id));
  const req = {
    model: LOOK, max_tokens: 8000, betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default',
    output_config: { effort: 'medium', format: { type: 'json_schema', schema: RECEIPT_SCHEMA } },
    system: 'You read purchase receipts, invoices and order confirmations for a design-build renovation firm and match each purchased line to the job\'s selection items. ' +
      'Read every line, including ones on later pages. Use only what the receipt shows. Mark a match "sure" only when you have no doubt: the model or SKU matches (ignore case, spaces and dashes), ' +
      'or the product name and finish clearly match and no other item is close. Use "check" whenever a person should confirm: a similar but not identical name, no model number to compare, ' +
      'two or more items could fit, or the quantity differs from the item\'s. When the same product appears on several items, prefer ones not ordered yet over ones already received, on site or installed. ' +
      'Use "none" with an empty itemId when nothing fits. Only use ids from the list.',
    messages: [{ role: 'user', content: [...att, { type: 'text', text: 'The job\'s items (JSON):\n' + JSON.stringify(items) }] }],
  };
  const msg = await client.beta.messages.create(req);
  if (msg.stop_reason === 'refusal') return { error: 'refusal', message: 'Claude declined to read this receipt.' };
  if (msg.stop_reason === 'max_tokens') return { error: 'truncated', message: 'The receipt was too long to read in one go; split it into smaller screenshots.' };
  const r = JSON.parse(msg.content.filter(b => b.type === 'text').map(b => b.text).join(''));
  r.lines = (r.lines || []).map(l => ids.has(l.itemId) && l.confidence !== 'none' ? l : { ...l, itemId: '', confidence: 'none' });
  return r;
}

/* ---------- dependency check (Design v68; Byron, 2026-12-03: "build the dependency check") ----------
   {depCheck: {selections: [...]}} — the Design page sends every selection of one job (title, room, category, tier, the chosen options
   with their details, how many options, BuilderTrend notes, the links a designer already made). Claude reads them with Bellweather's
   starter rules (src/dep-rules.json, a draft) and its own trade knowledge, and returns:
     link     — this selection depends on another selection in the job (the designer can link them)
     conflict — two chosen options don't work together (a 30 in hood over a 36 in range; single-hole faucets on a widespread top)
     missing  — the job needs a selection it doesn't have (a range with no hood); with a suggested title, room and category
   Nothing is saved here; the page keeps the result and the designer decides. One Claude call, about 20–50 thousand input tokens. */
let DEP_RULES = null;
const depRules = () => DEP_RULES || (DEP_RULES = (() => { try { return require('../dep-rules.json').rules || []; } catch (e) { return []; } })());
const DEP_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['flags'],
  properties: { flags: { type: 'array', items: { type: 'object', additionalProperties: false,
    required: ['selection', 'kind', 'related', 'needs', 'why', 'newTitle', 'newRoom', 'newCategory', 'rule'],
    properties: {
      selection: { type: 'string', description: 'id of the selection this is about (for link: the one that depends on the other).' },
      kind: { type: 'string', enum: ['link', 'conflict', 'missing'] },
      related: { type: 'array', items: { type: 'string' }, description: 'ids of the other selections involved (for link: the one it depends on, first). Empty for missing.' },
      needs: { type: 'string', description: 'Short, plain: what has to be decided or matched, e.g. "Hood at least 36 in wide, 600 CFM or more".' },
      why: { type: 'string', description: 'One sentence a designer would accept: why it matters on site or in ordering.' },
      newTitle: { type: 'string', description: 'missing only: title for the new selection, e.g. "Range Hood". Else empty.' },
      newRoom: { type: 'string', description: 'missing only: the room it belongs in, using the job\'s room names. Else empty.' },
      newCategory: { type: 'string', description: 'missing only: one of the category names given. Else empty.' },
      rule: { type: 'string', description: 'id of the Bellweather rule it follows (r001…), or empty.' } } } } },
};
const clip = (v, n) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n);
function depInput(raw) {
  const sels = (Array.isArray(raw && raw.selections) ? raw.selections : []).slice(0, 400).map(x => ({
    id: clip(x.id, 60), title: clip(x.title, 160), room: clip(x.room, 80), category: clip(x.category, 60), tier: Number(x.tier) || 0,
    options: Math.max(0, Math.min(99, Number(x.options) || 0)), notes: clip(x.notes, 400),
    chosen: (Array.isArray(x.chosen) ? x.chosen : []).slice(0, 3).map(c => ({ title: clip(c.title, 160), details: clip(c.details, 600) })),
    dependsOn: (Array.isArray(x.dependsOn) ? x.dependsOn : []).slice(0, 12).map(d => clip(d, 60)) })).filter(x => x.id && x.title);
  const cats = (Array.isArray(raw && raw.categories) ? raw.categories : []).slice(0, 20).map(c => clip(c, 60)).filter(Boolean);
  return { sels, cats };
}
async function depCheck(client, raw) {
  const { sels, cats } = depInput(raw);
  if (!sels.length) return { error: 'bad_request', message: 'No selections to check.' };
  const ids = new Set(sels.map(x => x.id));
  const msg = await client.beta.messages.create({
    model: MODEL, max_tokens: 16000, betas: ['server-side-fallback-2026-07-01'], fallbacks: 'default',
    output_config: { effort: 'medium', format: { type: 'json_schema', schema: DEP_SCHEMA } },
    system: 'You check a residential design-build job\'s selections for dependencies, for the designer. A dependency is when one selection decides, limits or must match another: size, rough-in, mounting, hole count, finish, voltage, order of work. Report only what matters on site or in ordering; no generic advice, no duplicates, no flags about selections that already match. Use only the selection ids given. At most 60 flags, the most important first.',
    messages: [{ role: 'user', content: [{ type: 'text', text:
      'Bellweather\'s starter rules (a draft: guidance, not a complete list; use your own trade knowledge too). Each: id | category | when | needs | why\n' +
      depRules().map(r => r.join(' | ')).join('\n') +
      '\n\nCategories: ' + cats.join('; ') +
      '\n\nThe job\'s selections (JSON; chosen = the options the client chose, with their details; notes are the designer\'s or BuilderTrend\'s; dependsOn = links the designer already made, by id):\n' + JSON.stringify(sels) +
      '\n\nReturn flags:\n- link: a selection depends on another selection in this job and they are not already linked (dependsOn). selection = the dependent one, related[0] = the one it depends on.\n- conflict: chosen options that do not work together (size, holes, finish meant to match, rough-in). selection and related = the selections involved; needs = what must change or be confirmed.\n- missing: the job needs a selection it does not have (an item a chosen product requires, or the usual partner of a selection). Give newTitle, newRoom (a room of this job) and newCategory (one of the categories).\nDo not flag a missing item that an existing selection already covers under another name.' }] }],
  });
  if (msg.stop_reason === 'refusal') return { error: 'refusal', message: 'Claude declined to check these selections.' };
  if (msg.stop_reason === 'max_tokens') return { error: 'truncated', message: 'The answer was cut off; try again.' };
  const out = JSON.parse(msg.content.filter(b => b.type === 'text').map(b => b.text).join(''));
  const flags = (out.flags || []).filter(f => ids.has(f.selection)).map(f => Object.assign(f, { related: (f.related || []).filter(r => ids.has(r) && r !== f.selection) }))
    .filter(f => f.kind === 'missing' ? !!clip(f.newTitle, 1) : f.related.length).slice(0, 60);
  return { flags, checked: sels.length, rules: depRules().length };
}

app.http('gatherProduct', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous', // the caller's Microsoft sign-in is checked below; CORS limits the calling pages
  handler: async (request, context) => {
    // GET: a health check anyone can open in a browser. Says whether the function is running and whether the Anthropic key is set
    // (never the key itself). Used to tell "not deployed" from "missing key" from "blocked by the browser".
    // Receipt reading has its own key, ANTHROPIC_API_SELECTIONS_RECEIPTS (Byron, 2026-12-08), so its usage shows on its own in the Anthropic
    // Console; without it, receipts use the Selections key like everything else here.
    const RECEIPT_KEY = 'ANTHROPIC_API_SELECTIONS_RECEIPTS', hasRk = !!String(process.env[RECEIPT_KEY] || '').trim();
    let keyName = process.env.ANTHROPIC_API_KEY_SELECTIONS ? 'ANTHROPIC_API_KEY_SELECTIONS' : '';
    if (request.method === 'GET') return { status: 200, jsonBody: { ok: true, fn: 'gatherProduct', anthropicKey: !!keyName, keySetting: keyName || null, receiptKey: hasRk, workspaceId: !!String(process.env.ANTHROPIC_WORKSPACE_ID || '').trim(), model: MODEL } };
    let body; try { body = await request.json(); } catch (e) { return { status: 400, jsonBody: { error: 'bad_request', message: 'The request was empty or not JSON.' } }; }
    if (!(await allowed(request))) return { status: 401, jsonBody: { error: 'sign_in', message: 'Sign in with your Bellweather account to read product pages.' } };
    if (body.fetchDoc) { const u = String(body.fetchDoc).trim().slice(0, 2000); if (!/^https:\/\//i.test(u)) return { status: 400, jsonBody: { error: 'bad_url', message: 'Only https links.' } };
      const r = await fetchDoc(u); return { status: r.error ? 422 : 200, jsonBody: r }; }
    if (body.quick) {   // layer 1: no Claude
      const u = String(body.url || '').trim().slice(0, 2000), q0 = Date.now(); let page;
      try { await checkUrl(u); page = await getPage(u); }
      catch (e) {
        if (['blocked', 'http', 'timeout', 'too_large'].includes(e.code)) return { status: 200, jsonBody: { blocked: true, host: hostOf(u), remembered: !!e.remembered, message: e.message, ms: { page: Date.now() - q0 } } };
        return { status: 200, jsonBody: { error: e.code || 'failure', message: String(e.message || e).slice(0, 200) } };
      }
      if (!/html|xml|text\/plain/i.test(page.type)) return { status: 200, jsonBody: { error: 'not_a_page', message: 'That link isn’t a web page. If it is a PDF, add it as a document.' } };
      const f = pageFacts(page.buf.toString('utf8'), page.url), t1 = Date.now();
      /* v75: the first picture's address only; the page shows it straight from the shop and saves a copy in the background */
      return { status: 200, jsonBody: { page: page.url, host: hostOf(page.url), product: quickFacts(f), images: f.images, thin: f.text.length < 200 && !f.products.length, pictureUrl: f.images[0] || '', ms: { page: t1 - q0 } } };
    }
    if (Array.isArray(body.pics)) {   // the pictures the designer picked
      const q0 = Date.now(), list = body.pics.map(x => String(x || '').trim()).filter(x => /^https?:\/\//i.test(x)).slice(0, 8);
      const pictures = (await Promise.all(list.map(getPic))).filter(Boolean);
      return { status: 200, jsonBody: { pictures, ms: { pictures: Date.now() - q0 } } };
    }
    if (body.receipt && typeof body.receipt === 'object' && hasRk) keyName = RECEIPT_KEY;
    const apiKey = (keyName ? String(process.env[keyName]) : '').replace(/\s+/g, '').replace(/^["']+|["']+$/g, '');   // a pasted key often carries a space, line break or quotes
    if (/^wrkspc_/.test(apiKey)) return { status: 500, jsonBody: { error: 'not_a_key', message: keyName + ' holds a workspace id (wrkspc_…), not an API key. In the Anthropic Console, create an API key inside that workspace and paste the key itself (it starts with sk-ant-).' } };
    if (!apiKey) { context.error('ANTHROPIC_API_KEY_SELECTIONS app setting is missing.'); return { status: 500, jsonBody: { error: 'not_configured', message: 'The Gather server has no Anthropic key: an administrator adds ANTHROPIC_API_KEY_SELECTIONS under the Function App’s Settings > Environment variables.' } }; }
    // A key made outside any Anthropic workspace needs the workspace's id on every request (ANTHROPIC_WORKSPACE_ID, optional)
    const ws = String(process.env.ANTHROPIC_WORKSPACE_ID || '').trim();
    // Classic keys (sk-ant-api…) go in x-api-key; newer ones (e.g. sk-ant-usr…, the current Selections key) go the SDK's default way
    // (Authorization: Bearer). authToken null so nothing else is picked up from the environment. Timeout: a search fallback can take a minute.
    const wsH = ws ? { 'anthropic-workspace-id': ws } : {};
    const client = /^sk-ant-api/.test(apiKey)
      ? new Anthropic({ apiKey: null, authToken: null, timeout: 150000, defaultHeaders: { 'x-api-key': apiKey, authorization: null, ...wsH } })
      : new Anthropic({ apiKey, authToken: null, timeout: 150000, defaultHeaders: wsH });
    const url = String(body.url || '').trim().slice(0, 2000), pasted = String(body.text || '').slice(0, 200000), t0 = Date.now();
    try {
      if (body.depCheck) { const r = await depCheck(client, body.depCheck); return { status: r.error === 'bad_request' ? 400 : 200, jsonBody: r }; }
      if (body.receipt && typeof body.receipt === 'object') { const r = await readReceipt(client, body); return { status: r.error === 'bad_request' ? 400 : 200, jsonBody: r }; }
      if (body.docs && typeof body.docs === 'object') {   // the background document search
        const d = body.docs, c = (v, n) => String(v || '').trim().slice(0, n);
        const out = { title: c(d.title, 140), manufacturer: c(d.manufacturer, 80), model: c(d.model, 80), specSheetUrl: c(d.specSheetUrl, 2000),
          documents: (Array.isArray(d.documents) ? d.documents : []).slice(0, 20).map(x => ({ name: c(x && x.name, 120), type: c(x && x.type, 30), url: c(x && x.url, 2000) })) };
        const have = out.documents.map(x => x.url).filter(Boolean).concat(out.specSheetUrl || []).filter(Boolean);
        await settleDocs(client, out, { pdfs: have.map(u => ({ url: u })), links: [], text: '' }, '', c(d.page, 2000), Date.now(), context);
        return { status: 200, jsonBody: { documents: out.documents, specSheetUrl: out.specSheetUrl, documentsNote: out.documentsNote, ms: { docs: Date.now() - t0 } } };
      }
      const att = attachments(body);
      let src;
      const given = String(body.html || '').slice(0, MAX_HTML);
      if ((given || pasted.trim().length >= 200) && !body.elsewhere) {   // v75: the page as the designer copied it, or a PDF's text: nothing is fetched
        const f = given ? pageFacts(given, url || 'https://page.invalid/') : null;
        const text = [f && f.text, pasted].filter(Boolean).join('\n\n');
        src = { url: url || '', via: body.via === 'pdf' ? 'pdf' : 'paste', title: f ? f.title : '', products: f ? f.products : [], meta: f ? f.meta : {}, images: f ? f.images : [], pdfs: f ? f.pdfs : [], links: f ? f.links : [], text };
        if (!f) { const links = [...pasted.matchAll(/https?:\/\/[^\s<>"')\]]+/g)].map(m => m[0]); src.images = links.filter(l => /\.(jpe?g|png|webp)(\?|$)/i.test(l)).slice(0, 8); src.pdfs = links.filter(l => /\.pdf(\?|$)/i.test(l)).map(u => ({ url: u, text: '' })); }
      }
      else if (url && body.elsewhere) { await checkUrl(url); src = await findElsewhere(client, url, context); }   // only when asked (Byron, 2026-12-04)
      else if (url) {
        await checkUrl(url);   // never ask Claude to fetch an address this server wouldn't
        let page = null;
        try { page = await getPage(url); }
        catch (e) { if (!['blocked', 'http', 'timeout', 'too_large'].includes(e.code)) throw e; context.warn('page refused', url, e.code, e.status || ''); }
        if (page && !/html|xml|text\/plain/i.test(page.type)) return { status: 200, jsonBody: { error: 'not_a_page', message: 'That link isn’t a web page. If it is a PDF, add it as the spec sheet.' } };
        const facts = page ? pageFacts(page.buf.toString('utf8'), page.url) : null;
        if (facts && (facts.text.length >= 200 || facts.products.length)) src = Object.assign({ url: page.url, via: 'direct' }, facts);
        else if (att.length) src = Object.assign({ url, via: 'attachments', title: '', products: [], meta: {}, images: [], pdfs: [], links: [], text: '' }, facts || {}, { url: facts ? page.url : url, via: 'attachments' });   // the shop refused: the designer's PDF or screenshots carry the page
        else if (body.pageOnly) return { status: 200, jsonBody: { error: 'blocked', blocked: true, host: hostOf(url), message: `${hostOf(url) || 'The shop'} blocked us.`, ms: { read: Date.now() - t0 } } };
        else src = await findElsewhere(client, url, context);   // fallbacks 1 and 2
      } else if (pasted.trim()) {
        const links = [...pasted.matchAll(/https?:\/\/[^\s<>"')\]]+/g)].map(m => m[0]);
        src = { url: body.pageUrl || '', title: '', products: [], meta: {}, images: links.filter(l => /\.(jpe?g|png|webp)(\?|$)/i.test(l)).slice(0, 8), pdfs: links.filter(l => /\.pdf(\?|$)/i.test(l)).map(u => ({ url: u, text: '' })), text: pasted };
      } else if (att.length) src = { url: '', via: 'attachments', title: '', products: [], meta: {}, images: [], pdfs: [], text: '' };
      else return { status: 400, jsonBody: { error: 'bad_request', message: 'Paste a link or some text, or add a PDF or screenshot of the page.' } };
      // the details the client will see for this category (Design v65), so Claude looks hardest for those; plain labels only
      const need = (Array.isArray(body.need) ? body.need : []).map(x => String(x || '').replace(/[^A-Za-z /]/g, '').trim().slice(0, 30)).filter(Boolean).slice(0, 12);
      const t1 = Date.now(), out = await extract(client, src, att, need), t2 = Date.now(), later = !!body.docsLater;
      // documents: links the page showed, or that answer as a PDF; then a search of the maker's site fills the gaps (Byron, 2026-12-03).
      // With docsLater the search is left for a {docs} request in the background (Design v71).
      await settleDocs(client, out, src, pasted, src.url || url, t0, context, !later);
      const keep = new Set(src.images), pics = [], t3 = Date.now();
      if (later) return { status: 200, jsonBody: { page: url || src.url || '', source: src.url || '', via: src.via || (url ? 'direct' : 'text'), product: out, pictures: [],
        images: (src.images || []).slice(0, 16), ms: { read: t1 - t0, fill: t2 - t1, docs: t3 - t2 } } };
      for (const u of (out.imageUrls || []).filter(x => keep.has(x)).slice(0, 4)) {
        try { const g = await safeGet(u, MAX_IMG, 'image/avif,image/webp,image/png,image/jpeg,image/*'); if (/^image\/(png|jpe?g|webp|gif|avif)/i.test(g.type)) pics.push({ url: u, type: g.type.split(';')[0], data: g.buf.toString('base64') }); }
        catch (e) { context.warn('picture skipped', u, e.code || e.message); }
      }
      return { status: 200, jsonBody: { page: url || src.url || '', source: src.url || '', via: src.via || (url ? 'direct' : 'text'), product: out, pictures: pics, images: (src.images || []).slice(0, 16),
        ms: { read: t1 - t0, fill: t2 - t1, docs: t3 - t2, pictures: Date.now() - t3 } } };
    } catch (e) {
      if (e && e.code) return { status: 200, jsonBody: { error: e.code, message: e.message } };
      if (e instanceof Anthropic.RateLimitError) return { status: 200, jsonBody: { error: 'busy', message: 'Too many requests right now; try again in a minute.' } };
      if (e instanceof Anthropic.BadRequestError && /workspace/i.test(String(e.message))) { context.error('Anthropic key needs a workspace'); return { status: 502, jsonBody: { error: 'workspace', message: 'The Anthropic key isn’t tied to a workspace. Either make a new key inside a workspace (Anthropic Console > Workspaces > a workspace > API keys) and put it in ANTHROPIC_API_KEY_SELECTIONS, or add the app setting ANTHROPIC_WORKSPACE_ID with the workspace’s id (wrkspc_…).' } }; }
      if (e instanceof Anthropic.AuthenticationError) { context.error('Anthropic key rejected'); return { status: 502, jsonBody: { error: 'bad_key', message: 'Anthropic refused the server’s key (' + keyName + '): it may be wrong, expired or out of credit.' } }; }
      if (e instanceof Anthropic.APIError) { context.error('Anthropic API error', e.status, e.message); return { status: 502, jsonBody: { error: 'upstream', message: 'Claude returned an error (' + e.status + '): ' + String(e.message || '').slice(0, 200) } }; }
      context.error('gatherProduct failure', e); return { status: 500, jsonBody: { error: 'failure', message: 'Something went wrong on the Gather server: ' + String(e && e.message || e).slice(0, 200) } };
    }
  },
});

module.exports = { quickFacts, pageFacts, privateIp, SCHEMA, attachments, settleDocs, probePdf, fetchDoc, depCheck, depInput, depRules, DEP_SCHEMA };   // for tests
