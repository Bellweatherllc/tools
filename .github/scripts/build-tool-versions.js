// Writes tool-versions.json: the current version and last-modified time of every
// page in the repo, read by bw-tool-index.html to label its tiles.
//
// Run by .github/workflows/tool-versions.yml on every push to main (needs full
// git history: actions/checkout with fetch-depth: 0). Safe to run locally:
//   node .github/scripts/build-tool-versions.js
//
// Version: taken from the page itself — a CORE_VERSION / MGR_VERSION / VERSION
// constant if it has one, otherwise the first badge element that holds "vN".
// Modified: the last commit touching the page. A manual's words live in its .md
// (the .html only loads it), so a manual takes the later of its .html and .md.
// Lists: SharePoint list names (CORE_Xxx, plus the System Map's other lists) in the page and the repo lib/ scripts
// it loads. Links: other pages in this repo that the page (or those scripts)
// links to. Catalog pages that name everything are skipped for both.
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const ROOT = path.resolve(__dirname, '..', '..');
const SKIP_DIRS = new Set(['.git', '.github', 'archive', 'node_modules', 'azure-function-proxy', 'lib', 'fonts', 'logos']);

function pages(dir, rel = '') {
  const out = [];
  for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
    if (ent.isDirectory()) {
      if (!SKIP_DIRS.has(ent.name) && !ent.name.startsWith('.')) out.push(...pages(path.join(dir, ent.name), rel + ent.name + '/'));
    } else if (ent.name.endsWith('.html')) {
      out.push(rel + ent.name);
    }
  }
  return out;
}

function lastCommit(file) {
  try {
    return execFileSync('git', ['log', '-1', '--format=%cI', '--', file], { cwd: ROOT, encoding: 'utf8' }).trim() || null;
  } catch { return null; }
}

function version(src) {
  const c = src.match(/(?:const|let|var)\s+(?:CORE_VERSION|MGR_VERSION|VERSION)\s*=\s*['"]?(v?\d+(?:\.\d+)*)['"]?\s*;/);
  if (c) return c[1].startsWith('v') ? c[1] : 'v' + c[1];
  const b = src.match(/<[^>]*(?:ver|badge)[^>]*>\s*(v\d+(?:\.\d+)*)\s*</i);
  return b ? b[1] : null;
}

// CORE_ + a capital + at least one lowercase letter: list names (CORE_Projects,
// CORE_Budget_Config), not constants (CORE_VERSION).
const LIST_RX = /\bCORE_[A-Z][A-Za-z0-9]*[a-z][A-Za-z0-9_]*\b/g;
// Lists named some other way (ScoutBoard, CP_ProcessScoring, PB_Config, PA_Sessions,
// FBA-SOPs …) come from the System Map's catalog: every store of kind "list" there.
// A page uses one when it names it in quotes or as a URL segment ('ScoutBoard', /PB_Config/).
function catalogLists() {
  try {
    const src = fs.readFileSync(path.join(ROOT, 'core-system-map.html'), 'utf8');
    const m = src.match(/<script[^>]*id=["']map-data["'][^>]*>([\s\S]*?)<\/script>/);
    return JSON.parse(m[1]).stores.filter(x => x.kind === 'list' && !/^CORE_/.test(x.id))
      .map(x => ({ name: x.id, rx: new RegExp('[\'"`/]' + x.id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '[\'"`/?]') }));
  } catch (e) { console.warn('System Map list catalog not read:', e.message); return []; }
}
const OTHER_LISTS = catalogLists();
const LINK_RX = /["'(=]((?:https:\/\/bellweatherllc\.github\.io\/tools\/)?[A-Za-z0-9_\-./]+\.html)(?=[?#"')\s])/g;
const SITE = 'https://bellweatherllc.github.io/tools/';
// Catalogs name every list and link every page; the Tool Index links every page.
const CATALOGS = new Set(['core-system-map.html', 'core_roadmap.html', 'bw-tool-index.html']);

function title(src) {
  const m = src.match(/<title>([^<]*)<\/title>/i);
  return m ? m[1].replace(/&amp;/g, '&').replace(/&#x27;|&#39;/g, "'").replace(/\s+/g, ' ').trim() : null;
}

function localLibs(rel, src) {
  const dir = path.posix.dirname(rel), out = [];
  for (const m of src.matchAll(/<script[^>]+src=["']([^"'?#]+\.js)[^"']*["']/g)) {
    let u = m[1];
    if (u.startsWith(SITE)) u = u.slice(SITE.length);
    else if (/^https?:/.test(u)) continue;
    const p = u.startsWith(SITE) ? u : path.posix.normalize(path.posix.join(dir, u));
    if (fs.existsSync(path.join(ROOT, p))) out.push(p);
  }
  return out;
}

function connections(rel, src, known) {
  if (CATALOGS.has(rel)) return { lists: [], links: [] };
  const dir = path.posix.dirname(rel);
  const texts = [src].concat(localLibs(rel, src).map(l => fs.readFileSync(path.join(ROOT, l), 'utf8')));
  const lists = new Set(), links = new Set();
  for (const t of texts) {
    for (const m of t.matchAll(LIST_RX)) lists.add(m[0]);
    for (const l of OTHER_LISTS) if (l.rx.test(t)) lists.add(l.name);
    for (const m of t.matchAll(LINK_RX)) {
      const p = m[1].startsWith(SITE) ? m[1].slice(SITE.length) : path.posix.normalize(path.posix.join(dir, m[1]));
      if (p !== rel && known.has(p)) links.add(p);
    }
  }
  return { lists: [...lists].sort(), links: [...links].sort() };
}

const files = {};
const allPages = pages(ROOT).sort();
const known = new Set(allPages);
for (const rel of allPages) {
  const src = fs.readFileSync(path.join(ROOT, rel), 'utf8');
  let modified = lastCommit(rel);
  const md = rel.replace(/\.html$/, '.md');
  if (fs.existsSync(path.join(ROOT, md)) && /fetch\(/.test(src)) {
    const mdTime = lastCommit(md);
    if (mdTime && (!modified || Date.parse(mdTime) > Date.parse(modified))) modified = mdTime;
  }
  if (!modified) continue;  // not committed yet
  files[rel] = Object.assign({ version: version(src), modified, title: title(src) }, connections(rel, src, known));
}

const out = JSON.stringify({ files }, null, 1) + '\n';
fs.writeFileSync(path.join(ROOT, 'tool-versions.json'), out);
console.log(`tool-versions.json: ${Object.keys(files).length} pages`);
