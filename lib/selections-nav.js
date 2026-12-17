/**
 * Selections top bar — one header for Sales, Design, LC, Warehouse and Field Mechanic (tools/selections/*.html).
 *
 * Byron, 2026-12-01: the header is identical on every screen, so moving between screens is seamless.
 *   Left:  the Bellweather mark | "Selections" · status dot · "SharePoint" · v#
 *                                 FIRST-NAME pill (you), then a pill for everyone else signed in (as on the Pipeline)
 *   Right: SALES  DESIGN  LC  WAREHOUSE  FM   ?
 * This file owns the header's look (every rule below is scoped to header.bwtb, so a page's own older header styles can't
 * make one screen differ), the screen links, and the people pills. Each page keeps filling in its own parts by id, as before:
 * #bwtbDot (class on / bad), #bwtbConn (text), #versionBadge (v#), #bwtbSub (the signed-in name; shown here as a first-name pill).
 *
 * Markup, the same on all five pages except data-screen and the manual's address:
 *   <header class="bwtb" id="bwtb"><div class="bwtb-left"><img class="bwtb-logo" …><div class="bwtb-div"></div>
 *     <div class="bwtb-id"><div class="bwtb-row1"><span class="bwtb-title">Selections</span><span class="bwtb-dot" id="bwtbDot"></span>
 *       <span class="bwtb-conn" id="bwtbConn">Connecting…</span><span class="bwtb-ver" id="versionBadge"></span></div>
 *       <div class="bwtb-people" id="bwtbPeople"><span class="bwtb-sub" id="bwtbSub" hidden></span></div></div></div>
 *     <div class="bwtb-right"><nav class="bwtb-nav" data-screen="design" aria-label="Screens"></nav><a class="bwtb-help" …>?</a></div></header>
 *
 * Screen links: the current screen is marked; the others open on the same project (?job=<code>). The project is read when a link
 * is clicked: window.SelNav.job() if the page sets it, else window.__backJob(), else ?job=, else #job-<code> (Sales).
 *
 * Who else is signed in to Selections (not the Pipeline: separate tools, Byron 2026-12-01). One row per person in Selections' own list,
 * CORE_SelectionDesignDocs: Job '_presence', Collection 'presence', DocId = sign-in (lowercase), Title 'presence/<sign-in>',
 * Data {name, at, screen}. Every 30 seconds this page writes your row and shows a pill for each other person seen on a Selections screen
 * in the last 90 seconds. Visibility only. Only on the live site (or when window.__selPresence is set, for tests).
 */
(function (global) {
  'use strict';
  const NAV_SRC = (document.currentScript && document.currentScript.src) || '';
  const SCREENS = [['sales', 'Sales', 'sales.html'], ['design', 'Design', 'design.html'], ['lc', 'LC', 'lc-portal.html'],
    ['warehouse', 'Warehouse', 'warehouse.html', 'Warehouse: tablet and desktop'], ['fm', 'FM', 'field-view.html', 'Field Mechanic, on a phone']];
  const H = 'html body header.bwtb';
  const css = `${H}{display:flex;align-items:center;justify-content:space-between;gap:24px;padding:0 24px;min-height:60px;margin:0;box-sizing:border-box;background:#263860;border-bottom:1px solid rgba(255,255,255,.14);color:#fff;font-family:'TT Norms Pro',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;-webkit-font-smoothing:antialiased}
${H} .bwtb-left{display:flex;align-items:center;gap:14px;min-width:0;overflow:hidden}
${H} .bwtb-logo{height:28px;width:auto;flex:none;display:block}
${H} .bwtb-div{width:1px;height:32px;background:rgba(255,255,255,.18);flex:none}
${H} .bwtb-id{display:flex;flex-direction:column;justify-content:center;gap:5px;min-width:0}
${H} .bwtb-row1{display:flex;align-items:center;gap:8px;white-space:nowrap;min-width:0}
${H} .bwtb-title{font:500 18px/1.1 'Swear Text',Georgia,serif;color:#fff;margin:0 4px 0 0;white-space:nowrap}
${H} .bwtb-dot{width:7px;height:7px;border-radius:50%;background:#B7A9A3;flex:none;margin:0}
${H} .bwtb-dot.on{background:#2d8a5e}
${H} .bwtb-dot.bad{background:#ef4444}
${H} .bwtb-conn{font:600 10px/1 'TT Norms Pro',sans-serif;letter-spacing:.06em;color:rgba(255,255,255,.6);white-space:nowrap;text-transform:none;margin:0}
${H} .bwtb-ver{font:700 10px/1 'TT Norms Pro',sans-serif;letter-spacing:.5px;color:#ef4444;margin:0 0 0 4px;background:none;border:0;padding:0}
${H} .bwtb-ver:empty{display:none}
${H} .bwtb-people{display:flex;align-items:center;gap:5px;min-height:17px;min-width:0;overflow:hidden}
${H} .bwtb-sub{display:none!important}
${H} .bwtb-pill{font:700 9px/1 'TT Norms Pro',sans-serif;letter-spacing:.06em;text-transform:uppercase;padding:3px 9px;border-radius:9px;background:rgba(255,255,255,.10);color:rgba(255,255,255,.78);border:1px solid rgba(255,255,255,.20);white-space:nowrap;cursor:default;flex:none}
${H} .bwtb-pill.me{background:rgba(255,255,255,.18);color:#fff;border-color:rgba(255,255,255,.38)}
${H} .bwtb-right{display:flex;align-items:stretch;align-self:stretch;gap:0;flex:none;min-width:0}
${H} .bwtb-nav{display:flex;align-items:stretch;gap:26px;min-width:0;margin:0 20px 0 0;overflow-x:auto;scrollbar-width:none}
${H} .bwtb-nav::-webkit-scrollbar{display:none}
${H} .bwtb-nav a,${H} .bwtb-nav span{display:flex;align-items:center;padding:0 1px;font:600 12px/1 'TT Norms Pro',-apple-system,BlinkMacSystemFont,sans-serif;letter-spacing:1.6px;text-transform:uppercase;white-space:nowrap;color:rgba(255,255,255,.62);text-decoration:none;box-shadow:inset 0 -3px 0 transparent;flex:none}
${H} .bwtb-nav a:hover{color:#fff;box-shadow:inset 0 -3px 0 rgba(255,255,255,.28)}
${H} .bwtb-nav a:focus-visible{outline:2px solid #fff;outline-offset:-4px}
${H} .bwtb-nav .on{color:#fff;box-shadow:inset 0 -3px 0 #fff}
${H} .bwtb-help{align-self:center;position:relative;display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;flex:none;border-radius:50%;border:1px solid rgba(255,255,255,.3);color:rgba(255,255,255,.6);font:700 11px/1 'TT Norms Pro',sans-serif;text-decoration:none;margin:0;padding:0;background:none}
${H} .bwtb-help:hover{border-color:#fff;color:#fff}
@media (max-width:1100px){${H} .bwtb-nav{gap:20px;margin-right:16px}}
@media (max-width:900px){${H}{padding:0 16px;gap:14px}${H} .bwtb-conn{display:none}}
@media (max-width:640px){${H} .bwtb-title,${H} .bwtb-conn,${H} .bwtb-people,${H} .bwtb-div{display:none}${H} .bwtb-ver{margin:0}${H}{gap:10px}${H} .bwtb-nav{gap:15px;margin-right:12px}${H} .bwtb-nav a,${H} .bwtb-nav span{font-size:11px;letter-spacing:1px}}
@media (max-width:480px){${H} .bwtb-logo{display:none}${H} .bwtb-nav{gap:13px;margin-right:10px}${H} .bwtb-nav a,${H} .bwtb-nav span{letter-spacing:.7px}}`;
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const first = n => String(n || '').trim().split(/\s+/)[0] || '';
  function curJob() {
    try { const f = global.SelNav && global.SelNav.job; const j = typeof f === 'function' ? f() : ''; if (j) return String(j); } catch (e) {}
    try { const j = global.__backJob && global.__backJob(); if (j) return String(j); } catch (e) {}
    const q = new URLSearchParams(location.search).get('job'); if (q) return q;
    const m = /^#job-(.+)$/.exec(location.hash); return m ? decodeURIComponent(m[1]) : '';
  }
  function href(k) { const s = SCREENS.find(x => x[0] === k); if (!s) return '#'; const j = curJob(); return s[2] + (j ? '?job=' + encodeURIComponent(j) : ''); }

  /* ---------- people: you, then everyone else signed in ---------- */
  let PEERS = [];
  function renderPeople() {
    const box = document.getElementById('bwtbPeople'); if (!box) return;
    const src = document.getElementById('bwtbSub'), me = src ? src.textContent.trim() : '';
    const html = (me ? `<span class="bwtb-pill me" data-tip="${esc(me)}" data-tip-d="You, signed in">${esc(first(me))}</span>` : '')
      + PEERS.map(p => `<span class="bwtb-pill" data-tip="${esc(p.name)}" data-tip-d="${esc(p.screen ? 'On ' + p.screen : 'Also in Selections')}">${esc(first(p.name))}</span>`).join('');
    box.querySelectorAll('.bwtb-pill').forEach(x => x.remove()); box.insertAdjacentHTML('beforeend', html);
  }
  const DOCS = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:/lists/CORE_SelectionDesignDocs/items';
  const BEAT_MS = 30000, STALE_MS = 90000, SCREEN_NAMES = { sales: 'Sales', design: 'Design', lc: 'LC', warehouse: 'Warehouse', fm: 'Field Mechanic' };
  let presId = null, busy = false;
  const presenceOn = () => global.__selPresence === true || location.hostname === 'bellweatherllc.github.io';
  const pj = t => { try { return JSON.parse(t || '{}') || {}; } catch (e) { return {}; } };
  async function tick() {
    const A = global.SherpaAuth; if (busy || !presenceOn() || !A || !A.isSignedIn || !A.isSignedIn() || !A.graph) return;
    if (document.querySelector('header.bwtb') == null) return;
    const acct = A.getAccount && A.getAccount(), me = String((acct && (acct.name || acct.username)) || '').trim(), id = String((acct && (acct.username || acct.name)) || '').trim().toLowerCase(); if (!me || !id) return;
    const nav = document.querySelector('nav.bwtb-nav[data-screen]'), screen = nav ? nav.dataset.screen : '';
    busy = true;
    try {
      const j = await A.graph(DOCS + "?$filter=fields/Job eq '_presence'&$expand=fields($select=Title,Job,Collection,DocId,Data)&$top=999");
      const rows = ((j && j.value) || []).filter(r => r.fields && r.fields.Job === '_presence' && r.fields.Collection === 'presence'), cut = Date.now() - STALE_MS, seen = new Map();
      for (const r of rows) { const d = pj(r.fields.Data), k = String(r.fields.DocId || '').toLowerCase(); if (!d.name || k === id || !(Date.parse(d.at) >= cut)) continue; seen.set(k, { name: String(d.name), screen: SCREEN_NAMES[d.screen] || '' }); }
      PEERS = [...seen.values()].sort((a, b) => a.name.localeCompare(b.name));
      renderPeople();
      const Data = JSON.stringify({ name: me, at: new Date().toISOString(), screen });
      if (!presId) { const mine = rows.find(r => String(r.fields.DocId || '').toLowerCase() === id); if (mine) presId = mine.id; }
      if (presId) await A.graph(DOCS + '/' + presId + '/fields', { method: 'PATCH', body: JSON.stringify({ Data }) });
      else { const r = await A.graph(DOCS, { method: 'POST', body: JSON.stringify({ fields: { Title: ('presence/' + id).slice(0, 255), Job: '_presence', Collection: 'presence', DocId: id, Data } }) }); presId = r && r.id; }
    } catch (e) { console.warn('Selections presence:', e && e.message); }
    finally { busy = false; }
  }


  /* ---------- search across all projects (2026-12-08, Byron: "nearly universal, maybe not Sales"; everyone sees prices for now) ----------
     A magnifier in the top bar of every screen (Sales included, so the bar stays identical), outside the screen links, so it stays on the phone (FM stub mode too).
     Reads every project's selections and options once per visit (CORE_Selections + CORE_SelectionChoices + CORE_Projects names), then
     searches in the browser: model numbers first (case, spaces and dashes ignored), then names. Results are grouped by product with
     "used on N projects, approved on M"; each row opens that project on this screen. Nothing is written. */
  const LISTS = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:/lists';
  const FIND_SVG = '<svg viewBox="0 0 24 24" width="16" height="16" aria-hidden="true"><circle cx="11" cy="11" r="6.5" fill="none" stroke="currentColor" stroke-width="2"/><path d="M16 16l4.5 4.5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>';
  const findCss = `${H} .bwtb-find{align-self:center;display:inline-flex;align-items:center;gap:7px;height:28px;padding:0 10px;margin:0 16px 0 0;border:1px solid rgba(255,255,255,.3);border-radius:14px;background:none;color:rgba(255,255,255,.75);font:600 11px/1 'TT Norms Pro',sans-serif;letter-spacing:1px;text-transform:uppercase;cursor:pointer;flex:none}
${H} .bwtb-find:hover{border-color:#fff;color:#fff}
@media (max-width:900px){${H} .bwtb-find span{display:none}${H} .bwtb-find{padding:0 7px;margin-right:12px}}
.sfx-scrim{position:fixed;inset:0;background:rgba(16,24,32,.45);z-index:2147483000;display:flex;justify-content:center;align-items:flex-start;padding:60px 16px 16px;box-sizing:border-box}
.sfx{background:#fff;color:#101820;width:min(820px,100%);max-height:calc(100vh - 80px);display:flex;flex-direction:column;border-radius:12px;box-shadow:0 18px 50px rgba(0,0,0,.3);font:14px/1.4 'TT Norms Pro',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;overflow:hidden}
.sfx-top{display:flex;gap:10px;align-items:center;padding:14px 16px;border-bottom:1px solid #e3e0d8}
.sfx-top input{flex:1;font:inherit;font-size:16px;padding:10px 12px;border:1px solid #c9c4b8;border-radius:8px;min-width:0}
.sfx-x{border:0;background:none;font:600 13px/1 'TT Norms Pro',sans-serif;color:#555;cursor:pointer;padding:8px}
.sfx-body{overflow:auto;padding:6px 16px 16px}
.sfx-note{color:#6f7276;font-size:13px;padding:12px 0}
.sfx-g{padding:14px 0;border-bottom:1px solid #ece9e2}
.sfx-gh{font:500 17px/1.25 'Swear Text',Georgia,serif;margin:0 0 2px}
.sfx-gm{color:#6f7276;font-size:12.5px;margin-bottom:6px}
.sfx-gm b{color:#101820}
.sfx-r{display:grid;grid-template-columns:1fr auto;gap:2px 12px;padding:7px 8px;margin:0 -8px;border-radius:8px;color:inherit;text-decoration:none}
.sfx-r:hover,.sfx-r:focus-visible{background:#f2f0ea;outline:none}
.sfx-p{font-weight:600}
.sfx-s{color:#444;font-size:13px;grid-column:1}
.sfx-st{font-size:12px;font-weight:600;white-space:nowrap;text-align:right}
.sfx-st.ok{color:#2d8a5e}.sfx-st.no{color:#8a8a8a}
.sfx-pr{font-size:13px;text-align:right;white-space:nowrap}
.sfx-tag{display:inline-block;font:700 9px/1 'TT Norms Pro',sans-serif;letter-spacing:.06em;text-transform:uppercase;padding:3px 6px;border-radius:6px;background:#f2f0ea;color:#555;margin-left:6px;vertical-align:2px}
@media (max-width:640px){.sfx-scrim{padding:0}.sfx{border-radius:0;max-height:100vh;height:100vh}}`;
  const norm = s => String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, '');
  const pjs = t => { try { const o = JSON.parse(t || '{}'); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; } };
  /* 2026-12-17 (Byron: "search for every text field, including notes"): the text in a JSON field (DesignData, OpsData), leaving out ids, links, dates and money */
  const SRCH_SKIP = /^(id|spId|history|approval|createdAt)$|(Id|Key|Url|url|Cents|cents|At|Date|Email|email)$/;
  function srchText(v, out, d) {
    out = out || []; d = d || 0; if (v == null || d > 8) return out;
    if (typeof v === 'string') { const t = v.trim(); if (!t || t.length > 6000 || /^(https?:|data:|blob:)/i.test(t) || /^[0-9a-f-]{16,}$/i.test(t) || /^\d{4}-\d\d-\d\d(T|$)/.test(t)) return out;
      if (/^[[{]/.test(t)) { try { return srchText(JSON.parse(t), out, d + 1); } catch (e) { /* not JSON: plain text */ } } out.push(t); return out; }
    if (Array.isArray(v)) { for (const x of v) srchText(x, out, d + 1); return out; }
    if (typeof v === 'object') for (const k of Object.keys(v)) if (!SRCH_SKIP.test(k)) srchText(v[k], out, d + 1);
    return out;
  }
  const money = c => typeof c === 'number' && c ? (c / 100).toLocaleString(undefined, { style: 'currency', currency: 'USD', maximumFractionDigits: 0 }) : '';
  let FD = null, FDat = 0;
  async function findAll(url) { const A = global.SherpaAuth; let out = [], next = url; while (next) { const j = await A.graph(next); out = out.concat((j && j.value) || []); next = j && j['@odata.nextLink'] || null; } return out; }
  async function findData() {
    if (FD && Date.now() - FDat < 5 * 60000) return FD;
    const [pr, jb, se, ch] = await Promise.all([
      findAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=Title,JobCode,ProjectName,ClientName)&$top=999`).catch(() => []),
      findAll(`${LISTS}/CORE_SelectionJobs/items?$expand=fields($select=Title,Job,Archived)&$top=999`).catch(() => []),
      findAll(`${LISTS}/CORE_Selections/items?$expand=fields($select=Title,Job,Category,Location,OnHandLocation,Ordered,DateReceived,Notes,DesignStatus,SelectionTotalCents,DesignData,OpsData)&$top=999`),
      findAll(`${LISTS}/CORE_SelectionChoices/items?$expand=fields($select=Title,Job,SelectionLookupId,Description,PriceCents,ChoiceStatus,SelectedDate,DesignData)&$top=999`)]);
    const names = new Map(), arch = new Set();
    for (const r of pr) { const f = r.fields || {}, k = String(f.JobCode || '').trim().toUpperCase(); if (!k) continue;
      const ok = v => { v = String(v || '').trim(); return v && v.toUpperCase() !== k ? v : ''; };
      names.set(k, { name: ok(f.ProjectName) || ok(f.Title) || ok(f.ClientName) || k, client: String(f.ClientName || '').trim() }); }
    for (const r of jb) { const f = r.fields || {}; if (f.Archived) arch.add(String(f.Job || f.Title || '').trim().toUpperCase()); }
    const sels = new Map();
    for (const r of se) { const f = r.fields || {}; if (String(f.DesignStatus || '') === 'removed') continue; sels.set(String(r.id), { id: String(r.id), f, chs: [] }); }
    const chs = [];
    for (const r of ch) { const f = r.fields || {}; if (f.ChoiceStatus === 'Removed') continue; const sl = sels.get(String(f.SelectionLookupId || '')); if (!sl) continue;
      const d = pjs(f.DesignData), c = { f, sel: sl, model: String(d.model || '').trim(), maker: String(d.maker || '').trim(), finish: String(d.finish || '').trim() };
      c.hay = [f.Title, c.maker, c.model, c.finish, f.Description, sl.f.Title, sl.f.Location].concat(srchText(d)).join(' ').toLowerCase();   // 2026-12-17: every text field of the option's Design details too c.nhay = norm(c.hay);
      sl.chs.push(c); chs.push(c); }
    FD = { names, arch, sels: [...sels.values()], chs }; FDat = Date.now(); return FD;
  }
  function findRun(q, D) {
    const words = String(q || '').toLowerCase().split(/\s+/).filter(Boolean), qn = norm(q);
    if (!qn || qn.length < 2) return [];
    const modelish = /\d/.test(qn) && qn.length >= 3, groups = new Map(), hitSel = new Set();
    const add = (key, head, row, how) => { let gr = groups.get(key); if (!gr) groups.set(key, gr = { head, rows: [], how, model: false }); if (how === 'model') gr.model = true; gr.rows.push(row); };
    for (const c of FD.chs) {
      const mn = norm(c.model), byModel = modelish && ((mn && (mn.includes(qn) || (mn.length >= 4 && qn.includes(mn)))) || c.nhay.includes(qn));
      const byName = !byModel && words.every(w => c.hay.includes(w));
      if (!byModel && !byName) continue;
      const key = mn ? 'm:' + mn : 't:' + norm(c.f.Title + ' ' + c.finish);
      add(key, { title: c.f.Title || c.sel.f.Title || 'Option', maker: c.maker, model: c.model, finish: c.finish }, { job: c.f.Job || c.sel.f.Job, sel: c.sel, ch: c }, byModel ? 'model' : 'name'); hitSel.add(c.sel.id);
    }
    for (const sl of FD.sels) {   // a selection with no option that matched: its own title, room or where it is ("bay B4")
      if (hitSel.has(sl.id)) continue;
      const hay = [sl.f.Title, sl.f.Location, sl.f.OnHandLocation, sl.f.Category, sl.f.Ordered, sl.f.Notes].concat(srchText(sl.f.DesignData), srchText(sl.f.OpsData)).join(' ').toLowerCase();   // 2026-12-17: notes and every text field
      if (!words.every(w => hay.includes(w))) continue;
      add('s:' + norm(sl.f.Title), { title: sl.f.Title || 'Selection', maker: '', model: '', finish: '' }, { job: sl.f.Job, sel: sl, ch: null }, 'name');
    }
    const out = [...groups.values()];
    for (const g of out) { g.jobs = new Set(g.rows.map(r => String(r.job).toUpperCase())); g.appr = new Set(g.rows.filter(r => r.ch && r.ch.f.ChoiceStatus === 'Selected').map(r => String(r.job).toUpperCase()));
      g.rows.sort((a, b) => ((b.ch && b.ch.f.ChoiceStatus === 'Selected') - (a.ch && a.ch.f.ChoiceStatus === 'Selected')) || String((b.ch && b.ch.f.SelectedDate) || '').localeCompare(String((a.ch && a.ch.f.SelectedDate) || ''))); }
    return out.sort((a, b) => (b.model - a.model) || (b.jobs.size - a.jobs.size) || a.head.title.localeCompare(b.head.title)).slice(0, 40);
  }
  function findPaint(box, q) {
    if (!FD) return;
    const G = findRun(q, FD), cur = (document.querySelector('nav.bwtb-nav[data-screen]') || {}).dataset || {}, scr = SCREENS.find(x => x[0] === cur.screen) || SCREENS[1];
    let shell = false; try { shell = window.parent !== window && window.parent.document.documentElement.hasAttribute('data-phone-shell'); } catch (e) {}
    if (String(q || '').replace(/\s/g, '').length < 2) { box.innerHTML = `<div class="sfx-note">Type a model number (K-2362, any spacing), a product or maker, a room, or a bay. Searches every project, archived ones too. ${FD.chs.length} options across ${new Set(FD.sels.map(s => String(s.f.Job).toUpperCase())).size} projects.</div>`; return; }
    if (!G.length) { box.innerHTML = `<div class="sfx-note">Nothing in any project matches “${esc(q)}”.</div>`; return; }
    const ST = { Selected: ['Approved', 'ok'], Declined: ['Not chosen', 'no'] };
    box.innerHTML = G.map(g => {
      const meta = [g.head.maker, g.head.model, g.head.finish].filter(Boolean).join(' · ');
      const rows = g.rows.slice(0, 25).map(r => { const k = String(r.job).toUpperCase(), n = FD.names.get(k), st = r.ch ? (ST[r.ch.f.ChoiceStatus] || ['Considered', '']) : ['Selection', ''];
        const where = r.sel.f.OnHandLocation ? 'Where: ' + r.sel.f.OnHandLocation : '';
        const sub = [r.sel.f.Location, r.ch ? r.sel.f.Title : '', where, r.ch && r.ch.f.SelectedDate ? String(r.ch.f.SelectedDate).slice(0, 10) : ''].filter(Boolean).join(' · ');
        const price = r.ch ? money(r.ch.f.PriceCents) : money(r.sel.f.SelectionTotalCents);
        return `<a class="sfx-r" href="${esc(scr[2] + '?job=' + encodeURIComponent(r.job))}"${shell ? ' target="_top"' : ''}><span class="sfx-p">${esc(n ? n.name : r.job)}${FD.arch.has(k) ? '<span class="sfx-tag">Archived</span>' : ''}</span><span class="sfx-st ${st[1]}">${st[0]}</span><span class="sfx-s">${esc(sub)}</span><span class="sfx-pr">${esc(price)}</span></a>`; }).join('');
      return `<div class="sfx-g"><div class="sfx-gh">${esc(g.head.title)}${g.model ? '<span class="sfx-tag">Model match</span>' : ''}</div>${meta ? `<div class="sfx-gm">${esc(meta)}</div>` : ''}<div class="sfx-gm">Used on <b>${g.jobs.size}</b> project${g.jobs.size === 1 ? '' : 's'}${g.rows.some(r => r.ch) ? `, approved on <b>${g.appr.size}</b>` : ''}${g.rows.length > 25 ? ` · first 25 of ${g.rows.length}` : ''}</div>${rows}</div>`;
    }).join('') + (G.length === 40 ? '<div class="sfx-note">Showing the first 40 products. Type more to narrow it.</div>' : '');
  }
  function findOpen() {
    if (document.querySelector('.sfx-scrim')) return;
    const sc = document.createElement('div'); sc.className = 'sfx-scrim';
    sc.innerHTML = `<div class="sfx" role="dialog" aria-modal="true" aria-label="Search all projects"><div class="sfx-top"><input type="search" placeholder="Search all projects: model number, product, maker, room, bay, notes" aria-label="Search all projects" autocomplete="off"><button class="sfx-x" type="button">Close</button></div><div class="sfx-body"><div class="sfx-note">Reading every project…</div></div></div>`;
    document.body.appendChild(sc);
    const inp = sc.querySelector('input'), box = sc.querySelector('.sfx-body');
    const close = () => { sc.remove(); document.removeEventListener('keydown', onKey, true); };
    const onKey = e => { if (e.key === 'Escape') { e.preventDefault(); close(); } };
    document.addEventListener('keydown', onKey, true);
    sc.addEventListener('click', e => { if (e.target === sc || e.target.closest('.sfx-x')) close(); });
    let t = null; inp.addEventListener('input', () => { clearTimeout(t); t = setTimeout(() => findPaint(box, inp.value), 150); });
    setTimeout(() => inp.focus(), 0);
    const A = global.SherpaAuth;
    if (!A || !A.isSignedIn || !A.isSignedIn()) { box.innerHTML = '<div class="sfx-note">Sign in to search.</div>'; return; }
    findData().then(() => findPaint(box, inp.value), e => { console.warn('Selections search:', e); box.innerHTML = '<div class="sfx-note">Couldn’t read the projects. Check your connection and try again.</div>'; });
  }

  /* ---------- Admin: archive and bring back projects (Byron, 2026-12-08) ----------
     A switch beside the version number, as on the Pipeline. Shown only to admins: CORE_TeamMembers PipelineRole = admin (the same
     column the Pipeline reads; matched by sign-in address, then by name). Switching it on (red) opens the panel; closing the panel
     switches it off. Active projects (a Selections row, or a signed Pipeline stage) each have Archive; archived ones are found by
     search and have Bring back. Writes CORE_SelectionJobs.Archived only (adds the row if the project has none). The page reloads on
     close when anything changed, so every list reads SharePoint fresh. */
  const admCss = `${H} .bwtb-adm{display:none;align-items:center;gap:6px;margin:0 0 0 6px;cursor:pointer;flex:none}
${H} .bwtb-adm.ok{display:inline-flex}
${H} .bwtb-adm input{position:absolute;opacity:0;width:1px;height:1px;pointer-events:none}
${H} .bwtb-adm-l{font:700 9px/1 'TT Norms Pro',sans-serif;letter-spacing:.08em;text-transform:uppercase;color:rgba(255,255,255,.6)}
${H} .bwtb-adm-t{width:28px;height:16px;border-radius:8px;background:rgba(255,255,255,.18);border:1px solid rgba(255,255,255,.2);position:relative;box-sizing:border-box;transition:background .18s,border-color .18s}
${H} .bwtb-adm-t::after{content:'';position:absolute;left:2px;top:2px;width:10px;height:10px;border-radius:50%;background:#fff;box-shadow:0 1px 3px rgba(0,0,0,.35);transition:transform .18s}
${H} .bwtb-adm input:checked+.bwtb-adm-t{background:#c53030;border-color:#c53030}
${H} .bwtb-adm input:checked+.bwtb-adm-t::after{transform:translateX(12px)}
${H} .bwtb-adm input:focus-visible+.bwtb-adm-t{outline:2px solid #fff;outline-offset:2px}
@media (max-width:640px){${H} .bwtb-adm-l{display:none}}
.adm-scrim{position:fixed;inset:0;background:rgba(16,24,32,.45);z-index:2147483000;display:flex;justify-content:center;align-items:flex-start;padding:60px 16px 16px;box-sizing:border-box}
.adm{background:#fff;color:#101820;width:min(720px,100%);max-height:calc(100vh - 80px);display:flex;flex-direction:column;border-radius:12px;box-shadow:0 18px 50px rgba(0,0,0,.3);font:14px/1.4 'TT Norms Pro',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;overflow:hidden;border-top:4px solid #c53030}
.adm-top{display:flex;align-items:center;gap:10px;padding:14px 18px;border-bottom:1px solid #e3e0d8}
.adm-top h2{font:500 19px/1.2 'Swear Text',Georgia,serif;margin:0;flex:1}
.adm-body{overflow:auto;padding:4px 18px 18px}
.adm-h{font:700 10px/1 'TT Norms Pro',sans-serif;letter-spacing:.08em;text-transform:uppercase;color:#6f7276;margin:18px 0 6px;display:flex;justify-content:space-between;gap:10px}
.adm-note{color:#6f7276;font-size:13px;padding:8px 0}
.adm-r{display:flex;align-items:center;gap:12px;padding:8px 0;border-bottom:1px solid #ece9e2}
.adm-n{flex:1;min-width:0}.adm-n b{font-weight:600}.adm-n span{color:#6f7276;font-size:12.5px;margin-left:8px}
.adm-b{font:600 12px/1 'TT Norms Pro',sans-serif;padding:7px 12px;border-radius:7px;border:1px solid #c9c4b8;background:#fff;color:#101820;cursor:pointer;white-space:nowrap}
.adm-b:hover{border-color:#101820}
.adm-b.arm{background:#c53030;border-color:#c53030;color:#fff}
.adm-b:disabled{opacity:.5;cursor:default}
.adm-q{width:100%;box-sizing:border-box;font:inherit;font-size:15px;padding:9px 11px;border:1px solid #c9c4b8;border-radius:8px;margin:2px 0 4px}
.adm-fee{display:grid;gap:8px;margin:4px 0 6px}
.adm-fee-row{display:flex;flex-wrap:wrap;align-items:center;gap:8px;font-size:13.5px}
.adm-fee input{width:64px;font:inherit;font-size:14px;padding:6px 8px;border:1px solid #c9c4b8;border-radius:6px;text-align:right}
.adm-fee .adm-del{border:0;background:none;color:#8a8a8a;cursor:pointer;font:600 12px/1 'TT Norms Pro',sans-serif;padding:4px}
.adm-fee-act{display:flex;gap:10px;align-items:center;margin-top:4px}
.adm-fee-msg{font-size:12.5px;color:#6f7276}
.adm-x{border:0;background:none;font:600 13px/1 'TT Norms Pro',sans-serif;color:#555;cursor:pointer;padding:8px}
@media (max-width:640px){.adm-scrim{padding:0}.adm{border-radius:0;max-height:100vh;height:100vh}}`;
  const ADM_ACTIVE = new Set(['DA Signed', 'CA Signed', 'Paused']);   // the same stages as the project picker (lib/selections-projects.js)
  let ADM = null;   // { ok, P: Map code -> {code,name,client,stage,sel,archived,spId} }
  const admLabel = (f, code) => { const c = s => String(s == null ? '' : s).trim().replace(/\s+/g, ' '), k = c(code).toUpperCase(); const n = s => { s = c(s); return s && s.toUpperCase() !== k ? s : ''; }; return n(f.ProjectName) || n(f.Title) || n(f.ClientName) || c(code); };
  async function admRole() {
    const A = global.SherpaAuth, acct = (A.getAccount && A.getAccount()) || {}, cl = acct.idTokenClaims || {};
    const ids = [acct.username, cl.preferred_username, cl.email, cl.upn].map(v => String(v || '').trim().toLowerCase()).filter(Boolean), me = String(acct.name || '').trim().toLowerCase();
    const rows = (await findAll(`${LISTS}/CORE_TeamMembers/items?$expand=fields($select=Title,EmployeeName,email,PipelineRole)&$top=999`)).map(r => r.fields || {});
    const hit = rows.find(f => String(f.email || '').toLowerCase().split(/[;,]/).map(x => x.trim()).some(x => x && ids.includes(x)))
      || rows.find(f => { const n = String(f.EmployeeName || f.Title || '').trim().toLowerCase(); return n && n === me; });
    return !!hit && String(hit.PipelineRole || '').trim().toLowerCase() === 'admin';
  }
  async function admLoad() {
    const [pr, jb] = await Promise.all([
      findAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=Title,JobCode,ProjectName,ClientName,PipelineStage)&$top=999`).catch(() => []),
      findAll(`${LISTS}/CORE_SelectionJobs/items?$expand=fields($select=Title,Job,Archived)&$top=999`)]);
    const P = new Map();
    for (const r of pr) { const f = r.fields || {}, code = String(f.JobCode || '').trim(); if (!code) continue;
      P.set(code.toUpperCase(), { code, name: admLabel(f, code), client: String(f.ClientName || '').trim(), stage: String(f.PipelineStage || '').trim(), sel: false, archived: false, spId: '' }); }
    for (const r of jb) { const f = r.fields || {}, code = String(f.Job || f.Title || '').trim(); if (!code) continue; const k = code.toUpperCase();
      const o = P.get(k) || { code, name: code, client: '', stage: '', sel: false, archived: false, spId: '' }; o.sel = true; o.archived = !!f.Archived; o.spId = String(r.id); P.set(k, o); }
    ADM.P = P;
  }
  async function admSet(o, archived) {
    const A = global.SherpaAuth, J = `${LISTS}/CORE_SelectionJobs/items`;
    if (o.spId) await A.graph(`${J}/${o.spId}/fields`, { method: 'PATCH', body: JSON.stringify({ Archived: archived }) });
    else { const r = await A.graph(J, { method: 'POST', body: JSON.stringify({ fields: { Title: o.code, Job: o.code, Archived: archived } }) }); o.spId = String(r && r.id || ''); o.sel = true; }
    o.archived = archived; FD = null;
  }
  function admRow(o, act) {
    const sub = [o.code !== o.name ? o.code : '', o.stage].filter(Boolean).join(' · ');
    return `<div class="adm-r"><div class="adm-n"><b>${esc(o.name)}</b>${sub ? `<span>${esc(sub)}</span>` : ''}</div><button class="adm-b" type="button" data-adm="${act}" data-code="${esc(o.code)}" data-tip="${act === 'arch' ? 'Archive: hidden from the project lists. Click twice.' : 'Bring back: listed again with the active projects'}">${act === 'arch' ? 'Archive' : 'Bring back'}</button></div>`;
  }
  function admPaint(sc) {
    const body = sc.querySelector('.adm-body'), q = sc.querySelector('.adm-q'), qv = q ? q.value : '';
    const all = [...ADM.P.values()].sort((a, b) => a.name.localeCompare(b.name));
    const act = all.filter(o => !o.archived && (o.sel || ADM_ACTIVE.has(o.stage))), arc = all.filter(o => o.archived);
    const words = String(qv).toLowerCase().split(/\s+/).filter(Boolean), hit = arc.filter(o => words.every(w => (o.name + ' ' + o.code + ' ' + o.client).toLowerCase().includes(w)));
    const arcList = !words.length ? '<div class="adm-note">Type a name or job code to find an archived project.</div>'
      : hit.length ? hit.slice(0, 50).map(o => admRow(o, 'back')).join('') + (hit.length > 50 ? `<div class="adm-note">First 50 of ${hit.length}. Type more to narrow it.</div>` : '')
      : `<div class="adm-note">No archived project matches “${esc(qv)}”.</div>`;
    body.querySelector('.adm-act').innerHTML = `<div class="adm-h"><span>Active</span><span>${act.length}</span></div>` + (act.length ? act.map(o => admRow(o, 'arch')).join('') : '<div class="adm-note">No active projects.</div>');
    body.querySelector('.adm-arc-h').innerHTML = `<span>Archived</span><span>${arc.length}</span>`;
    body.querySelector('.adm-arc').innerHTML = arcList;
  }
  function admOpen(cb) {
    if (document.querySelector('.adm-scrim')) return;
    let changed = false;
    const sc = document.createElement('div'); sc.className = 'adm-scrim';
    sc.innerHTML = `<div class="adm" role="dialog" aria-modal="true" aria-label="Admin"><div class="adm-top"><h2>Admin</h2><button class="adm-x" type="button">Close</button></div><div class="adm-body"><div class="adm-h"><span>Selections overage fee</span><span>Everyone's budgets</span></div><div class="adm-fee"><div class="adm-note">Reading the rule…</div></div><div class="adm-act"><div class="adm-note">Reading projects…</div></div><div class="adm-h adm-arc-h"></div><input class="adm-q" type="search" placeholder="Find an archived project: name or job code" aria-label="Find an archived project" autocomplete="off"><div class="adm-arc"></div></div></div>`;
    document.body.appendChild(sc);
    const close = () => { sc.remove(); document.removeEventListener('keydown', onKey, true); if (cb) cb.checked = false; if (changed || (sc.querySelector('.adm-fee') && sc.querySelector('.adm-fee').dataset.saved)) location.reload(); };
    const onKey = e => { if (e.key === 'Escape') { e.preventDefault(); close(); } };
    document.addEventListener('keydown', onKey, true);
    sc.querySelector('.adm-q').addEventListener('input', () => ADM.P && admPaint(sc));
    sc.addEventListener('click', async e => {
      if (e.target === sc || e.target.closest('.adm-x')) return close();
      const b = e.target.closest('[data-adm]'); if (!b || b.disabled) return;
      const o = ADM.P.get(String(b.dataset.code).toUpperCase()); if (!o) return;
      if (b.dataset.adm === 'arch' && !b.classList.contains('arm')) {   // two clicks: the first arms it
        sc.querySelectorAll('.adm-b.arm').forEach(x => { x.classList.remove('arm'); x.textContent = 'Archive'; });
        b.classList.add('arm'); b.textContent = 'Click again to archive'; return; }
      b.disabled = true; b.textContent = 'Saving…';
      try { await admSet(o, b.dataset.adm === 'arch'); changed = true; admPaint(sc); }
      catch (err) { console.warn('Selections admin:', err); b.disabled = false; b.classList.remove('arm'); b.textContent = 'Didn’t save. Try again'; }
    });
    feeMount(sc.querySelector('.adm-fee'));
    admLoad().then(() => admPaint(sc), err => { console.warn('Selections admin:', err); sc.querySelector('.adm-act').innerHTML = '<div class="adm-note">Couldn’t read the projects. Check your connection and try again.</div>'; });
  }
  /* The overage fee rule (Byron, 2026-12-08), adjustable while it's worked out: under the grace %, dollar for dollar; from each band's
     % over, that fee % on the whole overage; from the "talk" %, Sales talks it through with the client. lib/selections-budget.js. */
  function budgetLib() {
    if (global.SelBudget) return Promise.resolve(global.SelBudget);
    return new Promise((ok, no) => { const s = document.createElement('script'); s.src = NAV_SRC ? new URL('selections-budget.js?v=1', NAV_SRC).href : '../lib/selections-budget.js?v=1';
      s.onload = () => global.SelBudget ? ok(global.SelBudget) : no(new Error('budget rules missing')); s.onerror = () => no(new Error('budget rules missing')); document.head.appendChild(s); });
  }
  async function feeMount(box) {
    let B; try { B = await budgetLib(); await B.load(true); } catch (e) { box.innerHTML = '<div class="adm-note">Couldn’t read the overage rule. Try again.</div>'; return; }
    let r = JSON.parse(JSON.stringify(B.rule()));
    const num = (k, v, w) => `<input type="number" step="0.5" min="0" data-f="${k}" value="${esc(v)}" aria-label="${esc(w)}">`;
    const paint = msg => {
      box.innerHTML = `<div class="adm-fee-row">Up to ${num('grace', r.graceBelowPct, 'Grace, percent over')} % over: no fee, the client pays the difference dollar for dollar.</div>`
        + r.bands.map((b, i) => `<div class="adm-fee-row">From ${num('from' + i, b.fromPct, 'Band from, percent over')} % over: ${num('rate' + i, b.ratePct, 'Fee percent')} % fee on the whole overage <button class="adm-del" type="button" data-fdel="${i}" aria-label="Remove this band">Remove</button></div>`).join('')
        + `<div class="adm-fee-row">From ${num('talk', r.talkFromPct == null ? '' : r.talkFromPct, 'Talk to Sales from, percent over')} % over: Sales talks it through with the client.</div>`
        + `<div class="adm-fee-act"><button class="adm-b" type="button" data-fadd>Add a band</button><button class="adm-b" type="button" data-fsave>Save</button><span class="adm-fee-msg">${esc(msg || 'Applies to every project’s budget: Sales, Design and the client view.')}</span></div>`;
    };
    const read = () => { const v = k => { const e = box.querySelector(`[data-f="${k}"]`); return e && e.value !== '' ? Number(e.value) : null; };
      r = { graceBelowPct: v('grace'), bands: r.bands.map((b, i) => ({ fromPct: v('from' + i), ratePct: v('rate' + i) })), talkFromPct: v('talk') }; };
    paint();
    box.addEventListener('click', async e => {
      if (e.target.closest('[data-fadd]')) { read(); const l = r.bands[r.bands.length - 1]; r.bands.push({ fromPct: l ? l.fromPct + 5 : 2, ratePct: l ? l.ratePct + 10 : 20 }); paint(); return; }
      const d = e.target.closest('[data-fdel]'); if (d) { read(); r.bands.splice(+d.dataset.fdel, 1); paint(); return; }
      const sv = e.target.closest('[data-fsave]'); if (!sv) return;
      read(); sv.disabled = true; sv.textContent = 'Saving…';
      try { r = JSON.parse(JSON.stringify(await B.save(r))); paint('Saved. Pages pick it up when they reload.'); box.dataset.saved = '1'; }
      catch (err) { console.warn('Selections overage rule:', err); paint('Didn’t save. Try again.'); }
    });
  }
  async function admMount() {
    const ver = document.getElementById('versionBadge'), A = global.SherpaAuth;
    if (!ver || document.documentElement.hasAttribute('data-phone-shell') || document.querySelector('.bwtb-adm')) return;
    ver.insertAdjacentHTML('afterend', '<label class="bwtb-adm" data-tip="Admin" data-tip-d="Archive and bring back projects"><span class="bwtb-adm-l">Admin</span><input type="checkbox" aria-label="Admin: archive and bring back projects"><span class="bwtb-adm-t"></span></label>');
    const lab = ver.parentNode.querySelector('.bwtb-adm'), cb = lab.querySelector('input');
    cb.addEventListener('change', () => { if (cb.checked) admOpen(cb); });
    ADM = { ok: false, P: null };
    for (let i = 0; i < 40 && !(A && A.isSignedIn && A.isSignedIn()); i++) await new Promise(r => setTimeout(r, 500));   // pages sign in after this file loads
    if (!(A && A.isSignedIn && A.isSignedIn())) return;
    try { ADM.ok = await admRole(); } catch (e) { console.warn('Selections admin role:', e && e.message); }
    lab.classList.toggle('ok', ADM.ok);
  }

  function mount() {
    if (!document.getElementById('selNavCss')) { const st = document.createElement('style'); st.id = 'selNavCss'; st.textContent = css + '\n' + findCss + '\n' + admCss; document.head.appendChild(st); }
    /* inside the phone frame (field-phone.html) the other screens open full size, not inside the phone */
    let shell = false; try { shell = window.parent !== window && window.parent.document.documentElement.hasAttribute('data-phone-shell'); } catch (e) {}
    document.querySelectorAll('nav.bwtb-nav[data-screen]').forEach(n => {
      const cur = n.dataset.screen;
      n.innerHTML = SCREENS.map(([k, l, f, tip]) => k === cur ? `<span class="on" aria-current="page"${tip ? ` data-tip="${esc(tip)}"` : ''}>${esc(l)}</span>`
        : `<a href="${esc(f)}" data-nav="${k}"${shell ? ' target="_top"' : ''}${tip ? ` data-tip="${esc(tip)}"` : ''}>${esc(l)}</a>`).join('');
      const on = n.querySelector('.on'); if (on && n.scrollWidth > n.clientWidth) n.scrollLeft = Math.max(0, on.offsetLeft - n.offsetLeft - 24);
    });
    document.querySelectorAll('nav.bwtb-nav[data-screen]').forEach(n => {   // search: every screen (Sales too, so the top bar is the same everywhere)
      if (n.parentNode.querySelector('.bwtb-find') || document.documentElement.hasAttribute('data-phone-shell')) return;   // the phone frame's own page: search is inside the phone
      n.insertAdjacentHTML('afterend', `<button class="bwtb-find" type="button" aria-label="Search all projects" data-tip="Search all projects" data-tip-d="Model numbers, products, makers, rooms, bays">${FIND_SVG}<span>Search</span></button>`);
      n.parentNode.querySelector('.bwtb-find').addEventListener('click', findOpen);
    });
    const src = document.getElementById('bwtbSub');
    if (src && !src.__selObs) { src.__selObs = new MutationObserver(renderPeople); src.__selObs.observe(src, { childList: true, characterData: true, subtree: true }); }
    renderPeople();
    admMount();
    setTimeout(tick, 2500); setInterval(tick, BEAT_MS);
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') tick(); });
  }
  /* the project is read at the moment of the click (and on press, so a middle-click or a new-tab click carries it too) */
  const fix = e => { const a = e.target.closest && e.target.closest('a[data-nav]'); if (a) a.href = href(a.dataset.nav); };
  document.addEventListener('pointerdown', fix, true); document.addEventListener('click', fix, true); document.addEventListener('focusin', fix, true);
  global.SelNav = Object.assign(global.SelNav || {}, { SCREENS, mount, href, tick, findOpen, admOpen, job: (global.SelNav && global.SelNav.job) || null });
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
})(window);
