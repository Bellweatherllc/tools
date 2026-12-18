/**
 * Selections project picker — shared by the Sales, Design and LC screens (tools/selections/*.html).
 *
 * One way to choose and switch projects on every Selections screen (decided 2026-11-30):
 *   - My projects: every project whose team (Projects Manager → CORE_Projects SalesPerson, DesignerName,
 *     SecondaryDesigner, PMName, LogisticsCoordinator1/2) names you. You are found by your sign-in email
 *     in CORE_TeamMembers (email → EmployeeName, Department).
 *   - Each person's projects, visible to everyone (this screen's role first, other roles folded).
 *   - All projects: active on the Pipeline (DA Signed, CA Signed, Paused) plus every job with selections
 *     (CORE_SelectionJobs); archived jobs are kept apart.
 *   - Custom lists: anyone makes one, everyone sees it, only the owner changes it, anyone copies it.
 *     Stored in CORE_ProjectViews (Title, ViewKey, OwnerEmail, OwnerName, JobCodes), shared by all screens.
 *   - Screens are reached from the navy top bar (lib/selections-nav.js: Sales, Design, LC, Warehouse, FM; 2026-12-01).
 *     The old "<X> View ▾" screen menu beside the title is gone: screenButtonHtml() returns ''. Same project, same list on every screen.
 *   - M = My projects, A = All projects.
 * The current list is remembered in this browser (localStorage, a convenience only). Everything else is read
 * from SharePoint each time. Needs lib/sherpa-auth.js (signed in) before init().
 *
 * Usage:
 *   await SelProjects.init({screen:'design', onChange: render, onOpen: code => ..., toast: msg => ...});
 *   el.innerHTML = SelProjects.headHtml();            // list title (menu), Edit / Copy, screen menu, meta line
 *   el.innerHTML = SelProjects.projectTitleHtml(code); // project name as the switcher (style it with font: inherit)
 *   SelProjects.screenButtonHtml(code)                 // the screen menu alone
 *   SelProjects.jobs() / .inList(code) / .project(code) / .list()
 *   await SelProjects.loadCards(); el.innerHTML = SelProjects.cardHtml(code) // the project card (2026-12-18), on every staff screen
 * Warehouse and Field Mechanic don't use this file's picker (they read ?job= and ?from= themselves), only the project card.
 */
(function (global) {
  'use strict';
  const LISTS = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:/lists';
  const ROLES = [ // [CORE_Projects column, key, label]
    ['SalesPerson', 'sales', 'Sales'], ['DesignerName', 'des', 'Designer'], ['SecondaryDesigner', 'des2', 'Designer 2'],
    ['PMName', 'pm', 'PM'], ['LogisticsCoordinator1', 'lc1', 'LC'], ['LogisticsCoordinator2', 'lc2', 'LC 2']];
  /* The project card (Byron, 2026-12-18): one canonical source, the Projects Manager (CORE_Projects), shown the same way under the
     project name on every staff screen. Read-only: an "Edit in Projects Manager" link opens the project there (?focus=<item id>). */
  const CARD_COLS = ['Title', 'JobCode', 'ProjectName', 'ClientName', 'Address', 'Neighborhood', 'Latitude', 'Longitude', 'MatterportUrl',
    'SalesPerson', 'DesignerName', 'SecondaryDesigner', 'PMName', 'LogisticsCoordinator1', 'LogisticsCoordinator2', 'FieldMechanic'];
  const CARD_TEAM = [['Sales', ['SalesPerson']], ['Designer', ['DesignerName', 'SecondaryDesigner']], ['PM', ['PMName']],
    ['LC', ['LogisticsCoordinator1', 'LogisticsCoordinator2']], ['FM', ['FieldMechanic']]];
  const PM_URL = 'https://bellweatherllc.github.io/tools/core-projects-manager.html';
  const DEPT_GROUP = { sales: 'sales', design: 'design' };   // CORE_TeamMembers Department → people group
  const NOT_SELLER = /marketing\s+coordinator/i;
  // Role may hold several choices (array). Left out of Salespeople only if every role is a non-selling one.
  const isNonSeller = v => { const rs = (Array.isArray(v) ? v : String(v || '').split(';#')).map(x => String(x).trim()).filter(Boolean); return rs.length > 0 && rs.every(r => NOT_SELLER.test(r)); };   // CORE_TeamMembers Role: in the Sales department but doesn't sell jobs (Byron, 2026-12-08), so not listed under Salespeople
  const GROUPS = [['sales', ['sales'], 'Salespeople'], ['design', ['des', 'des2'], 'Designers'], ['pm', ['pm'], 'Project managers'], ['lc', ['lc1', 'lc2'], 'LCs']];
  const SCREENS = [
    { k: 'sales', l: 'Sales', f: 'sales.html', d: 'Allowances, Over/Under, overage follow-up', grp: 'sales' },
    { k: 'design', l: 'Design', f: 'design.html', d: 'Options, meetings, selection sheet', grp: 'design' },
    { k: 'lc', l: 'LC', f: 'lc-portal.html', d: 'Ordering, receiving, timeline', grp: 'lc' },
    { k: 'warehouse', l: 'Warehouse', f: 'warehouse.html', d: 'Check-in, bays, pull for site · tablet', site: true },
    { k: 'fm', l: 'Field Mechanic', f: 'field-view.html', d: 'By room, ready to install · phone', site: true }];
  const DEPT_SCREEN = { sales: 'sales', design: 'design', production: 'lc', operations: 'sales' };
  const ACTIVE = new Set(['DA Signed', 'CA Signed', 'Paused']);
  const CHEV = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 9l6 6 6-6"/></svg>';

  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const nm = s => String(s || '').trim().replace(/\s+/g, ' ').toLowerCase();
  const clean = s => String(s || '').trim().replace(/\s+/g, ' ');
  const first = s => clean(s).split(' ')[0] || '';
  const codes = s => String(s || '').split(/[,;\n]/).map(x => x.trim()).filter(Boolean);
/* Project label, the same on every Selections screen (2026-12-08): the Project Name (e.g. the surname); if it is blank or just
   the Job Code (SMITHJ), the Pipeline Title, then the Client Name; the code only when nothing else is filled in. */
  const projLabel=(f,code)=>{ const c=s=>String(s==null?'':s).trim().replace(/\s+/g,' '), k=c(code).toUpperCase(); f=f||{};
    const nm=s=>{ s=c(s); return s&&s.toUpperCase()!==k?s:''; };
    return nm(f.ProjectName)||nm(f.Title)||nm(f.ClientName)||c(code); };
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const store = { get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } }, set(k, v) { try { localStorage.setItem(k, v); } catch (e) {} } };

  async function g(url, opts) {
    for (let a = 0; ; a++) {
      try { return await global.SherpaAuth.graph(url, opts); }
      catch (e) { if ([429, 503, 504].includes(e.status) && a < 4) { await sleep(1200 * 2 ** a); continue; } throw e; }
    }
  }
  async function gAll(url) { let out = [], next = url; while (next) { const j = await g(next); out = out.concat(j.value || []); next = j['@odata.nextLink'] || null; } return out; }

  const S = { o: {}, screen: 'design', me: { name: '', email: '', dept: '' }, P: new Map(), people: new Map(), views: new Map(), viewsMissing: false, list: 'my', subs: [], pop: null, editing: null, naming: false };

  /* ---------- data ---------- */
  async function load() {
    const sel = 'Title,JobCode,ProjectName,ClientName,ShortDescription,PipelineStage,Address,' + ROLES.map(r => r[0]).join(',');
    const [pr, jb, tm] = await Promise.all([
      gAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=${sel})&$top=999`).catch(e => { console.warn('Selections: could not read CORE_Projects', e); return []; }),
      gAll(`${LISTS}/CORE_SelectionJobs/items?$expand=fields($select=Title,Job,Archived)&$top=999`).catch(e => { console.warn('Selections: could not read CORE_SelectionJobs', e); return []; }),
      gAll(`${LISTS}/CORE_TeamMembers/items?$expand=fields($select=Title,EmployeeName,email,Department,Role,Active)&$top=999`).catch(e => { console.warn('Selections: could not read CORE_TeamMembers', e); return []; })]);
    const by = new Map();
    for (const r of pr) {
      const f = r.fields || {}, code = clean(f.JobCode); if (!code) continue;
      const team = {}; for (const [col, k] of ROLES) { const v = clean(f[col]); if (v) team[k] = v; }
      by.set(code.toUpperCase(), { code, name: projLabel(f, code), client: clean(f.ClientName), title: clean(f.Title), address: clean(f.Address), stage: clean(f.PipelineStage), team, sel: false, archived: false, spId: String(r.id) });
    }
    for (const r of jb) {
      const f = r.fields || {}, code = clean(f.Job || f.Title); if (!code) continue; const k = code.toUpperCase();
      const o = by.get(k) || { code, name: code, title: '', address: '', stage: '', team: {} }; o.sel = true; o.archived = !!f.Archived; by.set(k, o);
    }
    S.P = new Map([...by].filter(([, o]) => o.sel || ACTIVE.has(o.stage)));
    try { sessionStorage.setItem('spk-names', JSON.stringify(Object.fromEntries([...by.values()].map(o => [o.code.toUpperCase(), o.name])))); } catch (e) {}   // read cache only: the next screen's header
    const acct = global.SherpaAuth.getAccount() || {}, email = String(acct.username || '').trim().toLowerCase();
    const rows = tm.map(r => r.fields || {});
    const hit = rows.find(f => String(f.email || '').split(/[;,]/).map(x => x.trim().toLowerCase()).includes(email));
    S.me = { name: clean(hit ? (hit.EmployeeName || hit.Title) : acct.name) || clean(acct.name), email, dept: clean(hit && hit.Department) };
    S.people = new Map();
    for (const p of S.P.values()) for (const n of Object.values(p.team)) if (!S.people.has(nm(n))) S.people.set(nm(n), n);
    /* Everyone active in CORE_TeamMembers whose Department is Sales or Design is listed under Salespeople / Designers, even with no
       signed project yet (Byron, 2026-11-30: a salesperson with only Lead projects was missing). Their list may be empty. */
    S.dept = new Map();
    for (const f of rows) { const n = clean(f.EmployeeName || f.Title), g = DEPT_GROUP[clean(f.Department).toLowerCase()];
      if (!n || !g || f.Active === false || (g === 'sales' && isNonSeller(f.Role))) continue; S.dept.set(nm(n), g); if (!S.people.has(nm(n))) S.people.set(nm(n), n); }
    await loadViews();
  }
  async function loadViews() {
    try {
      const rows = await gAll(`${LISTS}/CORE_ProjectViews/items?$expand=fields($select=Title,ViewKey,OwnerEmail,OwnerName,JobCodes)&$top=999`);
      S.views = new Map(); S.viewsMissing = false;
      for (const r of rows) { const f = r.fields || {}, key = clean(f.ViewKey) || 'sp' + r.id;
        S.views.set(key, { key, name: clean(f.Title) || 'Untitled list', owner: clean(f.OwnerName), ownerEmail: String(f.OwnerEmail || '').trim().toLowerCase(), jobs: codes(f.JobCodes), spId: String(r.id) }); }
    } catch (e) { if (e && e.status === 404) S.viewsMissing = true; else console.warn('Selections: could not read CORE_ProjectViews', e); }
  }
  async function saveView(v) {
    if (S.viewsMissing) throw Object.assign(new Error('The CORE_ProjectViews list does not exist yet. Run Selections Setup to create it.'), { code: 'nolist' });
    const f = { Title: String(v.name || 'Untitled list').slice(0, 255), ViewKey: v.key, OwnerEmail: v.ownerEmail, OwnerName: v.owner, JobCodes: v.jobs.join(', ') };
    if (v.spId) await g(`${LISTS}/CORE_ProjectViews/items/${v.spId}/fields`, { method: 'PATCH', body: JSON.stringify(f) });
    else { const r = await g(`${LISTS}/CORE_ProjectViews/items`, { method: 'POST', body: JSON.stringify({ fields: f }) }); v.spId = String(r.id); }
    S.views.set(v.key, v);
  }
  async function deleteView(v) { if (v.spId) await g(`${LISTS}/CORE_ProjectViews/items/${v.spId}`, { method: 'DELETE', raw: true }); S.views.delete(v.key); }

  /* ---------- lists ---------- */
  const proj = code => S.P.get(String(code || '').trim().toUpperCase()) || null;
  /* ---------- the project card ---------- */
  function cardOf(f, id) {
    const n = v => typeof v === 'number' && isFinite(v) ? v : (v != null && v !== '' && isFinite(+v) ? +v : null), code = clean(f.JobCode);
    const team = CARD_TEAM.map(([l, cols]) => [l, cols.map(c => clean(f[c])).filter(Boolean).join(', ')]).filter(x => x[1]);
    return { code, spId: String(id), name: projLabel(f, code), client: clean(f.ClientName), address: clean(f.Address), neighborhood: clean(f.Neighborhood),
      lat: n(f.Latitude), lng: n(f.Longitude), matterport: /^https?:\/\//i.test(clean(f.MatterportUrl)) ? clean(f.MatterportUrl) : '', team };
  }
  const CARD = new Map();   // job code → card (its own read, so a missing column can't break the picker)
  let cardP = null;
  const cardFor = code => CARD.get(String(code || '').trim().toUpperCase()) || null;
  const mapsUrl = c => c.lat != null && c.lng != null ? `https://www.google.com/maps/search/?api=1&query=${c.lat},${c.lng}`
    : c.address ? 'https://www.google.com/maps/search/?api=1&query=' + encodeURIComponent(c.address + (c.neighborhood ? ', ' + c.neighborhood : '')) : '';
  const PIN = '<svg viewBox="0 0 24 24" width="14" height="14" aria-hidden="true"><path d="M12 21s-6.5-5.6-6.5-11a6.5 6.5 0 0 1 13 0c0 5.4-6.5 11-6.5 11z" fill="none" stroke="currentColor" stroke-width="2"/><circle cx="12" cy="10" r="2.4" fill="none" stroke="currentColor" stroke-width="2"/></svg>';
  const onTeam = (p, n) => Object.values(p.team).some(x => nm(x) === nm(n));
  const rolesOf = (p, n) => ROLES.filter(r => p.team[r[1]] && nm(p.team[r[1]]) === nm(n)).map(r => r[2]);
  const byName = (a, b) => a.name.localeCompare(b.name);
  const ownView = v => !!v && !!S.me.email && v.ownerEmail === S.me.email;
  function listInfo(id) {
    if (id === 'all') return { id, name: 'All projects', kind: 'all' };
    if (id === 'my') return { id, name: 'My projects', kind: 'my' };
    if (id.startsWith('p:')) { const n = S.people.get(nm(id.slice(2))) || id.slice(2); return { id, name: first(n) + "'s projects", kind: 'person', person: n }; }
    if (id.startsWith('v:')) { const v = S.views.get(id.slice(2)); if (v) return { id, name: v.name, kind: 'view', owner: v.owner, mine: ownView(v), view: v }; }
    return null;
  }
  function jobsOf(id, withArchived) {
    const all = [...S.P.values()], L = listInfo(id) || listInfo('all');
    let out = L.kind === 'all' ? all : L.kind === 'my' ? all.filter(p => onTeam(p, S.me.name)) : L.kind === 'person' ? all.filter(p => onTeam(p, L.person)) : L.view.jobs.map(proj).filter(Boolean);
    out = out.filter((p, i) => out.indexOf(p) === i);
    return (withArchived ? out : out.filter(p => !p.archived)).sort(byName);
  }
  const listKey = () => 'sel-list:' + (S.me.email || 'anon');
  function setList(id, quiet) {
    if (!listInfo(id)) id = jobsOf('my').length ? 'my' : 'all';
    S.list = id; store.set(listKey(), id); S.editing = null; if (!quiet) notify();
  }
  function notify() { for (const f of S.subs) { try { f(); } catch (e) { console.error(e); } } if (S.o.onChange) S.o.onChange(); }

  /* ---------- styles (inherit the page's tokens where they exist) ---------- */
  function css() {
    if (document.getElementById('spk-css')) return;
    const st = document.createElement('style'); st.id = 'spk-css';
    st.textContent = `
.spk-card{--k-ink:var(--ink,#101820);--k-muted:var(--muted,#6f7276);--k-line:var(--line,#d6d2c4);--k-serif:var(--serif,'Swear Text',Georgia,serif);position:relative;display:block;margin:8px 0 14px;padding:13px 44px 11px 16px;border:1px solid var(--k-line);border-left:4px solid #4a6b52;border-radius:0;background:var(--paper,var(--surface,#fff));color:var(--k-ink);font:400 12px/1.45 var(--sans,'TT Norms Pro',-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif);text-align:left}
.spk-card .spk-client{font-weight:600;font-size:13.6px;margin-bottom:2px}
.spk-card .spk-addr{color:var(--k-muted)}
.spk-card .spk-addr a{color:inherit;text-decoration:underline;text-decoration-color:var(--k-line);text-underline-offset:3px}
.spk-card .spk-addr a:hover{color:var(--k-ink)}
.spk-card .spk-clinks{display:flex;flex-wrap:wrap;gap:5px 11px;margin-top:6px}
.spk-card .spk-clink,.spk-card .spk-clinks a{display:inline-flex;align-items:center;gap:5px;color:var(--k-ink);font-weight:600;font-size:10.4px;text-decoration:none}
.spk-card .spk-clink svg{width:11px;height:11px}
.spk-card .spk-clink.spk-map{color:#d32f2f}   /* the map link is red (Byron, 2026-12-18) */
.spk-card .spk-clink:hover,.spk-card .spk-clinks a:hover{text-decoration:underline}
.spk-card .spk-team{margin-top:6px;color:var(--k-ink)}
.spk-card .spk-team .spk-dot{color:var(--k-muted)}
.spk-card .spk-trow em{font-style:normal;color:var(--k-muted);margin-right:4px}
.spk-card .spk-none{color:var(--k-muted);font-style:italic}
.spk-card .spk-edit{position:absolute;top:9px;right:10px;display:inline-flex;align-items:center;justify-content:center;width:26px;height:26px;color:var(--k-muted);text-decoration:none}
.spk-card .spk-edit svg{width:15px;height:15px;fill:none;stroke:currentColor;stroke-width:1.7;stroke-linecap:round;stroke-linejoin:round}
.spk-card .spk-edit:hover,.spk-card .spk-edit:focus-visible{color:var(--k-ink)}
.spk-pop,.spk-head,.spk-scr,.spk-ptitle,.spk-title,.spk-vb{--k-ink:var(--ink,#101820);--k-muted:var(--muted,#6f7276);--k-line:var(--line,#d6d2c4);--k-paper:var(--paper,var(--surface,#fff));--k-wash:var(--wash,var(--soft,#f2f3f4));--k-serif:var(--serif,'Swear Text',Georgia,serif);--k-sans:var(--sans,'TT Norms Pro',system-ui,sans-serif);--k-go:#2d8a5e;--k-star:#b07a12}
.spk-pop{position:fixed;z-index:10000;width:380px;max-width:calc(100vw - 32px);max-height:min(70vh,560px);display:flex;flex-direction:column;background:var(--k-paper);color:var(--k-ink);border:1px solid var(--k-line);border-radius:12px;box-shadow:0 18px 50px rgba(16,24,32,.22);font:400 15px/1.4 var(--k-sans);text-align:left}
.spk-pop[hidden]{display:none}
.spk-q{padding:10px;border-bottom:1px solid var(--k-line)}
.spk-q input{width:100%;box-sizing:border-box;font:400 16px/1.3 var(--k-sans);padding:8px 10px;border:1px solid var(--k-line);border-radius:6px;background:var(--k-paper);color:var(--k-ink)}
.spk-list{overflow:auto;padding:4px 0 6px;flex:1}
.spk-h{font:600 11px/1 var(--k-sans);letter-spacing:.12em;text-transform:uppercase;color:var(--k-muted);padding:14px 14px 6px}
.spk-sub{font:600 12px/1 var(--k-sans);color:var(--k-muted);padding:10px 14px 4px 32px}
.spk-r{display:grid;grid-template-columns:18px minmax(0,1fr) auto;align-items:baseline;gap:2px 8px;width:100%;box-sizing:border-box;text-align:left;padding:8px 14px;border:0;background:none;color:inherit;cursor:pointer;font:inherit}
.spk-r:hover,.spk-r.kb{background:var(--k-wash)}
.spk-r:focus-visible{outline:2px solid var(--k-ink);outline-offset:-2px}
.spk-mk{color:var(--k-go);font-weight:600}
.spk-n{font:500 15px/1.25 var(--k-sans);min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.spk-pj .spk-n{font:500 16px/1.25 var(--k-serif)}
.spk-c{font-size:12px;color:var(--k-muted);font-variant-numeric:tabular-nums;white-space:nowrap}
.spk-m{grid-column:2/-1;font-size:12px;color:var(--k-muted)}
.spk-m.spk-cl{font-size:13px;color:var(--k-ink)}
.spk-r.arch .spk-n{color:var(--k-muted)}
.spk-k{font:700 10px/1 var(--k-sans);border:1px solid var(--k-line);border-radius:4px;padding:2px 4px;margin-left:8px;color:var(--k-ink)}
.spk-you{display:inline-block;font:700 11px/1.3 var(--k-sans);background:var(--k-wash);border-radius:4px;padding:1px 6px;margin-left:6px;color:var(--k-ink)}
.spk-add{display:block;width:100%;text-align:left;background:none;border:0;color:var(--k-ink);font:600 13px/1 var(--k-sans);padding:9px 14px 9px 40px;cursor:pointer}
.spk-add:hover{background:var(--k-wash)}
.spk-sep{border-top:1px solid var(--k-line);margin:6px 0 2px}
.spk-fold>summary{list-style:none;cursor:pointer;padding:8px 14px 8px 32px;font:600 13px/1 var(--k-sans);color:var(--k-ink)}
.spk-fold>summary::-webkit-details-marker{display:none}
.spk-fold>summary::after{content:" ›"}.spk-fold[open]>summary::after{content:" ⌄"}
.spk-new{display:flex;gap:6px;padding:6px 14px 8px 40px}
.spk-new input{flex:1;min-width:0;font:400 16px/1.3 var(--k-sans);padding:6px 9px;border:1px solid var(--k-line);border-radius:6px;background:var(--k-paper);color:var(--k-ink)}
.spk-btn{background:var(--k-ink);color:var(--k-paper);border:1px solid var(--k-ink);border-radius:6px;font:600 13px/1 var(--k-sans);padding:8px 12px;cursor:pointer}
.spk-lk{background:none;border:0;color:var(--k-ink);font:500 13px/1 var(--k-sans);padding:8px 6px;cursor:pointer;text-decoration:underline;text-underline-offset:3px}
.spk-lk.danger{color:#a03a2a}
.spk-foot{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:6px;border-top:1px solid var(--k-line);padding:8px 10px;font-size:13px;color:var(--k-muted)}
.spk-msg{padding:8px 14px;font-size:13px;color:#a03a2a}
.spk-empty{padding:14px;color:var(--k-muted);font-size:14px}
.spk-star{font-size:17px;line-height:1;color:var(--k-line)}
.spk-r[aria-pressed="true"] .spk-star{color:var(--k-star)}
.spk-ph{padding:12px 14px 4px;font-size:14px;color:var(--k-muted)}.spk-ph b{color:var(--k-ink);font:400 18px/1.2 var(--k-serif)}
.spk-sc .spk-r{padding:10px 14px}
.spk-vn{font:italic 500 17px/1.2 var(--k-serif)}   /* the top bar's own lettering: Swear Text, italic */
.spk-dt{font:700 11px/1 var(--k-sans);color:var(--k-muted);white-space:nowrap}
.spk-head{margin:0 0 22px}
/* One header on Sales, Design and LC, list or project (Byron, 2026-11-30: moving between them must not shift): a back link
   row, the title row (always 48px tall, so a 30px list title and a 34px project name sit on the same line), then the meta line.
   Pages put it first in a column that starts 24px under the top bar. */
.spk-crumb{display:inline-flex;align-items:center;height:20px;margin:0 0 4px;padding:0;border:0;background:none;font:500 14px/20px var(--k-sans);color:var(--k-ink);text-decoration:none;cursor:pointer;white-space:nowrap}
.spk-gap{cursor:default}
.spk-crumb:hover{text-decoration:underline;text-underline-offset:3px}
.spk-crumb:focus-visible{outline:2px solid var(--k-ink);outline-offset:3px;border-radius:4px}
.spk-row1{display:flex;flex-wrap:wrap;align-items:center;gap:8px 14px;min-height:48px}
.spk-pname{font:400 24px/1.15 var(--k-serif);letter-spacing:-.01em;margin:0;min-width:0;color:var(--k-ink)}
@media (max-width:640px){.spk-pname{font-size:20px}}
.spk-title{display:inline-flex;align-items:center;gap:8px;background:none;border:0;padding:2px 4px 2px 0;margin:0;color:var(--k-ink);font:400 30px/1.15 var(--k-serif);cursor:pointer;text-align:left;min-width:0}
.spk-title svg,.spk-ptitle svg,.spk-scr svg{flex-shrink:0;stroke:currentColor;fill:none;stroke-width:1.8;transition:transform .15s}
.spk-title svg{width:20px;height:20px;margin-top:3px}
.spk-title[aria-expanded="true"] svg,.spk-ptitle[aria-expanded="true"] svg,.spk-scr[aria-expanded="true"] svg{transform:rotate(180deg)}
.spk-title:hover,.spk-ptitle:hover{text-decoration:underline;text-decoration-thickness:1px;text-underline-offset:6px}
.spk-title:focus-visible,.spk-ptitle:focus-visible,.spk-scr:focus-visible{outline:2px solid var(--k-ink);outline-offset:3px;border-radius:4px}
.spk-ptitle{display:inline-flex;align-items:center;gap:6px;background:none;border:0;padding:0;margin:0;font:inherit;color:inherit;letter-spacing:inherit;cursor:pointer;text-align:left;min-width:0}
.spk-ptitle svg{width:.62em;height:.62em;margin-top:.12em}
.spk-scr{display:inline-flex;align-items:center;gap:6px;border:1px solid var(--k-line);background:var(--k-paper);color:var(--k-ink);border-radius:999px;padding:5px 11px 5px 14px;font:italic 500 17px/1.2 var(--k-serif);cursor:pointer;white-space:nowrap;vertical-align:middle}
.spk-scr svg{width:14px;height:14px}
.spk-scr:hover{border-color:var(--k-ink)}
.spk-vb{background:none;border:1px solid var(--k-line);border-radius:6px;color:var(--k-ink);font:600 13px/1 var(--k-sans);padding:7px 10px;cursor:pointer}
.spk-vb[aria-expanded="true"]{background:var(--k-ink);color:var(--k-paper);border-color:var(--k-ink)}
.spk-meta{color:var(--k-muted);font:400 14px/1.4 var(--k-sans);margin-top:4px}
@media (hover:none),(max-width:640px){.spk-k{display:none}}
@media (max-width:640px){.spk-title{font-size:26px}}
@media (prefers-reduced-motion:reduce){.spk-title svg,.spk-ptitle svg,.spk-scr svg{transition:none}}`;
    document.head.appendChild(st);
  }

  /* ---------- popups ---------- */
  function popEl() {
    let el = document.getElementById('spkPop');
    if (!el) { el = document.createElement('div'); el.id = 'spkPop'; el.className = 'spk-pop'; el.hidden = true; el.setAttribute('role', 'dialog'); document.body.appendChild(el); }
    return el;
  }
  function place(el, anchor) {
    const b = anchor.getBoundingClientRect(), w = Math.min(380, innerWidth - 32);
    el.style.left = Math.max(16, Math.min(b.left, innerWidth - 16 - w)) + 'px'; el.style.top = (b.bottom + 8) + 'px';
    const h = el.offsetHeight; if (b.bottom + 8 + h > innerHeight - 16) el.style.top = Math.max(16, Math.min(b.top - 8 - h, innerHeight - 16 - h)) + 'px';
  }
  function open(kind, anchor, arg) {
    close(); const el = popEl(); S.pop = { kind, anchor, arg, q: '' };
    paint(); el.hidden = false; place(el, anchor); anchor.setAttribute('aria-expanded', 'true');
    setTimeout(() => { const i = el.querySelector('.spk-q input'); if (i && matchMedia('(hover:hover)').matches) i.focus(); }, 0);
  }
  function close() {
    if (!S.pop) return; const a = S.pop.anchor; S.pop = null; S.naming = false; const el = popEl(); el.hidden = true; el.innerHTML = '';
    if (a && a.isConnected) a.setAttribute('aria-expanded', 'false');
  }
  function paint(msg) {
    const el = popEl(), P = S.pop; if (!P) return;
    const q = P.q.toLowerCase(), hasFocus = document.activeElement && document.activeElement.closest && document.activeElement.closest('#spkPop .spk-q');
    let body = '';
    if (P.kind === 'lists') body = listsHtml(q);
    else if (P.kind === 'switch') body = switchHtml(q, P.arg);
    else if (P.kind === 'edit') body = editHtml(q);
    else if (P.kind === 'screens') body = screensHtml(P.arg);
    const search = P.kind === 'screens' ? '' : `<div class="spk-q"><input type="search" autocomplete="off" aria-label="Search" placeholder="${P.kind === 'lists' ? 'Find a list or a person' : 'Find by name, address or person'}" value="${esc(P.q)}"></div>`;
    el.innerHTML = search + (msg ? `<div class="spk-msg">${esc(msg)}</div>` : '') + body;
    el.className = 'spk-pop' + (P.kind === 'screens' ? ' spk-sc' : '');
    if (hasFocus) { const i = el.querySelector('.spk-q input'); if (i) { i.focus(); i.setSelectionRange(i.value.length, i.value.length); } }
    if (S.naming) setTimeout(() => { const n = document.getElementById('spkName'); if (n) { n.focus(); n.select(); } }, 0);
  }
  const cnt = id => { const n = jobsOf(id).length; return n + ' project' + (n === 1 ? '' : 's'); };
  function listsHtml(q) {
    const hit = (...t) => !q || t.join(' ').toLowerCase().includes(q);
    const row = (id, k) => { const L = listInfo(id); if (!L || !hit(L.name, L.owner || '', L.person || '')) return '';
      return `<button class="spk-r" data-spk-list="${esc(id)}"${id === S.list ? ' aria-current="true"' : ''}><span class="spk-mk">${id === S.list ? '✓' : ''}</span><span class="spk-n">${esc(L.name)}</span><span class="spk-c">${cnt(id)}${k ? `<kbd class="spk-k">${k}</kbd>` : ''}</span></button>`; };
    let h = '<div class="spk-list">' + row('all', 'A') + '<div class="spk-sep"></div><div class="spk-h">My lists</div>' + row('my', 'M');
    const mine = [...S.views.values()].filter(ownView).sort(byName);
    h += mine.map(v => row('v:' + v.key)).join('');
    if (!q) h += S.naming ? `<form class="spk-new" data-spk-form="new"><input id="spkName" maxlength="80" placeholder="List name" aria-label="List name"><button class="spk-btn" type="submit">Create</button></form>` : `<button class="spk-add" data-spk-act="new">+ New list</button>`;
    const grp = (S.SCREEN && S.SCREEN.grp) || 'design';
    const inG = (n, g) => (S.dept && S.dept.get(nm(n)) === g[0]) || [...S.P.values()].some(p => g[1].some(k => p.team[k] && nm(p.team[k]) === nm(n)));
    const ppl = g => [...S.people.values()].filter(n => nm(n) !== nm(S.me.name) && inG(n, g)).sort().map(n => row('p:' + n)).join('');
    const own = GROUPS.find(x => x[0] === grp) || GROUPS[1], rest = GROUPS.filter(x => x !== own);
    const ownH = ppl(own), restH = rest.map(x => { const r = ppl(x); return r ? `<div class="spk-sub">${x[2]}</div>${r}` : ''; }).join('');
    if (ownH || restH) h += `<div class="spk-sep"></div><div class="spk-h">People · ${own[2]}</div>${ownH}${restH ? `<details class="spk-fold"${q ? ' open' : ''}><summary>Other people</summary>${restH}</details>` : ''}`;
    const others = [...S.views.values()].filter(v => !ownView(v)), owners = [...new Set(others.map(v => v.owner || 'Someone'))].sort();
    const ev = owners.map(o => { const r = others.filter(v => (v.owner || 'Someone') === o).sort(byName).map(v => row('v:' + v.key)).join(''); return r ? `<div class="spk-sub">${esc(o)}</div>${r}` : ''; }).join('');
    if (ev) h += `<div class="spk-sep"></div><div class="spk-h">Everyone's lists</div>${ev}`;
    return h + '</div>';
  }
  function projRow(p, cur, attr) {
    const you = rolesOf(p, S.me.name), t = p.team;
    // under the name (Byron, 2026-12-08): the client's full name, the address, then the Bellweather team: first names only, no
    // role words, in the order Sales, Design, LC, PM; someone in two roles is named once
    const first = n => clean(n).split(/\s+/)[0];
    const team = [...new Map([t.sales, t.des, t.des2, t.lc1, t.lc2, t.pm].filter(Boolean).map(n => [nm(n), first(n)])).values()].filter(Boolean).join(' · ');
    const lines = [p.client && nm(p.client) !== nm(p.name) ? `<span class="spk-m spk-cl">${esc(p.client)}</span>` : '', p.address ? `<span class="spk-m">${esc(p.address)}</span>` : '', team ? `<span class="spk-m spk-tm">${esc(team)}</span>` : ''].join('');
    return `<button class="spk-r spk-pj${p.archived ? ' arch' : ''}" ${attr}${cur ? ' aria-current="true"' : ''}><span class="spk-mk">${cur ? '✓' : ''}</span><span class="spk-n">${esc(p.name)}</span><span class="spk-c">${you.length ? `<span class="spk-you">You: ${esc(you.join(', '))}</span>` : ''}</span>${lines}</button>`;
  }
  const projHit = (p, q) => !q || [p.name, p.code, p.title, p.client, p.address, ...Object.values(p.team)].join(' ').toLowerCase().includes(q);
  function switchHtml(q, curCode) {
    const L = listInfo(S.list), inL = jobsOf(S.list), set = new Set(inL);
    const rest = [...S.P.values()].filter(p => !set.has(p) && !p.archived).sort(byName), arch = [...S.P.values()].filter(p => p.archived && !set.has(p)).sort(byName);
    const row = p => projHit(p, q) ? projRow(p, nm(p.code) === nm(curCode), `data-spk-job="${esc(p.code)}"`) : '';
    const a = inL.map(row).join(''), b = rest.map(row).join(''), c = q ? arch.map(row).join('') : '';
    let h = '<div class="spk-list">';
    if (a) h += `<div class="spk-h">${L.kind === 'all' ? 'All projects' : 'In ' + esc(L.name)}</div>` + a;
    if (b) h += `<div class="spk-h">Other projects</div>` + b;
    if (c) h += `<div class="spk-h">Archived</div>` + c;
    return h + (a || b || c ? '' : `<div class="spk-empty">No project matches “${esc(q)}”.</div>`) + '</div>';
  }
  function editHtml(q) {
    const L = listInfo(S.list); if (!L || L.kind !== 'view' || !L.mine) return '<div class="spk-empty">Only the owner can change this list.</div>';
    const on = new Set(L.view.jobs.map(c => c.toUpperCase()));
    const all = [...S.P.values()].filter(p => !p.archived && projHit(p, q)).sort((a, b) => (on.has(b.code.toUpperCase()) - on.has(a.code.toUpperCase())) || byName(a, b));
    const rows = all.map(p => { const s = on.has(p.code.toUpperCase());
      return `<button class="spk-r spk-pj" data-spk-star="${esc(p.code)}" aria-pressed="${s}"><span class="spk-star" aria-hidden="true">${s ? '★' : '☆'}</span><span class="spk-n">${esc(p.name)}</span><span class="spk-c"></span></button>`; }).join('');
    const foot = S.naming ? `<form class="spk-new" style="padding:0;flex:1" data-spk-form="rename"><input id="spkName" maxlength="80" value="${esc(L.name)}" aria-label="List name"><button class="spk-btn" type="submit">Save</button></form>`
      : `<span>${on.size} starred</span><span><button class="spk-lk" data-spk-act="rename">Rename</button><button class="spk-lk danger" data-spk-act="del">Delete list</button><button class="spk-btn" data-spk-act="done">Done</button></span>`;
    return `<div class="spk-ph">Star the projects that belong in <b>${esc(L.name)}</b>.</div><div class="spk-list">${rows || `<div class="spk-empty">No project matches “${esc(q)}”.</div>`}</div><div class="spk-foot">${foot}</div>`;
  }
  function screensHtml(code) {
    const home = homeScreen(), row = s => `<button class="spk-r" data-spk-screen="${s.k}"${s.k === S.screen ? ' aria-current="true"' : ''}><span class="spk-mk">${s.k === S.screen ? '✓' : ''}</span><span class="spk-n spk-vn">${esc(s.l)} View</span><span class="spk-c">${s.k === home ? '<span class="spk-dt">Your department</span>' : ''}</span><span class="spk-m">${esc(s.d)}</span></button>`;
    return `<div class="spk-list">${SCREENS.filter(s => !s.site).map(row).join('')}<div class="spk-sep"></div><div class="spk-h">On site</div>${SCREENS.filter(s => s.site).map(row).join('')}<div class="spk-empty" style="padding:6px 14px 10px;font-size:12px">${code ? 'Opens this project.' : 'Opens your current list.'} The Warehouse and Field Mechanic views have a Back button to return here.</div></div>`;
  }
  function homeScreen() { return DEPT_SCREEN[nm(S.me.dept)] || ''; }
  function screenUrl(k, code) {
    const s = SCREENS.find(x => x.k === k); if (!s) return '#';
    const q = new URLSearchParams(); if (code) q.set('job', code); if (s.site) q.set('from', S.screen);
    const qs = q.toString(); return s.f + (qs ? '?' + qs : '');
  }

  /* ---------- actions ---------- */
  function err(e, what) { console.warn('Selections lists:', e); paint(e && e.code === 'nolist' ? e.message : what); }
  async function act(a, b) {
    const L = listInfo(S.list);
    if (a === 'new') { S.naming = true; paint(); return; }
    if (a === 'rename') { S.naming = true; paint(); return; }
    if (a === 'done') { close(); notify(); return; }
    if (a === 'edit') { open('edit', b); return; }
    if (a === 'copy' && L && L.view) {
      const v = { key: 'v' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), name: L.name + ' (copy)', owner: S.me.name, ownerEmail: S.me.email, jobs: L.view.jobs.slice() };
      try { await saveView(v); setList('v:' + v.key); toast('Copied. It’s yours to change.'); } catch (e) { toast(e && e.code === 'nolist' ? e.message : 'Couldn’t copy the list. Try again.'); }
      return;
    }
    if (a === 'del' && L && L.mine) {
      if (b.dataset.armed !== '1') { b.dataset.armed = '1'; b.textContent = 'Click again to delete'; return; }
      try { await deleteView(L.view); close(); setList('my'); toast('List deleted.'); } catch (e) { err(e, 'Couldn’t delete the list. Try again.'); }
    }
  }
  async function submit(form) {
    const name = (document.getElementById('spkName').value || '').trim(); if (!name) return;
    if (form === 'new') {
      const v = { key: 'v' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), name, owner: S.me.name, ownerEmail: S.me.email, jobs: [] };
      try { await saveView(v); S.naming = false; const anchor = S.pop && S.pop.anchor; setList('v:' + v.key); close();
        setTimeout(() => { const e = document.querySelector('[data-spk-act="edit"]') || document.querySelector('[data-spk="lists"]') || anchor; if (e) open('edit', e); }, 30);
      } catch (e) { err(e, 'Couldn’t save the list. Try again.'); }
    } else {
      const L = listInfo(S.list); if (!L || !L.mine) return;
      try { await saveView({ ...L.view, name }); S.naming = false; paint(); notify(); } catch (e) { err(e, 'Couldn’t rename the list. Try again.'); }
    }
  }
  async function star(code) {
    const L = listInfo(S.list); if (!L || !L.mine) return;
    const was = L.view.jobs.slice(), up = code.toUpperCase(), has = was.some(c => c.toUpperCase() === up);
    const next = { ...L.view, jobs: has ? was.filter(c => c.toUpperCase() !== up) : was.concat(code) };
    S.views.set(next.key, next); paint();
    try { await saveView(next); notify(); } catch (e) { S.views.set(next.key, { ...next, jobs: was }); err(e, 'Couldn’t save the change. Try again.'); }
  }
  const toast = m => { if (S.o.toast) S.o.toast(m); };

  /* ---------- events ---------- */
  function wire() {
    document.addEventListener('click', e => {
      const t = e.target;
      const open1 = t.closest && t.closest('[data-spk]');
      if (open1) { e.preventDefault(); e.stopPropagation(); const k = open1.dataset.spk;
        if (S.pop && S.pop.anchor === open1) { close(); return; }
        if (k === 'lists') open('lists', open1); else if (k === 'switch') open('switch', open1, open1.dataset.job); else if (k === 'screens') open('screens', open1, open1.dataset.job); else if (k === 'edit') open('edit', open1);
        return; }
      const act1 = t.closest && t.closest('[data-spk-act]');
      if (act1 && (act1.closest('#spkPop') || act1.closest('.spk-head'))) { e.preventDefault(); e.stopPropagation(); act(act1.dataset.spkAct, act1); return; }
      if (!S.pop) return;
      const el = popEl();
      if (!el.contains(t)) { close(); return; }
      const li = t.closest('[data-spk-list]'); if (li) { close(); setList(li.dataset.spkList); return; }
      const jb = t.closest('[data-spk-job]'); if (jb) { const c = jb.dataset.spkJob; close(); if (S.o.onOpen) S.o.onOpen(c); return; }
      const st = t.closest('[data-spk-star]'); if (st) { star(st.dataset.spkStar); return; }
      const sc = t.closest('[data-spk-screen]'); if (sc) { const k = sc.dataset.spkScreen, code = S.pop.arg; close(); if (k !== S.screen) { store.set('sel-screen', k); location.href = screenUrl(k, code); } return; }
    }, true);
    document.addEventListener('submit', e => { const f = e.target.closest && e.target.closest('[data-spk-form]'); if (!f) return; e.preventDefault(); submit(f.dataset.spkForm); });
    document.addEventListener('input', e => { if (S.pop && e.target.closest && e.target.closest('#spkPop .spk-q')) { S.pop.q = e.target.value; paint(); } });
    document.addEventListener('keydown', e => {
      if (S.pop) {
        const el = popEl();
        if (e.key === 'Escape') { e.stopPropagation(); const a = S.pop.anchor; close(); if (a && a.isConnected) a.focus(); return; }
        if (!el.contains(e.target)) return;
        const rows = [...el.querySelectorAll('.spk-r')]; let i = rows.findIndex(r => r.classList.contains('kb'));
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') { e.preventDefault(); if (!rows.length) return; if (i >= 0) rows[i].classList.remove('kb'); i = e.key === 'ArrowDown' ? Math.min(rows.length - 1, i + 1) : Math.max(0, i - 1); rows[i].classList.add('kb'); rows[i].scrollIntoView({ block: 'nearest' }); }
        else if (e.key === 'Enter' && e.target.matches('.spk-q input')) { e.preventDefault(); const r = rows[i >= 0 ? i : 0]; if (r) r.click(); }
        return;
      }
      if (S.o.keys === false || e.metaKey || e.ctrlKey || e.altKey || e.repeat) return;
      const t = e.target; if (t && t.closest && t.closest('input,textarea,select,[contenteditable],dialog[open]')) return;
      const k = e.key.toLowerCase();
      if (k === 'm' || k === 'a') { const id = k === 'm' ? 'my' : 'all'; e.preventDefault(); setList(id); toast(listInfo(id).name); if (S.o.onKey) S.o.onKey(id); }
    });
    addEventListener('resize', () => { if (S.pop && S.pop.anchor && S.pop.anchor.isConnected) place(popEl(), S.pop.anchor); });
  }

  /* ---------- public ---------- */
  const API = {
    SCREENS, ROLES, ready: false,
    card: code => cardFor(code),
    mapsUrl: code => { const c = cardFor(code); return c ? mapsUrl(c) : ''; },
    /* Read the cards once per page (CORE_Projects, the card's columns only); every screen calls this, picker or not. */
    async loadCards() {
      if (!cardP) cardP = gAll(`${LISTS}/CORE_Projects/items?$expand=fields($select=${CARD_COLS.join(',')})&$top=999`).then(rows => {
        for (const r of rows) { const f = r.fields || {}, c = clean(f.JobCode); if (c) CARD.set(c.toUpperCase(), cardOf(f, r.id)); } }).catch(e => { cardP = null; console.warn('Selections: could not read CORE_Projects for the project card', e); });
      await cardP; return API;
    },
    /* The project card: client, address (Google Maps), neighborhood, the project team, all from the Projects Manager. o.extra: links a
       screen adds at the end (LC: Plans folder). '' when the project isn't in the Projects Manager. */
    cardHtml(code, o) {
      css(); o = o || {}; const c = cardFor(code); if (!c) return '';
      /* Byron, 2026-12-18: first names only, no role words (the role shows on hover); someone in two roles is named once */
      const fn = n => String(n || '').trim().split(/\s+/)[0], byP = new Map();
      for (const [l, v] of c.team) for (const n of String(v).split(/\s*,\s*/)) { const k = n.toLowerCase(); if (!n) continue; if (!byP.has(k)) byP.set(k, { n, roles: [] }); byP.get(k).roles.push(l); }
      const mu = mapsUrl(c), team = byP.size ? [...byP.values()].map(p => `<span class="spk-tn" data-tip="${esc(p.n)}" data-tip-d="${esc(p.roles.join(', '))}">${esc(fn(p.n))}</span>`).join('<span class="spk-dot" aria-hidden="true"> · </span>') : '<span class="spk-none">No team in the Projects Manager yet</span>';
      const links = (mu ? `<a class="spk-clink spk-map" href="${esc(mu)}" target="_blank" rel="noopener" data-tip="Open in Google Maps">${PIN}Map</a>` : '')
        + (c.matterport ? `<a class="spk-clink" href="${esc(c.matterport)}" target="_blank" rel="noopener">Matterport</a>` : '') + (o.extra || '');
      return `<section class="spk-card" aria-label="Project information"><div class="spk-cl">${c.client ? `<div class="spk-client">${esc(c.client)}</div>` : ''}`
        + (c.address ? `<div class="spk-addr">${mu ? `<a href="${esc(mu)}" target="_blank" rel="noopener" data-tip="Open in Google Maps">${esc(c.address)}</a>` : esc(c.address)}</div>` : '<div class="spk-none">No address in the Projects Manager yet</div>')
        + (c.neighborhood ? `<div class="spk-addr">${esc(c.neighborhood)}</div>` : '') + (links ? `<div class="spk-clinks">${links}</div>` : '')
        + `<div class="spk-team" aria-label="Project team">${team}</div></div>`
        + `<a class="spk-edit" href="${esc(PM_URL + '?focus=' + encodeURIComponent(c.spId))}" target="_blank" rel="noopener" aria-label="Edit in Projects Manager" data-tip="Edit in Projects Manager" data-tip-d="This information comes from the Projects Manager"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/><path d="M14 6l4 4"/></svg></a></section>`;
    },
    async init(o) {
      S.o = o || {}; S.screen = S.o.screen || 'design'; S.SCREEN = SCREENS.find(s => s.k === S.screen);
      css(); await load();
      const saved = store.get(listKey());
      setList(saved && listInfo(saved) ? saved : (jobsOf('my').length ? 'my' : 'all'), true);
      if (!S.SCREEN.site) store.set('sel-screen', S.screen);
      if (!API._wired) { wire(); API._wired = true; }
      API.ready = true;
      return API;
    },
    get me() { return { ...S.me }; },
    homeScreen,
    project: code => proj(code),
    projects: () => [...S.P.values()].sort(byName),
    rolesOf: (code, n) => { const p = proj(code); return p ? rolesOf(p, n || S.me.name) : []; },
    list: () => listInfo(S.list),
    jobs: (id, withArchived) => jobsOf(id || S.list, withArchived),
    archived: () => [...S.P.values()].filter(p => p.archived).sort(byName),
    inList: code => jobsOf(S.list, true).some(p => nm(p.code) === nm(code)),
    setList, on(f) { S.subs.push(f); }, close, screenUrl,
    viewsMissing: () => S.viewsMissing,
    async reloadViews() { await loadViews(); if (!listInfo(S.list)) setList('my', true); notify(); },
    saveView, // for one-time moves of older saved views (Design)
    viewByKey: k => S.views.get(k) || null,
    /* the list title (menu), Edit or Copy, the screen menu, and a line saying what the list is */
    headHtml(extraMeta, o) {   // o.after: extra buttons at the right end of the title row (LC: the calendar icon)
      o = o || {};
      const L = listInfo(S.list), n = jobsOf(S.list).length, all = jobsOf('all').length;
      const who = L.kind === 'my' ? (S.me.name ? 'Projects where you’re on the team (' + esc(S.me.name) + ')' : 'Projects where you’re on the team') : L.kind === 'person' ? 'Where ' + esc(L.person) + ' is on the team' : L.kind === 'view' ? (L.mine ? 'Your list' : esc(L.owner || 'Someone') + '’s list') : '';
      const empty = L.kind === 'my' && !n ? ' · You aren’t on any project’s team in Projects Manager. Press A for All projects.' : L.kind === 'view' && L.mine && !n ? ' · Use Edit to star its projects' : '';
      try { sessionStorage.setItem('spk-list-name', L.name); } catch (e) {}
      return `<div class="spk-head"><span class="spk-crumb spk-gap" aria-hidden="true"></span><div class="spk-row1"><button class="spk-title" data-spk="lists" aria-haspopup="true" aria-expanded="false">${esc(L.name)}${CHEV}</button>`
        + (L.kind === 'view' && L.mine ? `<button class="spk-vb" data-spk="edit" aria-haspopup="true" aria-expanded="false">Edit</button>` : '')
        + (L.kind === 'view' && !L.mine ? `<button class="spk-vb" data-spk-act="copy">Copy to my lists</button>` : '')
        + API.screenButtonHtml('') + (o.after || '') + `</div><div class="spk-meta">${who ? who + ' · ' : ''}${L.kind === 'all' ? n + ' projects' : n + ' of ' + all + ' projects'}${empty}${extraMeta ? ' · ' + extraMeta : ''}</div></div>`;
    },
    /* A project page's header, the same on every screen: "← <list>" back link, the project name (the switcher) and the view menu,
       then an optional meta line. back: {href} for a link, or {attrs} for a button the page handles. */
    projectHeadHtml(code, name, o) {
      o = o || {}; const b = o.back || {}, L = listInfo(S.list) || { name: 'My projects' };
      const crumb = b.attrs ? `<button type="button" class="spk-crumb" ${b.attrs}>← ${esc(L.name)}</button>` : `<a class="spk-crumb" href="${esc(b.href || '#')}">← ${esc(L.name)}</a>`;
      return `<div class="spk-head spk-phead">${crumb}<div class="spk-row1"><h1 class="spk-pname">${API.projectTitleHtml(code, name)}</h1>${API.screenButtonHtml(code)}${o.after || ''}</div>${o.meta ? `<div class="spk-meta">${o.meta}</div>` : ''}</div>`;
    },
    /* Before sign-in and data: the same header from what this browser tab already knows (the project's name and the list's name,
       remembered by the last screen), so going from one screen to the next draws the header at once, in the same place. */
    skeletonHtml(screen, code) {
      css(); const chip = '';   // no screen menu (2026-12-01): screens are in the top bar
      let ln = 'My projects'; try { ln = sessionStorage.getItem('spk-list-name') || ln; } catch (e) {}
      if (code) return `<div class="spk-head spk-phead"><span class="spk-crumb">← ${esc(ln)}</span><div class="spk-row1"><h1 class="spk-pname">${esc(API.cachedName(code))}</h1>${chip}</div></div>`;
      return `<div class="spk-head"><span class="spk-crumb spk-gap" aria-hidden="true"></span><div class="spk-row1"><span class="spk-title">${esc(ln)}${CHEV}</span>${chip}</div><div class="spk-meta">&nbsp;</div></div>`;
    },
    cachedName(code) { const k = String(code || '').trim().toUpperCase(); const p = proj(k); if (p) return p.name;
      try { return (JSON.parse(sessionStorage.getItem('spk-names') || '{}'))[k] || ''; } catch (e) { return ''; } },
    labelOf: projLabel,   // the project's label from CORE_Projects fields (Title, ProjectName, ClientName, ShortDescription)
    projectTitleHtml(code, name) {
      const p = proj(code);
      return `<button class="spk-ptitle" data-spk="switch" data-job="${esc(code)}" aria-haspopup="true" aria-expanded="false" aria-label="Switch project, now ${esc(name || (p && p.name) || code)}">${esc(name || (p && p.name) || code)}${CHEV}</button>`;
    },
    screenButtonHtml(code) { return ''; }   // retired 2026-12-01: the top bar's screen links (lib/selections-nav.js) replace the menu
  };
  global.SelProjects = API;
})(window);
