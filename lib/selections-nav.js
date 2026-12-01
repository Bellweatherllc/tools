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
 * Who else is signed in: the Pipeline's presence list, CORE_Presence (Title = full name, Mode, LastBeat). Every 30 seconds this
 * page writes your LastBeat (a new row: Mode 'viewing', as the Pipeline does; never changes another tool's Mode) and shows a pill for
 * each other person seen in the last 90 seconds, on the Pipeline or any Selections screen. Visibility only. Only on the live site
 * (or when window.__selPresence is set, for tests), so previews and demos never write.
 */
(function (global) {
  'use strict';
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
      + PEERS.map(p => `<span class="bwtb-pill" data-tip="${esc(p)}" data-tip-d="Also signed in to CORE">${esc(first(p))}</span>`).join('');
    box.querySelectorAll('.bwtb-pill').forEach(x => x.remove()); box.insertAdjacentHTML('beforeend', html);
  }
  const PRES = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:/lists/CORE_Presence/items';
  const BEAT_MS = 30000, STALE_MS = 90000;
  let presId = null, busy = false;
  const presenceOn = () => global.__selPresence === true || location.hostname === 'bellweatherllc.github.io';
  async function tick() {
    const A = global.SherpaAuth; if (busy || !presenceOn() || !A || !A.isSignedIn || !A.isSignedIn() || !A.graph) return;
    if (document.querySelector('header.bwtb') == null) return;
    const acct = A.getAccount && A.getAccount(), me = String((acct && (acct.name || acct.username)) || '').trim(); if (!me) return;
    busy = true;
    try {
      const j = await A.graph(PRES + '?$expand=fields($select=Title,Mode,LastBeat)&$top=999'), items = (j && j.value) || [], cut = Date.now() - STALE_MS;
      PEERS = [...new Set(items.map(i => i.fields || {}).filter(f => f.Title && f.Title !== me && f.LastBeat && Date.parse(f.LastBeat) >= cut).map(f => String(f.Title)))].sort();
      renderPeople();
      const now = new Date().toISOString();
      if (!presId) { const mine = items.find(i => ((i.fields || {}).Title || '') === me); if (mine) presId = mine.id; }
      if (presId) await A.graph(PRES + '/' + presId + '/fields', { method: 'PATCH', body: JSON.stringify({ LastBeat: now }) });
      else { const r = await A.graph(PRES, { method: 'POST', body: JSON.stringify({ fields: { Title: me, Mode: 'viewing', LastBeat: now } }) }); presId = r && r.id; }
    } catch (e) { console.warn('Selections presence:', e && e.message); }
    finally { busy = false; }
  }

  function mount() {
    if (!document.getElementById('selNavCss')) { const st = document.createElement('style'); st.id = 'selNavCss'; st.textContent = css; document.head.appendChild(st); }
    /* inside the phone frame (field-phone.html) the other screens open full size, not inside the phone */
    let shell = false; try { shell = window.parent !== window && window.parent.document.documentElement.hasAttribute('data-phone-shell'); } catch (e) {}
    document.querySelectorAll('nav.bwtb-nav[data-screen]').forEach(n => {
      const cur = n.dataset.screen;
      n.innerHTML = SCREENS.map(([k, l, f, tip]) => k === cur ? `<span class="on" aria-current="page"${tip ? ` data-tip="${esc(tip)}"` : ''}>${esc(l)}</span>`
        : `<a href="${esc(f)}" data-nav="${k}"${shell ? ' target="_top"' : ''}${tip ? ` data-tip="${esc(tip)}"` : ''}>${esc(l)}</a>`).join('');
      const on = n.querySelector('.on'); if (on && n.scrollWidth > n.clientWidth) n.scrollLeft = Math.max(0, on.offsetLeft - n.offsetLeft - 24);
    });
    const src = document.getElementById('bwtbSub');
    if (src && !src.__selObs) { src.__selObs = new MutationObserver(renderPeople); src.__selObs.observe(src, { childList: true, characterData: true, subtree: true }); }
    renderPeople();
    setTimeout(tick, 2500); setInterval(tick, BEAT_MS);
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') tick(); });
  }
  /* the project is read at the moment of the click (and on press, so a middle-click or a new-tab click carries it too) */
  const fix = e => { const a = e.target.closest && e.target.closest('a[data-nav]'); if (a) a.href = href(a.dataset.nav); };
  document.addEventListener('pointerdown', fix, true); document.addEventListener('click', fix, true); document.addEventListener('focusin', fix, true);
  global.SelNav = Object.assign(global.SelNav || {}, { SCREENS, mount, href, tick, job: (global.SelNav && global.SelNav.job) || null });
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
})(window);
