/**
 * Selections screen navigation — the navy top bar of Sales, Design, LC, Warehouse and Field Mechanic (tools/selections/*.html).
 *
 * Byron, 2026-12-01: the screens are reached from the top bar, not from a menu beside the project name:
 *   SALES  DESIGN  LC  WAREHOUSE  FM
 * The current screen is marked; the others open on the same project (?job=<code>), or on their own start page when no project
 * is open. Replaces the "<X> View ▾" screen menu and the Warehouse / Field "← Back" button.
 *
 * Markup: first in the top bar's right side (.bwtb-right), before the version, status and ? :
 *   <nav class="bwtb-nav" data-screen="design" aria-label="Screens"></nav>
 * The left side keeps the mark, "Selections" and the signed-in name (Byron, 2026-12-01).
 * The current project, read when a link is clicked: window.SelNav.job() if the page sets it, else window.__backJob(),
 * else ?job= in the address, else #job-<code> (Sales). No sign-in or data needed: the links draw at once.
 */
(function (global) {
  'use strict';
  const SCREENS = [['sales', 'Sales', 'sales.html'], ['design', 'Design', 'design.html'], ['lc', 'LC', 'lc-portal.html'],
    ['warehouse', 'Warehouse', 'warehouse.html', 'Warehouse, on a tablet'], ['fm', 'FM', 'field-view.html', 'Field Mechanic, on a phone']];
  const css = `.bwtb-right:has(.bwtb-nav){align-self:stretch}
.bwtb-nav{display:flex;align-items:stretch;align-self:stretch;gap:26px;min-width:0;margin-right:10px;overflow-x:auto;scrollbar-width:none}
.bwtb-nav::-webkit-scrollbar{display:none}
.bwtb-nav a,.bwtb-nav span{display:flex;align-items:center;padding:0 1px;font:600 12px/1 'TT Norms Pro',-apple-system,BlinkMacSystemFont,sans-serif;letter-spacing:1.6px;text-transform:uppercase;white-space:nowrap;color:rgba(255,255,255,.62);text-decoration:none;box-shadow:inset 0 -3px 0 transparent;flex:none}
.bwtb-nav a:hover{color:#fff;box-shadow:inset 0 -3px 0 rgba(255,255,255,.28)}
.bwtb-nav a:focus-visible{outline:2px solid #fff;outline-offset:-4px}
.bwtb-nav .on{color:#fff;box-shadow:inset 0 -3px 0 #fff}
@media (max-width:1100px){.bwtb-nav{gap:20px}.bwtb:has(.bwtb-nav) .bwtb-conn{display:none}}
@media (max-width:640px){.bwtb-nav{gap:15px;margin-right:4px}.bwtb-nav a,.bwtb-nav span{font-size:11px;letter-spacing:1px}.bwtb:has(.bwtb-nav) .bwtb-left>div[style]{display:none}}
@media (max-width:480px){.bwtb:has(.bwtb-nav) .bwtb-logo{display:none}.bwtb-nav{gap:13px}.bwtb-nav a,.bwtb-nav span{letter-spacing:.7px}}`;   /* left: mark, Selections, your name; right: screens, version, status, ? (Byron, 2026-12-01). Phones keep the screens: the words and then the mark give way */
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  function curJob() {
    try { const f = global.SelNav && global.SelNav.job; const j = typeof f === 'function' ? f() : ''; if (j) return String(j); } catch (e) {}
    try { const j = global.__backJob && global.__backJob(); if (j) return String(j); } catch (e) {}
    const q = new URLSearchParams(location.search).get('job'); if (q) return q;
    const m = /^#job-(.+)$/.exec(location.hash); return m ? decodeURIComponent(m[1]) : '';
  }
  function href(k) { const s = SCREENS.find(x => x[0] === k); if (!s) return '#'; const j = curJob(); return s[2] + (j ? '?job=' + encodeURIComponent(j) : ''); }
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
  }
  /* the project is read at the moment of the click (and on press, so a middle-click or a new-tab click carries it too) */
  const fix = e => { const a = e.target.closest && e.target.closest('a[data-nav]'); if (a) a.href = href(a.dataset.nav); };
  document.addEventListener('pointerdown', fix, true); document.addEventListener('click', fix, true); document.addEventListener('focusin', fix, true);
  global.SelNav = Object.assign(global.SelNav || {}, { SCREENS, mount, href, job: (global.SelNav && global.SelNav.job) || null });
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount); else mount();
})(window);
