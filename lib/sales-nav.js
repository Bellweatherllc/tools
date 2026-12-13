/**
 * Sales process nav — one bar shared by Intake & Estimating, DA Writer, Scope Outline Writer and CA Writer,
 * so a project can be walked from intake all the way to CA writing (Byron, 2026-12-13).
 *
 *   Intake & Estimating                                          | DA Writer  | CA Writer
 *   1 Client & Project  2 Scope Summary  3 Component Range Est.  4 Request Assessors | 5 DA Writer | 6 Scope Outline | 7 CA Writer
 *
 * Every link carries the open project (?project=<CORE_Projects id>). On Intake & Estimating,
 * steps 1–4 switch in place (no reload) through the page's onStep callback.
 *
 * Usage:
 *   <nav id="salesNav"></nav>
 *   <script src="lib/sales-nav.js"></script>
 *   SalesNav.mount(document.getElementById('salesNav'), { current:'da', projectId:'12' });
 *   SalesNav.update({ projectId, current, isAdmin, done });   // any subset
 *   SalesNav.doneFromFields(fields)  // green checks from a raw CORE_Projects fields object
 *
 * isAdmin: false hides step 4 (Request Assessors is admin-only). Left undefined, it shows.
 * Styles are scoped to nav.snav so a page's own .step rules can't leak in.
 */
(function (global) {
  'use strict';
  const STEPS = [
    { key: 'intake',    label: 'Client & Project',         file: 'intake-estimating.html', step: 'intake',    group: 'ie' },
    { key: 'scope',     label: 'Scope Summary',            file: 'intake-estimating.html', step: 'scope',     group: 'ie' },
    { key: 'estimate',  label: 'Component Range Estimate', file: 'intake-estimating.html', step: 'estimate',  group: 'ie' },
    { key: 'assessors', label: 'Request Assessors',        file: 'intake-estimating.html', step: 'assessors', group: 'ie', admin: true },
    { key: 'da',        label: 'DA Writer',                file: 'da-writer.html',         group: 'da' },
    { key: 'so',        label: 'Scope Outline',            file: 'scope-outline-writer.html', group: 'so' },
    { key: 'ca',        label: 'CA Writer',                file: 'ca-writer.html',         group: 'ca' },
  ];
  const GROUPS = { ie: 'Intake & Estimating', da: 'Design Agreement', so: 'Design', ca: 'Construction' };

  const N = 'nav.snav';
  const css = `${N}{margin:0 0 18px;font-family:inherit}
${N} .snav-groups{display:flex;gap:6px;margin-bottom:4px}
${N} .snav-group{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;box-sizing:border-box;font-size:9.5px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:#9091A0;border-bottom:1.5px solid #E5E1D8;padding-bottom:3px}
${N} .snav-row{display:flex;gap:6px}
${N} .snav-step{flex:1;min-width:0;display:flex;align-items:center;gap:8px;padding:10px 12px;background:#fff;border:1.5px solid #E5E1D8;border-radius:8px;text-decoration:none;font-size:12.5px;font-weight:600;color:#9091A0;line-height:1.25;box-sizing:border-box}
${N} .snav-step:hover{border-color:#263860;color:#263860}
${N} .snav-step.active{background:#263860;border-color:#263860;color:#fff}
${N} .snav-num{flex:none;width:22px;height:22px;border-radius:50%;border:1.5px solid currentColor;display:flex;align-items:center;justify-content:center;font-size:11px;box-sizing:border-box}
${N} .snav-step.done .snav-num{background:#2d8a5e;border-color:#2d8a5e;color:#fff}
${N} .snav-step.active.done .snav-num{border-color:#fff}
${N} .snav-label{overflow:hidden;text-overflow:ellipsis}
@media (max-width:760px){${N} .snav-groups{display:none}${N} .snav-row{flex-wrap:wrap}${N} .snav-step{flex:1 1 30%}}`;
  function injectCss() {
    if (document.getElementById('snav-css')) return;
    const st = document.createElement('style'); st.id = 'snav-css'; st.textContent = css;
    document.head.appendChild(st);
  }

  const state = { el: null, current: '', projectId: '', isAdmin: undefined, done: {}, onStep: null };

  function href(s) {
    const q = new URLSearchParams();
    if (state.projectId) q.set('project', state.projectId);
    if (s.step) { q.set('mode', 'working'); q.set('step', s.step); }
    const qs = q.toString();
    return s.file + (qs ? '?' + qs : '');
  }
  function esc(v) { return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

  function render() {
    const el = state.el; if (!el) return;
    el.classList.add('snav');
    el.setAttribute('aria-label', 'Sales process');
    const shown = STEPS.map((s, i) => ({ ...s, n: i + 1 })).filter(s => !(s.admin && state.isAdmin === false));
    // Group captions sized to the number of steps under each.
    const counts = {}; shown.forEach(s => { counts[s.group] = (counts[s.group] || 0) + 1; });
    // Each caption spans exactly its steps' width: k of N equal steps, plus the k-1 gaps between them.
    const N = shown.length;
    const groups = Object.keys(GROUPS).filter(g => counts[g]).map(g => {
      const k = counts[g];
      return `<div class="snav-group" style="flex:0 0 calc((100% - ${6 * (N - 1)}px) * ${k} / ${N} + ${6 * (k - 1)}px)">${esc(GROUPS[g])}</div>`;
    }).join('');
    const steps = shown.map(s => {
      const cls = ['snav-step', s.key === state.current ? 'active' : '', state.done[s.key] ? 'done' : ''].filter(Boolean).join(' ');
      return `<a class="${cls}" href="${esc(href(s))}" data-key="${s.key}"${s.key === state.current ? ' aria-current="step"' : ''}><span class="snav-num">${s.n}</span><span class="snav-label">${esc(s.label)}</span></a>`;
    }).join('');
    el.innerHTML = `<div class="snav-groups">${groups}</div><div class="snav-row">${steps}</div>`;
    el.querySelectorAll('.snav-step').forEach(a => a.addEventListener('click', e => {
      if (e.metaKey || e.ctrlKey || e.shiftKey || e.button === 1) return; // let new-tab clicks through
      const s = STEPS.find(x => x.key === a.dataset.key);
      if (state.onStep && s && state.onStep(s.key, s) === true) e.preventDefault();
    }));
  }

  function mount(el, opts) {
    injectCss();
    state.el = el;
    Object.assign(state, opts || {});
    render();
  }
  function update(opts) {
    Object.assign(state, opts || {});
    render();
  }

  function text(html) { const d = document.createElement('div'); d.innerHTML = html || ''; return d.textContent.trim(); }
  function json(v, fb) { try { return v ? JSON.parse(v) : fb; } catch (e) { return fb; } }
  // Green checks computed from a raw CORE_Projects `fields` object, so every page shows the same marks.
  function doneFromFields(f) {
    f = f || {};
    const stage = f.PipelineStage || 'Lead';
    const ce = json(f.ComponentEstimates, {}) || {};
    return {
      intake: !!(f.ClientName && f.Address && text(f.ClientProfile)),
      scope: !!text(f.ScopeSummary),
      estimate: (ce.items || []).some(it => it.category !== 'excluded'),
      assessors: json(f.LODRequestedAssessors, []).length + json(f.RequestedRangeAssessors, []).length > 0,
      da: stage === 'DA Signed' || stage === 'CA Signed',
      so: !!text(f.ScopeOutlineText),
      ca: stage === 'CA Signed',
    };
  }

  global.SalesNav = { mount, update, doneFromFields, STEPS };
})(window);
