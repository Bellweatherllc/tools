/**
 * Sales process nav — one bar shared by Intake & Estimating, DA Writer, Scope Outline Writer and CA Writer,
 * so a project can be walked from intake to CA writing (Byron, 2026-12-13).
 *
 *   Intake & Estimating (steps follow the Dec 11 alignment outline)                              | DA  | Design | Construction
 *   0 HubSpot Intake  1 Client & Project  2 Client Profile  3 Scope Summary  4 First Range  5 Contributors  6 Estimate Round  7 Triage  8 Set the Number | 9 DA Writer | 10 Scope Outline | 11 CA Writer
 * Step 0 (Joey 2026-12-22): the HubSpot intake. Every CORE project has been through it, so it is always checked;
 * on a project it opens Intake & Estimating's read-only record of the Confirm.
 *
 * Every link carries the open project (?project=<CORE_Projects id>). On Intake & Estimating,
 * steps 1–7 switch in place (no reload) through the page's onStep callback.
 *
 * Usage:
 *   SalesNav.mount(el, { current:'da', projectId:'12' });
 *   SalesNav.update({ projectId, current, isAdmin, isLead, done, locked });   // any subset
 *   SalesNav.doneFromFields(fields)  // green checks from a raw CORE_Projects fields object
 *
 * isLead false hides the lead steps (First Range, Contributors: admins and the project's salesperson);
 * isAdmin false hides Triage and Set the Number. Left undefined, they show. locked: { key: true } draws a step as
 * gated (required fields upstream are still blank); the page decides what a click on it shows.
 * Styles are scoped to nav.snav so a page's own .step rules can't leak in.
 */
(function (global) {
  'use strict';
  const IE = 'intake-estimating.html';
  const STEPS = [
    { key: 'start',        label: 'HubSpot Intake',   file: IE, step: 'start',        group: 'ie' },
    { key: 'intake',       label: 'Client & Project', file: IE, step: 'intake',       group: 'ie' },
    { key: 'profile',      label: 'Client Profile',   file: IE, step: 'profile',      group: 'ie' },
    { key: 'scope',        label: 'Scope Summary',    file: IE, step: 'scope',        group: 'ie' },
    { key: 'first',        label: 'First Range',      file: IE, step: 'first',        group: 'ie', lead: true },
    { key: 'contributors', label: 'Contributors',     file: IE, step: 'contributors', group: 'ie', lead: true },
    { key: 'estimate',     label: 'Estimate Round',   file: IE, step: 'estimate',     group: 'ie' },
    { key: 'triage',       label: 'Triage',           file: IE, step: 'triage',       group: 'ie', admin: true },
    { key: 'number',       label: 'Set the Number',   file: IE, step: 'number',       group: 'ie', admin: true },
    { key: 'da',        label: 'DA Writer',                file: 'da-writer.html',         group: 'da' },
    { key: 'so',        label: 'Scope Outline',            file: 'scope-outline-writer.html', group: 'so' },
    { key: 'ca',        label: 'CA Writer',                file: 'ca-writer.html',         group: 'ca' },
  ];
  const GROUPS = { ie: 'Intake & Estimating', da: 'Design Agreement', so: 'Design', ca: 'Construction' };

  const N = 'nav.snav';
  const css = `${N}{margin:0 0 18px;font-family:inherit}
${N} .snav-groups{display:grid;gap:6px;margin-bottom:10px;align-items:stretch}
${N} .snav-group{position:relative;display:flex;align-items:flex-end;min-height:2.5em;box-sizing:border-box;font-size:9.5px;line-height:1.25;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:#6c6e7a;border-bottom:2px solid #9091A0;padding:0 0 4px;min-width:0;justify-content:center;text-align:center;letter-spacing:.03em}
${N} .snav-group.wide{justify-content:flex-start;text-align:left;letter-spacing:.06em;padding:0 2px 4px}
${N} .snav-group::before,${N} .snav-group::after{content:'';position:absolute;bottom:-7px;width:2px;height:7px;background:#9091A0}
${N} .snav-group::before{left:0}${N} .snav-group::after{right:0}
${N} .snav-row{display:grid;gap:6px}
${N} .snav-step{min-width:0;display:flex;flex-direction:column;align-items:center;justify-content:flex-start;gap:4px;padding:7px 2px;text-align:center;background:#fff;border:1.5px solid #E5E1D8;border-radius:8px;text-decoration:none;font-size:11px;font-weight:600;color:#9091A0;line-height:1.2;box-sizing:border-box}
${N} .snav-step:hover{border-color:#263860;color:#263860}
${N} .snav-step.active{background:#263860;border-color:#263860;color:#fff}
${N} .snav-num{flex:none;width:20px;height:20px;border-radius:50%;border:1.5px solid currentColor;display:flex;align-items:center;justify-content:center;font-size:11px;box-sizing:border-box}
${N} .snav-step.done .snav-num{background:#2d8a5e;border-color:#2d8a5e;color:#fff}
${N} .snav-step.active.done .snav-num{border-color:#fff}
${N} .snav-label{overflow:hidden;max-width:100%;hyphens:auto;-webkit-hyphens:auto;overflow-wrap:normal;word-break:normal}
${N} .snav-step.locked{background:#F6F2EE;border-style:dashed;color:#B7A9A3}
${N} .snav-step.locked .snav-num{border-style:dashed}
@media (max-width:760px){${N} .snav-groups{display:none}${N} .snav-row{grid-template-columns:repeat(3,minmax(0,1fr))!important}}`;
  function injectCss() {
    if (document.getElementById('snav-css')) return;
    const st = document.createElement('style'); st.id = 'snav-css'; st.textContent = css;
    document.head.appendChild(st);
  }

  const state = { el: null, current: '', projectId: '', isAdmin: undefined, isLead: undefined, done: {}, locked: {}, onStep: null };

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
    el.setAttribute('aria-label', 'Sales process'); el.setAttribute('lang', 'en');   // lets long labels hyphenate (Contrib-utors), not split mid-word
    const shown = STEPS.map((s, i) => ({ ...s, n: i })).filter(s => !(s.admin && state.isAdmin === false) && !(s.lead && state.isLead === false && state.isAdmin !== true));
    // Group captions sized to the number of steps under each.
    const counts = {}; shown.forEach(s => { counts[s.group] = (counts[s.group] || 0) + 1; });
    // Each caption spans exactly its steps' width: k of N equal steps, plus the k-1 gaps between them.
    const N = shown.length;
    // v4: both rows are one grid of N equal columns, so a caption's bracket always ends exactly at its
    // last step, however long its text ("CONSTRUCTION" over one step used to stretch past CA Writer).
    const cols = `grid-template-columns:repeat(${N},minmax(0,1fr))`;
    const groups = Object.keys(GROUPS).filter(g => counts[g]).map(g => {
      const k = counts[g];
      return `<div class="snav-group${k > 1 ? ' wide' : ''}" style="grid-column:span ${k}">${esc(GROUPS[g])}</div>`;
    }).join('');
    const steps = shown.map(s => {
      const locked = !!(state.locked || {})[s.key];
      const cls = ['snav-step', s.key === state.current ? 'active' : '', state.done[s.key] ? 'done' : '', locked ? 'locked' : ''].filter(Boolean).join(' ');
      const aria = locked ? ` aria-label="${esc(s.label)} — not open yet: required fields upstream are blank"` : '';
      return `<a class="${cls}" href="${esc(href(s))}" data-key="${s.key}"${aria}${s.key === state.current ? ' aria-current="step"' : ''}><span class="snav-num">${s.n}</span><span class="snav-label">${esc(s.label)}</span></a>`;
    }).join('');
    el.innerHTML = `<div class="snav-groups" style="${cols}">${groups}</div><div class="snav-row" style="${cols}">${steps}</div>`;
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
  // Estimate Round needs the submissions list, so only Intake & Estimating can check it.
  function doneFromFields(f) {
    f = f || {};
    const stage = f.PipelineStage || 'Lead';
    const ce = json(f.ComponentEstimates, {}) || {};
    const people = new Set([...json(f.LODRequestedAssessors, []), ...json(f.RequestedRangeAssessors, [])]);
    if (f.SalesPerson) people.delete(f.SalesPerson);
    return {
      start: !!(f.ClientName || f.Title),
      intake: !!(f.ClientName && f.ClientEmail && f.Address && f.HomeValue && String(f.FirstImpression || '').trim() && f.SalesPerson),
      profile: !!(text(f.ClientProfile) && String(f.StatedBudget || '').trim()),
      scope: !!(text(f.ScopeSummary) && f.ScopeSummaryConfirmed),
      first: (ce.items || []).some(it => it.category !== 'excluded') && !!f.FirstRangeDate,
      contributors: people.size >= 3,
      triage: !!f.TriageReviewed,
      number: !!(String(f.TargetInvestmentDisplay || '').trim() && ((json(f.NumberDecision, {}) || {}).solar || {}).bodies && json(f.NumberDecision, {}).solar.bodies.some(b => b.role === 'sun' && b.name)),
      da: stage === 'DA Signed' || stage === 'CA Signed',
      so: !!text(f.ScopeOutlineText),
      ca: stage === 'CA Signed',
    };
  }

  global.SalesNav = { mount, update, doneFromFields, STEPS };
})(window);
