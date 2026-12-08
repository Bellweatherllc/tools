/**
 * Selections budget — one set of rules for the client view (Design), Sales and the Admin panel (Byron with the GM and head of sales, 2026-12-08).
 *
 * Three numbers, never mixed:
 *   1. Chosen so far: over or under on the approved selections only (each one's price against its own allowance).
 *   2. Left to spend: the whole selections allowance less what the approved selections cost, for the ones still open.
 *   3. Where you're heading: a low-to-high finish against the whole allowance, from the options gathered so far
 *      (an open selection with no priced option counts at its allowance).
 * All prices are direct cost (no markup anywhere in Selections). Money is integer cents.
 *
 * Overage fee (handling, installation, warranty): selections are one pool. Over by less than the grace %, the client pays the
 * difference dollar for dollar; from there the fee is a % of the whole overage, by band. From talkFromPct on, Sales talks it
 * through with the client. The rule is company-wide, editable in the Admin panel while it's being worked out:
 *   CORE_SelectionDesignDocs  Job '_config', Collection 'config', DocId 'overageRule', Data {graceBelowPct, bands:[{fromPct, ratePct}], talkFromPct}.
 * The client link gets it from the clientView server function (it can't read SharePoint itself).
 */
(function (global) {
  'use strict';
  const DEFAULT = { graceBelowPct: 2, bands: [{ fromPct: 2, ratePct: 20 }, { fromPct: 6, ratePct: 30 }, { fromPct: 10, ratePct: 40 }], talkFromPct: 10 };
  const DOCS = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:/lists/CORE_SelectionDesignDocs/items';
  const n = v => { if (v == null || v === '') return null; const x = Number(v); return Number.isFinite(x) ? x : null; };
  function clean(r) {
    r = r && typeof r === 'object' ? r : {};
    const bands = (Array.isArray(r.bands) ? r.bands : DEFAULT.bands).map(b => ({ fromPct: n(b && b.fromPct), ratePct: n(b && b.ratePct) }))
      .filter(b => b.fromPct != null && b.ratePct != null && b.fromPct >= 0 && b.ratePct >= 0).sort((a, b) => a.fromPct - b.fromPct);
    const g = n(r.graceBelowPct), t = n(r.talkFromPct);
    return { graceBelowPct: g != null && g >= 0 ? g : DEFAULT.graceBelowPct, bands, talkFromPct: t != null && t >= 0 ? t : null };
  }
  let RULE = clean(DEFAULT), rowId = null, loaded = false;

  /* the fee on an overage: overCents above allowCents (the whole selections allowance) */
  function fee(overCents, allowCents, rule) {
    const r = rule ? clean(rule) : RULE, over = Math.round(Number(overCents) || 0), allow = Math.round(Number(allowCents) || 0);
    if (over <= 0) return { over: Math.max(0, over), pct: 0, ratePct: 0, fee: 0, impact: Math.max(0, over), grace: false, talk: false };
    if (allow <= 0) return { over, pct: null, ratePct: null, fee: 0, impact: over, grace: false, talk: false, noAllow: true };   // no allowance to measure against: no fee worked out
    const pct = over / allow * 100;
    let ratePct = 0;
    if (pct >= r.graceBelowPct) for (const b of r.bands) if (pct >= b.fromPct) ratePct = b.ratePct;
    const f = Math.round(over * ratePct / 100);
    return { over, pct, ratePct, fee: f, impact: over + f, grace: ratePct === 0, talk: r.talkFromPct != null && pct >= r.talkFromPct };
  }
  /* rows: [{dollar, allow (cents|null), approved (bool), price (cents, the approved choice), opts ([priced option cents])}] */
  function summarize(rows) {
    const t = { allow: 0, n: 0, apprN: 0, apprAllow: 0, apprSpend: 0, apprDiff: 0, openN: 0, openAllow: 0, pricedOpenN: 0, unpricedN: 0, lo: 0, hi: 0 };
    for (const r of rows || []) {
      if (!r || !r.dollar) continue;
      const a = Math.round(Number(r.allow) || 0); t.n++; t.allow += a;
      if (r.approved && r.price != null) { const p = Math.round(Number(r.price) || 0); t.apprN++; t.apprAllow += a; t.apprSpend += p; t.apprDiff += p - a; t.lo += p - a; t.hi += p - a; continue; }
      t.openN++; t.openAllow += a;
      const ps = (r.opts || []).map(Number).filter(p => Number.isFinite(p) && p > 0).sort((x, y) => x - y);
      if (ps.length) { t.pricedOpenN++; t.lo += ps[0] - a; t.hi += ps[ps.length - 1] - a; } else t.unpricedN++;
    }
    t.left = t.allow - t.apprSpend;                // what's left to spend on the open ones, to finish at the whole allowance
    t.now = fee(t.apprDiff, t.allow);             // the fee on what's been approved so far
    t.feeLo = fee(t.lo, t.allow); t.feeHi = fee(t.hi, t.allow);
    return t;
  }
  /* "from 2%: 20% · from 6%: 30% · from 10%: 40%" */
  function bandsText(rule) { const r = rule ? clean(rule) : RULE; return r.bands.filter(b => b.ratePct > 0).map(b => `from ${b.fromPct}% over: ${b.ratePct}%`).join(' · '); }

  async function load(force) {
    const A = global.SherpaAuth; if (loaded && !force) return RULE;
    if (!A || !A.isSignedIn || !A.isSignedIn() || !A.graph) return RULE;
    try {
      const j = await A.graph(DOCS + "?$filter=fields/Job eq '_config'&$expand=fields($select=Title,Job,Collection,DocId,Data)&$top=999");
      const row = ((j && j.value) || []).find(x => x.fields && x.fields.Collection === 'config' && x.fields.DocId === 'overageRule');
      if (row) { rowId = row.id; try { RULE = clean(JSON.parse(row.fields.Data || '{}')); } catch (e) {} }
      loaded = true;
    } catch (e) { console.warn('Selections budget: could not read the overage rule, using the default', e && e.message); }
    return RULE;
  }
  async function save(rule) {
    const A = global.SherpaAuth, r = clean(rule), Data = JSON.stringify(r);
    if (!rowId) await load(true);
    if (rowId) await A.graph(DOCS + '/' + rowId + '/fields', { method: 'PATCH', body: JSON.stringify({ Data }) });
    else { const x = await A.graph(DOCS, { method: 'POST', body: JSON.stringify({ fields: { Title: 'config/overageRule', Job: '_config', Collection: 'config', DocId: 'overageRule', Data } }) }); rowId = x && x.id; }
    RULE = r; loaded = true; return RULE;
  }
  global.SelBudget = { DEFAULT: clean(DEFAULT), clean, fee, summarize, bandsText, load, save, rule: () => RULE, setRule: r => { RULE = clean(r); loaded = true; return RULE; } };
})(window);
