/* lib/scope-ai.js — "Ask Claude" under a rich-text scope editor.
 *
 * Adds a prompt box below a contenteditable editor. The person types (or pastes notes into)
 * an instruction; Claude returns the whole field revised; the page shows it as a preview with
 * Use this / Try again / Discard. "Use this" puts it in the editor and fires the editor's own
 * input event, so the page's normal autosave writes it — and Undo puts the old text back the
 * same way. The editor stays fully hand-editable throughout.
 *
 * Calls go through the scopeAssist Azure Function (the Anthropic key lives in its App
 * Settings, never here), with the person's own Microsoft token (SherpaAuth) so only
 * Bellweather accounts get answers. apiCall() is the one place that knows the endpoint.
 *
 * Usage:
 *   ScopeAI.attach(editorEl, {
 *     field: 'ScopeSummary',            // CORE_Projects column, tells Claude what kind of text it is
 *     label: 'Scope Summary',
 *     getKey: () => currentProj && currentProj.id,      // a result for another project is never applied
 *     getContext: () => ({ client, project, address, reference: { label, html } }),
 *     sanitize: sanitizeRichHtml,       // the page's sanitizer (defaults to window.sanitizeRichHtml)
 *   });
 *   ScopeAI.autoAttach('.scope-rt-edit', el => ({ field, label }));   // for editors rendered later
 */
(function () {
  'use strict';
  const PROXY_URL = 'https://bellweather-core-proxy-g3etccfth8cad9fd.westus3-01.azurewebsites.net/api/scopeAssist';

  let tokenFn = null;   // a page with its own MSAL (Projects Manager) passes its getToken via configure()
  function configure(o) { if (o && o.getToken) tokenFn = o.getToken; }
  async function apiCall(payload) {
    if (!tokenFn && (!window.SherpaAuth || !SherpaAuth.isSignedIn())) throw new Error('Sign in with Microsoft first.');
    let tok; try { tok = await (tokenFn ? tokenFn() : SherpaAuth.getToken()); } catch (e) { throw new Error('Your sign-in expired. Sign in again.'); }
    const res = await fetch(PROXY_URL, { method: 'POST', headers: { 'Content-Type': 'application/json', Authorization: 'Bearer ' + tok }, body: JSON.stringify(payload) });
    let j = null; try { j = await res.json(); } catch (e) {}
    if (!res.ok || (j && j.error)) throw new Error((j && (j.message || j.error)) || ('Claude service error ' + res.status));
    return j;
  }

  const CSS = `
.sai{margin-top:8px;border:1px solid #d9d3c7;border-radius:8px;background:#faf8f4;padding:8px 10px;font-size:13px}
.sai-row{display:flex;gap:8px;align-items:flex-start}
.sai-prompt{flex:1;min-height:38px;max-height:220px;resize:vertical;font:inherit;font-size:13px;padding:7px 9px;border:1px solid #d9d3c7;border-radius:6px;background:#fff;color:#282828}
.sai-prompt:focus{outline:none;border-color:#263860}
.sai-go{flex:none;font:inherit;font-size:13px;font-weight:600;padding:8px 12px;border-radius:6px;border:1px solid #263860;background:#263860;color:#fff;cursor:pointer;white-space:nowrap}
.sai-go:disabled{opacity:.55;cursor:default}
.sai-hint{margin-top:4px;font-size:11.5px;color:#8a8478}
.sai-status{margin-top:6px;font-size:12.5px;color:#6b665c}
.sai-status.err{color:#b3261e}
.sai-preview{margin-top:8px;border:1px solid #263860;border-radius:8px;background:#fff;overflow:hidden}
.sai-sum{padding:7px 10px;background:#eef1f7;color:#263860;font-size:12.5px;font-weight:600}
.sai-body{padding:8px 12px;max-height:360px;overflow:auto;line-height:1.5;color:#282828}
.sai-body p{margin:0 0 6px}.sai-body ul,.sai-body ol{margin:0 0 6px;padding-left:22px}
.sai-actions{display:flex;gap:8px;padding:8px 10px;border-top:1px solid #e5e1d8;flex-wrap:wrap}
.sai-btn{font:inherit;font-size:12.5px;padding:6px 11px;border-radius:6px;border:1px solid #d9d3c7;background:#fff;color:#282828;cursor:pointer}
.sai-btn.pri{background:#263860;border-color:#263860;color:#fff;font-weight:600}
.sai-undo{margin-top:6px;font-size:12.5px;color:#6b665c;display:flex;gap:8px;align-items:center}
.sai-link{font:inherit;font-size:12.5px;background:none;border:none;color:#263860;text-decoration:underline;cursor:pointer;padding:0}
`;
  function injectCss() {
    if (document.getElementById('scope-ai-css')) return;
    const s = document.createElement('style'); s.id = 'scope-ai-css'; s.textContent = CSS; document.head.appendChild(s);
  }
  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

  // Claude's HTML is parsed in an inert <template> first (nothing in it runs or loads), dropping
  // elements whose text isn't content and every on* attribute, before the page's own sanitizer.
  function preClean(html) {
    const t = document.createElement('template');
    t.innerHTML = html || '';
    t.content.querySelectorAll('script,style,noscript,template,iframe,object,embed,svg,math,head,title,link,meta').forEach(n => n.remove());
    t.content.querySelectorAll('*').forEach(el => Array.from(el.attributes).forEach(a => { if (/^on/i.test(a.name) || a.name === 'src' || a.name === 'href') el.removeAttribute(a.name); }));
    return t.innerHTML;
  }
  function attach(editor, opts) {
    if (!editor || editor._scopeAI) return editor && editor._scopeAI;
    opts = opts || {};
    injectCss();
    const sanitize = h => (opts.sanitize || window.sanitizeRichHtml || (x => x))(preClean(h));
    const key = () => (opts.getKey ? String(opts.getKey() || '') : '');
    const label = opts.label || 'this';

    const box = document.createElement('div');
    box.className = 'sai';
    box.innerHTML = `
      <div class="sai-row">
        <textarea class="sai-prompt" rows="2" aria-label="Instruction for Claude" placeholder="Ask Claude to change the ${esc(label)}: “turn these notes into a bulleted scope by room”, “tighten the kitchen section”, “add a powder room refresh”. You can paste notes in here too."></textarea>
        <button type="button" class="sai-go">Ask Claude</button>
      </div>
      <div class="sai-hint">Claude shows its version first; nothing changes until you choose Use this. Ctrl+Enter sends.</div>
      <div class="sai-status" hidden></div>
      <div class="sai-preview" hidden>
        <div class="sai-sum"></div>
        <div class="sai-body"></div>
        <div class="sai-actions">
          <button type="button" class="sai-btn pri" data-a="use">Use this</button>
          <button type="button" class="sai-btn" data-a="again">Try again</button>
          <button type="button" class="sai-btn" data-a="discard">Discard</button>
        </div>
      </div>
      <div class="sai-undo" hidden><span>Claude’s version is in the editor — keep editing by hand, or</span><button type="button" class="sai-link" data-a="undo">Undo</button></div>`;
    editor.insertAdjacentElement('afterend', box);
    const $ = s => box.querySelector(s);
    const prompt = $('.sai-prompt'), go = $('.sai-go'), status = $('.sai-status'), preview = $('.sai-preview'), undoRow = $('.sai-undo');
    let pending = null;   // { key, html, before }
    let undo = null;      // { key, html }
    let busy = false, seq = 0;

    function setStatus(msg, err) { status.hidden = !msg; status.textContent = msg || ''; status.classList.toggle('err', !!err); }
    function clearPreview() { pending = null; preview.hidden = true; }
    function setEditor(html) {
      editor.innerHTML = html;
      editor.dispatchEvent(new Event('input', { bubbles: true }));   // the page's own autosave picks it up
    }
    // Hide the bar whenever the editor is read-only (locked fields).
    function syncVisible() { box.style.display = editor.isContentEditable ? '' : 'none'; }
    new MutationObserver(syncVisible).observe(editor, { attributes: true, attributeFilter: ['contenteditable'] });
    syncVisible();

    async function ask() {
      const instruction = prompt.value.trim();
      if (!instruction) { prompt.focus(); setStatus('Type what you want Claude to change.', true); return; }
      if (busy) return;
      const k = key(), before = editor.innerHTML, my = ++seq;
      busy = true; go.disabled = true; go.textContent = 'Working…';
      clearPreview(); setStatus('Claude is revising the ' + label + '… usually 10–40 seconds.');
      try {
        const ctx = opts.getContext ? (opts.getContext() || {}) : {};
        const r = await apiCall({ field: opts.field || '', label: opts.label || '', instruction, html: sanitize(before), context: ctx });
        if (my !== seq) return;
        if (k !== key()) { setStatus('You switched projects while Claude worked, so its answer was set aside.', true); return; }
        pending = { key: k, html: sanitize(r.html || ''), before };
        $('.sai-sum').textContent = r.summary || 'Claude’s version:';
        $('.sai-body').innerHTML = pending.html || '<i>(empty)</i>';
        preview.hidden = false;
        setStatus(editor.innerHTML !== before ? 'The text changed while Claude worked — Use this replaces it, including your newest edits.' : '');
      } catch (e) {
        if (my === seq) setStatus('Claude couldn’t do that — ' + (e.message || e), true);
      } finally {
        if (my === seq) { busy = false; go.disabled = false; go.textContent = 'Ask Claude'; }
      }
    }

    go.addEventListener('click', ask);
    prompt.addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); ask(); } });
    box.addEventListener('click', e => {
      const a = e.target.closest('[data-a]'); if (!a) return;
      if (a.dataset.a === 'use') {
        if (!pending) return;
        if (pending.key !== key()) { clearPreview(); setStatus('That answer was for another project, so it was set aside.', true); return; }
        undo = { key: pending.key, html: editor.innerHTML };
        setEditor(pending.html);
        clearPreview(); setStatus(''); prompt.value = '';
        undoRow.hidden = false;
      } else if (a.dataset.a === 'again') {
        ask();
      } else if (a.dataset.a === 'discard') {
        clearPreview(); setStatus('');
      } else if (a.dataset.a === 'undo') {
        if (undo && undo.key === key()) setEditor(undo.html);
        undo = null; undoRow.hidden = true;
      }
    });

    const api = {
      // Call when the page loads a different project into the editor.
      reset() { seq++; busy = false; go.disabled = false; go.textContent = 'Ask Claude'; clearPreview(); setStatus(''); undo = null; undoRow.hidden = true; prompt.value = ''; syncVisible(); },
      el: box,
    };
    editor._scopeAI = api;
    return api;
  }

  // Attach to every matching editor now and as the page renders new ones (Projects Manager's detail panel).
  function autoAttach(selector, optsFor) {
    const scan = root => (root.querySelectorAll ? root.querySelectorAll(selector) : []).forEach(el => { if (!el._scopeAI) attach(el, optsFor ? optsFor(el) : {}); });
    scan(document);
    new MutationObserver(muts => muts.forEach(m => m.addedNodes.forEach(n => { if (n.nodeType === 1) { if (n.matches && n.matches(selector)) { if (!n._scopeAI) attach(n, optsFor ? optsFor(n) : {}); } else scan(n); } })))
      .observe(document.body, { childList: true, subtree: true });
  }

  window.ScopeAI = { attach, autoAttach, configure, apiCall, PROXY_URL };
})();
