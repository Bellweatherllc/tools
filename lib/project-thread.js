/* lib/project-thread.js — the project message board, one conversation per project that
 * follows it through the whole sales process (Intake → Scope → Estimate → Assessors → DA →
 * Scope Outline → CA). Every post records which stage it was written from.
 *
 * Data: SharePoint list CORE_ProjectMessages on BWCore (created on first use):
 *   Title        first words of the post (SharePoint's required column)
 *   ProjectId    CORE_Projects item id (indexed)
 *   Body         plain text, multi-line
 *   AuthorName / AuthorEmail   who posted (from the Microsoft sign-in)
 *   Stage        sales step key the post came from (intake, scope, estimate, assessors, da, so, ca, board)
 *   EditedAt     set when the author edits the post
 * SharePoint is the record; the only thing kept in localStorage is when you last read each
 * project's thread, for the unread count.
 *
 * Two ways to show it:
 *   ProjectThread.mount({ stage: 'da' })                    // floating Messages button + side drawer
 *   ProjectThread.mount({ stage: 'board', container: el })  // inline (project-messages.html)
 * then, whenever the page's project changes:
 *   ProjectThread.setProject(id, name)                      // '' hides it
 * Needs SherpaAuth signed in.
 */
(function () {
  'use strict';
  const BWC = 'https://graph.microsoft.com/v1.0/sites/bellweather.sharepoint.com:/sites/BWCore:';
  const LIST = 'CORE_ProjectMessages';
  const LIST_URL = `${BWC}/lists/${LIST}`;
  const ITEMS_URL = `${LIST_URL}/items`;
  const FIELDS = 'ProjectId,Body,AuthorName,AuthorEmail,Stage,EditedAt';
  const PREFER = { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' };
  const STAGES = { intake: 'Intake', profile: 'Client Profile', scope: 'Scope Summary', first: 'First Range', contributors: 'Contributors', estimate: 'Estimate Round', results: 'Results', triage: 'Triage', number: 'Set the Number', assessors: 'Assessors', da: 'DA Writer', so: 'Scope Outline', ca: 'CA Writer', board: 'Message board', pm: 'Projects Manager', lod: 'LOD' };
  const POLL_OPEN = 20000, POLL_CLOSED = 60000;
  const PAGE = 'https://bellweatherllc.github.io/tools/project-messages.html';

  // Round Messages button, top center, 25% taller than the page's header (Byron 2026-12-14).
  const ICON = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 12a8 8 0 0 1-11.6 7.1L4 20.5l1.4-4.6A8 8 0 1 1 21 12z"/></svg>';
  function sizeFab() {
    if (!els.fab) return;
    const hd = document.querySelector('.header, header');
    const h = hd ? hd.getBoundingClientRect().height : 0;
    els.fab.style.setProperty('--pt-d', Math.round((h > 20 ? h : 45) * 1.25) + 'px');
  }
  const CSS = `
.pt-fab{position:fixed;top:4px;left:50%;transform:translateX(-50%);width:var(--pt-d,56px);height:var(--pt-d,56px);z-index:120;display:none;flex-direction:column;align-items:center;justify-content:center;gap:1px;padding:0;border-radius:50%;border:2px solid #fff;background:#263860;color:#fff;font:600 10px/1 'TT Norms Pro',-apple-system,sans-serif;box-shadow:0 6px 18px rgba(0,0,0,.35),0 2px 5px rgba(0,0,0,.2);cursor:pointer;transition:transform .12s ease,box-shadow .12s ease}
.pt-fab:hover{transform:translateX(-50%) scale(1.06);box-shadow:0 8px 22px rgba(0,0,0,.4),0 2px 6px rgba(0,0,0,.22)}
.pt-fab svg{width:44%;height:44%;display:block}
.pt-fab .pt-n{opacity:.8;font-weight:500}
.pt-fab .pt-badge{position:absolute;top:-4px;right:-6px;background:#ef4444;color:#fff;border:2px solid #fff;border-radius:11px;min-width:22px;padding:3px 5px;font-size:11px;font-weight:600;text-align:center;box-shadow:0 2px 5px rgba(0,0,0,.25)}
.pt-drawer{position:fixed;top:0;right:0;bottom:0;width:400px;max-width:100vw;z-index:130;background:#F6F2EE;box-shadow:-6px 0 24px rgba(0,0,0,.18);display:flex;flex-direction:column;transform:translateX(105%);transition:transform .2s ease;font-family:'TT Norms Pro',-apple-system,sans-serif;color:#282828}
.pt-drawer.open{transform:none}
.pt-hd{padding:14px 16px;background:#282828;color:#fff;display:flex;align-items:flex-start;justify-content:space-between;gap:10px}
.pt-hd-t{font:500 16px 'Swear Text',serif}.pt-hd-s{font-size:12px;color:#B7A9A3;margin-top:2px}
.pt-hd a{color:#B7A9A3;font-size:11.5px}
.pt-x{background:none;border:none;color:#fff;font-size:22px;line-height:1;cursor:pointer;padding:0 2px}
.pt-wrap{display:flex;flex-direction:column;min-height:0;flex:1;font-family:'TT Norms Pro',-apple-system,sans-serif;color:#282828}
.pt-inline .pt-wrap{background:#fff;border-radius:10px;box-shadow:0 1px 3px rgba(40,40,40,.07),0 4px 12px rgba(40,40,40,.05);min-height:420px;max-height:calc(100vh - 220px)}
.pt-list{flex:1;overflow-y:auto;padding:12px 16px}
.pt-empty{color:#9091A0;font-style:italic;font-size:13px;padding:24px 4px;text-align:center}
.pt-day{text-align:center;font-size:11px;color:#9091A0;letter-spacing:.05em;text-transform:uppercase;margin:12px 0 8px}
.pt-msg{display:flex;gap:10px;margin-bottom:12px}
.pt-av{flex:none;width:30px;height:30px;border-radius:50%;background:#E5E1D8;color:#263860;font-size:11.5px;font-weight:700;display:flex;align-items:center;justify-content:center}
.pt-msg.mine .pt-av{background:#263860;color:#fff}
.pt-main{flex:1;min-width:0}
.pt-meta{font-size:11.5px;color:#9091A0;display:flex;gap:6px;align-items:baseline;flex-wrap:wrap}
.pt-name{font-weight:700;color:#282828;font-size:12.5px}
.pt-stage{font-size:10.5px;padding:1px 7px;border-radius:9px;background:#EDF5F9;color:#263860}
.pt-body{font-size:13.5px;line-height:1.5;white-space:pre-wrap;overflow-wrap:anywhere;margin-top:2px}
.pt-body a{color:#263860}.pt-body .pt-at{font-weight:700;color:#263860}
.pt-acts{margin-top:2px;display:flex;gap:10px}
.pt-acts button{background:none;border:none;padding:0;font:inherit;font-size:11.5px;color:#9091A0;cursor:pointer;text-decoration:underline}
.pt-edit-ta{width:100%;min-height:60px;font:inherit;font-size:13.5px;padding:6px 8px;border:1.5px solid #263860;border-radius:6px;margin-top:4px;resize:vertical}
.pt-compose{border-top:1px solid #E5E1D8;padding:10px 12px;background:#fff;display:flex;gap:8px;align-items:flex-end}
.pt-inline .pt-compose{border-radius:0 0 10px 10px}
.pt-ta{flex:1;min-height:42px;max-height:200px;resize:vertical;font:inherit;font-size:13.5px;padding:8px 10px;border:1.5px solid #E5E1D8;border-radius:8px}
.pt-ta:focus{outline:none;border-color:#263860}
.pt-send{flex:none;padding:10px 16px;border:none;border-radius:8px;background:#263860;color:#fff;font-family:inherit;font-weight:600;font-size:13px;cursor:pointer}
.pt-send:disabled{opacity:.5;cursor:default}
.pt-err{font-size:12px;color:#b3261e;padding:6px 16px}
.pt-hint{font-size:11px;color:#9091A0;padding:0 14px 8px;background:#fff}
.pt-inline .pt-hint{border-radius:0 0 10px 10px}
`;
  const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  function bodyHtml(t) {
    return esc(t)
      .replace(/(https?:\/\/[^\s<]+[^\s<.,;:!?)\]'"])/g, '<a href="$1" target="_blank" rel="noopener">$1</a>')
      .replace(/(^|[\s(])@([A-Za-z][\w.'-]*(?: [A-Z][\w'-]*)?)/g, '$1<span class="pt-at">@$2</span>');
  }
  const initials = n => (String(n || '?').trim().split(/\s+/).map(w => w[0]).slice(0, 2).join('') || '?').toUpperCase();
  const dayKey = d => d.toDateString();
  function dayLabel(d) {
    const today = new Date(), y = new Date(); y.setDate(today.getDate() - 1);
    if (dayKey(d) === dayKey(today)) return 'Today';
    if (dayKey(d) === dayKey(y)) return 'Yesterday';
    return d.toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric', year: d.getFullYear() === today.getFullYear() ? undefined : 'numeric' });
  }
  const timeLabel = d => d.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' });

  let opts = { stage: 'board' }, projectId = '', projectName = '', messages = [], me = { name: '', email: '' };
  let els = {}, isOpen = false, pollTimer = null, loadSeq = 0, listReady = false, mounted = false;

  async function ensureList() {
    if (listReady) return;
    try { await SherpaAuth.graph(`${LIST_URL}?$select=id`); listReady = true; return; }
    catch (e) { if (e.status && e.status !== 404) throw e; }
    await SherpaAuth.graph(`${BWC}/lists`, { method: 'POST', body: JSON.stringify({
      displayName: LIST, list: { template: 'genericList' },
      columns: [
        { name: 'ProjectId', text: {}, indexed: true },
        { name: 'Body', text: { allowMultipleLines: true, linesForEditing: 6 } },
        { name: 'AuthorName', text: {} },
        { name: 'AuthorEmail', text: {} },
        { name: 'Stage', text: {} },
        { name: 'EditedAt', dateTime: { displayAs: 'default', format: 'dateTime' } },
      ],
    }) });
    listReady = true;
  }

  const seenKey = id => 'pt-seen-' + id;
  const lastSeen = id => { try { return localStorage.getItem(seenKey(id)) || ''; } catch (e) { return ''; } };
  function markSeen() {
    if (!projectId || !messages.length) return;
    try { localStorage.setItem(seenKey(projectId), messages[messages.length - 1].created); } catch (e) {}
  }
  const isMine = m => (m.email && me.email && m.email.toLowerCase() === me.email.toLowerCase());

  async function load(quiet) {
    if (!projectId) return;
    const my = ++loadSeq, pid = projectId;
    try {
      const url = `${ITEMS_URL}?$select=id,createdDateTime&$expand=fields($select=${FIELDS})&$filter=fields/ProjectId eq '${pid.replace(/'/g, "''")}'&$top=999`;
      let data;
      try { data = await SherpaAuth.graph(url, { headers: PREFER }); }
      catch (e) { if (e.status === 404) { data = { value: [] }; } else throw e; }   // list not made yet = no messages
      if (my !== loadSeq || pid !== projectId) return;
      messages = (data.value || []).map(it => {
        const f = it.fields || {};
        return { id: it.id, created: it.createdDateTime, body: f.Body || '', name: f.AuthorName || '', email: f.AuthorEmail || '', stage: f.Stage || '', edited: f.EditedAt || '' };
      }).sort((a, b) => a.created.localeCompare(b.created));
      setErr('');
      render();
    } catch (e) {
      if (my === loadSeq && !quiet) setErr('Couldn’t load messages — ' + (e.message || e));
    }
  }

  function unreadCount() {
    const seen = lastSeen(projectId);
    return messages.filter(m => !isMine(m) && m.created > seen).length;
  }
  function render() {
    if (!els.list) return;
    const visible = opts.container || isOpen;
    if (visible) markSeen();
    if (els.fab) {
      const n = unreadCount();
      els.fab.innerHTML = `${ICON}${messages.length ? `<span class="pt-n">${messages.length}</span>` : ''}${n ? `<span class="pt-badge">${n}</span>` : ''}`;
      els.fab.setAttribute('aria-label', `Project messages${messages.length ? `, ${messages.length} posts` : ''}${n ? `, ${n} new` : ''}`);
    }
    if (!messages.length) { els.list.innerHTML = '<div class="pt-empty">No messages on this project yet. Start the conversation below.</div>'; return; }
    const nearBottom = els.list.scrollHeight - els.list.scrollTop - els.list.clientHeight < 80;
    let day = '', out = '';
    for (const m of messages) {
      const d = new Date(m.created);
      if (dayKey(d) !== day) { day = dayKey(d); out += `<div class="pt-day">${esc(dayLabel(d))}</div>`; }
      const mine = isMine(m);
      out += `<div class="pt-msg${mine ? ' mine' : ''}" data-id="${esc(m.id)}">
        <div class="pt-av" aria-hidden="true">${esc(initials(m.name))}</div>
        <div class="pt-main">
          <div class="pt-meta"><span class="pt-name">${esc(m.name || m.email || 'Someone')}</span>${m.stage ? `<span class="pt-stage">${esc(STAGES[m.stage] || m.stage)}</span>` : ''}<span>${esc(timeLabel(d))}${m.edited ? ' · edited' : ''}</span></div>
          <div class="pt-body">${bodyHtml(m.body)}</div>
          ${mine ? '<div class="pt-acts"><button type="button" data-a="edit">Edit</button><button type="button" data-a="del">Delete</button></div>' : ''}
        </div></div>`;
    }
    els.list.innerHTML = out;
    if (nearBottom || !render._scrolled) { els.list.scrollTop = els.list.scrollHeight; render._scrolled = true; }
  }
  function setErr(msg) { if (els.err) { els.err.textContent = msg; els.err.style.display = msg ? '' : 'none'; } }

  async function post() {
    const text = els.ta.value.trim();
    if (!text || !projectId) return;
    els.send.disabled = true;
    const pid = projectId;
    try {
      await ensureList();
      await SherpaAuth.graph(ITEMS_URL, { method: 'POST', body: JSON.stringify({ fields: {
        Title: text.replace(/\s+/g, ' ').slice(0, 80), ProjectId: pid, Body: text,
        AuthorName: me.name, AuthorEmail: me.email, Stage: opts.stage || 'board',
      } }) });
      if (pid === projectId) { els.ta.value = ''; render._scrolled = false; await load(); }
    } catch (e) {
      setErr('Couldn’t post — ' + (e.message || e) + '. Your message is still in the box.');
    } finally { els.send.disabled = false; }
  }

  async function onAction(e) {
    const b = e.target.closest('[data-a]'); if (!b) return;
    const row = b.closest('.pt-msg'), m = messages.find(x => x.id === row.dataset.id);
    if (!m || !isMine(m)) return;
    if (b.dataset.a === 'del') {
      if (!confirm('Delete this message? This can’t be undone.')) return;
      try { await SherpaAuth.graph(`${ITEMS_URL}/${m.id}`, { method: 'DELETE', raw: true }); await load(); }
      catch (err) { setErr('Couldn’t delete — ' + (err.message || err)); }
    } else if (b.dataset.a === 'edit') {
      const bodyEl = row.querySelector('.pt-body'), acts = row.querySelector('.pt-acts');
      bodyEl.innerHTML = `<textarea class="pt-edit-ta" aria-label="Edit message">${esc(m.body)}</textarea>`;
      acts.innerHTML = '<button type="button" data-a="save">Save</button><button type="button" data-a="cancel">Cancel</button>';
      stopPoll();   // don't redraw over the edit box
      bodyEl.querySelector('textarea').focus();
    } else if (b.dataset.a === 'cancel') {
      render(); startPoll();
    } else if (b.dataset.a === 'save') {
      const text = row.querySelector('.pt-edit-ta').value.trim();
      if (!text) return;
      try {
        await SherpaAuth.graph(`${ITEMS_URL}/${m.id}/fields`, { method: 'PATCH', body: JSON.stringify({ Body: text, Title: text.replace(/\s+/g, ' ').slice(0, 80), EditedAt: new Date().toISOString() }) });
        await load();
      } catch (err) { setErr('Couldn’t save — ' + (err.message || err)); }
      startPoll();
    }
  }

  function stopPoll() { clearInterval(pollTimer); pollTimer = null; }
  function startPoll() {
    stopPoll();
    if (!projectId) return;
    pollTimer = setInterval(() => { if (!document.hidden) load(true); }, (opts.container || isOpen) ? POLL_OPEN : POLL_CLOSED);
  }

  function open(v) {
    if (!els.drawer) return;
    isOpen = v;
    els.drawer.classList.toggle('open', v);
    if (v) { render._scrolled = false; load(); setTimeout(() => els.ta.focus(), 200); }
    else render();
    startPoll();
  }

  function build() {
    if (!document.getElementById('pt-css')) { const s = document.createElement('style'); s.id = 'pt-css'; s.textContent = CSS; document.head.appendChild(s); }
    const inner = `
      <div class="pt-list" aria-live="polite"></div>
      <div class="pt-err" style="display:none"></div>
      <div class="pt-compose">
        <textarea class="pt-ta" rows="2" aria-label="Write a message" placeholder="Write a message about this project…"></textarea>
        <button type="button" class="pt-send">Post</button>
      </div>
      <div class="pt-hint">Ctrl+Enter posts · Everyone working on this project sees it, at every stage.</div>`;
    let wrap;
    if (opts.container) {
      opts.container.classList.add('pt-inline');
      opts.container.innerHTML = `<div class="pt-wrap">${inner}</div>`;
      wrap = opts.container.querySelector('.pt-wrap');
    } else {
      const fab = document.createElement('button');
      fab.type = 'button'; fab.className = 'pt-fab'; fab.setAttribute('aria-label', 'Project messages');
      document.body.appendChild(fab);
      const dr = document.createElement('aside');
      dr.className = 'pt-drawer'; dr.setAttribute('aria-label', 'Project messages');
      dr.innerHTML = `<div class="pt-hd"><div><div class="pt-hd-t">Messages</div><div class="pt-hd-s"></div><a class="pt-full" target="_blank" rel="noopener">Open full page ↗</a></div><button type="button" class="pt-x" aria-label="Close messages">×</button></div><div class="pt-wrap">${inner}</div>`;
      document.body.appendChild(dr);
      els.fab = fab; els.drawer = dr; els.sub = dr.querySelector('.pt-hd-s'); els.full = dr.querySelector('.pt-full');
      fab.addEventListener('click', () => open(true));
      sizeFab(); window.addEventListener('resize', sizeFab);
      if (document.fonts && document.fonts.ready) document.fonts.ready.then(sizeFab);
      dr.querySelector('.pt-x').addEventListener('click', () => open(false));
      document.addEventListener('keydown', e => { if (e.key === 'Escape' && isOpen) open(false); });
      wrap = dr.querySelector('.pt-wrap');
    }
    els.list = wrap.querySelector('.pt-list'); els.err = wrap.querySelector('.pt-err');
    els.ta = wrap.querySelector('.pt-ta'); els.send = wrap.querySelector('.pt-send');
    els.send.addEventListener('click', post);
    els.ta.addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); post(); } });
    els.list.addEventListener('click', onAction);
    document.addEventListener('visibilitychange', () => { if (!document.hidden && projectId) load(true); });
  }

  function mount(o) {
    opts = Object.assign({}, opts, o || {});
    if (!mounted) { build(); mounted = true; }
    whoAmI();
  }
  function whoAmI() {
    let a = null; try { a = SherpaAuth.getAccount(); } catch (e) {}   // throws before SherpaAuth.init()
    if (a) me = { name: a.name || a.username || '', email: a.username || '' };
  }
  function setProject(id, name) {
    id = id ? String(id) : '';
    if (!mounted) mount({});
    if (!me.email) whoAmI();
    const changed = id !== projectId;
    projectId = id; projectName = name || '';
    if (els.fab) { els.fab.style.display = id ? 'flex' : 'none'; if (id) sizeFab(); }
    if (els.sub) els.sub.textContent = projectName;
    if (els.full) els.full.href = PAGE + '?project=' + encodeURIComponent(id);
    if (!id) { if (isOpen) open(false); stopPoll(); messages = []; return; }
    if (changed) { messages = []; render._scrolled = false; setErr(''); if (els.ta) els.ta.value = ''; render(); load(); }
    startPoll();
  }

  function setStage(st) { opts.stage = st || opts.stage; }
  window.ProjectThread = { mount, setProject, setStage, open: () => open(true), close: () => open(false), STAGES };
})();
