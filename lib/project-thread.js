/* lib/project-thread.js — the project message board, one conversation per project that
 * follows it through the whole sales process (Intake → Scope → Estimate → Assessors → DA →
 * Scope Outline → CA). Every post records which stage it was written from.
 *
 * Data: SharePoint list CORE_ProjectMessages on BWCore (created on first use):
 *   Title        first words of the post (SharePoint's required column)
 *   ProjectId    CORE_Projects item id (indexed)
 *   Body         plain text, multi-line
 *   AuthorName / AuthorEmail   who posted (from the Microsoft sign-in)
 *   Stage        sales step key the post came from — still recorded, no longer shown (Byron 2026-12-14)
 *   EditedAt     set when the author edits the post
 *   ReplyToId    id of the message this one answers (Apple-Messages-style reply), blank otherwise
 *   Files        JSON [{i: driveItem id, n: file name}] — pictures posted with the message
 * Pictures live in their own document library, CORE_MessageFiles on BWCore (created on first
 * use), one folder per project id — kept apart from CORE_SalesPictures (Byron 2026-12-14).
 * Thumbnails come from Graph; the message only keeps driveItem ids, so folder moves don't matter.
 *
 * Read / unread lives in SharePoint too, not the browser (Byron 2026-12-14) — list
 * CORE_MessageReads on BWCore (created on first use), one row per person per project:
 *   Title = reader's email (lower case) · ProjectId (indexed) · ReaderName · LastReadAt
 * Unread = other people's posts newer than your LastReadAt. The same rows give "Seen by …".
 * Nothing about messages is kept in localStorage (an old pt-seen-<id> value seeds your row once).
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
  const FILES_LIB = 'CORE_MessageFiles';
  const MAX_SIDE = 2000, MAX_BYTES = 25 * 1024 * 1024;
  const READS = 'CORE_MessageReads';
  const READS_URL = `${BWC}/lists/${READS}`;
  const PREFER = { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' };
  const STAGES = { intake: 'Intake', profile: 'Client Profile', scope: 'Scope Summary', first: 'First Range', contributors: 'Contributors', estimate: 'Estimate Round', results: 'Results', triage: 'Triage', number: 'Set the Number', assessors: 'Assessors', da: 'DA Writer', so: 'Scope Outline', ca: 'CA Writer', board: 'Message board', pm: 'Projects Manager', lod: 'LOD' };
  const POLL_OPEN = 20000, POLL_CLOSED = 60000;
  const PAGE = 'https://bellweatherllc.github.io/tools/project-messages.html';

  // Round Messages button, top center, 25% taller than the page's header (Byron 2026-12-14).
  // The Pipeline's note pencil (same glyph as its planning-note / project-note buttons), so the
  // message system reads the same if it moves into the Pipeline. White when the thread is
  // empty, gold (#d8b64f, the Pipeline's "has a note" color) once it has posts.
  const ICON = '<svg viewBox="0 0 16 16" fill="none" aria-hidden="true"><path d="M11.5 2.5l2 2L5 13H3v-2L11.5 2.5z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/><path d="M9.5 4.5l2 2" stroke="currentColor" stroke-width="1.5"/></svg>';
  function sizeFab() {
    if (!els.fab) return;
    const hd = document.querySelector('.header, header');
    const h = hd ? hd.getBoundingClientRect().height : 0;
    els.fab.style.setProperty('--pt-d', Math.round((h > 20 ? h : 45) * 1.25) + 'px');
  }
  const CSS = `
.pt-fab{position:fixed;top:4px;left:50%;transform:translateX(-50%);width:var(--pt-d,56px);height:var(--pt-d,56px);z-index:120;display:none;flex-direction:column;align-items:center;justify-content:center;gap:1px;padding:0;border-radius:50%;border:2px solid #fff;background:#263860;color:#fff;font:600 10px/1 'TT Norms Pro',-apple-system,sans-serif;box-shadow:0 6px 18px rgba(0,0,0,.35),0 2px 5px rgba(0,0,0,.2);cursor:pointer;transition:transform .12s ease,box-shadow .12s ease}
.pt-fab:hover{transform:translateX(-50%) scale(1.06);box-shadow:0 8px 22px rgba(0,0,0,.4),0 2px 6px rgba(0,0,0,.22)}
.pt-fab svg{width:42%;height:42%;display:block}
.pt-fab.has{color:#d8b64f}
.pt-fab .pt-n{color:#fff}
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
.pt-list{flex:1;overflow-y:auto;padding:12px 14px;background:#F6F2EE}
.pt-empty{color:#9091A0;font-style:italic;font-size:13px;padding:24px 4px;text-align:center}
.pt-day{text-align:center;font-size:11px;color:#9091A0;letter-spacing:.05em;text-transform:uppercase;margin:14px 0 8px}
.pt-msg{display:flex;gap:8px;margin-bottom:10px;align-items:flex-end;position:relative}
.pt-msg.cont{margin-top:-6px}
.pt-av{flex:none;width:28px;height:28px;border-radius:50%;background:#E5E1D8;color:#263860;font-size:11px;font-weight:700;display:flex;align-items:center;justify-content:center}
.pt-msg.cont .pt-av{visibility:hidden}
.pt-main{min-width:0;max-width:80%;display:flex;flex-direction:column;align-items:flex-start}
.pt-meta{font-size:11px;color:#9091A0;display:flex;gap:6px;align-items:baseline;flex-wrap:wrap;margin:0 10px 3px}
.pt-msg.cont .pt-meta{display:none}
.pt-name{font-weight:700;color:#282828;font-size:12px}
.pt-stage{font-size:10px;padding:1px 7px;border-radius:9px;background:#EDF5F9;color:#263860}
.pt-body{font-size:13.5px;line-height:1.45;white-space:pre-wrap;overflow-wrap:anywhere;padding:8px 12px;border-radius:16px 16px 16px 5px;background:#fff;box-shadow:0 1px 2px rgba(40,40,40,.08);color:#282828}
.pt-body a{color:#263860}.pt-body .pt-at{font-weight:700;color:#263860}
.pt-msg.mine{flex-direction:row-reverse}
.pt-msg.mine .pt-av{display:none}
.pt-msg.mine .pt-main{align-items:flex-end;margin-left:auto}
.pt-msg.mine .pt-meta .pt-name{display:none}
.pt-msg.mine .pt-body{background:#263860;color:#fff;border-radius:16px 16px 5px 16px}
.pt-msg.mine .pt-body a,.pt-msg.mine .pt-body .pt-at{color:#fff;text-decoration:underline}
.pt-quote{display:block;max-width:100%;text-align:left;font:inherit;font-size:12px;line-height:1.35;color:#5d5f6b;background:rgba(255,255,255,.55);border:1px dashed #cfc8bb;border-radius:12px;padding:5px 10px;margin:0 0 3px;cursor:pointer;white-space:normal}
.pt-qt{overflow:hidden;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}
.pt-quote b{color:#282828;font-weight:600}
.pt-quote:hover{background:#fff}
.pt-quote.gone{cursor:default;font-style:italic}
.pt-foot{display:flex;gap:10px;align-items:center;margin:3px 10px 0;min-height:15px;font-size:11px;color:#9091A0}
.pt-acts{display:flex;gap:10px;opacity:0;transition:opacity .1s}
.pt-msg:hover .pt-acts,.pt-msg:focus-within .pt-acts,.pt-acts.on{opacity:1}
.pt-ask{color:#b3261e;font-weight:600}
.pt-acts button.pt-yes{background:#b3261e;color:#fff;border-radius:10px;padding:2px 10px;font-weight:600}
.pt-acts button.pt-yes:hover{color:#fff;text-decoration:none;background:#8f1d17}
.pt-msg.pt-del-ask .pt-body{opacity:.55;outline:2px solid #b3261e;outline-offset:1px}
@media (hover:none){.pt-acts{opacity:1}}
.pt-acts button,.pt-replies{background:none;border:none;padding:0;font:inherit;font-size:11px;color:#6c6e7a;cursor:pointer}
.pt-acts button:hover,.pt-replies:hover{color:#263860;text-decoration:underline}
.pt-replies{color:#263860;font-weight:600}
.pt-seen{font-size:11px;color:#9091A0;text-align:right;margin:-4px 4px 10px}
.pt-seen.theirs{text-align:left;margin-left:40px}
.pt-msg.flash .pt-body{animation:ptflash 1.4s ease}
@keyframes ptflash{0%,40%{box-shadow:0 0 0 3px #d8b64f}100%{box-shadow:0 1px 2px rgba(40,40,40,.08)}}
.pt-pics{display:flex;flex-wrap:wrap;gap:4px;margin:2px 0;max-width:260px}
.pt-msg.mine .pt-pics{justify-content:flex-end}
.pt-pic{width:124px;height:124px;border-radius:12px;background:#E5E1D8 center/cover no-repeat;border:none;padding:0;cursor:zoom-in;box-shadow:0 1px 2px rgba(40,40,40,.12)}
.pt-pics.one{max-width:240px}.pt-pics.one .pt-pic{width:240px;height:180px}
.pt-pic.gone{cursor:default;display:flex;align-items:center;justify-content:center;font-size:11px;color:#9091A0;text-align:center;padding:6px}
.pt-tray{display:none;gap:6px;flex-wrap:wrap;padding:8px 12px 0;background:#fff;border-top:1px solid #E5E1D8}
.pt-tray.on{display:flex}
.pt-tray .pt-tp{position:relative;width:56px;height:56px;border-radius:8px;background:#E5E1D8 center/cover no-repeat}
.pt-tray .pt-tp button{position:absolute;top:-6px;right:-6px;width:20px;height:20px;border-radius:50%;border:2px solid #fff;background:#282828;color:#fff;font-size:12px;line-height:1;cursor:pointer;padding:0}
.pt-tray.on + .pt-compose{border-top:none}
.pt-clip{flex:none;width:38px;height:38px;border-radius:8px;border:1.5px solid #E5E1D8;background:#fff;color:#263860;cursor:pointer;display:flex;align-items:center;justify-content:center;padding:0}
.pt-clip:hover{border-color:#263860}
.pt-clip svg{width:18px;height:18px}
.pt-wrap.pt-drop .pt-compose,.pt-wrap.pt-drop .pt-tray{background:#EDF5F9}
.pt-wrap.pt-drop .pt-ta{border-color:#263860;border-style:dashed}
.pt-lb{position:fixed;inset:0;z-index:200;background:rgba(20,20,20,.88);display:flex;align-items:center;justify-content:center}
.pt-lb img{max-width:92vw;max-height:86vh;border-radius:6px;box-shadow:0 10px 40px rgba(0,0,0,.5);background:#333}
.pt-lb button{position:absolute;background:rgba(255,255,255,.12);color:#fff;border:none;border-radius:50%;width:44px;height:44px;font-size:22px;cursor:pointer}
.pt-lb button:hover{background:rgba(255,255,255,.25)}
.pt-lb .pt-lbx{top:16px;right:16px}.pt-lb .pt-lbp{left:16px;top:50%}.pt-lb .pt-lbn{right:16px;top:50%}
.pt-lb .pt-lbc{position:absolute;bottom:16px;left:0;right:0;text-align:center;color:#ddd;font-size:12px}
.pt-lb .pt-lbc a{color:#fff;margin-left:10px}
.pt-replybar{display:none;align-items:center;gap:8px;padding:7px 12px;background:#EDF5F9;border-top:1px solid #E5E1D8;font-size:12px;color:#263860}
.pt-replybar.on{display:flex}
.pt-replybar span{flex:1;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.pt-replybar button{background:none;border:none;font-size:17px;line-height:1;color:#263860;cursor:pointer;padding:0 2px}
/* List look — .pt-look-rows on the wrapper; Chat (bubbles) is the default. Each person picks with the Chat / List switch. */
.pt-look-rows .pt-msg.mine .pt-pics{justify-content:flex-start}
.pt-lk{display:inline-flex;border:1px solid rgba(255,255,255,.25);border-radius:14px;overflow:hidden;flex:none;align-self:center}
.pt-lk button{background:none;border:none;color:#B7A9A3;font:600 11px 'TT Norms Pro',-apple-system,sans-serif;padding:4px 10px;cursor:pointer}
.pt-lk button[aria-pressed="true"]{background:#fff;color:#282828}
.pt-inline .pt-lkbar{display:flex;justify-content:flex-end;padding:8px 12px 0;background:#F6F2EE;border-radius:10px 10px 0 0}
.pt-inline .pt-lk{border-color:#E5E1D8}
.pt-inline .pt-lk button{color:#6c6e7a}
.pt-inline .pt-lk button[aria-pressed="true"]{background:#263860;color:#fff}
.pt-hd-r{display:flex;align-items:center;gap:12px}
.pt-look-rows .pt-msg,.pt-look-rows .pt-msg.mine{flex-direction:row;align-items:flex-start}
.pt-look-rows .pt-msg.mine .pt-av{display:flex;background:#263860;color:#fff}
.pt-look-rows .pt-main,.pt-look-rows .pt-msg.mine .pt-main{max-width:none;flex:1;align-items:stretch;margin:0}
.pt-look-rows .pt-meta{margin:0 0 1px}.pt-look-rows .pt-msg.mine .pt-meta .pt-name{display:inline}
.pt-look-rows .pt-body,.pt-look-rows .pt-msg.mine .pt-body{background:none;box-shadow:none;padding:0;border-radius:0;color:#282828}
.pt-look-rows .pt-msg.mine .pt-body a,.pt-look-rows .pt-msg.mine .pt-body .pt-at{color:#263860;text-decoration:none}
.pt-look-rows .pt-foot{margin:2px 0 0}.pt-look-rows .pt-quote{border-style:solid;border-width:0 0 0 3px;border-radius:0 6px 6px 0;background:#F6F2EE}
.pt-look-rows .pt-seen{text-align:left;margin-left:36px}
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
  let look = 'chat', lookLoaded = false;
  let pending = [], filesDrive = '', thumbs = {}, posting = false;
  let replyTo = '', hasReplyCol = null, hasFilesCol = null, reads = [], myRead = null, readsReady = false, readSaving = false;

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
        { name: 'ReplyToId', text: {} },
        { name: 'Files', text: { allowMultipleLines: true, linesForEditing: 3 } },
      ],
    }) });
    listReady = true; hasReplyCol = true; hasFilesCol = true;
  }
  // The ReplyToId column, added to a list made before replies existed. Selecting a column
  // that isn't there can fail the whole read, so we check first.
  // Same for Files (pictures). One columns read covers both.
  async function checkCols() {
    if (hasReplyCol !== null && hasFilesCol !== null) return;
    let names;
    try { const d = await SherpaAuth.graph(`${LIST_URL}/columns?$select=name`); names = (d.value || []).map(c => c.name); listReady = true; }
    catch (e) { if (e.status === 404) return; throw e; }
    hasReplyCol = names.includes('ReplyToId'); hasFilesCol = names.includes('Files');
    if (!hasReplyCol) {
      try { await SherpaAuth.graph(`${LIST_URL}/columns`, { method: 'POST', body: JSON.stringify({ name: 'ReplyToId', text: {} }) }); hasReplyCol = true; }
      catch (e) { hasReplyCol = false; }   // can't add it — replies post as plain messages
    }
    if (!hasFilesCol) {
      try { await SherpaAuth.graph(`${LIST_URL}/columns`, { method: 'POST', body: JSON.stringify({ name: 'Files', text: { allowMultipleLines: true, linesForEditing: 3 } }) }); hasFilesCol = true; }
      catch (e) { hasFilesCol = false; }
    }
  }
  async function checkReplyCol() { await checkCols(); return !!hasReplyCol; }

  // ── Chat / List look: each person's choice, saved in CORE_ToolSettings (Title "MessagesLook:<email>",
  // Data {"look":"chat"|"list"}). localStorage only paints the last choice before SharePoint answers.
  const SETTINGS_URL = `${BWC}/lists/CORE_ToolSettings`;
  const lookKey = () => 'MessagesLook:' + lc(me.email);
  let lookItemId = '';
  function applyLook(v) {
    look = v === 'list' ? 'list' : 'chat';
    if (els.wrap) els.wrap.classList.toggle('pt-look-rows', look === 'list');
    document.querySelectorAll('.pt-lk button').forEach(b => b.setAttribute('aria-pressed', b.dataset.look === look ? 'true' : 'false'));
  }
  async function loadLook() {
    if (lookLoaded || !me.email) return;
    lookLoaded = true;
    try { const c = localStorage.getItem('pt-look'); if (c) applyLook(c); } catch (e) {}
    try {
      const d = await SherpaAuth.graph(`${SETTINGS_URL}/items?$select=id&$expand=fields($select=Title,Data)&$top=500`);
      const it = (d.value || []).find(x => lc((x.fields || {}).Title) === lc(lookKey()));
      if (it) { lookItemId = it.id; let j = {}; try { j = JSON.parse(it.fields.Data || '{}'); } catch (e) {} applyLook(j.look); try { localStorage.setItem('pt-look', look); } catch (e) {} }
    } catch (e) { /* no settings list yet — Chat */ }
  }
  async function saveLook(v) {
    applyLook(v);
    try { localStorage.setItem('pt-look', look); } catch (e) {}
    if (!me.email) return;
    const data = JSON.stringify({ look, savedAt: new Date().toISOString() });
    try {
      if (lookItemId) { await SherpaAuth.graph(`${SETTINGS_URL}/items/${lookItemId}/fields`, { method: 'PATCH', body: JSON.stringify({ Data: data }) }); return; }
      try { await SherpaAuth.graph(`${SETTINGS_URL}?$select=id`); }
      catch (e) {
        if (e.status !== 404) throw e;
        await SherpaAuth.graph(`${BWC}/lists`, { method: 'POST', body: JSON.stringify({ displayName: 'CORE_ToolSettings', list: { template: 'genericList' }, columns: [{ name: 'Data', text: { allowMultipleLines: true, linesForEditing: 10 } }] }) });
      }
      const r = await SherpaAuth.graph(`${SETTINGS_URL}/items`, { method: 'POST', body: JSON.stringify({ fields: { Title: lookKey(), Data: data } }) });
      lookItemId = r.id;
    } catch (e) { setErr('Couldn’t save your view choice — ' + (e.message || e)); }
  }
  const LOOK_SWITCH = '<div class="pt-lk" role="group" aria-label="Message view"><button type="button" data-look="list" aria-pressed="false">List</button><button type="button" data-look="chat" aria-pressed="true">Chat</button></div>';

  // ── Pictures: CORE_MessageFiles library ──
  async function filesDriveId() {
    if (filesDrive) return filesDrive;
    const url = `${BWC}/lists/${FILES_LIB}/drive?$select=id`;
    try { filesDrive = (await SherpaAuth.graph(url)).id; return filesDrive; }
    catch (e) { if (e.status && e.status !== 404) throw e; }
    await SherpaAuth.graph(`${BWC}/lists`, { method: 'POST', body: JSON.stringify({ displayName: FILES_LIB, list: { template: 'documentLibrary' } }) });
    for (let a = 0; ; a++) {   // the new library's drive can take a moment to answer
      try { filesDrive = (await SherpaAuth.graph(url)).id; return filesDrive; }
      catch (e) { if (a >= 4) throw e; await new Promise(r => setTimeout(r, 700 * (a + 1))); }
    }
  }
  const cleanName = n => String(n || 'picture').replace(/[\\/:*?"<>|#%]+/g, '-').replace(/^[\s.]+|[\s.]+$/g, '').slice(0, 120) || 'picture';
  // Phone photos are big; shrink anything over 2000px on its long side to a JPEG first.
  function shrink(file) {
    return new Promise(resolve => {
      if (!/^image\/(jpeg|png|webp|heic|heif)$/i.test(file.type)) return resolve(file);
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(url);
        const k = Math.min(1, MAX_SIDE / Math.max(img.naturalWidth, img.naturalHeight));
        if (k >= 1 && file.size < 1.5 * 1024 * 1024) return resolve(file);
        const c = document.createElement('canvas');
        c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        c.toBlob(b => {
          if (!b) return resolve(file);
          const name = cleanName(file.name).replace(/\.[^.]+$/, '') + '.jpg';
          resolve(new File([b], name, { type: 'image/jpeg' }));
        }, 'image/jpeg', 0.85);
      };
      img.onerror = () => { URL.revokeObjectURL(url); resolve(file); };
      img.src = url;
    });
  }
  async function uploadOne(pid, file) {
    const drive = await filesDriveId();
    const f = await shrink(file);
    if (f.size > MAX_BYTES) throw new Error(`${file.name} is over 25 MB`);
    const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\..*$/, '');
    const path = encodeURIComponent(pid) + '/' + encodeURIComponent(stamp + ' ' + cleanName(f.name));
    const it = await SherpaAuth.graph(`https://graph.microsoft.com/v1.0/drives/${drive}/root:/${path}:/content?@microsoft.graph.conflictBehavior=rename`,
      { method: 'PUT', body: f, headers: { 'Content-Type': f.type || 'application/octet-stream' } });
    return { i: it.id, n: f.name };
  }
  async function deleteFiles(list) {
    if (!list || !list.length) return;
    try { const drive = await filesDriveId(); for (const f of list) { try { await SherpaAuth.graph(`https://graph.microsoft.com/v1.0/drives/${drive}/items/${f.i}`, { method: 'DELETE', raw: true }); } catch (e) {} } } catch (e) {}
  }
  async function thumbUrl(id) {
    if (thumbs[id] !== undefined) return thumbs[id];
    thumbs[id] = null;
    try {
      const drive = await filesDriveId();
      const t = await SherpaAuth.graph(`https://graph.microsoft.com/v1.0/drives/${drive}/items/${id}/thumbnails?select=large`);
      const x = t && t.value && t.value[0] && t.value[0].large;
      thumbs[id] = x && x.url ? x.url : '';
    } catch (e) { thumbs[id] = e.status === 404 ? 'gone' : ''; }
    return thumbs[id];
  }
  function fillThumbs() {
    els.list.querySelectorAll('.pt-pic[data-f]').forEach(async b => {
      const id = b.dataset.f, u = await thumbUrl(id);
      if (u === 'gone') { b.classList.add('gone'); b.textContent = 'Picture removed'; b.removeAttribute('data-f'); }
      else if (u) b.style.backgroundImage = `url("${u}")`;
    });
  }
  // Full size: the file's own bytes through Graph, shown in an overlay with ← → between a post's pictures.
  async function lightbox(files, idx) {
    let lb = document.querySelector('.pt-lb');
    if (!lb) {
      lb = document.createElement('div'); lb.className = 'pt-lb'; lb.setAttribute('role', 'dialog'); lb.setAttribute('aria-label', 'Picture');
      lb.innerHTML = '<img alt=""><button type="button" class="pt-lbx" aria-label="Close">×</button><button type="button" class="pt-lbp" aria-label="Previous picture">‹</button><button type="button" class="pt-lbn" aria-label="Next picture">›</button><div class="pt-lbc"></div>';
      document.body.appendChild(lb);
      lb.addEventListener('click', e => { if (e.target === lb || e.target.classList.contains('pt-lbx')) closeLb(); });
      lb.querySelector('.pt-lbp').addEventListener('click', () => lb._go(-1));
      lb.querySelector('.pt-lbn').addEventListener('click', () => lb._go(1));
    }
    const show = async i => {
      lb._i = (i + files.length) % files.length;
      const f = files[lb._i], img = lb.querySelector('img');
      lb.querySelector('.pt-lbp').style.display = lb.querySelector('.pt-lbn').style.display = files.length > 1 ? '' : 'none';
      lb.querySelector('.pt-lbc').innerHTML = `${esc(f.n)}${files.length > 1 ? ` · ${lb._i + 1} of ${files.length}` : ''}`;
      img.alt = f.n; img.src = thumbs[f.i] && thumbs[f.i] !== 'gone' ? thumbs[f.i] : '';
      try {
        const drive = await filesDriveId();
        const r = await SherpaAuth.graph(`https://graph.microsoft.com/v1.0/drives/${drive}/items/${f.i}/content`, { raw: true });
        const blob = await r.blob();
        if (lb._i === files.indexOf(f) && document.body.contains(lb)) { if (lb._url) URL.revokeObjectURL(lb._url); lb._url = URL.createObjectURL(blob); img.src = lb._url; }
      } catch (e) { /* the large thumbnail stays */ }
    };
    lb._go = d => show(lb._i + d);
    lb.style.display = 'flex';
    show(idx);
  }
  function closeLb() { const lb = document.querySelector('.pt-lb'); if (lb) { lb.style.display = 'none'; if (lb._url) { URL.revokeObjectURL(lb._url); lb._url = ''; } } }
  function lbOpen() { const lb = document.querySelector('.pt-lb'); return lb && lb.style.display !== 'none'; }
  // Pictures waiting in the box before Post
  function addPending(list) {
    const imgs = Array.from(list || []).filter(f => /^image\//.test(f.type));
    if (!imgs.length) return false;
    for (const f of imgs) { if (pending.length >= 10) { setErr('Up to 10 pictures per message.'); break; } pending.push({ file: f, url: URL.createObjectURL(f) }); }
    renderTray();
    return true;
  }
  function renderTray() {
    if (!els.tray) return;
    els.tray.innerHTML = pending.map((p, i) => `<div class="pt-tp" style="background-image:url('${p.url}')"><button type="button" data-rm="${i}" aria-label="Remove picture">×</button></div>`).join('');
    els.tray.classList.toggle('on', pending.length > 0);
  }
  function clearPending() { pending.forEach(p => URL.revokeObjectURL(p.url)); pending = []; renderTray(); }

  // ── Read / unread, in SharePoint (CORE_MessageReads) ──
  const lc = s => String(s || '').toLowerCase();
  async function ensureReads() {
    if (readsReady) return;
    try { await SherpaAuth.graph(`${READS_URL}?$select=id`); readsReady = true; return; }
    catch (e) { if (e.status && e.status !== 404) throw e; }
    await SherpaAuth.graph(`${BWC}/lists`, { method: 'POST', body: JSON.stringify({
      displayName: READS, list: { template: 'genericList' },
      columns: [
        { name: 'ProjectId', text: {}, indexed: true },
        { name: 'ReaderName', text: {} },
        { name: 'LastReadAt', dateTime: { displayAs: 'default', format: 'dateTime' } },
      ],
    }) });
    readsReady = true;
  }
  async function loadReads(pid) {
    try {
      const d = await SherpaAuth.graph(`${READS_URL}/items?$select=id&$expand=fields($select=Title,ProjectId,ReaderName,LastReadAt)&$filter=fields/ProjectId eq '${pid.replace(/'/g, "''")}'&$top=999`, { headers: PREFER });
      readsReady = true;
      return (d.value || []).map(it => ({ id: it.id, email: lc(it.fields.Title), name: it.fields.ReaderName || '', at: it.fields.LastReadAt || '' }));
    } catch (e) { if (e.status === 404) return []; throw e; }
  }
  function legacySeen(pid) {   // the old browser-only value, used once to seed your row
    try { const v = localStorage.getItem('pt-seen-' + pid) || ''; if (v) localStorage.removeItem('pt-seen-' + pid); return v; } catch (e) { return ''; }
  }
  // Your read time updates on screen at once; the SharePoint write follows, one at a time,
  // always catching up to the newest time asked for.
  let savedAt = '', pendingAt = '';
  async function saveRead(at) {
    if (!projectId || !me.email) return;
    pendingAt = at;
    if (readSaving) return;
    readSaving = true; const pid = projectId;
    try {
      while (pendingAt && pendingAt !== savedAt && pid === projectId) {
        const want = pendingAt;
        if (myRead && myRead.id) {
          await SherpaAuth.graph(`${READS_URL}/items/${myRead.id}/fields`, { method: 'PATCH', body: JSON.stringify({ LastReadAt: want, ReaderName: me.name }) });
        } else {
          await ensureReads();
          const r = await SherpaAuth.graph(`${READS_URL}/items`, { method: 'POST', body: JSON.stringify({ fields: { Title: lc(me.email), ProjectId: pid, ReaderName: me.name, LastReadAt: want } }) });
          if (pid === projectId) {
            if (myRead) myRead.id = r.id; else myRead = { id: r.id, email: lc(me.email), name: me.name, at: want };
            if (!reads.includes(myRead)) reads.push(myRead);
          }
        }
        savedAt = want;
      }
    } catch (e) { /* tried again the next time the thread is read */ savedAt = ''; }
    finally { readSaving = false; }
  }
  function setMyRead(at) {
    if (!me.email) return;
    if (!myRead) myRead = { id: '', email: lc(me.email), name: me.name, at: '' };
    if (myRead.at && new Date(myRead.at) >= new Date(at)) return;
    myRead.at = at;
    saveRead(at);
  }
  function markSeen() {
    if (!projectId || !messages.length) return;
    setMyRead(messages[messages.length - 1].created);
  }

  const isMine = m => (m.email && me.email && m.email.toLowerCase() === me.email.toLowerCase());

  async function load(quiet) {
    if (!projectId) return;
    const my = ++loadSeq, pid = projectId;
    try {
      await checkCols().catch(() => {});
      const url = `${ITEMS_URL}?$select=id,createdDateTime&$expand=fields($select=${FIELDS}${hasReplyCol ? ',ReplyToId' : ''}${hasFilesCol ? ',Files' : ''})&$filter=fields/ProjectId eq '${pid.replace(/'/g, "''")}'&$top=999`;
      let data;
      try { data = await SherpaAuth.graph(url, { headers: PREFER }); }
      catch (e) { if (e.status === 404) { data = { value: [] }; } else throw e; }   // list not made yet = no messages
      const rd = await loadReads(pid).catch(() => null);
      if (my !== loadSeq || pid !== projectId) return;
      if (rd) {
        const mine = rd.find(r => r.email === lc(me.email)) || null;
        // keep a newer local read time (a write still in flight) over what SharePoint returned
        if (mine && myRead && myRead.at && (!mine.at || new Date(myRead.at) > new Date(mine.at))) mine.at = myRead.at;
        if (mine) savedAt = savedAt || mine.at;
        reads = rd; myRead = mine || (myRead && !myRead.id ? myRead : null);
        if (!myRead && me.email) { const old = legacySeen(pid); if (old) setMyRead(old); }
      }
      messages = (data.value || []).map(it => {
        const f = it.fields || {};
        return { id: it.id, created: it.createdDateTime, body: f.Body || '', name: f.AuthorName || '', email: f.AuthorEmail || '', stage: f.Stage || '', edited: f.EditedAt || '', replyTo: f.ReplyToId || '', files: parseFiles(f.Files) };
      }).sort((a, b) => a.created.localeCompare(b.created));
      setErr('');
      render();
    } catch (e) {
      if (my === loadSeq && !quiet) setErr('Couldn’t load messages — ' + (e.message || e));
    }
  }

  function parseFiles(v) { try { const a = JSON.parse(v || '[]'); return Array.isArray(a) ? a.filter(x => x && x.i) : []; } catch (e) { return []; } }
  const snippet = m => m.body ? m.body.replace(/\s+/g, ' ') : (m.files.length ? (m.files.length === 1 ? 'Picture' : m.files.length + ' pictures') : '');
  function unreadCount() {
    const seen = myRead && myRead.at ? new Date(myRead.at) : null;
    return messages.filter(m => !isMine(m) && (!seen || new Date(m.created) > seen)).length;
  }
  function render() {
    if (!els.list) return;
    const visible = opts.container || isOpen;
    if (visible) markSeen();
    if (els.fab) {
      const n = unreadCount();
      els.fab.classList.toggle('has', messages.length > 0);
      els.fab.innerHTML = `${ICON}${messages.length ? `<span class="pt-n">${messages.length}</span>` : ''}${n ? `<span class="pt-badge">${n}</span>` : ''}`;
      els.fab.setAttribute('aria-label', `Project messages${messages.length ? `, ${messages.length} posts` : ''}${n ? `, ${n} new` : ''}`);
    }
    if (!messages.length) { els.list.innerHTML = '<div class="pt-empty">No messages on this project yet. Start the conversation below.</div>'; return; }
    const nearBottom = els.list.scrollHeight - els.list.scrollTop - els.list.clientHeight < 80;
    let day = '', out = '', prev = null;
    const byId = {}; messages.forEach(m => { byId[m.id] = m; });
    const replyCount = {}; messages.forEach(m => { if (m.replyTo) replyCount[m.replyTo] = (replyCount[m.replyTo] || 0) + 1; });
    for (const m of messages) {
      const d = new Date(m.created);
      const newDay = dayKey(d) !== day;
      if (newDay) { day = dayKey(d); out += `<div class="pt-day">${esc(dayLabel(d))}</div>`; }
      const mine = isMine(m);
      // a run of posts by one person within 5 minutes shows the name/time once (Messages-style)
      const cont = !newDay && prev && lc(prev.email) === lc(m.email) && !m.replyTo && (d - new Date(prev.created)) < 300000;
      const q = m.replyTo ? byId[m.replyTo] : null;
      const quote = m.replyTo ? (q
        ? `<button type="button" class="pt-quote" data-a="goto" data-to="${esc(q.id)}" aria-label="Go to the message this replies to"><span class="pt-qt"><b>${esc(isMine(q) ? 'You' : (q.name || 'Someone'))}:</b> ${esc(snippet(q).slice(0, 160))}</span></button>`
        : '<div class="pt-quote gone">Replying to a deleted message</div>') : '';
      const rc = replyCount[m.id] || 0;
      out += `<div class="pt-msg${mine ? ' mine' : ''}${cont ? ' cont' : ''}" data-id="${esc(m.id)}">
        <div class="pt-av" aria-hidden="true">${esc(initials(m.name))}</div>
        <div class="pt-main">
          <div class="pt-meta"><span class="pt-name">${esc(m.name || m.email || 'Someone')}</span><span>${esc(timeLabel(d))}${m.edited ? ' · edited' : ''}</span></div>
          ${quote}
          ${m.files.length ? `<div class="pt-pics${m.files.length === 1 ? ' one' : ''}">${m.files.map((f, i) => `<button type="button" class="pt-pic" data-a="pic" data-i="${i}" data-f="${esc(f.i)}" aria-label="Open picture ${esc(f.n)}"></button>`).join('')}</div>` : ''}
          ${m.body || !m.files.length ? `<div class="pt-body">${bodyHtml(m.body)}</div>` : ''}
          <div class="pt-foot">${rc ? `<button type="button" class="pt-replies" data-a="replies">${rc} ${rc === 1 ? 'reply' : 'replies'}</button>` : ''}<span class="pt-acts"><button type="button" data-a="reply">Reply</button>${mine ? '<button type="button" data-a="edit">Edit</button><button type="button" data-a="del">Delete</button>' : ''}</span></div>
        </div></div>`;
      prev = m;
    }
    // "Seen by" under the newest post: everyone (but its author) whose LastReadAt has reached it
    const last = messages[messages.length - 1];
    const seenBy = reads.filter(r => r.at && r.email !== lc(last.email) && new Date(r.at) >= new Date(last.created))
      .map(r => r.email === lc(me.email) ? '' : (r.name || r.email)).filter(Boolean);
    if (seenBy.length) out += `<div class="pt-seen${isMine(last) ? '' : ' theirs'}">Seen by ${esc(seenBy.join(', '))}</div>`;
    els.list.innerHTML = out;
    fillThumbs();
    if (nearBottom || !render._scrolled) { els.list.scrollTop = els.list.scrollHeight; render._scrolled = true; }
  }
  function setErr(msg) { if (els.err) { els.err.textContent = msg; els.err.style.display = msg ? '' : 'none'; } }

  async function post() {
    const text = els.ta.value.trim();
    if ((!text && !pending.length) || !projectId || posting) return;
    posting = true; els.send.disabled = true;
    const pid = projectId, sendLabel = els.send.textContent;
    let uploaded = [];
    try {
      await ensureList();
      await checkCols().catch(() => {});
      if (pending.length) {
        if (!hasFilesCol) throw new Error('the message list has no Files column for pictures');
        for (let k = 0; k < pending.length; k++) {
          els.send.textContent = pending.length > 1 ? `Uploading ${k + 1}/${pending.length}…` : 'Uploading…';
          uploaded.push(await uploadOne(pid, pending[k].file));
        }
        els.send.textContent = 'Posting…';
      }
      const title = text ? text.replace(/\s+/g, ' ').slice(0, 80) : (uploaded.length === 1 ? 'Picture' : uploaded.length + ' pictures');
      const fields = { Title: title, ProjectId: pid, Body: text,
        AuthorName: me.name, AuthorEmail: me.email, Stage: opts.stage || 'board' };
      if (replyTo && hasReplyCol) fields.ReplyToId = replyTo;
      if (uploaded.length) fields.Files = JSON.stringify(uploaded);
      await SherpaAuth.graph(ITEMS_URL, { method: 'POST', body: JSON.stringify({ fields }) });
      uploaded = [];
      if (pid === projectId) { els.ta.value = ''; clearPending(); setReply(''); render._scrolled = false; await load(); }
    } catch (e) {
      deleteFiles(uploaded);   // pictures sent before the message failed — don't leave them orphaned
      setErr('Couldn’t post — ' + (e.message || e) + '. Your message is still in the box.');
    } finally { posting = false; els.send.disabled = false; els.send.textContent = sendLabel; }
  }

  async function onAction(e) {
    const b = e.target.closest('[data-a]'); if (!b) return;
    const row = b.closest('.pt-msg'), m = row && messages.find(x => x.id === row.dataset.id);
    if (!m) return;
    if (b.dataset.a === 'reply') { setReply(m.id); return; }
    if (b.dataset.a === 'pic') { lightbox(m.files, +b.dataset.i || 0); return; }
    if (b.dataset.a === 'goto') { flashTo(b.dataset.to); return; }
    if (b.dataset.a === 'replies') { const r = messages.find(x => x.replyTo === m.id); if (r) flashTo(r.id); return; }
    if (!isMine(m)) return;
    if (b.dataset.a === 'del') {
      // confirm right under the message, not with a browser pop-up (Byron 2026-12-14)
      const acts = row.querySelector('.pt-acts');
      row.classList.add('pt-del-ask'); acts.classList.add('on');
      acts.innerHTML = '<span class="pt-ask">Delete this message?</span><button type="button" class="pt-yes" data-a="delyes">Delete</button><button type="button" data-a="cancel">Keep</button>';
      stopPoll();   // don't redraw over the question
      acts.querySelector('.pt-yes').focus();
    } else if (b.dataset.a === 'delyes') {
      b.disabled = true; b.textContent = 'Deleting…';
      try { await SherpaAuth.graph(`${ITEMS_URL}/${m.id}`, { method: 'DELETE', raw: true }); deleteFiles(m.files); if (replyTo === m.id) setReply(''); await load(); }
      catch (err) { setErr('Couldn’t delete — ' + (err.message || err)); render(); }
      startPoll();
    } else if (b.dataset.a === 'edit') {
      let bodyEl = row.querySelector('.pt-body'); const acts = row.querySelector('.pt-acts');
      if (!bodyEl) { bodyEl = document.createElement('div'); bodyEl.className = 'pt-body'; acts.closest('.pt-foot').before(bodyEl); }
      bodyEl.innerHTML = `<textarea class="pt-edit-ta" aria-label="Edit message">${esc(m.body)}</textarea>`;
      acts.classList.add('on');
      acts.innerHTML = '<button type="button" data-a="save">Save</button><button type="button" data-a="cancel">Cancel</button>';
      stopPoll();   // don't redraw over the edit box
      bodyEl.querySelector('textarea').focus();
    } else if (b.dataset.a === 'cancel') {
      render(); startPoll();
    } else if (b.dataset.a === 'save') {
      const text = row.querySelector('.pt-edit-ta').value.trim();
      if (!text && !m.files.length) return;
      try {
        const title = text ? text.replace(/\s+/g, ' ').slice(0, 80) : (m.files.length === 1 ? 'Picture' : m.files.length + ' pictures');
        await SherpaAuth.graph(`${ITEMS_URL}/${m.id}/fields`, { method: 'PATCH', body: JSON.stringify({ Body: text, Title: title, EditedAt: new Date().toISOString() }) });
        await load();
      } catch (err) { setErr('Couldn’t save — ' + (err.message || err)); }
      startPoll();
    }
  }

  function setReply(id) {
    replyTo = id || '';
    if (!els.replybar) return;
    const m = messages.find(x => x.id === replyTo);
    if (!m) { replyTo = ''; els.replybar.classList.remove('on'); return; }
    els.replybar.querySelector('span').innerHTML = `Replying to <b>${esc(isMine(m) ? 'yourself' : (m.name || 'Someone'))}</b>: ${esc(snippet(m).slice(0, 120))}`;
    els.replybar.classList.add('on');
    els.ta.focus();
  }
  function flashTo(id) {
    const row = els.list.querySelector(`.pt-msg[data-id="${window.CSS && window.CSS.escape ? window.CSS.escape(id) : id}"]`);
    if (!row) return;
    row.scrollIntoView({ behavior: 'smooth', block: 'center' });
    row.classList.remove('flash'); void row.offsetWidth; row.classList.add('flash');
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
      ${opts.container ? `<div class="pt-lkbar">${LOOK_SWITCH}</div>` : ''}
      <div class="pt-list" aria-live="polite"></div>
      <div class="pt-err" style="display:none"></div>
      <div class="pt-replybar"><span></span><button type="button" class="pt-replyx" aria-label="Cancel reply">×</button></div>
      <div class="pt-tray" aria-label="Pictures to post"></div>
      <div class="pt-compose">
        <button type="button" class="pt-clip" aria-label="Add pictures"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21.4 11.1l-8.9 8.9a5.5 5.5 0 0 1-7.8-7.8l8.9-8.9a3.7 3.7 0 0 1 5.2 5.2l-8.9 8.9a1.8 1.8 0 0 1-2.6-2.6l8.2-8.2"/></svg></button>
        <input type="file" class="pt-file" accept="image/*" multiple hidden>
        <textarea class="pt-ta" rows="2" aria-label="Write a message" placeholder="Write a message about this project…"></textarea>
        <button type="button" class="pt-send">Post</button>
      </div>
      <div class="pt-hint">Ctrl+Enter posts · Drop or paste pictures · Reply under any message (or double-click it) · Everyone on this project sees it.</div>`;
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
      dr.innerHTML = `<div class="pt-hd"><div><div class="pt-hd-t">Messages</div><div class="pt-hd-s"></div><a class="pt-full" target="_blank" rel="noopener">Open full page ↗</a></div><div class="pt-hd-r">${LOOK_SWITCH}<button type="button" class="pt-x" aria-label="Close messages">×</button></div></div><div class="pt-wrap">${inner}</div>`;
      document.body.appendChild(dr);
      els.fab = fab; els.drawer = dr; els.sub = dr.querySelector('.pt-hd-s'); els.full = dr.querySelector('.pt-full');
      fab.addEventListener('click', () => open(true));
      sizeFab(); window.addEventListener('resize', sizeFab);
      if (document.fonts && document.fonts.ready) document.fonts.ready.then(sizeFab);
      dr.querySelector('.pt-x').addEventListener('click', () => open(false));
      document.addEventListener('keydown', e => {
        if (e.key !== 'Escape' || !isOpen) return;
        if (lbOpen()) return;
        if (els.list.querySelector('.pt-del-ask')) { render(); startPoll(); return; }
        open(false);
      });
      wrap = dr.querySelector('.pt-wrap');
    }
    els.list = wrap.querySelector('.pt-list'); els.err = wrap.querySelector('.pt-err');
    els.ta = wrap.querySelector('.pt-ta'); els.send = wrap.querySelector('.pt-send');
    els.replybar = wrap.querySelector('.pt-replybar');
    els.tray = wrap.querySelector('.pt-tray');
    const fileIn = wrap.querySelector('.pt-file');
    wrap.querySelector('.pt-clip').addEventListener('click', () => fileIn.click());
    fileIn.addEventListener('change', () => { addPending(fileIn.files); fileIn.value = ''; els.ta.focus(); });
    els.tray.addEventListener('click', e => { const b = e.target.closest('[data-rm]'); if (!b) return; const p = pending.splice(+b.dataset.rm, 1)[0]; if (p) URL.revokeObjectURL(p.url); renderTray(); });
    els.ta.addEventListener('paste', e => { const fs = e.clipboardData && e.clipboardData.files; if (fs && fs.length && addPending(fs)) e.preventDefault(); });
    let dragN = 0;
    wrap.addEventListener('dragenter', e => { if (e.dataTransfer && [...e.dataTransfer.types].includes('Files')) { dragN++; wrap.classList.add('pt-drop'); e.preventDefault(); } });
    wrap.addEventListener('dragover', e => { if (e.dataTransfer && [...e.dataTransfer.types].includes('Files')) e.preventDefault(); });
    wrap.addEventListener('dragleave', () => { if (--dragN <= 0) { dragN = 0; wrap.classList.remove('pt-drop'); } });
    wrap.addEventListener('drop', e => { dragN = 0; wrap.classList.remove('pt-drop'); if (e.dataTransfer && e.dataTransfer.files.length) { e.preventDefault(); addPending(e.dataTransfer.files); els.ta.focus(); } });
    document.addEventListener('keydown', e => {
      if (!lbOpen()) return;
      if (e.key === 'Escape') { e.preventDefault(); e.stopImmediatePropagation(); closeLb(); }
      else if (e.key === 'ArrowLeft') document.querySelector('.pt-lb')._go(-1);
      else if (e.key === 'ArrowRight') document.querySelector('.pt-lb')._go(1);
    }, true);
    els.replybar.querySelector('.pt-replyx').addEventListener('click', () => setReply(''));
    els.list.addEventListener('dblclick', e => { const row = e.target.closest('.pt-msg'); if (row && e.target.closest('.pt-body')) setReply(row.dataset.id); });
    els.wrap = wrap;
    (els.drawer || wrap).querySelectorAll('.pt-lk button').forEach(b => b.addEventListener('click', () => saveLook(b.dataset.look)));
    applyLook(look);
    els.send.addEventListener('click', post);
    els.ta.addEventListener('keydown', e => {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); post(); }
      else if (e.key === 'Escape' && replyTo) { e.stopPropagation(); setReply(''); }
    });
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
    if (a) { me = { name: a.name || a.username || '', email: a.username || '' }; loadLook(); }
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
    if (!id) { if (isOpen) open(false); stopPoll(); messages = []; reads = []; myRead = null; savedAt = pendingAt = ''; setReply(''); return; }
    if (changed) { messages = []; reads = []; myRead = null; savedAt = pendingAt = ''; setReply(''); clearPending(); closeLb(); render._scrolled = false; setErr(''); if (els.ta) els.ta.value = ''; render(); load(); }
    startPoll();
  }

  function setStage(st) { opts.stage = st || opts.stage; }
  window.ProjectThread = { mount, setProject, setStage, open: () => open(true), close: () => open(false), STAGES };
})();
