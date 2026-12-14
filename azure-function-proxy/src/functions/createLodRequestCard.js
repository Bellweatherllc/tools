const { app } = require('@azure/functions');

// This function is the only thing that ever sees the real Trello API key/token
// for this feature — they live in Azure Function App Settings (the same
// TRELLO_API_KEY / TRELLO_TOKEN createTrelloBoard.js already uses), never in
// the browser tool or in source control. The client sends a board name, a
// list name, a card name/description, a list of Trello usernames, and an
// optional due date; this finds that board+list by name, creates the card
// (with the due date, when given), and adds each person to the board (so
// they can actually be added to the card — Trello won't let you add a card
// member who isn't already a board member) and then to the card itself,
// server-side. The message (with its @mentions) is posted as a card comment,
// not the card description — Trello only fires "you were mentioned"
// notifications for @mentions inside a comment.
//
// Per-person creator (Intake & Estimating v22, Byron 2026-12-14): when the body carries
// userToken (that person's own Trello token, kept only in their browser — see trelloConnect.js),
// every Trello call here uses it instead of TRELLO_TOKEN, so the card is created by whoever is
// signed in. That path also requires their Microsoft sign-in (Bearer), checked against Graph.
// Without userToken it behaves exactly as before (LOD still uses the shared token).

const TENANT_ID = 'ff0e3f46-615a-4a22-8a80-4bb83d627785'; // public identifiers, same as lib/sherpa-auth.js
const CLIENT_ID = '84b37f0e-b149-4089-9bdc-fc654715db23';
function jwtClaims(t) { try { return JSON.parse(Buffer.from(t.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8')); } catch (e) { return null; } }
async function verifyCaller(request) {
  const m = (request.headers.get('authorization') || '').match(/^Bearer\s+(.+)$/i);
  if (!m) return 'Missing sign-in token';
  const c = jwtClaims(m[1].trim());
  if (!c || c.tid !== TENANT_ID || (c.appid || c.azp) !== CLIENT_ID) return 'Wrong sign-in';
  const me = await fetch('https://graph.microsoft.com/v1.0/me?$select=id', { headers: { Authorization: `Bearer ${m[1].trim()}` } });
  return me.ok ? null : 'Sign-in token rejected';
}

app.http('createLodRequestCard', {
  methods: ['POST'],
  authLevel: 'anonymous', // access is limited via CORS (Function App > CORS) to the GitHub Pages origin
  handler: async (request, context) => {
    let body;
    try {
      body = await request.json();
    } catch (e) {
      return { status: 400, jsonBody: { error: 'Invalid JSON body' } };
    }

    const boardName = (body.boardName || '').toString().trim();
    const listName = (body.listName || '').toString().trim();
    const cardName = (body.cardName || '').toString().trim().slice(0, 200);
    const description = (body.description || '').toString().slice(0, 16000);
    const usernames = Array.isArray(body.usernames)
      ? body.usernames.map(u => (u || '').toString().trim().replace(/^@/, '')).filter(Boolean).slice(0, 50)
      : [];
    const dueRaw = (body.due || '').toString().trim();
    const due = dueRaw && !isNaN(Date.parse(dueRaw)) ? dueRaw : null;
    if (!boardName) return { status: 400, jsonBody: { error: 'boardName required' } };
    if (!listName) return { status: 400, jsonBody: { error: 'listName required' } };
    if (!cardName) return { status: 400, jsonBody: { error: 'cardName required' } };

    const key = process.env.TRELLO_API_KEY;
    const userToken = (body.userToken || '').toString().trim();
    if (userToken) {
      if (!/^[A-Za-z0-9]{32,128}$/.test(userToken)) return { status: 400, jsonBody: { error: 'Bad Trello token' } };
      const denied = await verifyCaller(request).catch(() => 'Could not verify sign-in');
      if (denied) return { status: 401, jsonBody: { error: denied } };
    }
    const token = userToken || process.env.TRELLO_TOKEN;
    if (!key || !token) {
      context.error('Trello app settings missing (TRELLO_API_KEY / TRELLO_TOKEN).');
      return { status: 500, jsonBody: { error: 'Server not configured' } };
    }
    const qs = (params) => new URLSearchParams({ ...params, key, token }).toString();
    const norm = (s) => (s || '').trim().toLowerCase();

    try {
      // Find the board by exact name (case-insensitive) among boards this token
      // can see — not a fuzzy/partial search, since the two real targets (the
      // Sales Big Board, and whatever test board is in use) are known, fixed names.
      const boardsRes = await fetch(`https://api.trello.com/1/members/me/boards?${qs({ fields: 'name,id' })}`);
      if (userToken && boardsRes.status === 401) return { status: 401, jsonBody: { error: 'trello_token_invalid' } };
      if (!boardsRes.ok) throw new Error('Board lookup failed: ' + boardsRes.status);
      const boards = await boardsRes.json();
      const board = boards.find(b => norm(b.name) === norm(boardName));
      if (!board) return { status: 404, jsonBody: { error: userToken ? `Your Trello account isn't on the board "${boardName}" — ask its admin to add you` : `No board named "${boardName}" found` } };

      const listsRes = await fetch(`https://api.trello.com/1/boards/${board.id}/lists?${qs({ fields: 'name,id' })}`);
      if (!listsRes.ok) throw new Error('List lookup failed: ' + listsRes.status);
      const lists = await listsRes.json();
      const list = lists.find(l => norm(l.name) === norm(listName));
      if (!list) return { status: 404, jsonBody: { error: `No list named "${listName}" found on board "${boardName}"` } };

      // Resolve each username to a member id and make sure they're a board
      // member first — Trello rejects adding a card member who isn't already
      // on the board.
      const memberIds = [];
      const failed = [];
      for (const username of usernames) {
        try {
          const mRes = await fetch(`https://api.trello.com/1/members/${encodeURIComponent(username)}?${qs({ fields: 'id' })}`);
          if (!mRes.ok) throw new Error('unknown Trello user');
          const member = await mRes.json();
          const aRes = await fetch(`https://api.trello.com/1/boards/${board.id}/members/${member.id}?${qs({ type: 'normal' })}`, { method: 'PUT' });
          if (!aRes.ok) throw new Error('board add failed');
          memberIds.push(member.id);
        } catch (e) {
          failed.push(username);
        }
      }

      const cardParams = { idList: list.id, name: cardName };
      if (memberIds.length) cardParams.idMembers = memberIds.join(',');
      if (due) cardParams.due = due;
      const cRes = await fetch(`https://api.trello.com/1/cards?${qs(cardParams)}`, { method: 'POST' });
      if (!cRes.ok) throw new Error('Card create failed: ' + cRes.status + ' ' + await cRes.text());
      const card = await cRes.json();

      // The @mentions live in the message, so the message has to be a comment, not
      // the card description — Trello only sends "you were mentioned" notifications
      // for @mentions inside a comment, never for text sitting in the description.
      let commentPosted = true;
      if (description) {
        const cmRes = await fetch(`https://api.trello.com/1/cards/${card.id}/actions/comments?${qs({ text: description })}`, { method: 'POST' });
        if (!cmRes.ok) { commentPosted = false; context.error('Comment post failed: ' + cmRes.status + ' ' + await cmRes.text()); }
      }

      return { status: 200, jsonBody: { card: { id: card.id, url: card.url, name: card.name }, failed, commentPosted } };
    } catch (e) {
      context.error('Trello proxy failure:', e);
      return { status: 502, jsonBody: { error: e.message || 'Trello proxy failure' } };
    }
  },
});
