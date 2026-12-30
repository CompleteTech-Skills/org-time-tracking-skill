// After the app has finished loading (~20 s), click "See more" if needed, set TEAMS_P (or window.__PARAMS), and paste this script.
// Review window.__CH_CANDIDATES, set window.__TEAMS_SELECTED to the chosen IDs, then start collection in the background:
//   window.collectSelectedTeamsChats().then(result => { window.__CH = result; }, error => { window.__cherror = String(error); });
// Poll window.__chdone until true, then inspect window.__CH or window.__cherror. Nothing here is org- or date-specific.
var TEAMS_P = Object.assign({
  START: '',              // REQUIRED: inclusive start date, YYYY-MM-DD, interpreted as local midnight in the browser's zone
  SCROLL_PAUSE_MS: 900, MAX_SCROLL_STEPS: 300, STABLE_STEPS: 3,
  CLICK_WAIT_MS: 3500,              // wait after an explicitly selected chat row is opened
  MAX_TEXT: 700,                    // chars kept per message
  ME_MARK: 'ChatMyMessage',         // class marker on my own messages
  ME_LABEL: 'ME',                   // author label written for my messages (map to your name in the config)
  SKIP_ROWS: '^(Copilot|Quick views|Mentions|Drafts|Favorites|Chats|Teams and channels|See all your teams|Communities|Join communities|See more|See less)',
}, window.__PARAMS || {});
if (!TEAMS_P.START) throw new Error('Set START (YYYY-MM-DD) in TEAMS_P or window.__PARAMS before running');
window.__STARTMS = new Date(TEAMS_P.START + 'T00:00:00').getTime();

window.__grab = async function () {
  const vp = document.querySelector('[data-tid="message-pane-list-viewport"]'); if (!vp) return null;
  let stable = 0, lastCount = -1;
  for (let i = 0; i < TEAMS_P.MAX_SCROLL_STEPS; i++) {
    vp.scrollTop = 0; await new Promise(r => setTimeout(r, TEAMS_P.SCROLL_PAUSE_MS));
    const mids = [...vp.querySelectorAll('[data-mid]')].map(e => +e.getAttribute('data-mid')).filter(x => x > 1e12);
    if (mids.length && Math.min(...mids) < window.__STARTMS) break;       // reached before the start date
    if (mids.length === lastCount) { if (++stable >= TEAMS_P.STABLE_STEPS) break; } else { stable = 0; lastCount = mids.length; }
  }
  const out = []; let author = '';
  vp.querySelectorAll('[data-tid="chat-pane-item"]').forEach(it => {
    const m = it.querySelector('[data-tid="chat-pane-message"]'); const mid = +(m?.getAttribute('data-mid') || 0);
    const me = it.innerHTML.slice(0, 2500).includes(TEAMS_P.ME_MARK);
    const a = it.querySelector('[data-tid="message-author-name"]')?.innerText.trim();
    if (a) author = a;                                                      // later messages by the same author omit the name
    if (!(mid > 1e12)) return;
    out.push({ mid, author: me ? TEAMS_P.ME_LABEL : (a || author), text: (m.innerText || '').replace(/\s+/g, ' ').trim().slice(0, TEAMS_P.MAX_TEXT) });
  });
  return out;
};

window.__CH = []; window.__chdone = false; window.__chstatus = '';
const __skipTeamsRows = new RegExp(TEAMS_P.SKIP_ROWS);
const __teamsLeaves = () => [...document.querySelectorAll('[role="treeitem"]')]
  .filter(e => !e.querySelector('[role="treeitem"]') && !__skipTeamsRows.test(e.innerText.trim()));

// This first pass reads row labels only. It never opens a chat or inspects the message pane.
const __teamsCandidateNodes = __teamsLeaves();
window.__CH_CANDIDATES = __teamsCandidateNodes.map((el, i) => ({
  id: 'chat-' + i,
  label: el.innerText.replace(/\s+/g, ' ').trim().slice(0, 80),
}));
window.__TEAMS_SELECTED = window.__TEAMS_SELECTED || [];

// Explicitly select IDs from __CH_CANDIDATES, then call this function. Retaining the row
// element itself means a list reorder cannot redirect consent to a different conversation.
window.collectSelectedTeamsChats = async function () {
  window.__CH = []; window.__chdone = false; window.__cherror = ''; window.__chstatus = '';
  try {
    const selected = window.__TEAMS_SELECTED;
    if (!Array.isArray(selected) || !selected.length) throw new Error('Select one or more candidate IDs in __TEAMS_SELECTED before collecting');
    if (new Set(selected).size !== selected.length) throw new Error('Duplicate chat selection; no chats were opened');
    const rows = selected.map(id => {
      const i = Number(String(id).replace(/^chat-/, ''));
      if (!Number.isInteger(i) || id !== 'chat-' + i || !window.__CH_CANDIDATES[i]) throw new Error('Missing or ambiguous chat selection; no chats were opened');
      const el = __teamsCandidateNodes[i];
      const label = window.__CH_CANDIDATES[i].label;
      if (!el || !el.isConnected || !__teamsLeaves().includes(el) || el.innerText.replace(/\s+/g, ' ').trim().slice(0, 80) !== label) {
        throw new Error('Selected chat changed or disappeared; no chats were opened');
      }
      return { i, el, label };
    });
    for (const row of rows) {
      // Revalidate immediately before opening; do not fall back to a row at the old index.
      if (!row.el.isConnected || !__teamsLeaves().includes(row.el) ||
          row.el.innerText.replace(/\s+/g, ' ').trim().slice(0, 80) !== row.label) {
        throw new Error('Selected chat changed or disappeared; collection stopped');
      }
      window.__chstatus = row.i + '/' + window.__CH_CANDIDATES.length + ' ' + row.label;
      row.el.click(); await new Promise(r => setTimeout(r, TEAMS_P.CLICK_WAIT_MS));
      const activeRows = __teamsLeaves();
      if (!row.el.isConnected || activeRows.filter(el => el === row.el).length !== 1 ||
          activeRows.filter(el => el.getAttribute('aria-selected') === 'true').length !== 1 ||
          row.el.getAttribute('aria-selected') !== 'true' ||
          row.el.innerText.replace(/\s+/g, ' ').trim().slice(0, 80) !== row.label) {
        throw new Error('Selected chat did not become the unique active row; collection stopped before reading');
      }
      const msgs = await window.__grab();
      if (msgs === null) throw new Error('Message pane not found for the selected chat; nothing was read');
      window.__CH.push({ i: row.i, label: row.label, title: document.title, msgs: msgs.filter(m => m.mid >= window.__STARTMS) });
    }
    return window.__CH;
  } catch (error) {
    window.__cherror = String(error);
    throw error;
  } finally {
    window.__chdone = true;
  }
};

// After explicit selection and collection, dump the chosen chats as lines
//   "YYYY-MM-DD|HH:MM|teams|<chat>|<author>|<text>"  (local time via new Date(mid)), redacting secrets first,
// into an <article> (see outlook_collect.js dumpOutlook for the pattern) and read it in <=8500-char chunks.
window.summarizeChats = () => JSON.stringify(window.__CH.map(c => c.i + '|' + c.label.slice(0, 24) + '|' + [...new Set(c.msgs.map(m => m.author))].join(',').slice(0, 50) + '|' + c.msgs.length));
