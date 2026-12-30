'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
const collectSource = fs.readFileSync(path.join(root, 'scripts/teams_collect.js'), 'utf8');
const meetingsSource = fs.readFileSync(path.join(root, 'scripts/teams_meetings.js'), 'utf8');
const browserReference = fs.readFileSync(path.join(root, 'references/browser-collection.md'), 'utf8');

test('chat collector header explains the selection-first background workflow', () => {
  const header = collectSource.split('\n').slice(0, 4).join('\n');
  assert.match(header, /window\.__CH_CANDIDATES/);
  assert.match(header, /window\.__TEAMS_SELECTED/);
  assert.match(header, /window\.collectSelectedTeamsChats\(\)\.then\(/);
  assert.match(header, /Poll window\.__chdone until true/);
  assert.match(header, /inspect window\.__CH or window\.__cherror/);
});

test('operator instructions keep long Teams scans in the background and expose completion', () => {
  assert.match(browserReference, /window\.collectSelectedTeamsChats\(\)\.then\(/);
  assert.match(browserReference, /inspect `window\.__CH` or `window\.__cherror`/);
  assert.match(browserReference, /Poll `window\.__chdone` until it is `true`/);
  assert.match(browserReference, /window\.__scanMeet\(\)\.then\(/);
  assert.match(browserReference, /Poll `window\.__meetDone`/);
  assert.match(meetingsSource, /window\.__scanMeet\(\)` in the\s+\/\/ background and poll a completion flag/);
});

function harness(source, { rows = [], makeViewport = () => null, params = {} } = {}) {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const document = {
    title: 'Synthetic Teams',
    querySelectorAll(selector) {
      if (selector === '[role="treeitem"]') return rows;
      return [];
    },
    querySelector(selector) {
      if (selector === '[data-tid="message-pane-list-viewport"]') {
        reads.paneQueries++;
        return makeViewport(reads);
      }
      return null;
    },
  };
  const window = { __PARAMS: params };
  const context = {
    window, document, Date, Set, RegExp, Promise, Math,
    setTimeout: (fn) => { fn(); return 0; },
  };
  vm.runInNewContext(source, context);
  return { window, document, reads, context };
}

function fakeRow(label, reads) {
  return {
    innerText: label,
    isConnected: true,
    getAttribute(name) { return name === 'aria-selected' ? (this.selected ? 'true' : 'false') : null; },
    selected: false,
    querySelector(selector) { return null; },
    click() { reads.clicks.push(label); this.selected = true; },
  };
}

function messageViewport(reads, messages) {
  return {
    scrollTop: 0,
    querySelectorAll(selector) {
      if (selector === '[data-mid]') return messages.map((m) => ({ getAttribute: () => String(m.mid) }));
      if (selector === '[data-tid="chat-pane-item"]') {
        return messages.map((m) => ({
          innerHTML: m.own ? 'ChatMyMessage' : '',
          querySelector(q) {
            if (q === '[data-tid="chat-pane-message"]') return {
              getAttribute: () => String(m.mid),
              get innerText() { reads.messageReads++; return m.text; },
            };
            if (q === '[data-tid="message-author-name"]') return m.author ? { innerText: m.author } : null;
            return null;
          },
        }));
      }
      return [];
    },
  };
}

test('chat candidates are identified without opening chats or reading messages', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const rows = [fakeRow('Approved synthetic chat', reads), fakeRow('Unconfirmed synthetic chat', reads)];
  const h = harness(collectSource, { rows, makeViewport: () => messageViewport(reads, [{ mid: 1900000000000, text: 'private synthetic', author: 'A' }]), params: { START: '2026-01-01' } });

  assert.deepEqual(JSON.parse(JSON.stringify(h.window.__CH_CANDIDATES.map((c) => c.label))), ['Approved synthetic chat', 'Unconfirmed synthetic chat']);
  assert.deepEqual(reads.clicks, []);
  assert.equal(reads.messageReads, 0);
  assert.equal(reads.paneQueries, 0);
});

test('reordered chat rows cannot expand the explicitly selected node scope', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const approved = fakeRow('Approved synthetic chat', reads);
  const unconfirmed = fakeRow('Unconfirmed synthetic chat', reads);
  const rows = [approved, unconfirmed];
  const h = harness(collectSource, {
    rows,
    makeViewport: () => messageViewport(reads, [{ mid: 1900000000000, text: 'approved text', author: 'A' }]),
    params: { START: '2026-01-01', SCROLL_PAUSE_MS: 0, CLICK_WAIT_MS: 0 },
  });
  const chosen = h.window.__CH_CANDIDATES.find((c) => c.label === 'Approved synthetic chat');
  rows.reverse();
  h.window.__TEAMS_SELECTED = [chosen.id];
  await h.window.collectSelectedTeamsChats();

  assert.deepEqual(reads.clicks, ['Approved synthetic chat']);
  assert.equal(reads.messageReads, 1);
  assert.equal(h.window.__CH.length, 1);
  assert.equal(h.window.__CH[0].label, 'Approved synthetic chat');
  assert.equal(h.window.__CH[0].msgs[0].text, 'approved text');
});

test('a click that does not confirm the selected chat never reads the message pane', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const row = fakeRow('Approved synthetic chat', reads);
  row.click = () => reads.clicks.push(row.innerText); // simulate a click that failed to open/select the row
  const h = harness(collectSource, {
    rows: [row],
    makeViewport: () => messageViewport(reads, [{ mid: 1900000000000, text: 'must stay unread', author: 'A' }]),
    params: { START: '2026-01-01', CLICK_WAIT_MS: 0 },
  });
  h.window.__TEAMS_SELECTED = [h.window.__CH_CANDIDATES[0].id];

  await assert.rejects(h.window.collectSelectedTeamsChats(), /not selected|selection changed|confirmed|unique active/i);
  assert.deepEqual(reads.clicks, ['Approved synthetic chat']);
  assert.equal(reads.paneQueries, 0);
  assert.equal(reads.messageReads, 0);
});

test('failed collection clears stale results and always exposes a completed error state', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const row = fakeRow('Approved synthetic chat', reads);
  row.click = () => reads.clicks.push(row.innerText); // simulate a click that failed to open/select the row
  const h = harness(collectSource, { rows: [row], params: { START: '2026-01-01', CLICK_WAIT_MS: 0 } });
  h.window.__CH = [{ label: 'stale prior result' }];
  h.window.__cherror = 'stale prior error';
  h.window.__TEAMS_SELECTED = [h.window.__CH_CANDIDATES[0].id];

  await assert.rejects(h.window.collectSelectedTeamsChats(), /unique active row/);

  assert.equal(h.window.__chdone, true);
  assert.match(h.window.__cherror, /unique active row/);
  assert.deepEqual(JSON.parse(JSON.stringify(h.window.__CH)), []);
  assert.equal(reads.paneQueries, 0);
  assert.equal(reads.messageReads, 0);
});

test('a missing message pane fails the selected chat and exposes the gap', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const row = fakeRow('Approved synthetic chat', reads);
  const h = harness(collectSource, { rows: [row], params: { START: '2026-01-01', CLICK_WAIT_MS: 0 } });
  h.window.__TEAMS_SELECTED = [h.window.__CH_CANDIDATES[0].id];

  await assert.rejects(h.window.collectSelectedTeamsChats(), /Message pane not found.*nothing was read/);

  assert.equal(h.window.__chdone, true);
  assert.match(h.window.__cherror, /Message pane not found/);
  assert.deepEqual(JSON.parse(JSON.stringify(h.window.__CH)), []);
  assert.equal(h.reads.paneQueries, 1);
  assert.equal(reads.messageReads, 0);
});

test('collection refuses to read when another leaf row remains selected', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const approved = fakeRow('Approved synthetic chat', reads);
  const stale = fakeRow('Stale synthetic chat', reads);
  stale.selected = true;
  const h = harness(collectSource, {
    rows: [approved, stale],
    makeViewport: () => messageViewport(reads, [{ mid: 1900000000000, text: 'must stay unread', author: 'A' }]),
    params: { START: '2026-01-01', CLICK_WAIT_MS: 0 },
  });
  h.window.__TEAMS_SELECTED = [h.window.__CH_CANDIDATES[0].id];

  await assert.rejects(h.window.collectSelectedTeamsChats(), /unique active row/);

  assert.equal(h.window.__chdone, true);
  assert.match(h.window.__cherror, /unique active row/);
  assert.deepEqual(reads.clicks, ['Approved synthetic chat']);
  assert.equal(reads.paneQueries, 0);
  assert.equal(reads.messageReads, 0);
});

test('meeting candidate listing does not read cards; selected chat yields synthetic cards', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const rows = [fakeRow('Approved meeting chat', reads), fakeRow('Unconfirmed meeting chat', reads)];
  const cards = ['Meeting started at Wednesday 12:59 PM', 'Meeting ended: at 8/5 4:42 PM after 42 minutes 17 seconds'];
  const viewport = {
    scrollTop: 0,
    querySelectorAll(selector) {
      if (selector.includes('chat-pane-item')) return cards.map((text) => ({ get innerText() { reads.cardReads++; return text; } }));
      if (selector === '[role="separator"]') return [];
      return [];
    },
  };
  const h = harness(meetingsSource, { rows, makeViewport: () => viewport, params: { START: '2026-01-01', CONFIRMED_CHAT: 'Approved meeting chat', SCROLL_PAUSE_MS: 0, STABLE_STEPS: 1 } });

  assert.deepEqual(reads.clicks, []);
  assert.equal(reads.cardReads, 0);
  assert.deepEqual(JSON.parse(JSON.stringify(h.window.__meetCandidates())), ['Approved meeting chat', 'Unconfirmed meeting chat']);
  await assert.rejects(h.window.__scanMeet(), /currently selected/);
  assert.equal(reads.paneQueries, 0);
  assert.equal(reads.cardReads, 0);
  h.context.MEET_P.CONFIRMED_CHAT = 'Approved meeting chat';
  rows[0].selected = true;
  assert.deepEqual(JSON.parse(JSON.stringify(await h.window.__scanMeet())), cards);
  assert.equal(reads.cardReads, 2);
  assert.deepEqual(JSON.parse(JSON.stringify(h.window.parseMeetCard(cards[1], new Date('2026-08-10T12:00:00')))), {
    date: '2026-08-05', time: '4:42 PM', kind: 'ended', minutes: 42,
  });
});

test('a missing meeting message pane rejects instead of reporting an empty scan', async () => {
  const reads = { clicks: [], paneQueries: 0, cardReads: 0, messageReads: 0 };
  const row = fakeRow('Approved meeting chat', reads);
  row.selected = true;
  const h = harness(meetingsSource, {
    rows: [row], makeViewport: () => null,
    params: { START: '2026-01-01', CONFIRMED_CHAT: 'Approved meeting chat' },
  });

  await assert.rejects(h.window.__scanMeet(), /Message pane not found.*no meeting cards were read/);

  assert.equal(h.reads.paneQueries, 1);
  assert.equal(reads.cardReads, 0);
});
