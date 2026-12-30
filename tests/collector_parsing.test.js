'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
const sources = Object.fromEntries(['outlook_collect', 'calendar_collect', 'teams_collect', 'teams_meetings'].map((name) => [name, fs.readFileSync(path.join(root, `scripts/${name}.js`), 'utf8')]));

function run(source, { params = {}, document = {} } = {}) {
  const window = { __PARAMS: params };
  const context = {
    window, document, Date, Map, Set, RegExp, Promise, Math,
    setTimeout(fn) { fn(); return 0; },
  };
  vm.runInNewContext(source, context);
  return { window, context };
}

test('all collectors reject missing START before reading page content', () => {
  for (const [name, source] of Object.entries(sources)) {
    const reads = { query: 0 };
    const document = {
      querySelector() { reads.query++; throw new Error('content was read'); },
      querySelectorAll() { reads.query++; throw new Error('content was read'); },
    };
    assert.throws(() => run(source, { document }), /Set START/, name);
    assert.equal(reads.query, 0, name);
  }
});

test('Outlook parsing strips repeated prefixes, deduplicates labels, resolves weekdays, includes START, and limits rows', async () => {
  const parent = { scrollTop: 0, scrollHeight: 100 };
  const labels = [
    'Unread Collapsed Has attachments Wed 8:12 AM first',
    'Unread Collapsed Has attachments Wed 8:12 AM first',
    '8/12/2026 start row',
    '8/11/2026 prior row',
    'Tue 8/11 9:00 AM dated weekday',
  ];
  const nodes = labels.map((label) => ({ getAttribute: () => label, parentElement: parent }));
  const document = {
    querySelector: () => nodes[0],
    querySelectorAll: () => nodes,
    getElementById: () => null,
    createElement: () => ({ style: {}, textContent: '', remove() {} }),
    body: { appendChild(el) { this.last = el; } },
  };
  const { window } = run(sources.outlook_collect, {
    params: { START: '2026-08-12', ANCESTOR_LEVELS: 0, PAUSE_MS: 0, STABLE_STEPS: 1, MAX_STEPS: 2, ROW_CHARS: 26 }, document,
  });
  await new Promise((resolve) => setImmediate(resolve));
  const result = window.dumpOutlook(new Date(2026, 7, 12, 12));
  assert.match(result, /^2 rows,/);
  assert.match(document.body.last.textContent, /2026-08-12 \| Wed 8:12 AM first/);
  assert.doesNotMatch(document.body.last.textContent, /2026-08-11|Unread|Collapsed|Has attachments/);
  assert.ok(document.body.last.textContent.split('\n').every((line) => line.split(' | ')[1].length <= 26));
  assert.ok(window.__R.size < labels.length);
  assert.equal(window.__R.size, 4);
  assert.equal(window.__PARAMS_OUTLOOK.ROW_CHARS, 26);
});

test('calendar parses, sorts and suppresses duplicate labels and filters before START', async () => {
  const labels = [
    'Later, 2:00 PM to 3:00 PM, Friday, August 14, 2026, Room A',
    'Earlier, 9:00 AM to 10:00 AM, Thursday, August 13, 2026',
    'Earlier, 9:00 AM to 10:00 AM, Thursday, August 13, 2026',
    'Before, 9:00 AM to 10:00 AM, Wednesday, August 12, 2026',
  ];
  const document = {
    querySelectorAll(selector) { return selector === '[aria-label]' ? labels.map((a) => ({ getAttribute: () => a })) : []; },
    querySelector: () => null,
  };
  const { window } = run(sources.calendar_collect, { params: { START: '2026-08-13', MONTHS_BACK: 0, PAGE_WAIT_MS: 0 }, document });
  await new Promise((resolve) => setImmediate(resolve));
  assert.deepEqual(Array.from(window.parseCalendar()), [
    '2026-08-13 | 9:00 AM | 10:00 AM | Earlier | ',
    '2026-08-14 | 2:00 PM | 3:00 PM | Later | Room A',
  ]);
});

function messageItem(m) {
  return {
    innerHTML: m.own ? 'ChatMyMessage' : '',
    querySelector(selector) {
      if (selector === '[data-tid="chat-pane-message"]') return { getAttribute: () => String(m.mid), innerText: m.text };
      if (selector === '[data-tid="message-author-name"]') return m.author ? { innerText: m.author } : null;
      return null;
    },
  };
}

test('confirmed Teams messages carry authors forward, label own messages, truncate text and include START', async () => {
  const start = new Date(2026, 7, 12).getTime();
  const items = [
    { mid: start - 1, author: 'Old', text: 'excluded' },
    { mid: start, author: 'Alex', text: 'first' },
    { mid: start + 1000, text: 'own message long', own: true },
    { mid: start + 2000, text: 'follow-up' },
  ].map(messageItem);
  const viewport = { querySelectorAll(selector) { return selector === '[data-mid]' ? items.map((e) => e.querySelector('[data-tid="chat-pane-message"]')) : selector === '[data-tid="chat-pane-item"]' ? items : []; } };
  const row = { innerText: 'Approved chat', isConnected: true, selected: false, getAttribute(name) { return name === 'aria-selected' && this.selected ? 'true' : 'false'; }, querySelector: () => null, click() { this.selected = true; } };
  const collected = run(sources.teams_collect, { params: { START: '2026-08-12', MAX_TEXT: 5, STABLE_STEPS: 1, SCROLL_PAUSE_MS: 0, CLICK_WAIT_MS: 0 }, document: { querySelector: () => viewport, querySelectorAll: () => [row], title: 'Synthetic' } });
  collected.window.__TEAMS_SELECTED = [collected.window.__CH_CANDIDATES[0].id];
  const got = await collected.window.collectSelectedTeamsChats();
  assert.deepEqual(JSON.parse(JSON.stringify(got[0].msgs)), [
    { mid: start, author: 'Alex', text: 'first' },
    { mid: start + 1000, author: 'ME', text: 'own m' },
    { mid: start + 2000, author: 'Alex', text: 'follo' },
  ]);
});

test('confirmed meeting cards deduplicate, parse dates, and round duration at threshold', async () => {
  const row = { innerText: 'Approved chat', querySelector: () => null, getAttribute: () => 'true' };
  const cards = [
    'Meeting ended: at 8/12/2026 4:42 PM after 4 minutes 29 seconds',
    'Meeting ended: at 8/12/2026 4:42 PM after 4 minutes 30 seconds',
    'Meeting ended: at 8/11/2026 4:42 PM after 1 minute',
    'Meeting ended: at 8/12/2026 4:42 PM after 4 minutes 29 seconds',
  ];
  const viewport = { scrollTop: 0, querySelectorAll(selector) { return selector.includes('chat-pane-item') ? cards.map((innerText) => ({ innerText })) : []; } };
  const { window } = run(sources.teams_meetings, { params: { START: '2026-08-12', CONFIRMED_CHAT: 'Approved chat', SCROLL_PAUSE_MS: 0, STABLE_STEPS: 1, ROUND_SECONDS_UP_AT: 30 }, document: { querySelectorAll: () => [row], querySelector: () => viewport } });
  const parsed = cards.slice(0, 2).map((card) => window.parseMeetCard(card, new Date(2026, 7, 12, 12)));
  assert.equal(window.parseMeetCard(cards[2], new Date(2026, 7, 12, 12)).date, '2026-08-11');
  assert.equal(parsed[0].minutes, 4);
  assert.equal(parsed[1].minutes, 5);
  assert.deepEqual(JSON.parse(JSON.stringify(await window.__scanMeet())), [cards[0], cards[1], cards[2]]);
});
