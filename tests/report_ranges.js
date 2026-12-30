#!/usr/bin/env node
"use strict";

// Run the report's embedded browser script against a tiny fake DOM.
// Usage: node tests/report_ranges.js <inline-script.js> <expectations.json>
// Each expectation scenario has query (optional), actions (optional), and
// expected fields: range, loggedMinutes, bestMinutes, meetingDays, taskEffort, heldRows
// ([date,title,status,card,evidence]), skippedRows ([date,title,status]),
// taskNames, monthHeadings, and optionally inactiveDay.
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");

const [scriptPath, expectationsPath] = process.argv.slice(2);
if (!scriptPath || !expectationsPath) {
  throw new Error("usage: node tests/report_ranges.js <inline-script.js> <expectations.json>");
}
const source = fs.readFileSync(scriptPath, "utf8");
const { scenarios } = JSON.parse(fs.readFileSync(expectationsPath, "utf8"));
assert(Array.isArray(scenarios) && scenarios.length, "expectations must contain scenarios");

function element(id) {
  return {
    id, hidden: true, value: "", textContent: "", innerHTML: "", children: [], listeners: {},
    appendChild(child) { this.children.push(child); },
    addEventListener(type, callback) { this.listeners[type] = callback; },
    fire(type) { assert(this.listeners[type], `${id} has no ${type} listener`); this.listeners[type](); }
  };
}
function run(scenario) {
  const ids = ["from", "to", "month", "filters", "range", "tiles", "billed", "cal", "held", "skipped", "tasks", "reset"];
  const els = Object.fromEntries(ids.map(id => [id, element(id)]));
  const location = { pathname: "/report.html", search: scenario.query || "" };
  const history = { replaceState(_state, _title, url) { this.url = url; } };
  const context = {
    document: { getElementById: id => els[id], createElement: tag => ({ tag, value: "", textContent: "" }) },
    location, history, URLSearchParams, Date, Math, String, Object, Array, Number,
  };
  vm.runInNewContext(source, context, { timeout: 1000, filename: "report-inline.js" });
  for (const action of scenario.actions || []) {
    if (action.control === "reset") els.reset.fire("click");
    else {
      const control = els[action.control];
      assert(control, `unknown control ${action.control}`);
      control.value = action.value;
      control.fire("change");
    }
  }
  return els;
}
function decode(s) {
  return s.replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'");
}
function rows(html) {
  return [...html.matchAll(/<tr>(.*?)<\/tr>/g)].map(row =>
    [...row[1].matchAll(/<td[^>]*>(.*?)<\/td>/g)].map(cell => decode(cell[1]))
  ).filter(cells => cells.length);
}
function totalMinutes(html, label) {
  const row = html.split("</tr>").find(x => x.includes(label));
  assert(row, `missing billing row ${label}`);
  const cells = [...row.matchAll(/<td[^>]*>(.*?)<\/td>/g)];
  assert(cells.length >= 3, `malformed billing row ${label}`);
  return Number(decode(cells[2][1]));
}
function verify(scenario) {
  const out = run(scenario), expected = scenario.expected;
  assert.equal(out.range.textContent, expected.range, `${scenario.name}: selected range`);
  assert.equal(totalMinutes(out.billed.innerHTML, "Total billed time (logged basis)"), expected.loggedMinutes,
    `${scenario.name}: logged total`);
  assert.equal(totalMinutes(out.billed.innerHTML, "Total using the best-case meeting figure"), expected.bestMinutes,
    `${scenario.name}: best-case total`);
  const meetingTile = out.tiles.innerHTML.match(/<b>(\d+)<\/b><span>Days with an actual meeting/);
  assert(meetingTile, `${scenario.name}: missing meeting day tile`);
  assert.equal(Number(meetingTile[1]), expected.meetingDays, `${scenario.name}: meeting days without top-ups`);
  const effortTile = out.tiles.innerHTML.match(/<b>([\d.]+)<\/b><span>Estimated task effort, likely \(h\)<\/span>/);
  assert(effortTile, `${scenario.name}: missing task effort tile`);
  assert.equal(Number(effortTile[1]), expected.taskEffort, `${scenario.name}: task effort by raised date`);
  assert.deepEqual(rows(out.held.innerHTML), expected.heldRows, `${scenario.name}: held meeting rows`);
  assert.deepEqual(rows(out.skipped.innerHTML), expected.skippedRows, `${scenario.name}: skipped meeting rows`);
  assert.deepEqual(rows(out.tasks.innerHTML).map(cells => cells[0]), expected.taskNames, `${scenario.name}: tasks by raised date`);
  const headings = [...out.cal.innerHTML.matchAll(/<h3>(.*?)<\/h3>/g)].map(m => decode(m[1]));
  assert.deepEqual(headings, expected.monthHeadings, `${scenario.name}: calendar month sums`);
  if (expected.inactiveDay) {
    const day = expected.inactiveDay;
    const cell = out.cal.innerHTML.match(new RegExp('<div class="c[^>]*><span class="d">' + day + '<\\/span>(.*?)<\\/div>'));
    assert(cell, `${scenario.name}: calendar day ${day} missing`);
    const minutes = cell[1].match(/<span class="m">(.*?)<\/span>/);
    assert(minutes && minutes[1] === "", `${scenario.name}: expected ${day} to have no activity`);
  }
}
for (const scenario of scenarios) verify(scenario);
process.stdout.write(`report range scenarios passed: ${scenarios.length}\n`);
