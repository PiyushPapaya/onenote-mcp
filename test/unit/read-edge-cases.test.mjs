// Read-side edge cases: throttle wake-up, truncated sync listing, ink edge cases, safe file names, sync deadline.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import { Throttle, ThrottleWaitError } from "../../dist/graph/throttle.js";
import { parseInk } from "../../dist/ink/parse.js";
import { safeName } from "../../dist/tools/read.js";
import { syncIndex, LIST_LIMIT } from "../../dist/search/sync.js";
import { openIndex, closeAllIndexes } from "../../dist/search/db.js";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

test("throttle: a failed waiter hands the wake-up to the next queued call", async () => {
  const t = new Throttle({ concurrency: 1, perMinute: 1, perHour: 100, maxWaitMs: 1000, sleep: async () => {} });
  let release;
  const first = t.run(() => new Promise((r) => (release = r)));
  const second = t.run(async () => "x").catch((e) => e);
  const third = t.run(async () => "y").catch((e) => e);
  await new Promise((r) => setImmediate(r));
  release();
  await first;
  const winner = await Promise.race([Promise.all([second, third]), new Promise((r) => setTimeout(() => r("hung"), 500))]);
  assert.notEqual(winner, "hung");
  assert.ok(winner[0] instanceof ThrottleWaitError && winner[1] instanceof ThrottleWaitError);
});

test("ink: deeply nested trace groups do not throw; huge force traces do not overflow the stack", () => {
  const deep = "<traceGroup>".repeat(80) + "<trace>1 1, 2 2</trace>" + "</traceGroup>".repeat(80);
  assert.doesNotThrow(() => parseInk(`<ink xmlns="http://www.w3.org/2003/InkML">${deep}</ink>`));
  const n = 300_000;
  const body = Array.from({ length: n }, (_, i) => `${i} ${i} ${i % 100}`).join(",");
  const ink = `<ink xmlns="http://www.w3.org/2003/InkML"><definitions><context id="c"><inkSource id="s"><traceFormat><channel name="X" type="decimal"/><channel name="Y" type="decimal"/><channel name="F" type="decimal"/></traceFormat></inkSource></context></definitions><trace contextRef="#c">${body}</trace></ink>`;
  const r = parseInk(ink);
  assert.equal(r.strokes[0].points.length, n);
});

test("safeName: Windows device names and trailing dots are neutralised", () => {
  assert.equal(safeName("NUL.txt", "f"), "_NUL.txt");
  assert.equal(safeName("con", "f"), "_con");
  assert.equal(safeName("report. ", "f"), "report");
  assert.equal(safeName("notes.pdf", "f"), "notes.pdf");
});

function fakeOne(pages, extra = {}) {
  return {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => [],
    listPages: async () => pages,
    getPageContent: async () => ({ html: "<html><head><title>t</title></head><body><p>hello</p></body></html>", inkExpected: false }),
    ...extra,
  };
}

test("sync: a truncated section listing does not purge pages it left out", async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "rr-"));
  const db = openIndex(dir);
  const ins = db.prepare("INSERT INTO pages(id, title, section_id, last_modified) VALUES(?,?,?,?)");
  db.exec("BEGIN");
  for (let i = 0; i < LIST_LIMIT; i++) ins.run(`p${i}`, "t", "S", "2024-01-01T00:00:00Z");
  ins.run("old", "t", "S", "2024-01-01T00:00:00Z");
  db.exec("COMMIT");
  const listed = Array.from({ length: LIST_LIMIT }, (_, i) => ({ id: `p${i}`, title: "t", lastModifiedDateTime: "2024-01-01T00:00:00Z" }));
  const r = await syncIndex(fakeOne(listed), db, { scope: { sectionId: "S" }, maxPages: 5 });
  assert.equal(r.deleted, 0);
  // a complete listing still removes pages that are gone
  const r2 = await syncIndex(fakeOne(listed.slice(0, 10)), db, { scope: { sectionId: "S" }, maxPages: 5 });
  assert.ok(r2.deleted > 0);
  closeAllIndexes();
});

test("sync: an aborted call stops fetching and reports stoppedBy=time", async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "rr-"));
  const db = openIndex(dir);
  const pages = [1, 2, 3].map((i) => ({ id: `n${i}`, title: "t", lastModifiedDateTime: `2024-01-0${i}T00:00:00Z` }));
  let fetched = 0;
  const one = fakeOne(pages, { getPageContent: async () => { fetched++; return { html: "<p>x</p>", inkExpected: false }; } });
  const ac = new AbortController();
  ac.abort();
  const r = await syncIndex(one, db, { scope: { sectionId: "S2" }, maxPages: 10, signal: ac.signal });
  assert.equal(fetched, 0);
  assert.equal(r.stoppedBy, "time");
  closeAllIndexes();
});
