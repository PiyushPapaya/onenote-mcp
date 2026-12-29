// Behaviour of the real Graph API that a mock would not show: paging without nextLink, accounts with many sections,
// password-protected sections, shared hourly budget, MathML with &nbsp;, incremental index sync.
import { test } from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { GraphClient, GraphError } from "../../dist/graph/client.js";
import { Throttle } from "../../dist/graph/throttle.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { parsePageHtml } from "../../dist/content/html.js";
import { syncIndex } from "../../dist/search/sync.js";
import { openIndex, closeAllIndexes } from "../../dist/search/db.js";

test("collect: a full page without @odata.nextLink is followed with $skip", async () => {
  const calls = [];
  const server = http.createServer((req, res) => {
    calls.push(req.url);
    const skip = Number(new URL(req.url, "http://x").searchParams.get("$skip") ?? 0);
    const n = skip === 0 ? 2 : skip === 2 ? 2 : 1;
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({ value: Array.from({ length: n }, (_, i) => ({ id: `s${skip + i}` })) }));
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const root = `http://127.0.0.1:${server.address().port}/v1.0`;
  const cfg = { graphRoot: root, basePath: "me/onenote", allowedHosts: new Set([new URL(root).host]), concurrency: 5, hourlyRequestBudget: 400 };
  const client = new GraphClient(cfg, { getToken: async () => "t", usesStaticToken: true });
  try {
    const items = await client.collect("sections", { $top: 2 }, 100);
    assert.deepEqual(items.map((i) => i.id), ["s0", "s1", "s2", "s3", "s4"]);
    assert.equal(calls.length, 3);
  } finally {
    server.closeAllConnections();
    server.close();
  }
});

test("throttle: the hourly bucket is shared through the state file", async () => {
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "th-")), "request-log.json");
  const a = new Throttle({ concurrency: 5, perMinute: 1000, perHour: 10, stateFile: file });
  for (let i = 0; i < 4; i++) await a.run(async () => {});
  const b = new Throttle({ concurrency: 5, perMinute: 1000, perHour: 10, stateFile: file });
  assert.ok(b.hourlyRemaining <= 6);
});

const tooMany = () => new GraphError("400: The number of maximum sections is exceeded", 400, "20266");
function fakeOneNote(sections, pagesBySection) {
  const asked = [];
  const graph = {
    collect: async (p) => {
      if (/(^|\/)pages$/.test(p) && !/sections\//.test(p)) throw tooMany();
      if (/(^|\/)sections$/.test(p)) return sections;
      const id = decodeURIComponent(/sections\/([^/]+)\/pages/.exec(p)[1]);
      asked.push(id);
      if (pagesBySection[id] === "locked") throw new GraphError("403: Encrypted sections are not accessible.", 403, "40004");
      return pagesBySection[id] ?? [];
    },
  };
  return { one: new OneNote(graph, ["me"]), asked };
}

test("listPages: too many sections -> recent pages come from the most recently modified sections only", async () => {
  const sections = [
    { id: "old", displayName: "old", lastModifiedDateTime: "2024-01-01T00:00:00Z" },
    { id: "new", displayName: "new", lastModifiedDateTime: "2026-12-01T00:00:00Z" },
    { id: "mid", displayName: "mid", lastModifiedDateTime: "2025-06-01T00:00:00Z" },
  ];
  const pages = {
    new: [{ id: "p1", lastModifiedDateTime: "2026-12-01T00:00:00Z" }],
    mid: [{ id: "p2", lastModifiedDateTime: "2025-06-01T00:00:00Z" }],
    old: [{ id: "p3", lastModifiedDateTime: "2024-01-01T00:00:00Z" }],
  };
  const { one, asked } = fakeOneNote(sections, pages);
  const r = await one.listPages({ limit: 2 });
  assert.deepEqual(r.map((p) => p.id), ["p1", "p2"]);
  assert.deepEqual(asked.sort(), ["mid", "new"]);
});

test("listPages: too many sections + title filter fails fast and points to the index", async () => {
  const { one, asked } = fakeOneNote([{ id: "a", displayName: "a" }], {});
  await assert.rejects(one.listPages({ titleContains: "x", limit: 5 }), /onenote_sync_index/);
  assert.equal(asked.length, 0);
});

test("listPages: a password-protected section is skipped, not fatal", async () => {
  const { one } = fakeOneNote([{ id: "a", displayName: "a" }, { id: "b", displayName: "b" }], {});
  const nb = { id: "nb", sections: [{ id: "a", displayName: "a" }, { id: "b", displayName: "b" }] };
  one.getNotebookTree = async () => nb;
  const { one: one2 } = fakeOneNote([], { a: "locked", b: [{ id: "pb", lastModifiedDateTime: "2026-01-01T00:00:00Z" }] });
  one2.getNotebookTree = async () => nb;
  const r = await one2.listPages({ notebookId: "nb", limit: 10 });
  assert.deepEqual(r.map((p) => p.id), ["pb"]);
});

test("math: &nbsp; inside MathML does not leak into the LaTeX", () => {
  const p = parsePageHtml(`<html><head><title>t</title></head><body><p><math><mi>a</mi><mo>+</mo><mo>&#160;</mo><mi>b</mi></math></p></body></html>`);
  assert.doesNotMatch(p.markdown, /nbsp/);
  assert.match(p.markdown, /\$a \+ b\$/);
});

test("sync: unchanged sections are not listed again once fully indexed", async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "lf-"));
  const db = openIndex(dir);
  const listed = [];
  const fake = {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => [{ id: "nb", displayName: "NB", sections: [{ id: "S1", displayName: "S1", lastModifiedDateTime: "2026-01-01T00:00:00Z" }] }],
    listPages: async ({ sectionId }) => {
      listed.push(sectionId);
      return [{ id: "p1", title: "t", lastModifiedDateTime: "2026-01-01T00:00:00Z" }];
    },
    getPageContent: async () => ({ html: "<html><head><title>t</title></head><body><p>hi</p></body></html>", inkExpected: false }),
  };
  await syncIndex(fake, db, { scope: {}, maxPages: 5 });
  const r2 = await syncIndex(fake, db, { scope: {}, maxPages: 5 });
  assert.deepEqual(listed, ["S1"]);
  assert.equal(r2.sectionsLeft, 0);
  closeAllIndexes();
});

test("sync: a section whose pages were not all fetched is listed again", async () => {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "lf-"));
  const db = openIndex(dir);
  const listed = [];
  const fake = {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => [{ id: "nb", displayName: "NB", sections: [{ id: "S1", displayName: "S1", lastModifiedDateTime: "2026-01-01T00:00:00Z" }] }],
    listPages: async ({ sectionId }) => {
      listed.push(sectionId);
      return [1, 2, 3].map((i) => ({ id: `p${i}`, title: "t", lastModifiedDateTime: `2026-01-0${i}T00:00:00Z` }));
    },
    getPageContent: async () => ({ html: "<html><head><title>t</title></head><body><p>hi</p></body></html>", inkExpected: false }),
  };
  await syncIndex(fake, db, { scope: {}, maxPages: 1 });
  await syncIndex(fake, db, { scope: {}, maxPages: 5 });
  await syncIndex(fake, db, { scope: {}, maxPages: 5 });
  assert.deepEqual(listed, ["S1", "S1"]);
  closeAllIndexes();
});

test("ink render: a lone stroke far from the rest is left out of the bounds", async () => {
  const { renderInkTiles } = await import("../../dist/ink/render.js");
  const stroke = (x, y) => ({ points: [{ x, y }, { x: x + 30, y: y + 10 }], width: 2, color: "#000000", opacity: 1, highlighter: false, pressure: false });
  const notes = [];
  for (let i = 0; i < 40; i++) notes.push(stroke(100 + (i % 8) * 50, 100 + Math.floor(i / 8) * 40));
  const opts = () => ({ tilePx: 1200, maxTiles: 4, tileOffset: 0, budget: { remaining: 2_000_000 } });

  const r = await renderInkTiles([...notes, stroke(6000, 300)], opts());
  assert.equal(r.ignored, 1);
  assert.ok(r.bounds.right < 600, `bounds.right ${r.bounds.right}`);

  // Two real blocks of notes far apart are both kept.
  const other = notes.map((s) => ({ ...s, points: s.points.map((p) => ({ x: p.x + 3000, y: p.y })) }));
  const both = await renderInkTiles([...notes, ...other], opts());
  assert.equal(both.ignored, 0);
  assert.ok(both.bounds.right > 3000);
});

test("sync: a 429 while listing notebooks is reported as throttled, not thrown", async () => {
  const db = openIndex(fs.mkdtempSync(path.join(os.tmpdir(), "lf-")));
  const fake = {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => { throw new GraphError("429: too many", 429); },
  };
  const r = await syncIndex(fake, db, { scope: {}, maxPages: 5 });
  assert.equal(r.stoppedBy, "throttle");
  assert.equal(r.errors.length, 1);
  closeAllIndexes();
});

test("sync: after the first 429 no further requests are sent", async () => {
  const db = openIndex(fs.mkdtempSync(path.join(os.tmpdir(), "lf-")));
  let listCalls = 0;
  let pageCalls = 0;
  const sections = Array.from({ length: 12 }, (_, i) => ({ id: `S${i}`, displayName: `S${i}`, lastModifiedDateTime: "2026-01-01T00:00:00Z" }));
  const fake = {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => [{ id: "nb", displayName: "NB", sections }],
    listPages: async ({ sectionId }) => {
      listCalls++;
      await new Promise((r) => setTimeout(r, 5));
      if (sectionId === "S0") throw new GraphError("429: too many", 429);
      return [{ id: `p-${sectionId}`, title: "t", lastModifiedDateTime: "2026-01-01T00:00:00Z" }];
    },
    getPageContent: async () => { pageCalls++; return { html: "<html><body><p>x</p></body></html>", inkExpected: false }; },
  };
  const r = await syncIndex(fake, db, { scope: {}, maxPages: 50 });
  assert.equal(r.stoppedBy, "throttle");
  assert.ok(listCalls <= 4, `listCalls ${listCalls}`); // only the first parallel wave
  assert.equal(pageCalls, 0);
  closeAllIndexes();
});

test("sync: lists only as many sections as one run can fetch, and finishes them in order", async () => {
  const db = openIndex(fs.mkdtempSync(path.join(os.tmpdir(), "lf-")));
  const listed = [];
  const sections = Array.from({ length: 6 }, (_, i) => ({ id: `S${i}`, displayName: `S${i}`, lastModifiedDateTime: "2026-01-01T00:00:00Z" }));
  const fake = {
    graph: { hourlyBudgetLeft: 400 },
    listNotebooks: async () => [{ id: "nb", displayName: "NB", sections }],
    listPages: async ({ sectionId }) => {
      listed.push(sectionId);
      // Later sections hold older pages: a global oldest-first order would start everywhere at once.
      const n = Number(sectionId.slice(1));
      return Array.from({ length: 10 }, (_, k) => ({ id: `${sectionId}-p${k}`, title: "t", lastModifiedDateTime: new Date(Date.UTC(2025, 0, 30 - n * 5, k)).toISOString() }));
    },
    getPageContent: async () => ({ html: "<html><body><p>x</p></body></html>", inkExpected: false }),
  };
  const r = await syncIndex(fake, db, { scope: {}, maxPages: 10 });
  assert.equal(r.synced, 10);
  assert.ok(listed.length <= 2, `listed ${listed}`);
  await syncIndex(fake, db, { scope: {}, maxPages: 10 });
  assert.equal(listed.filter((s) => s === "S0").length, 1, `S0 finished in run 1, not listed again: ${listed}`);
  closeAllIndexes();
});

test("disk cache: page HTML is reused while lastModified matches, resources always", async () => {
  const { DiskCache } = await import("../../dist/onenote/disk-cache.js");
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "dc-"));
  let textCalls = 0;
  let byteCalls = 0;
  const graph = {
    text: async () => { textCalls++; return `<html><body><p>v${textCalls}</p></body></html>`; },
    bytes: async () => { byteCalls++; return { data: Buffer.from("img"), contentType: "image/png" }; },
  };
  const disk = new DiskCache(path.join(dir, "c.sqlite"));
  const fresh = () => { const o = new OneNote(graph, ["me"]); o.diskCache = () => disk; return o; }; // new process = empty memory LRU
  assert.match((await fresh().getParsedPage("p1", { id: "p1", lastModifiedDateTime: "2026-01-01T00:00:00Z" })).markdown, /v1/);
  assert.match((await fresh().getParsedPage("p1", { id: "p1", lastModifiedDateTime: "2026-01-01T00:00:00Z" })).markdown, /v1/);
  assert.equal(textCalls, 1);
  assert.match((await fresh().getParsedPage("p1", { id: "p1", lastModifiedDateTime: "2026-02-01T00:00:00Z" })).markdown, /v2/);
  await fresh().getParsedPage("p1"); // unknown lastModified: always fetched
  assert.equal(textCalls, 3);
  await fresh().getResource("https://graph/x/$value");
  assert.deepEqual((await fresh().getResource("https://graph/x/$value")).data, Buffer.from("img"));
  assert.equal(byteCalls, 1);
});

test("disk cache: oldest entries are dropped beyond the size cap", async () => {
  const { DiskCache } = await import("../../dist/onenote/disk-cache.js");
  const disk = new DiskCache(path.join(fs.mkdtempSync(path.join(os.tmpdir(), "dc-")), "c.sqlite"), 1000);
  disk.setHtml("a", false, "t", "x".repeat(300)); // 600 bytes
  await new Promise((r) => setTimeout(r, 5));
  disk.setHtml("b", false, "t", "y".repeat(300));
  assert.equal(disk.getHtml("a", false, "t"), undefined);
  assert.equal(disk.getHtml("b", false, "t"), "y".repeat(300));
});

test("metafile: an EMF image is converted to PNG on Windows", { skip: process.platform !== "win32" }, async () => {
  const { execFileSync } = await import("node:child_process");
  const sharp = (await import("sharp")).default;
  const { metafileToPng } = await import("../../dist/images/metafile.js");
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "mf-")), "a.emf");
  // Record a 200x100 EMF with a red left half.
  const ps = `Add-Type -AssemblyName System.Drawing; $b = New-Object System.Drawing.Bitmap(1,1); $g0 = [System.Drawing.Graphics]::FromImage($b); $hdc = $g0.GetHdc();
$m = New-Object System.Drawing.Imaging.Metafile($env:EMF, $hdc, (New-Object System.Drawing.Rectangle(0,0,200,100)), [System.Drawing.Imaging.MetafileFrameUnit]::Pixel);
$g0.ReleaseHdc($hdc); $g = [System.Drawing.Graphics]::FromImage($m); $g.FillRectangle([System.Drawing.Brushes]::Red, 0, 0, 100, 100); $g.Dispose(); $m.Dispose()`;
  execFileSync("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", ps], { env: { ...process.env, EMF: file } });
  const png = await metafileToPng(fs.readFileSync(file), "EMF");
  const { data, info } = await sharp(png).raw().toBuffer({ resolveWithObject: true });
  assert.ok(info.width > info.height, `${info.width}x${info.height}`);
  const px = (x, y) => [...data.subarray((y * info.width + x) * info.channels, (y * info.width + x) * info.channels + 3)];
  assert.deepEqual(px(Math.floor(info.width * 0.2), Math.floor(info.height / 2)), [255, 0, 0]);
  assert.deepEqual(px(Math.floor(info.width * 0.8), Math.floor(info.height / 2)), [255, 255, 255]);
  assert.equal(parsePageHtml('<html><body><img src="https://x/1" data-src-type="image/x-emf" /></body></html>').images[0].unreadable, undefined);
});

test("metafile: files without an EMF/WMF header never reach GDI+; ONENOTE_METAFILE=off disables it", async () => {
  const { metafileToPng, metafileSupported, looksLikeMetafile } = await import("../../dist/images/metafile.js");
  assert.equal(looksLikeMetafile(Buffer.from("<html>not an emf</html>".padEnd(100))), false);
  assert.equal(metafileSupported("win32", { ONENOTE_METAFILE: "off" }), false);
  assert.equal(metafileSupported("linux", {}), false);
  if (process.platform === "win32") await assert.rejects(metafileToPng(Buffer.alloc(200), "EMF"), /not a valid EMF/);
});

test("disk cache: a write drops the stored HTML and later reads of that page skip the disk", async () => {
  const { DiskCache } = await import("../../dist/onenote/disk-cache.js");
  const disk = new DiskCache(path.join(fs.mkdtempSync(path.join(os.tmpdir(), "dc-")), "c.sqlite"));
  let n = 0;
  const graph = { text: async () => `<html><body><p>v${++n}</p></body></html>` };
  const a = new OneNote(graph, ["me"]);
  a.diskCache = () => disk;
  assert.match((await a.getParsedPage("p1", { id: "p1", lastModifiedDateTime: "t0" })).markdown, /v1/);
  a.invalidate("p1"); // Graph keeps lastModified at "t0" after the write
  assert.equal(disk.getHtml("p1", false, "t0"), undefined);
  assert.match((await a.getParsedPage("p1", { id: "p1", lastModifiedDateTime: "t0" })).markdown, /v2/);
  a.invalidate("p1");
  assert.match((await a.getParsedPage("p1", { id: "p1", lastModifiedDateTime: "t0" })).markdown, /v3/);
});

test("ink fetch: the empty InkML document Graph sends for pages without ink counts as no ink", async () => {
  const { splitPageContent } = await import("../../dist/ink/fetch.js");
  const b = "BOUND";
  const part = (type, data) => `--${b}\r\nContent-Type: ${type}\r\n\r\n${data}\r\n`;
  const body = (ink) => Buffer.from(part("text/html", "<html><body><p>x</p></body></html>") + part("application/inkml+xml", ink) + `--${b}--\r\n`);
  const ct = `multipart/form-data; boundary=${b}`;
  const empty = '<?xml version="1.0"?><inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions/></inkml:ink>';
  assert.equal(splitPageContent(body(empty), ct).inkml, undefined);
  const real = '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:trace>0 0, 10 10</inkml:trace></inkml:ink>';
  assert.match(splitPageContent(body(real), ct).inkml, /trace/);
});

test("compose: to-do list items become tagged paragraphs (OneNote drops data-tag on li)", async () => {
  const { composeBody } = await import("../../dist/content/compose.js");
  const html = composeBody("- Punkt\n- [ ] offen\n- [x] fertig\n- Rest", "markdown");
  assert.match(html, /^<ul><li>Punkt<\/li><\/ul><p data-tag="to-do">offen<\/p><p data-tag="to-do:completed">fertig<\/p><ul><li>Rest<\/li><\/ul>/);
  assert.doesNotMatch(html, /<li[^>]*data-tag/);
});

test("compose: formulas are split where OneNote would cut them off, and temml hints are dropped", async () => {
  const { composeBody } = await import("../../dist/content/compose.js");
  const parts = (tex) => composeBody(`$${tex}$`, "markdown").match(/<math[\s>]/g).length;
  assert.equal(parts("E = mc^2"), 2); // "E = m" + "c^2": sent whole, OneNote stored only "E = m"
  assert.equal(parts("x = y \\frac{a}{b}"), 2);
  assert.equal(parts("\\sqrt{b^2-4ac}"), 1);
  const html = composeBody("$f(x) = \\lim_{n} x$", "markdown");
  assert.doesNotMatch(html, /\s(form|stretchy|lspace|rspace|fence)=|&#x2061;|<mrow><mrow/);
});

test("read: content after a self-closed <object /> (a PDF's printout images) is kept", () => {
  const p = parsePageHtml('<html><body><div><object data-attachment="a.pdf" type="application/pdf" data="https://x/1" /><img alt="Seite 1" src="https://x/2" width="700" height="1122" /><p>Nachher</p></div></body></html>');
  assert.equal(p.attachments.length, 1);
  assert.match(p.markdown, /\[Attachment 1: a\.pdf[^\]]*\]\s+\[Image 1: Seite 1 \(700x1122\)\]\s+Nachher/);
});
