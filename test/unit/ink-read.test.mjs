// Ink parse/render, get_page modes, multi-location listing, transcripts, index sync + search (mock Graph, in-process MCP).
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import sharp from "sharp";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { parseInk, strokeBounds, decodeTrace } from "../../dist/ink/parse.js";
import { renderInkTiles } from "../../dist/ink/render.js";
import { loadConfig } from "../../dist/config.js";
import { Auth } from "../../dist/auth/msal.js";
import { GraphClient } from "../../dist/graph/client.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { registerTools } from "../../dist/tools/register.js";
import { closeAllIndexes } from "../../dist/search/db.js";

const wrap = (defs, body) => `<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions>${defs}</inkml:definitions>${body}</inkml:ink>`;
const ctx = (fmt, extra = "") => `<inkml:context xml:id="c0"><inkml:inkSource xml:id="s0"><inkml:traceFormat>${fmt}</inkml:traceFormat>${extra}</inkml:inkSource></inkml:context>`;
const ch = (n, u) => `<inkml:channel name="${n}" type="integer" units="${u}"/>`;

// ---------------------------------------------------------------- parse
test("ink parse: himetric X Y F, pressure is not a coordinate", () => {
  const p = parseInk(wrap(ctx(ch("X", "himetric") + ch("Y", "himetric") + ch("F", "dev")), `<inkml:trace>0 0 9000, 2540 0 9100, 2540 2540 9200</inkml:trace>`));
  const b = strokeBounds(p.strokes);
  assert.ok(Math.abs(b.right - b.left - 96 - p.strokes[0].width) < 0.5);
  assert.ok(p.strokes[0].pressure);
});

test("ink parse: cm, mm, inch units land at 96 dpi", () => {
  for (const [u, v, px] of [["cm", 2.54, 96], ["mm", 25.4, 96], ["in", 1, 96]]) {
    const p = parseInk(wrap(ctx(ch("X", u) + ch("Y", u)), `<inkml:trace>0 0, ${v} ${v}</inkml:trace>`));
    const s = p.strokes[0];
    assert.ok(Math.abs(s.points[1].x - px) < 0.01, u);
  }
});

test("ink parse: channel resolution (1000 steps per cm)", () => {
  const props = `<inkml:channelProperties><inkml:channelProperty channel="X" name="resolution" value="1000" units="1/cm"/></inkml:channelProperties>`;
  const p = parseInk(wrap(ctx(ch("X", "dev") + ch("Y", "dev"), props), `<inkml:trace>0 0, 1000 1000</inkml:trace>`));
  assert.ok(Math.abs(p.strokes[0].points[1].x - 96 / 2.54) < 0.01);
});

test("ink parse: brush width, colour, highlighter and a canvas transform", () => {
  const brushes =
    `<inkml:brush xml:id="b0"><inkml:brushProperty name="width" value="0.1" units="cm"/><inkml:brushProperty name="color" value="#FF0000"/></inkml:brush>` +
    `<inkml:brush xml:id="b1"><inkml:brushProperty name="width" value="0.5" units="cm"/><inkml:brushProperty name="transparency" value="191"/><inkml:brushProperty name="rasterOp" value="maskPen"/></inkml:brush>`;
  const c = `<inkml:context xml:id="c0"><inkml:inkSource><inkml:traceFormat>${ch("X", "cm")}${ch("Y", "cm")}</inkml:traceFormat></inkml:inkSource>` +
    `<inkml:canvasTransform><inkml:mapping type="affine"><inkml:matrix>2 0 10, 0 2 20, 0 0 1</inkml:matrix></inkml:mapping></inkml:canvasTransform></inkml:context>`;
  const p = parseInk(wrap(brushes + c, `<inkml:trace brushRef="#b0">0 0, 1 1</inkml:trace><inkml:trace brushRef="#b1">0 0, 1 1</inkml:trace>`));
  const [pen, hl] = p.strokes;
  assert.equal(pen.color, "#ff0000");
  assert.ok(Math.abs(pen.width - 0.1 * (96 / 2.54) * 2) < 0.01); // scaled by the transform
  assert.ok(Math.abs(pen.points[1].x - (96 / 2.54 * 2 + 10)) < 0.01);
  assert.ok(hl.highlighter && hl.opacity < 0.3);
});

test("ink parse: difference-coded trace, single point kept, no strokes", () => {
  assert.deepEqual(decodeTrace("10 20, '5 '5, \"1 \"0", 2), [[10, 20], [15, 25], [21, 30]]);
  const one = parseInk(wrap(ctx(ch("X", "himetric") + ch("Y", "himetric")), `<inkml:trace>100 100</inkml:trace>`));
  assert.equal(one.strokes[0].points.length, 1);
  assert.equal(parseInk("<html>no ink</html>").strokes.length, 0);
});

// ---------------------------------------------------------------- render
test("ink render: non-empty PNG inside the expected bounds", async () => {
  const p = parseInk(wrap(ctx(ch("X", "himetric") + ch("Y", "himetric")), `<inkml:trace>0 0, 5080 5080</inkml:trace>`));
  const budget = { remaining: 700_000 };
  const r = await renderInkTiles(p.strokes, { tilePx: 800, maxTiles: 4, tileOffset: 0, budget });
  assert.equal(r.tiles.length, 1);
  const { data, info } = await sharp(r.tiles[0].png).greyscale().raw().toBuffer({ resolveWithObject: true });
  assert.ok(info.width <= 800 && info.width > 100);
  assert.ok(data.some((v) => v < 128));
  assert.ok(budget.remaining < 700_000);
});

test("ink render: a very tall page is tiled, never above 32767 px", async () => {
  const p = parseInk(wrap(ctx(ch("X", "himetric") + ch("Y", "himetric")), `<inkml:trace>0 0, 100 2540000</inkml:trace><inkml:trace>0 0, 2540 10</inkml:trace>`));
  const r = await renderInkTiles(p.strokes, { tilePx: 1000, maxTiles: 4, tileOffset: 0, budget: { remaining: 5_000_000 } });
  assert.ok(r.total > 4);
  assert.equal(r.tiles.length, 4);
  assert.equal(r.nextOffset, 4);
  for (const t of r.tiles) assert.ok(t.width <= 32767 && t.height <= 32767 && t.height <= 1100);
  const more = await renderInkTiles(p.strokes, { tilePx: 1000, maxTiles: 4, tileOffset: 4, budget: { remaining: 5_000_000 } });
  assert.equal(more.tiles[0].index, 5);
});

// ---------------------------------------------------------------- tools
const TOKEN = "t";
const INK_A = wrap(ctx(ch("X", "himetric") + ch("Y", "himetric")), `<inkml:trace>0 0, 3000 3000, 6000 0</inkml:trace>`);
let tooManySections = false;
let onenote, server, tmp, client, port, inkVersion = 0, contentHits = 0;
const mp = (html, ink) => {
  const b = "BOUNDARY";
  return Buffer.from(`--${b}\r\nContent-Type: text/html\r\nContent-Disposition: form-data; name="Presentation"\r\n\r\n${html}\r\n--${b}\r\nContent-Type: application/inkml+xml\r\nContent-Disposition: form-data; name="InkML"\r\n\r\n${ink}\r\n--${b}--\r\n`);
};
const textOf = (r) => r.content.filter((c) => c.type === "text").map((c) => c.text).join("\n");
const hashOf = (t) => /ink_hash="([0-9a-f]+)"/.exec(t)?.[1];

const pg = (id, title, sec, nb, mod) => ({ id, title, createdDateTime: "2026-10-01T00:00:00Z", lastModifiedDateTime: mod, parentSection: { id: sec, displayName: sec }, parentNotebook: { id: nb, displayName: nb }, level: 0, order: 0 });
const PAGES = {
  "1-00000000-0000-pg-text": pg("1-00000000-0000-pg-text", "Plain", "1-00000000-0000-sec-1", "1-00000000-0000-nb-1", "2026-10-02T00:00:00Z"),
  "1-00000000-0000-pg-ink": pg("1-00000000-0000-pg-ink", "Whiteboard", "1-00000000-0000-sec-1", "1-00000000-0000-nb-1", "2026-10-03T00:00:00Z"),
  "1-00000000-0000-pg-noink": pg("1-00000000-0000-pg-noink", "Broken ink", "1-00000000-0000-sec-2", "1-00000000-0000-nb-1", "2026-10-04T00:00:00Z"),
  "1-00000000-0000-pg-grp": pg("1-00000000-0000-pg-grp", "Team page", "1-00000000-0000-gsec-1", "1-00000000-0000-gnb-1", "2026-10-05T00:00:00Z"),
};
const HTML = {
  "1-00000000-0000-pg-text": `<html><head><title>Plain</title></head><body><div data-id="_default"><p data-tag="to-do">Buy cables</p><p>Formula <math><mfrac><mi>a</mi><mn>2</mn></mfrac></math> done</p><p>Quokka facts</p><img src="http://x/e.emf" data-src-type="image/x-emf" /></div></body></html>`,
  "1-00000000-0000-pg-ink": `<html><head><title>Whiteboard</title></head><body><div data-id="_default"><p>Typed intro</p><!-- InkNode is not supported --></div></body></html>`,
  "1-00000000-0000-pg-noink": `<html><head><title>Broken ink</title></head><body><div><p>text</p><!-- InkNode is not supported --></div></body></html>`,
  "1-00000000-0000-pg-grp": `<html><head><title>Team page</title></head><body><div><p>Group notebook text</p></div></body></html>`,
};

before(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-ink-"));
  server = http.createServer((req, res) => {
    const url = new URL(req.url, "http://x");
    const m = /^\/v1\.0\/(me|groups\/g1)\/onenote\/(.*)$/.exec(url.pathname);
    const rel = m ? decodeURIComponent(m[2]) : "";
    const grp = m?.[1] === "groups/g1";
    const json = (o, s = 200) => { res.writeHead(s, { "content-type": "application/json" }); res.end(JSON.stringify(o)); };
    if (!m || req.headers.authorization !== `Bearer ${TOKEN}`) return json({ error: { code: "401", message: "no" } }, 401);
    if (rel === "notebooks") return json({ value: grp ? [{ id: "1-00000000-0000-gnb-1", displayName: "Team notebook", sections: [{ id: "1-00000000-0000-gsec-1", displayName: "Team notes" }], sectionGroups: [] }] : [{ id: "1-00000000-0000-nb-1", displayName: "Work", sections: [{ id: "1-00000000-0000-sec-1", displayName: "1-00000000-0000-sec-1" }, { id: "1-00000000-0000-sec-2", displayName: "1-00000000-0000-sec-2" }], sectionGroups: [] }] });
    if (rel === "notebooks/1-00000000-0000-nb-1") return json({ id: "1-00000000-0000-nb-1", displayName: "Work", sections: [{ id: "1-00000000-0000-sec-1", displayName: "1-00000000-0000-sec-1" }, { id: "1-00000000-0000-sec-2", displayName: "1-00000000-0000-sec-2" }], sectionGroups: [] });
    if (rel === "pages" && tooManySections) return json({ error: { code: "20266", message: "The number of maximum sections is exceeded for this request." } }, 400);
    const secPages = /^sections\/([^/]+)\/pages$/.exec(rel);
    if (secPages) return json({ value: Object.values(PAGES).filter((p) => p.parentSection.id === secPages[1]) });
    const prev = /^pages\/([^/]+)\/preview$/.exec(rel);
    if (prev) return json({ previewText: `preview of ${prev[1]}` });
    const meta = /^pages\/([^/]+)$/.exec(rel);
    if (meta) return PAGES[meta[1]] ? json(PAGES[meta[1]]) : json({ error: { code: "20102", message: "nf" } }, 404);
    const content = /^pages\/([^/]+)\/content$/.exec(rel);
    if (content) {
      contentHits++;
      const id = content[1];
      if (id === "1-00000000-0000-pg-ink" && url.searchParams.get("includeInkML") === "true") {
        assert.equal(req.headers.accept, "*/*", "no Accept header may be sent for includeInkML");
        res.writeHead(200, { "content-type": 'multipart/form-data; boundary="BOUNDARY"' });
        return res.end(mp(HTML[id], inkVersion ? INK_A.replace("6000 0", "6000 900") : INK_A));
      }
      res.writeHead(200, { "content-type": "text/html" });
      return res.end(HTML[id]);
    }
    json({ error: { code: "404", message: `no route ${rel}` } }, 404);
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  port = server.address().port;
  const cfg = loadConfig({
    ONENOTE_ACCESS_TOKEN: TOKEN,
    ONENOTE_GRAPH_ROOT: `http://127.0.0.1:${port}/v1.0`,
    ONENOTE_CACHE_DIR: path.join(tmp, "cache"),
    ONENOTE_DOWNLOAD_DIR: path.join(tmp, "dl"),
    ONENOTE_LOCATIONS: "me,groups/g1",
  });
  const auth = new Auth(cfg);
  onenote = new OneNote(new GraphClient(cfg, auth), cfg.locations);
  const mcp = new McpServer({ name: "t", version: "1" });
  registerTools(mcp, { cfg, auth, onenote });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await mcp.connect(a);
  client = new Client({ name: "c", version: "1" });
  await client.connect(b);
});

after(async () => {
  await client?.close();
  server?.close();
  closeAllIndexes();
  await fs.rm(tmp, { recursive: true, force: true }).catch(() => {});
});

const call = (name, args) => client.callTool({ name, arguments: args });

test("lists notebooks from every location", async () => {
  const t = textOf(await call("onenote_list_notebooks", {}));
  assert.match(t, /Work/);
  assert.match(t, /Team notebook \(groups\/g1\)/);
});

test("get_page modes: text has math, tag, EMF placeholder, metadata; no images", async () => {
  const r = await call("onenote_get_page", { page_id: "1-00000000-0000-pg-text", mode: "text" });
  const t = textOf(r);
  assert.match(t, /\$\\frac\{a\}\{2\}\$/);
  assert.match(t, /\[ \] Buy cables/);
  assert.match(t, process.platform === "win32" ? /Image 1 \(EMF\)/ : /EMF image 1, not decodable/);
  assert.match(t, /Level: 0/);
  assert.equal(r.content.filter((c) => c.type === "image").length, 0);
});

test("a page in a group notebook is read through its own location", async () => {
  await call("onenote_list_notebooks", {});
  await call("onenote_list_pages", { section_id: "1-00000000-0000-gsec-1" });
  const t = textOf(await call("onenote_get_page", { page_id: "1-00000000-0000-pg-grp", mode: "text" }));
  assert.match(t, /Group notebook text/);
});

test("list_pages preview, capped at 20", async () => {
  const t = textOf(await call("onenote_list_pages", { section_id: "1-00000000-0000-sec-1", include_preview: true }));
  assert.match(t, /preview: preview of 1-00000000-0000-pg-ink/);
});

test("mode=full: ink tiles, then a saved transcript replaces the image; changed ink invalidates it", async () => {
  const r1 = await call("onenote_get_page", { page_id: "1-00000000-0000-pg-ink", mode: "full" });
  assert.ok(r1.content.some((c) => c.type === "image" && c.mimeType === "image/png"));
  const hash = hashOf(textOf(r1));
  assert.ok(hash);
  await call("onenote_save_ink_transcript", { page_id: "1-00000000-0000-pg-ink", text: "zebra crossing", ink_hash: hash });
  const r2 = await call("onenote_get_page", { page_id: "1-00000000-0000-pg-ink", mode: "full" });
  assert.equal(r2.content.filter((c) => c.type === "image").length, 0);
  assert.match(textOf(r2), /zebra crossing/);
  const forced = await call("onenote_get_page_ink", { page_id: "1-00000000-0000-pg-ink", force_render: true });
  assert.ok(forced.content.some((c) => c.type === "image"));
  inkVersion = 1; // same lastModified, different strokes
  const r3 = await call("onenote_get_page", { page_id: "1-00000000-0000-pg-ink", mode: "full" });
  assert.ok(r3.content.some((c) => c.type === "image"));
  assert.doesNotMatch(textOf(r3), /zebra/);
  inkVersion = 0;
});

test("ink expected but not returned is reported", async () => {
  const r = await call("onenote_get_page_ink", { page_id: "1-00000000-0000-pg-noink" });
  assert.match(textOf(r), /Ink expected but not returned/);
  // Desktop OneNote, when switched on, delivers the ink Graph leaves out; its failure is no error of its own.
  onenote.desktopInk = async (id) => (assert.equal(id, "1-00000000-0000-pg-noink"), wrap(ctx(ch("X", "px") + ch("Y", "px")), `<inkml:trace>0 0, 50 40</inkml:trace>`));
  const d = await call("onenote_get_page_ink", { page_id: "1-00000000-0000-pg-noink" });
  assert.match(textOf(d), /1 strokes rendered/);
  assert.ok(d.content.some((c) => c.type === "image"));
  onenote.desktopInk = async () => { throw new Error("not open"); };
  assert.match(textOf(await call("onenote_get_page_ink", { page_id: "1-00000000-0000-pg-noink" })), /Ink expected but not returned/);
  onenote.desktopInk = undefined;
  // Ink that OneNote holds as written words (InkWord) is not in Graph's answer: the desktop's ink is used instead.
  onenote.desktopXml = async () => "<one:Page><one:InkWord/></one:Page>";
  onenote.desktopInk = async () => wrap(ctx(ch("X", "px") + ch("Y", "px")), "<inkml:trace>0 0, 50 40</inkml:trace>".repeat(5));
  assert.match(textOf(await call("onenote_get_page_ink", { page_id: "1-00000000-0000-pg-ink", force_render: true })), /5 strokes rendered/);
  onenote.desktopInk = onenote.desktopXml = undefined;
});

test("sync_index + search: body hit, ink transcript hit, tags, re-sync fetches only changed pages", async () => {
  const s1 = textOf(await call("onenote_sync_index", { notebook_id: "1-00000000-0000-nb-1" }));
  assert.match(s1, /3 page\(s\) fetched, 0 remaining/);
  const body = textOf(await call("onenote_search", { query: "quokka", mode: "fulltext" }));
  assert.match(body, /Plain/);
  const ink = textOf(await call("onenote_search", { query: "zebra", mode: "fulltext" }));
  assert.match(ink, /Whiteboard/);
  assert.match(ink, /\[ink\]/);
  assert.doesNotMatch(textOf(await call("onenote_search", { query: "quokka", section_id: "1-00000000-0000-sec-2" })), /Plain/);
  const tag = textOf(await call("onenote_search", { tag: "to-do" }));
  assert.match(tag, /Plain/);
  const tags = textOf(await call("onenote_search", { action: "list_tags" }));
  assert.match(tags, /to-do: 1 open/);
  const before = contentHits;
  PAGES["1-00000000-0000-pg-text"].lastModifiedDateTime = "2026-10-09T00:00:00Z";
  const s2 = textOf(await call("onenote_sync_index", { notebook_id: "1-00000000-0000-nb-1" }));
  assert.match(s2, /1 page\(s\) fetched/);
  assert.equal(contentHits - before, 1);
});

test("search mode=title: when Graph refuses the unscoped query (20266), titles come from the index", async () => {
  tooManySections = true;
  try {
    const t = textOf(await call("onenote_search", { query: "whiteboard", mode: "title" }));
    assert.match(t, /titles from the local index/);
    assert.match(t, /Whiteboard/);
    assert.doesNotMatch(t, /Plain/);
  } finally {
    tooManySections = false;
  }
});

test("sync_index stops at max_pages and is resumable", async () => {
  for (const p of Object.values(PAGES)) p.lastModifiedDateTime = "2026-11-01T00:00:00Z";
  const a = textOf(await call("onenote_sync_index", { notebook_id: "1-00000000-0000-nb-1", max_pages: 1 }));
  assert.match(a, /1 page\(s\) fetched, 2 remaining/);
  const b = textOf(await call("onenote_sync_index", { notebook_id: "1-00000000-0000-nb-1" }));
  assert.match(b, /2 page\(s\) fetched, 0 remaining/);
});
