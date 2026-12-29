// The index between syncs: reads, writes, background sync; search inside words; append to an existing page; cancelling.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { InMemoryTransport } from "@modelcontextprotocol/sdk/inMemory.js";
import { loadConfig } from "../../dist/config.js";
import { Auth } from "../../dist/auth/msal.js";
import { composeInline } from "../../dist/content/compose.js";
import { GraphClient } from "../../dist/graph/client.js";
import { Throttle } from "../../dist/graph/throttle.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { closeAllIndexes, openIndex } from "../../dist/search/db.js";
import { backgroundSync, indexRead } from "../../dist/search/live.js";
import { accountDir } from "../../dist/storage.js";
import { registerTools } from "../../dist/tools/register.js";
import { withSignal } from "../../dist/tools/signal.js";

const T0 = "2026-10-01T00:00:00Z";
const section = { id: "1-00000000-0000-S", displayName: "Notes", lastModifiedDateTime: T0 };
const pages = new Map();
const put = (id, title, body, extra = {}) => pages.set(id, { id, title, body, lastModifiedDateTime: T0, createdDateTime: T0, parentSection: { id: "1-00000000-0000-S", displayName: "Notes" }, parentNotebook: { id: "1-00000000-0000-N", displayName: "Book" }, ...extra });
const reqs = [];
let srv, tmp, cfg, auth, onenote, client, hang;

before(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-live-"));
  put("1-00000000-0000-a", "Fourier", "<p>[Image 1] nothing here</p>");
  put("1-00000000-0000-b", "Limits", "<p>Der Grenzwertsatz und die Grenzwerte</p>");
  put("1-00000000-0000-c", "Übungen", "<p>buy milk [ ] now</p>");
  srv = http.createServer(async (req, res) => {
    let body = "";
    for await (const c of req) body += c;
    const url = new URL(req.url, "http://x");
    const rel = decodeURIComponent(url.pathname.replace("/v1.0/me/onenote/", ""));
    reqs.push(`${req.method} ${rel}`);
    const json = (o, s = 200) => { res.writeHead(s, { "content-type": "application/json" }); res.end(JSON.stringify(o)); };
    if (rel === "slow") return void (hang = res);
    if (rel === "notebooks") return json({ value: [{ id: "1-00000000-0000-N", displayName: "Book", sections: [section] }] });
    if (rel === "sections/1-00000000-0000-S/pages" && req.method === "GET") {
      const m = /contains\(tolower\(title\),'([^']*)'\)/.exec(url.searchParams.get("$filter") ?? "");
      return json({ value: [...pages.values()].filter((p) => !m || p.title.toLowerCase().includes(m[1])).map(({ body: _, ...p }) => p) });
    }
    if (rel === "sections/1-00000000-0000-S/pages") {
      // Like Graph: a new page has no title for a while.
      put("1-00000000-0000-new", "", /<body[^>]*>([\s\S]*)<\/body>/.exec(body)[1]);
      return json({ id: "1-00000000-0000-new" }, 201);
    }
    const p = pages.get(/^pages\/([^/]+)/.exec(rel)?.[1]);
    if (!p) return json({ error: { code: "20102", message: "not found" } }, 404);
    if (req.method === "PATCH") { p.body += JSON.parse(body)[0].content; return json({}, 204); }
    if (req.method === "DELETE") { pages.delete(p.id); return json({}, 204); }
    if (rel.endsWith("/content")) { res.writeHead(200, { "content-type": "text/html" }); return res.end(`<html><head><title>${p.title}</title></head><body>${p.body}</body></html>`); }
    const { body: _, ...meta } = p;
    json(meta);
  });
  await new Promise((r) => srv.listen(0, "127.0.0.1", r));
  cfg = loadConfig({ ONENOTE_ACCESS_TOKEN: "t", ONENOTE_GRAPH_ROOT: `http://127.0.0.1:${srv.address().port}/v1.0`, ONENOTE_CACHE_DIR: path.join(tmp, "cache"), ONENOTE_DOWNLOAD_DIR: path.join(tmp, "dl"), ONENOTE_VERSION_DAYS: "0" });
  auth = new Auth(cfg);
  onenote = new OneNote(new GraphClient(cfg, auth), cfg.locations);
  const mcp = new McpServer({ name: "t", version: "1" });
  registerTools(mcp, { cfg, auth, onenote });
  const [x, y] = InMemoryTransport.createLinkedPair();
  await mcp.connect(x);
  client = new Client({ name: "c", version: "1" });
  await client.connect(y);
});
after(async () => {
  await client.close();
  closeAllIndexes();
  srv.closeAllConnections();
  srv.close();
  await fs.rm(tmp, { recursive: true, force: true });
});
const call = async (name, args) => (await client.callTool({ name, arguments: args })).content.map((c) => c.text ?? "").join("\n");
const db = () => openIndex(accountDir(cfg, auth.accountId));
const count = () => db().prepare("SELECT COUNT(*) AS n FROM pages").get().n;

test("reading a page before the first sync indexes nothing, so the search does not take one page for all", async () => {
  await call("onenote_get_page", { page_id: "1-00000000-0000-a" });
  assert.equal(count(), 0);
  assert.equal(await backgroundSync(cfg, auth, onenote), false);
});

test("search: parts of words, some of the words, and a snippet that shows the match despite brackets in the text", async () => {
  assert.match(await call("onenote_sync_index", {}), /3 page\(s\) fetched, 0 remaining/);
  assert.match(await call("onenote_search", { query: "werte" }), /Limits[\s\S]*\[body\] Der Grenzwertsatz und die Grenz\[werte\]/);
  assert.match(await call("onenote_search", { query: "grenzwert satz" }), /1 matching[\s\S]*Limits/);
  assert.match(await call("onenote_search", { query: "bungen" }), /\[title\] Ü\[bungen\]/);
  assert.match(await call("onenote_search", { query: "fourier" }), /\[title\] \[Fourier\]/);
  assert.match(await call("onenote_search", { query: "milk unicorn" }), /No page has all words[\s\S]*Übungen/);
  assert.match(await call("onenote_search", { query: "unicorn" }), /No pages matched/);
});

test("a changed page is indexed when it is read, a deleted one leaves the index", async () => {
  Object.assign(pages.get("1-00000000-0000-b"), { body: "<p>Taylorreihe</p>", lastModifiedDateTime: "2026-10-02T00:00:00Z" });
  onenote.clearCaches();
  await call("onenote_get_page", { page_id: "1-00000000-0000-b" });
  assert.match(await call("onenote_search", { query: "taylorreihe" }), /Limits/);
  put("1-00000000-0000-gone", "Gone", "<p>x</p>");
  await call("onenote_get_page", { page_id: "1-00000000-0000-gone" });
  assert.equal(count(), 4);
  await call("onenote_delete_page", { page_id: "1-00000000-0000-gone", confirm: true });
  assert.equal(count(), 3);
});

test("if_exists=append: a second entry goes to the page just created, although Graph does not list its title yet", async () => {
  const entry = (content) => call("onenote_create_page", { section_id: "1-00000000-0000-S", title: "Journal: 29.12.26", content, if_exists: "append" });
  assert.match(await entry("Morning **swim**"), /Created page/);
  assert.match(await call("onenote_search", { query: "swim" }), /Journal: 29\.12\.26/);
  onenote.createdTitles.clear(); // as in a second server: only the index knows the title
  assert.match(await entry("Evening walk"), /Appended to the existing page "Journal: 29\.12\.26"[\s\S]*Page id: 1-00000000-0000-new/);
  assert.equal(reqs.filter((r) => r === "POST sections/1-00000000-0000-S/pages").length, 1);
  assert.match(pages.get("1-00000000-0000-new").body, /swim[\s\S]*Evening walk/);
});

test("the section of a changed page is listed again although Graph keeps its old time; the background sync does it", async () => {
  pages.get("1-00000000-0000-new").title = "Journal: 29.12.26";
  assert.equal(await backgroundSync(cfg, auth, onenote), false, "a sync ran just now");
  db().prepare("UPDATE sync_state SET value = '2026-01-01T00:00:00Z' WHERE key = 'last_sync'").run();
  assert.equal(await backgroundSync(cfg, auth, onenote), true);
  assert.match(await call("onenote_search", { query: "evening" }), /Journal: 29\.12\.26/);
  assert.equal(await backgroundSync(cfg, auth, onenote), false);
});

test("text read without its ink does not hide the ink from the next sync", async () => {
  const get = () => db().prepare("SELECT last_modified, ink_hash, ink_pending FROM pages WHERE id = '1-00000000-0000-a'").get();
  db().prepare("UPDATE pages SET ink_hash = 'h', ink_pending = 1, last_modified = 'old' WHERE id = '1-00000000-0000-a'").run();
  const page = { id: "1-00000000-0000-a", title: "Fourier", lastModifiedDateTime: "2026-12-01T00:00:00Z", parentSection: { id: "1-00000000-0000-S" } };
  indexRead(db(), page, { html: "<html><body><!-- InkNode is not supported --><p>typed</p></body></html>", inkExpected: true }, false);
  assert.deepEqual({ ...get() }, { last_modified: "old", ink_hash: "h", ink_pending: 1 });
  assert.match(await call("onenote_search", { query: "typed" }), /Fourier/);
  assert.match(await call("onenote_search", { action: "list_untranscribed" }), /1 page\(s\) with handwriting[\s\S]*Fourier[\s\S]*id: 1-00000000-0000-a/);
});

test("table cells: inline markdown and math, markup stays text", () => {
  assert.equal(composeInline("**a** & <b>x</b>"), "<strong>a</strong> &amp; &lt;b&gt;x&lt;/b&gt;");
  assert.match(composeInline("$x^2$"), /^<math/);
  assert.equal(composeInline("1. no list\nsecond"), "1. no list<br />second");
  assert.doesNotMatch(composeInline("[x](javascript:alert(1))"), /javascript/);
});

test("cancelling a call ends a running read without a retry, and sends nothing afterwards", { timeout: 10_000 }, async () => {
  const ac = new AbortController();
  const n = reqs.length;
  const read = withSignal(ac.signal, () => onenote.graph.get("slow"));
  while (!hang) await new Promise((r) => setTimeout(r, 5));
  ac.abort();
  await assert.rejects(read, /cancelled/);
  await assert.rejects(withSignal(ac.signal, () => onenote.graph.json("PATCH", "pages/1-00000000-0000-a/content", { json: [] })), /cancelled/);
  assert.equal(reqs.length, n + 1);
});

test("throttle: the minute limit is shared through the state file", async () => {
  let t = 1e6;
  const o = { concurrency: 5, perMinute: 2, perHour: 100, maxWaitMs: 1000, stateFile: path.join(tmp, "log.json"), now: () => t, sleep: async (ms) => void (t += ms) };
  const [a, b] = [new Throttle(o), new Throttle(o)];
  await a.run(async () => {});
  await b.run(async () => {});
  await assert.rejects(a.run(async () => {}), /retry in about 60 s/);
});

test("reading asks for metadata and content at the same time; after a list the metadata is not asked for again", async () => {
  onenote.clearCaches();
  const id = "1-00000000-0000-c";
  let n = reqs.length;
  await call("onenote_get_page", { page_id: id });
  assert.deepEqual(reqs.slice(n).sort(), [`GET pages/${id}`, `GET pages/${id}/content`]);
  onenote.clearCaches();
  await call("onenote_list_pages", { section_id: "Book / Notes" });
  n = reqs.length;
  assert.match(await call("onenote_get_page", { page_id: id }), /Übungen/);
  assert.deepEqual(reqs.slice(n), [`GET pages/${id}/content`]);
});
