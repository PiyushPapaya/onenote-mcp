// onenote_versions: snapshot before writes, list/read/restore, write cancelled when the snapshot fails.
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
import { GraphClient } from "../../dist/graph/client.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { registerTools } from "../../dist/tools/register.js";

let server, client, tmp, base;
const seen = [];
const bodies = [];
let text = "first";

before(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-ver-"));
  server = http.createServer((req, res) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => {
      const url = new URL(req.url, "http://x");
      const rel = decodeURIComponent(url.pathname.replace(/^\/v1\.0\/me\/onenote\//, ""));
      seen.push(`${req.method} ${rel}`);
      const json = (o, s = 200) => { res.writeHead(s, { "content-type": "application/json" }); res.end(JSON.stringify(o)); };
      if (rel === "pages/1-00000000-0000-p1/content" && req.method === "GET") {
        res.writeHead(200, { "content-type": "text/html" });
        return res.end(`<html><head><title>T</title></head><body><div id="div:{a}{1}"><p>${text}</p><img src="${base}/me/onenote/resources/r1/$value" /></div></body></html>`);
      }
      if (rel === "pages/1-00000000-0000-p1/content" && req.method === "PATCH") { text = "second"; res.writeHead(204); return res.end(); }
      if (rel === "pages/1-00000000-0000-p1" && req.method === "DELETE") { res.writeHead(204); return res.end(); }
      if (rel === "pages/1-00000000-0000-p1") return json({ id: "1-00000000-0000-p1", title: "T", lastModifiedDateTime: "2026-01-01T00:00:00Z", parentSection: { id: "1-00000000-0000-s1" } });
      if (rel === "pages/1-00000000-0000-bad/content") { res.writeHead(200, { "content-type": "text/html" }); return res.end('<html><body><div id="div:{z}{1}"><p>b</p></div></body></html>'); }
      if (rel === "pages/1-00000000-0000-bad") return json({ error: { code: "20102", message: "broken" } }, 500);
      if (rel === "resources/r1/$value") { res.writeHead(200, { "content-type": "image/png" }); return res.end(Buffer.from("PNGDATA")); }
      if (rel === "sections/1-00000000-0000-s1/pages" && req.method === "POST") { bodies.push(Buffer.concat(chunks).toString("latin1")); return json({ id: "restored1", title: "T" }, 201); }
      return json({ error: { code: "404", message: `no route ${req.method} ${rel}` } }, 404);
    });
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  base = `http://127.0.0.1:${server.address().port}/v1.0`;
  const cfg = loadConfig({ ONENOTE_ACCESS_TOKEN: "t", ONENOTE_GRAPH_ROOT: base, ONENOTE_CACHE_DIR: path.join(tmp, "cache") });
  cfg.allowedHosts.add(new URL(base).host);
  const auth = new Auth(cfg);
  const mcp = new McpServer({ name: "t", version: "1" });
  registerTools(mcp, { cfg, auth, onenote: new OneNote(new GraphClient(cfg, auth), cfg.locations) });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await mcp.connect(a);
  client = new Client({ name: "c", version: "1" });
  await client.connect(b);
});
after(async () => { await client?.close(); server?.close(); await fs.rm(tmp, { recursive: true, force: true }).catch(() => {}); });

const call = async (name, args) => {
  const r = await client.callTool({ name, arguments: args });
  return { text: r.content.map((c) => c.text).join("\n"), isError: r.isError };
};

test("versions: a write snapshots the page first; list, read and restore it", async () => {
  const w = await call("onenote_update_page", { page_id: "1-00000000-0000-p1", content: "<p>more</p>" });
  assert.ok(!w.isError, w.text);
  const firstGet = seen.findIndex((s) => s === "GET pages/1-00000000-0000-p1/content");
  assert.ok(firstGet >= 0 && firstGet < seen.findIndex((s) => s.startsWith("PATCH")), seen.join("\n"));

  // A second write in the same minute reuses the snapshot.
  await call("onenote_update_page", { page_id: "1-00000000-0000-p1", content: "<p>again</p>" });
  const list = await call("onenote_versions", { action: "list", page_id: "1-00000000-0000-p1" });
  assert.match(list.text, /1 version\(s\)/);
  const id = Number(/version (\d+)/.exec(list.text)[1]);
  assert.match(list.text, /before update/);
  assert.match(list.text, /1 file\(s\)/);

  const read = await call("onenote_versions", { action: "read", version_id: id });
  assert.match(read.text, /first/);

  const restored = await call("onenote_versions", { action: "restore", version_id: id });
  assert.ok(!restored.isError, restored.text);
  assert.match(restored.text, /restored1/);
  assert.match(bodies[0], /PNGDATA/);
  assert.match(bodies[0], /first/);
});

test("versions: a manual snapshot of changed content is a new version", async () => {
  const r = await call("onenote_versions", { action: "snapshot", page_id: "1-00000000-0000-p1" });
  assert.match(r.text, /Saved/);
  assert.match((await call("onenote_versions", { action: "list" })).text, /Newest version of 1 page/);
});

test("versions: a delete right after an update still keeps the last state", async () => {
  text = "third"; // changed elsewhere after the manual snapshot
  await call("onenote_update_page", { page_id: "1-00000000-0000-p1", content: "<p>x</p>" }); // within the same-call window: no snapshot
  text = "fourth";
  const d = await call("onenote_delete_page", { page_id: "1-00000000-0000-p1", confirm: true });
  assert.ok(!d.isError, d.text);
  const list = await call("onenote_versions", { action: "list", page_id: "1-00000000-0000-p1" });
  assert.match(list.text, /before delete/);
  const id = Number(/version (\d+)/.exec(list.text)[1]);
  assert.match((await call("onenote_versions", { action: "read", version_id: id })).text, /fourth/);
});

test("versions: when the snapshot fails the page is not changed", async () => {
  seen.length = 0;
  const w = await call("onenote_update_page", { page_id: "1-00000000-0000-bad", content: "<p>x</p>" });
  assert.ok(w.isError);
  assert.match(w.text, /not changed/);
  assert.ok(!seen.some((s) => s.startsWith("PATCH")), seen.join("\n"));
});
