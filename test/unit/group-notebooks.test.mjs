// Writes must go through the item's own location (group notebook), not the default one.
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

let server, client, tmp;
const seen = [];
const TOKEN = "t0k";
const text = (r) => r.content.map((c) => c.text ?? "").join("\n");

before(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-loc-"));
  server = http.createServer((req, res) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => {
      const url = new URL(req.url, "http://x");
      const m = /^\/v1\.0\/(me|groups\/g1)\/onenote\/(.*)$/.exec(url.pathname);
      const rel = m ? decodeURIComponent(m[2]) : "";
      seen.push(`${req.method} ${m?.[1]} ${rel}`);
      const json = (o, s = 200) => { res.writeHead(s, { "content-type": "application/json" }); res.end(JSON.stringify(o)); };
      if (!m) return json({ error: { code: "x", message: "bad" } }, 404);
      const grp = m[1] === "groups/g1";
      if (rel === "notebooks" && req.method === "GET") return json({ value: grp ? [{ id: "1-00000000-0000-gnb", displayName: "Team", sections: [{ id: "1-00000000-0000-gsec", displayName: "S" }], sectionGroups: [] }] : [] });
      if (rel === "sections/1-00000000-0000-gsec/pages" && req.method === "POST") return json({ id: "1-00000000-0000-gnew", title: "T", parentSection: { id: "1-00000000-0000-gsec" } }, 201);
      if (rel === "pages/1-00000000-0000-gnew/content" && req.method === "PATCH") { res.writeHead(204); return res.end(); }
      if (rel === "pages/1-00000000-0000-gnew/content" && req.method === "GET") { res.writeHead(200, { "content-type": "text/html" }); return res.end('<html><body><div id="div:{a}{1}" data-id="_default"><p>x</p></div></body></html>'); }
      if (rel === "pages/1-00000000-0000-gnew" && req.method === "DELETE") { res.writeHead(204); return res.end(); }
      if (rel === "notebooks/1-00000000-0000-gnb/sections" && req.method === "POST") return json({ id: "1-00000000-0000-gsec2", displayName: "N" }, 201);
      return json({ error: { code: "404", message: `no route ${req.method} ${rel}` } }, 404);
    });
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const cfg = loadConfig({
    ONENOTE_ACCESS_TOKEN: TOKEN,
    ONENOTE_GRAPH_ROOT: `http://127.0.0.1:${server.address().port}/v1.0`,
    ONENOTE_CACHE_DIR: path.join(tmp, "cache"),
    ONENOTE_DOWNLOAD_DIR: path.join(tmp, "dl"),
    ONENOTE_LOCATIONS: "me,groups/g1",
  });
  const auth = new Auth(cfg);
  const mcp = new McpServer({ name: "t", version: "1" });
  registerTools(mcp, { cfg, auth, onenote: new OneNote(new GraphClient(cfg, auth), cfg.locations) });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await mcp.connect(a);
  client = new Client({ name: "c", version: "1" });
  await client.connect(b);
});
after(async () => { await client?.close(); server?.close(); await fs.rm(tmp, { recursive: true, force: true }).catch(() => {}); });
const call = (name, args) => client.callTool({ name, arguments: args });

test("create, append, delete in a group notebook hit groups/g1 only", async () => {
  await call("onenote_list_notebooks", {});
  seen.length = 0;
  const r = await call("onenote_create_page", { title: "T", content: "hello", section_id: "1-00000000-0000-gsec" });
  assert.ok(!r.isError, text(r));
  const u = await call("onenote_update_page", { page_id: "1-00000000-0000-gnew", content: "more" });
  assert.ok(!u.isError, text(u));
  const d = await call("onenote_delete_page", { page_id: "1-00000000-0000-gnew", confirm: true });
  assert.ok(!d.isError, text(d));
  const s = await call("onenote_create_section", { notebook_id: "1-00000000-0000-gnb", name: "N" });
  assert.ok(!s.isError, text(s));
  const writes = seen.filter((x) => !x.startsWith("GET"));
  assert.deepEqual(writes, ["POST groups/g1 sections/1-00000000-0000-gsec/pages", "PATCH groups/g1 pages/1-00000000-0000-gnew/content", "DELETE groups/g1 pages/1-00000000-0000-gnew", "POST groups/g1 notebooks/1-00000000-0000-gnb/sections"]);
  assert.ok(seen.every((x) => x.split(" ")[1] === "groups/g1"));
});
