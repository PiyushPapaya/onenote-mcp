// Write safety: private addresses, sanitizing, credential files, no silent data loss.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { loadConfig } from "../../dist/config.js";
import { Auth } from "../../dist/auth/msal.js";
import { GraphClient } from "../../dist/graph/client.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { isPrivateIp, guardedLookup } from "../../dist/content/outgoing.js";
import { sanitizeRawHtml } from "../../dist/content/compose.js";
import { assertNoLostMedia, deleteElement } from "../../dist/onenote/write.js";
import { movePage, operationStatus } from "../../dist/onenote/structure.js";
import { exportPages } from "../../dist/content/export.js";
import { pageHasInk } from "../../dist/ink/detect.js";

let server, onenote, tmp;
const seen = [];
const PAGE = '<html><head><title>T</title></head><body><div id="div:{a}{1}"><p id="p:{b}{2}">x</p><img id="img:{c}{3}" src="https://graph.invalid/res/1/$value" /></div></body></html>';

before(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-rw-"));
  server = http.createServer((req, res) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => {
      const url = new URL(req.url, "http://x");
      const rel = decodeURIComponent(url.pathname.replace(/^\/v1\.0\/me\/onenote\//, ""));
      seen.push(`${req.method} ${rel}`);
      const json = (o, s = 200) => { res.writeHead(s, { "content-type": "application/json" }); res.end(JSON.stringify(o)); };
      if (req.method === "PATCH") return json({ error: { code: "10001", message: "nope" } }, 400);
      if (rel === "pages/ink/content") { res.writeHead(200, { "content-type": "text/html" }); return res.end("<html><body><!-- InkNode is not supported --></body></html>"); }
      if (rel === "pages/p1/content") { res.writeHead(200, { "content-type": "text/html" }); return res.end(PAGE); }
      if (rel === "pages/p1") return json({ id: "p1", title: "T", lastModifiedDateTime: "2026-01-01T00:00:00Z" });
      if (rel === "pages/p1/copyToSection") return json({ error: { code: "501", message: "no" } }, 501);
      if (rel === "sections/s2/pages" && req.method === "POST") return json({ id: "copy1", title: "T" }, 201);
      if (req.method === "DELETE") { res.writeHead(204); return res.end(); }
      return json({ error: { code: "404", message: `no route ${req.method} ${rel}` } }, 404);
    });
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const cfg = loadConfig({
    ONENOTE_ACCESS_TOKEN: "t",
    ONENOTE_GRAPH_ROOT: `http://127.0.0.1:${server.address().port}/v1.0`,
    ONENOTE_CACHE_DIR: path.join(tmp, "cache"),
    ONENOTE_DOWNLOAD_DIR: path.join(tmp, "dl"),
  });
  const auth = new Auth(cfg);
  onenote = new OneNote(new GraphClient(cfg, auth), cfg.locations);
});
after(async () => { server?.close(); await fs.rm(tmp, { recursive: true, force: true }).catch(() => {}); });

test("SSRF: IPv4 hidden in IPv6 (hex form, NAT64, 6to4, compat) is private", () => {
  for (const ip of ["::ffff:7f00:1", "::ffff:a9fe:a9fe", "::127.0.0.1", "64:ff9b::7f00:1", "2002:7f00:1::", "fec0::1", "2001:db8::1", "0:0:0:0:0:ffff:c0a8:1"]) {
    assert.ok(isPrivateIp(ip), ip);
  }
  assert.ok(!isPrivateIp("2606:4700::1111"));
  assert.ok(!isPrivateIp("::ffff:808:808"));
});

test("SSRF: the connect-time lookup refuses names that resolve to loopback (DNS rebinding)", async () => {
  const err = await new Promise((resolve) => guardedLookup("localhost", {}, (e) => resolve(e)));
  assert.match(String(err?.message), /Refusing to connect/);
});

test("sanitizer strips javascript: URLs hidden with control characters", () => {
  const out = sanitizeRawHtml('<a href="java\tscript:alert(1)">x</a><a href=" \njavascript:1">y</a><a href="https://ok">z</a>');
  assert.doesNotMatch(out, /script:/i);
  assert.match(out, /https:\/\/ok/);
});

test("delete without force stops before any body rewrite and says what a rewrite loses", async () => {
  seen.length = 0;
  await assert.rejects(deleteElement(onenote, "p1", "p:{b}{2}", false), /images and handwriting/);
  assert.equal(seen.filter((s) => s.startsWith("PATCH")).length, 2, "native delete and replace were tried, no body replace");
});

test("move: a manual copy that lost an image never deletes the original", async () => {
  seen.length = 0;
  const r = await movePage(onenote, { pageId: "p1", sectionId: "s2", allowInkLoss: false });
  assert.equal(r.deleted, false);
  assert.ok(!seen.some((s) => s.startsWith("DELETE")), seen.join("\n"));
  assert.match(r.notes.join(" "), /kept/);
});

test("pageHasInk: also true when Graph only sends the InkNode marker", async () => {
  assert.equal(await pageHasInk(onenote, "p1"), false);
  assert.equal(await pageHasInk(onenote, "ink"), true);
});

test("replace/delete of a container with images needs force; the image itself or a replacement with it does not", async () => {
  const guard = (target, html, force = false) => assertNoLostMedia(onenote, "p1", target, html, force);
  await assert.rejects(guard("div:{a}{1}", "<p>new</p>"), /1 image\/file/);
  await guard("div:{a}{1}", "<p>new</p>", true);
  await guard("div:{a}{1}", '<img src="name:x" />');
  await guard("img:{c}{3}", "");
  await guard("p:{b}{2}", "");
});

test("operation status never sends the token to a foreign host", async () => {
  for (const u of ["https://evil.example/op", "https://graph.microsoft.com.evil.example/op", "https://graph.microsoft.com@evil.example/op"]) {
    await assert.rejects(operationStatus(onenote, u), /Refusing to send credentials/);
  }
});

test("export md never overwrites an earlier export", async () => {
  const dir = path.join(tmp, "exp");
  const fake = { getParsedPage: async () => ({ markdown: "hi" }) };
  const run = async () => path.basename((await exportPages(fake, [{ id: "p", title: "T" }], dir, "T", "md")).files[0]);
  assert.equal(await run(), "T.md");
  assert.equal(await run(), "T-2.md");
});
