// Write-side tests: tools are registered on a fake server and run against a local mock Graph.
import { test, before, after, beforeEach } from "node:test";
import assert from "node:assert/strict";
import http from "node:http";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import sharp from "sharp";
import { loadConfig } from "../../dist/config.js";
import { GraphClient } from "../../dist/graph/client.js";
import { OneNote } from "../../dist/onenote/pages.js";
import { registerWriteTools } from "../../dist/tools/write.js";
import { isPrivateIp } from "../../dist/content/outgoing.js";
import { composeBody } from "../../dist/content/compose.js";
import { lastOutlineIdIn } from "../../dist/onenote/write.js";

let srv, port, tmp;
let reqs;
let mode;
const tools = new Map();

const IDS_HTML = `<html><head><title>T</title></head><body>
<div id="div:{a}{1}" data-id="_default" style="position:absolute;left:48px;top:120px"><p id="p:{x}{2}">first</p></div>
<div id="div:{b}{3}" style="position:absolute;left:48px;top:600px"><p id="p:{y}{4}" data-tag="to-do">buy milk</p>
<table id="table:{t}{5}" border="1"><tr id="tr:{r1}{6}"><td id="td:{c1}{7}">A</td><td>B</td></tr><tr><td>1</td><td>2</td></tr></table></div>
</body></html>`;
const PLAIN_HTML = (R) => `<html><head><title>Src</title><meta name="created" content="2026-01-02T03:04:05.0000000" /></head><body>
<div data-id="_default" id="div:{a}{1}"><p>hello</p><img src="${R}/resources/r1/$value" data-fullres-src="${R}/resources/r1/$value" width="10" height="10" />
<object data-attachment="f.pdf" data="${R}/resources/r2/$value" type="application/pdf" /><p>after the file</p></div></body></html>`;

before(async () => {
  tmp = await fs.mkdtemp(path.join(os.tmpdir(), "onenote-write-"));
  srv = http.createServer((req, res) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => {
      const body = Buffer.concat(chunks);
      const url = new URL(req.url, "http://x");
      const rec = { method: req.method, path: url.pathname, query: url.search, body, type: req.headers["content-type"] ?? "" };
      reqs.push(rec);
      const R = `http://127.0.0.1:${port}/v1.0/me/onenote`;
      const json = (code, obj, headers = {}) => {
        res.writeHead(code, { "content-type": "application/json", ...headers });
        res.end(JSON.stringify(obj));
      };
      if (body.length > 4_000_000) return json(413, { error: { code: "413", message: "too large" } });
      const p = url.pathname.replace("/v1.0/me/onenote/", "");
      if (req.method === "POST" && p === "sections/S1/pages") return json(201, { id: "new1" });
      if (req.method === "PATCH" && p.startsWith("pages/")) {
        const text = body.toString("latin1");
        if (mode.patchDelete400 && text.includes('"action":"delete"')) return json(400, { error: { code: "10001", message: "delete not supported" } });
        if (mode.replace400 && text.includes("&nbsp;")) return json(400, { error: { code: "10001", message: "no" } });
        return json(204, {});
      }
      if (req.method === "GET" && p === "pages/P1/content") {
        if (url.searchParams.get("includeIDs") && !url.searchParams.get("includeInkML")) { res.writeHead(200, { "content-type": "text/html" }); return res.end(mode.idsHtml ?? IDS_HTML); }
        if (url.searchParams.get("includeInkML")) {
          if (mode.ink) {
            res.writeHead(200, { "content-type": "multipart/form-data; boundary=BB" });
            return res.end("--BB\r\nContent-Type: text/html\r\n\r\n<html></html>\r\n--BB\r\nContent-Type: application/inkml+xml\r\n\r\n<ink><trace>0 0, 5 5</trace></ink>\r\n--BB--\r\n");
          }
          res.writeHead(200, { "content-type": "text/html" });
          return res.end("<html></html>");
        }
        res.writeHead(200, { "content-type": "text/html" });
        return res.end(PLAIN_HTML(R));
      }
      if (req.method === "GET" && p === "pages/P1") return json(200, { id: "P1", title: "Src", lastModifiedDateTime: "2026-01-01T00:00:00Z" });
      if (req.method === "GET" && p.startsWith("resources/")) {
        res.writeHead(200, { "content-type": p.includes("r1") ? "image/png" : "application/pdf" });
        return res.end(p.includes("r1") ? PNG : Buffer.from("%PDF-1.4 tiny"));
      }
      if (req.method === "POST" && p === "pages/P1/copyToSection") {
        if (mode.copy501) return json(501, { error: { code: "501", message: "not implemented" } });
        return json(202, {}, { "operation-location": `${R}/operations/op1` });
      }
      if (req.method === "GET" && p === "operations/op1") {
        mode.opPolls++;
        return json(200, mode.opPolls < 2 ? { status: "Running" } : { status: "Completed", resourceId: "copied1" });
      }
      if (req.method === "DELETE") return json(204, {});
      return json(404, { error: { code: "404", message: `no route ${req.method} ${p}` } });
    });
  });
  await new Promise((r) => srv.listen(0, "127.0.0.1", r));
  port = srv.address().port;
  const cfg = loadConfig({ ONENOTE_GRAPH_ROOT: `http://127.0.0.1:${port}/v1.0`, ONENOTE_CACHE_DIR: path.join(tmp, "cache"), ONENOTE_DOWNLOAD_DIR: path.join(tmp, "dl"), ONENOTE_ATTACH_DIRS: tmp, ONENOTE_ACCESS_TOKEN: "t" });
  const auth = { usesStaticToken: true, getToken: async () => "t" };
  const onenote = new OneNote(new GraphClient(cfg, auth));
  const server = { registerTool: (name, _c, fn) => tools.set(name, fn) };
  registerWriteTools(server, { cfg, onenote, names: { find: async (id) => ({ id }) } }, {
    tool: (name, c, h) => tools.set(name, h),
    txt: (text) => ({ type: "text", text }),
    webUrl: () => undefined,
  });
});
after(async () => {
  srv.close();
  await fs.rm(tmp, { recursive: true, force: true });
});
beforeEach(() => {
  reqs = [];
  mode = { opPolls: 0 };
});

const PNG = await sharp({ create: { width: 8, height: 8, channels: 3, background: "#f00" } }).png().toBuffer();
const call = async (name, args) => {
  const defaults = { content_format: "markdown", math: "mathml", force: false, action: "append", target: "body", content: "", allow_ink_loss: false, preview: false, confirm: false, if_exists: "create", kind: "section", create_section_if_missing: false };
  try {
    return { text: (await tools.get(name)({ ...defaults, ...args })).content.map((c) => c.text).join("\n") };
  } catch (e) {
    return { error: e.message };
  }
};
const noise = (n) => sharp({ create: { width: n, height: n, channels: 3, noise: { type: "gaussian", mean: 128, sigma: 70 } } }).png().toBuffer();
const writes = () => reqs.filter((r) => r.method !== "GET");

test("5 MB image is re-encoded: the request stays under 3.5 MB and is utf-8 multipart", async () => {
  const big = await noise(1500);
  assert.ok(big.length > 4_500_000, `fixture ${big.length}`);
  const file = path.join(tmp, "big.png");
  await fs.writeFile(file, big);
  const r = await call("onenote_create_page", { title: "Big", content: `![x](${file})`, section_id: "S1" });
  assert.ok(!r.error, r.error);
  const post = reqs.find((x) => x.method === "POST");
  assert.ok(post.body.length < 3_500_000, `sent ${post.body.length}`);
  assert.match(post.type, /^multipart\/form-data/);
  assert.match(post.body.toString("latin1"), /name="Presentation"\r\nContent-Type: text\/html; charset=utf-8/);
  assert.match(post.body.toString("latin1"), /Content-Type: image\/jpeg/);
});

test("images that do not fit one request follow as PATCH appends", async () => {
  const files = [];
  for (let i = 0; i < 3; i++) {
    const f = path.join(tmp, `n${i}.png`);
    await fs.writeFile(f, await noise(700));
    files.push(f);
  }
  const r = await call("onenote_create_page", { title: "Many", content: files.map((f) => `![x](${f})`).join("\n\n"), section_id: "S1" });
  assert.ok(!r.error, r.error);
  const w = writes();
  assert.equal(w[0].method, "POST");
  assert.ok(w.length >= 2 && w.every((x) => x.body.length < 3_500_000), w.map((x) => x.body.length).join(","));
  assert.equal(w[1].method, "PATCH");
  assert.match(w[1].path, /pages\/new1\/content/);
});

test("5 MB PDF is refused before any request", async () => {
  const f = path.join(tmp, "big.pdf");
  await fs.writeFile(f, Buffer.alloc(5_000_000, 1));
  const r = await call("onenote_attach_file", { page_id: "P1", file_path: f });
  assert.match(r.error, /not sent|nothing was sent/);
  assert.equal(reqs.length, 0);
});

test("attach_file with preview builds object + data-render-src parts", async () => {
  const f = path.join(tmp, "a.pdf");
  await fs.writeFile(f, Buffer.from("%PDF-1.4 hi"));
  const r = await call("onenote_attach_file", { page_id: "P1", file_path: f, preview: true });
  assert.ok(!r.error, r.error);
  const patch = reqs.find((x) => x.method === "PATCH");
  const t = patch.body.toString("latin1");
  assert.match(t, /name="Commands"/);
  assert.match(t, /data-attachment=\\"a\.pdf\\"/);
  assert.match(t, /data-render-src=\\"name:file1\\"/);
  assert.match(t, /name="file1"\r\nContent-Type: application\/pdf/);
  assert.match(t, /"target":"div:\{b\}\{3\}"/);
});

test("append goes to the last outline, not body", async () => {
  assert.equal(lastOutlineIdIn(IDS_HTML), "div:{b}{3}");
  const r = await call("onenote_update_page", { page_id: "P1", content: "more" });
  assert.ok(!r.error, r.error);
  const cmd = JSON.parse(reqs.find((x) => x.method === "PATCH").body.toString());
  assert.equal(cmd[0].target, "div:{b}{3}");
  assert.equal(cmd[0].action, "append");
});

test("math becomes MathML (or Unicode) and note tags map to data-tag", () => {
  const m = composeBody("Euler $e^{i\\pi}$ and\n\n$$\\frac{a}{b}$$\n\nPrice is $5 and $6.", "markdown");
  assert.match(m, /<math/);
  assert.doesNotMatch(m, /class="/);
  assert.match(m, /Price is (\$|&#x24;)5 and (\$|&#x24;)6/);
  const u = composeBody("$x^2$", "markdown", "unicode");
  assert.doesNotMatch(u, /<math/);
  assert.match(u, /x/);
  const t = composeBody("[!important,question] Check this\n\n- [!idea] item", "markdown");
  assert.match(t, /data-tag="important,question"/);
  assert.match(t, /data-tag="idea"/);
  assert.throws(() => composeBody("$\\frac{$$ x", "markdown", "mathml"), /Invalid LaTeX|./);
});

test("raw HTML is sanitised", () => {
  const h = composeBody('<p onclick="x()">a</p><script>alert(1)</script><a href="javascript:evil()">l</a><iframe src="x"></iframe>', "html");
  assert.doesNotMatch(h, /script|onclick|javascript:|iframe/);
});

test("created date goes into the page meta", async () => {
  await call("onenote_create_page", { title: "D", content: "x", section_id: "S1", created: "2020-05-06T07:08:09Z" });
  assert.match(reqs.find((x) => x.method === "POST").body.toString(), /name="created" content="2020-05-06T07:08:09.000Z"/);
});

test("delete: native, then fallback to empty paragraph, then refused without force", async () => {
  let r = await call("onenote_update_page", { page_id: "P1", action: "delete", target: "p:{x}{2}" });
  assert.match(r.text, /native delete/);
  assert.equal(JSON.parse(writes()[0].body.toString())[0].action, "delete");

  reqs = [];
  mode.patchDelete400 = true;
  r = await call("onenote_update_page", { page_id: "P1", action: "delete", target: "p:{x}{2}" });
  assert.match(r.text, /empty paragraph/);
  const cmds = writes().map((x) => JSON.parse(x.body.toString())[0]);
  assert.deepEqual(cmds.map((c) => c.action), ["delete", "replace"]);
  assert.equal(cmds[1].content, "<p>&nbsp;</p>");

  reqs = [];
  mode.replace400 = true;
  r = await call("onenote_update_page", { page_id: "P1", action: "delete", target: "p:{x}{2}" });
  assert.match(r.error, /force/);
});

test("body rewrite is refused on an ink page, and by the image guard", async () => {
  mode.patchDelete400 = true;
  mode.replace400 = true;
  mode.ink = true;
  let r = await call("onenote_update_page", { page_id: "P1", action: "delete", target: "p:{x}{2}", force: false });
  assert.match(r.error, /force/);
  // With force the rewrite is attempted: body replace.
  r = await call("onenote_update_page", { page_id: "P1", action: "delete", target: "p:{x}{2}", force: true });
  assert.match(r.text, /body rewrite/);
  const last = JSON.parse(writes().at(-1).body.toString())[0];
  assert.equal(last.target, "body");
  assert.doesNotMatch(last.content, /first/);
});

test("toggle_todo and edit_table replace only the element", async () => {
  let r = await call("onenote_update_page", { page_id: "P1", action: "toggle_todo", target: "p:{y}{4}" });
  assert.match(r.text, /checked/);
  let cmd = JSON.parse(writes().at(-1).body.toString())[0];
  assert.equal(cmd.target, "p:{y}{4}");
  assert.match(cmd.content, /data-tag="to-do:completed"/);

  r = await call("onenote_edit_table", { page_id: "P1", table_id: "table:{t}{5}", action: "read" });
  assert.match(r.text, /\| A \| B \|/);
  r = await call("onenote_edit_table", { page_id: "P1", table_id: "table:{t}{5}", action: "set_cell", row: 2, col: 2, text: "<x>" });
  assert.ok(!r.error, r.error);
  cmd = JSON.parse(writes().at(-1).body.toString())[0];
  assert.equal(cmd.target, "table:{t}{5}");
  assert.match(cmd.content, /<td>&lt;x&gt;<\/td>/);
  assert.doesNotMatch(cmd.content, /id="/);

  r = await call("onenote_edit_table", { page_id: "P1", table_id: "table:{t}{5}", action: "set_cell", edits: [{ row: 1, col: 1, text: "**N**" }, { row: 2, col: 2, text: "$x$" }] });
  assert.ok(!r.error, r.error);
  cmd = JSON.parse(writes().at(-1).body.toString())[0];
  assert.match(cmd.content, /<td><strong>N<\/strong><\/td>[\s\S]*<td><math/);
  const sent = writes().length;
  r = await call("onenote_edit_table", { page_id: "P1", table_id: "table:{t}{5}", action: "set_cell", edits: [{ row: 1, col: 1, text: "a" }, { row: 9, col: 1, text: "b" }] });
  assert.match(r.error, /Row must be/);
  assert.equal(writes().length, sent, "one bad cell: nothing is written");
});

test("SSRF guard classifies addresses", () => {
  for (const ip of ["127.0.0.1", "10.1.2.3", "192.168.0.5", "172.20.0.1", "169.254.169.254", "100.64.0.1", "::1", "fe80::1", "fd00::1", "::ffff:127.0.0.1", "0.0.0.0"]) assert.ok(isPrivateIp(ip), ip);
  for (const ip of ["8.8.8.8", "93.184.216.34", "2606:4700::1111"]) assert.ok(!isPrivateIp(ip), ip);
});

test("delete_page needs confirm", async () => {
  assert.match((await call("onenote_delete_page", { page_id: "P1" })).error, /confirm/);
  assert.equal(reqs.length, 0);
  await call("onenote_delete_page", { page_id: "P1", confirm: true });
  assert.equal(reqs.at(-1).method, "DELETE");
});

test("move: copyToSection, poll operation, delete original", async () => {
  const r = await call("onenote_copy_move", { action: "move", page_id: "P1", to_section_id: "S2" });
  assert.match(r.text, /New id: copied1/);
  assert.match(r.text, /Original deleted/);
  const seq = reqs.map((x) => `${x.method} ${x.path.split("/onenote/")[1]}`);
  assert.deepEqual(seq.filter((s) => !s.startsWith("GET pages/P1/content")), [
    "POST pages/P1/copyToSection", "GET operations/op1", "GET operations/op1", "DELETE pages/P1",
  ]);
  assert.deepEqual(JSON.parse(reqs.find((x) => x.method === "POST").body.toString()), { id: "S2" });
});

test("501 move of an ink page: refused without allow_ink_loss, and the original is never deleted", async () => {
  mode.copy501 = true;
  mode.ink = true;
  let r = await call("onenote_copy_move", { action: "move", page_id: "P1", to_section_id: "S1" });
  assert.match(r.error, /allow_ink_loss/);
  assert.ok(!reqs.some((x) => x.method === "DELETE" || x.path.endsWith("/sections/S1/pages")));

  reqs = [];
  r = await call("onenote_copy_move", { action: "move", page_id: "P1", to_section_id: "S1", allow_ink_loss: true });
  assert.match(r.text, /Original kept/);
  assert.ok(reqs.some((x) => x.method === "POST" && x.path.endsWith("/sections/S1/pages")));
  assert.ok(!reqs.some((x) => x.method === "DELETE"));
});

test("501 copy of a plain page re-uploads images and files; move then deletes", async () => {
  mode.copy501 = true;
  const r = await call("onenote_copy_move", { action: "move", page_id: "P1", to_section_id: "S1" });
  assert.match(r.text, /Original deleted/, r.error ?? r.text);
  const post = reqs.find((x) => x.method === "POST" && x.path.endsWith("/sections/S1/pages"));
  const t = post.body.toString("latin1");
  assert.match(t, /name="res1"\r\nContent-Type: image\/png/);
  assert.match(t, /name="res2"\r\nContent-Type: application\/pdf/);
  assert.match(t, /src="name:res1"/);
  assert.match(t, /data="name:res2"/);
  assert.match(t, /name="created" content="2026-01-02T03:04:05.000Z"/); // Graph's zone-less UTC stays UTC
  assert.match(t, /<\/object>\s*<p>after the file<\/p>/); // not nested in the object, where OneNote drops it
  assert.equal(reqs.at(-1).method, "DELETE");
});

test("export docx without pandoc gives a clear error", async () => {
  process.env.ONENOTE_PANDOC = "definitely-not-pandoc-xyz";
  let r = await call("onenote_export", { target: "page", id: "P1", format: "docx" });
  assert.match(r.error, /pandoc/);
  delete process.env.ONENOTE_PANDOC;
});

test("insert_image: after an element, width alone keeps the aspect ratio, caption below", async () => {
  const f = path.join(tmp, "wide.png");
  await fs.writeFile(f, await sharp({ create: { width: 200, height: 100, channels: 3, background: "#0f0" } }).png().toBuffer());
  const r = await call("onenote_insert_image", { page_id: "P1", action: "insert", source: f, target: "p:{x}{2}", width: 100, caption: "Fig. 1 <b>" });
  assert.ok(!r.error, r.error);
  const t = reqs.find((x) => x.method === "PATCH").body.toString("latin1");
  assert.match(t, /"target":"p:\{x\}\{2\}","action":"insert","content":"[^"]*name:img1[^"]*","position":"after"|"position":"after"/);
  assert.match(t, /width=\\"100\\" height=\\"50\\"/);
  assert.match(t, /Fig\. 1 &lt;b&gt;/);
});

test("insert_image: resize re-uploads the page's own image at the new size", async () => {
  mode.idsHtml = IDS_HTML.replace("first</p>", 'first</p><img id="img:{i}{9}" alt="old" src="x" width="10" height="10" />');
  const r = await call("onenote_insert_image", { page_id: "P1", action: "resize", target: "img:{i}{9}", width: 40 });
  assert.ok(!r.error, r.error);
  const t = reqs.find((x) => x.method === "PATCH").body.toString("latin1");
  assert.match(t, /name="img1"\r\nContent-Type: image\/png/);
  assert.match(t, /"target":"img:\{i\}\{9\}","action":"replace"/);
  assert.match(t, /alt=\\"old\\"/);
  assert.match(t, /width=\\"40\\" height=\\"40\\"/);
  const bad = await call("onenote_insert_image", { page_id: "P1", action: "resize", target: "p:{x}{2}", width: 40 });
  assert.match(bad.error, /No image with id/);
});

test("insert_image: edit changes the page's own image and keeps its scale; edit without changes is refused", async () => {
  mode.idsHtml = IDS_HTML.replace("first</p>", 'first</p><img id="img:{i}{9}" src="x" width="80" height="40" />');
  const r = await call("onenote_insert_image", { page_id: "P1", action: "edit", target: "img:{i}{9}", edit: { crop: { x: 0, y: 0, width: 0.5, height: 1 } } });
  assert.ok(!r.error, r.error);
  assert.match(r.text, /Edited image/);
  assert.match(reqs.find((x) => x.method === "PATCH").body.toString("latin1"), /width=\\"40\\" height=\\"80\\"/); // the mock image is square
  assert.match((await call("onenote_insert_image", { page_id: "P1", action: "edit", target: "img:{i}{9}", edit: {} })).error, /needs edit/);
});

test("editImage: rotate, then flip, then crop; tones", async () => {
  const { editImage } = await import("../../dist/images/edit.js");
  // Left half red, right half blue, 40x20.
  const src = await sharp({ create: { width: 40, height: 20, channels: 3, background: "#ff0000" } })
    .composite([{ input: { create: { width: 20, height: 20, channels: 3, background: "#0000ff" } }, left: 20, top: 0 }]).png().toBuffer();
  const px = async (b, x, y) => {
    const { data, info } = await sharp(b).removeAlpha().toColourspace("srgb").raw().toBuffer({ resolveWithObject: true });
    return { size: [info.width, info.height], rgb: [...data.subarray((y * info.width + x) * info.channels, (y * info.width + x) * info.channels + 3)] };
  };
  assert.deepEqual(await px(await editImage(src, { rotate: 90 }), 5, 5), { size: [20, 40], rgb: [255, 0, 0] }); // clockwise: left goes up
  assert.deepEqual((await px(await editImage(src, { flip: "horizontal" }), 5, 5)).rgb, [0, 0, 255]);
  assert.deepEqual(await px(await editImage(src, { rotate: 90, crop: { x: 0, y: 0.5, width: 1, height: 0.5 } }), 5, 5), { size: [20, 20], rgb: [0, 0, 255] });
  const gray = (await px(await editImage(src, { grayscale: true }), 5, 5)).rgb;
  assert.ok(gray[0] === gray[1] && gray[1] === gray[2]);
  const flat = await sharp({ create: { width: 8, height: 8, channels: 3, background: "#a0a0a0" } }).jpeg().toBuffer();
  const out = await editImage(flat, { contrast: 1.5 });
  assert.equal((await sharp(out).metadata()).format, "jpeg");
  assert.ok(Math.abs((await px(out, 4, 4)).rgb[0] - 176) <= 2);
});

test("clipboard:/screenshot: in page markdown are refused (only insert_image may capture)", async () => {
  const r = await call("onenote_update_page", { page_id: "P1", content: "![x](screenshot:)" });
  assert.match(r.error, /only accepted as onenote_insert_image source/);
  assert.equal(writes().length, 0);
});

test("UNC image paths are refused before any request", async () => {
  for (const src of ["\\\\host\\share\\a.png", "//host/share/a.png", "file://host/share/a.png"]) {
    const r = await call("onenote_insert_image", { page_id: "P1", action: "insert", source: src });
    assert.match(r.error, /Network paths are not accepted|File URL host/, src);
  }
  assert.equal(writes().length, 0);
});

test("a transcript keeps markdown and math, but its markup is text and loads nothing", async () => {
  const { composeTranscript } = await import("../../dist/content/compose.js");
  const h = composeTranscript('**Satz** $a<b$ x < y\nmit <img src="http://e.x/p.png"> ![i](http://e.x/q.png) [l](javascript:alert(1))\n\n<iframe src="http://e.x"></iframe>\n\n- $\\frac{a}{b}$');
  assert.doesNotMatch(h, /<img|<iframe|href="javascript/i);
  assert.match(h, /&lt;img src/);
  assert.match(h, /&lt;iframe/);
  assert.match(h, /x &lt; y<br \/>mit/);
  assert.match(h, /<mi>a<\/mi><mo>&amp;lt;<\/mo><mi>b<\/mi>/);
  assert.match(h, /<li><math[^>]*><mfrac>/);
  // Markup that hides behind an escape, a dollar sign, a code span or a rarely used element.
  for (const bad of ["\\<xmp><img src=x>", "$ <img src=x> $", "5$ <img src=x> 6$", "`a <img src=x>", "<xmp><img src=x></xmp>", "<noembed><img src=x>",
    "<plaintext><img src=x>", "$\\text{<img src=x>}$", "$$<img src=x>$$", "[l](https://e.x/$a$ \"$b$\")", "[l](data:text/html,x)", "<!-- x --><svg onload=x>",
    "<code><!-- --!><img/src=x>", "<kbd><p/style=position:absolute>", "<pre>\n<img/src=x", "<script><img/src=x>", "a <pre><img/src=x> b"]) {
    const out = composeTranscript(bad);
    assert.match(out, /^<p><(em|i|span)/);
    assert.doesNotMatch(out, /<(img|xmp|noembed|plaintext|svg|!--)|href="(data|[^"]*<)|title=|<p[/ ]style/i, `${bad} -> ${out}`);
  }
});
