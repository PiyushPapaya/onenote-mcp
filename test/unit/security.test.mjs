// Attack-style tests: what a hidden instruction in a note, a crafted page or a planted file could try.
import { test, before, after } from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { loadConfig } from "../../dist/config.js";
import { attachableFile } from "../../dist/content/attachable.js";
import { composeBody, sanitizeRawHtml } from "../../dist/content/compose.js";
import { parsePageHtml } from "../../dist/content/html.js";
import { isPrivateIp } from "../../dist/content/outgoing.js";
import { GraphClient } from "../../dist/graph/client.js";
import { findOnPath, POWERSHELL } from "../../dist/programs.js";
import { targetSelector } from "../../dist/onenote/write.js";
import { compile } from "../../dist/ink/expression.js";

const win = process.platform === "win32";
let tmp, ok, out, cache, cfg;

before(async () => {
  tmp = await fs.realpath(await fs.mkdtemp(path.join(os.tmpdir(), "onenote-sec-")));
  [ok, out, cache] = ["ok", "ok-but-not", "ok/cache"].map((d) => path.join(tmp, d));
  for (const d of [ok, out, cache]) await fs.mkdir(d, { recursive: true });
  cfg = { attachDirs: [ok], cacheDir: cache };
  for (const f of [path.join(ok, "report.pdf"), path.join(out, "private.txt"), path.join(cache, "msal-cache.json")]) await fs.writeFile(f, "x");
});
after(() => fs.rm(tmp, { recursive: true, force: true }));

test("attach: only files inside the allowed folders, however the path is written", async () => {
  assert.equal(await attachableFile(path.join(ok, "report.pdf"), cfg), path.join(ok, "report.pdf"));
  if (win) assert.equal(await attachableFile(path.join(ok, "REPORT.pdf").toUpperCase(), cfg), path.join(ok, "report.pdf"));
  for (const f of [path.join(out, "private.txt"), `${ok}${path.sep}..${path.sep}ok-but-not${path.sep}private.txt`, process.execPath]) {
    await assert.rejects(attachableFile(f, cfg), /outside the folders/, f);
  }
  await assert.rejects(attachableFile("report.pdf", cfg), /absolute/);
  await assert.rejects(attachableFile(ok, cfg), /not found/);
});

test("attach: outside the allowed folders the answer does not tell whether a file exists", async () => {
  const say = (f) => attachableFile(f, cfg).then(() => "", (e) => e.message.replace(f, "F"));
  assert.equal(await say(path.join(out, "private.txt")), await say(path.join(out, "missing.txt")));
});

test("attach: a link inside an allowed folder does not lead out of it", async () => {
  await fs.symlink(out, path.join(ok, "link"), "junction");
  await assert.rejects(attachableFile(path.join(ok, "link", "private.txt"), cfg), /outside the folders/);
});

test("attach: network and device paths are refused in every spelling", async () => {
  for (const f of ["\\\\evil\\share\\a.pdf", "//evil/share/a.pdf", "\\/evil/share/a.pdf", "/\\evil\\share\\a.pdf", "\\\\?\\UNC\\evil\\share\\a.pdf", "\\\\.\\C:\\a.pdf"]) {
    await assert.rejects(attachableFile(f, { ...cfg, attachDirs: [path.parse(ok).root] }), /Network/, f);
  }
});

test("attach: keys, credentials and the server's own folder stay refused inside an allowed folder", async () => {
  const names = [".env", ".env.local", ".npmrc", ".git-credentials", "id_rsa", "id_ed25519.pub", "server.PEM", "a.ppk", "vault.kdbx", "credentials.json",
    ".ssh/config", ".aws/config", ".docker/config.json", ".config/gh/hosts.yml", ".config/gcloud/x.db"];
  for (const n of names) {
    const f = path.join(ok, n);
    await fs.mkdir(path.dirname(f), { recursive: true });
    await fs.writeFile(f, "secret");
    await assert.rejects(attachableFile(f, cfg), /Refusing/, n);
  }
  await assert.rejects(attachableFile(path.join(cache, "msal-cache.json"), cfg), /Refusing/);
  if (win) await assert.rejects(attachableFile(path.join(ok, "server.PEM::$DATA"), cfg), /Refusing|not found|outside/);
});

test("attach: the download folder is allowed, more folders only by an absolute setting", () => {
  const c = loadConfig({ ONENOTE_CACHE_DIR: cache, ONENOTE_DOWNLOAD_DIR: ok, ONENOTE_ATTACH_DIRS: ` ${out} ;` });
  assert.deepEqual(c.attachDirs, [ok, out]);
  assert.deepEqual(loadConfig({ ONENOTE_CACHE_DIR: cache, ONENOTE_DOWNLOAD_DIR: ok }).attachDirs, [ok]);
  assert.throws(() => loadConfig({ ONENOTE_CACHE_DIR: cache, ONENOTE_ATTACH_DIRS: "docs" }), /absolute/);
});

test("programs: an exe lying in the working folder is not started", { skip: !win }, async () => {
  const dir = path.join(tmp, "project");
  await fs.mkdir(dir);
  for (const n of ["pandoc.exe", "powershell.exe", "rundll32.exe"]) await fs.copyFile(path.join(process.env.SystemRoot, "System32", "whoami.exe"), path.join(dir, n));
  const env = { ...process.env, PATH: `.;${dir.slice(0, 2)};${path.join(process.env.SystemRoot, "System32")}` };
  for (const k of Object.keys(env)) if (/^(NoDefaultCurrentDirectoryInExePath|Path)$/i.test(k) && k !== "PATH") delete env[k];
  const js = `import(${JSON.stringify(pathToFileURL(path.resolve("dist/programs.js")).href)}).then((p) => console.log(JSON.stringify([p.findOnPath("pandoc") ?? null, p.POWERSHELL, p.system32("rundll32.exe")])))`;
  const found = JSON.parse(execFileSync(process.execPath, ["-e", js], { cwd: dir, env, encoding: "utf8" }));
  assert.equal(found[0], null);
  for (const f of found.slice(1)) assert.ok(path.isAbsolute(f) && !f.startsWith(dir), f);
  // The test means something only if the bare name does start the planted file.
  const bare = `process.stdout.write(require("child_process").spawnSync("pandoc.exe", { encoding: "utf8" }).stdout ?? "")`;
  assert.notEqual(spawnSync(process.execPath, ["-e", bare], { cwd: dir, env, encoding: "utf8" }).stdout, "");
  await fs.access(POWERSHELL);
});

test("programs: the sources start nothing by its bare name on Windows", async () => {
  for (const f of await fs.readdir("src", { recursive: true })) {
    if (!f.endsWith(".ts")) continue;
    assert.doesNotMatch(await fs.readFile(path.join("src", f), "utf8"), /(spawn|execFile|execFileSync)\(\s*["'`]/, f);
  }
  assert.equal(findOnPath("no-such-program"), undefined);
});

test("pages: hostile nesting and size are refused quickly", () => {
  const pages = ["<div>", "<span>", "<ul><li>", "<table><tr><td>", "<math><mfrac>", "<b><p>"].map((t) => t.repeat(20_000)).concat("<p>a</p>".repeat(200_000));
  for (const p of pages) {
    const t = performance.now();
    assert.throws(() => parsePageHtml(`<html><body>${p}</body></html>`), /to read safely/);
    assert.throws(() => composeBody(p, "html"), /to read safely/);
    assert.ok(performance.now() - t < 10_000, p.slice(0, 20));
  }
});

test("pages: many formulas, deep lists and text that looks like tags still read", () => {
  const md = parsePageHtml(`<html><body>${"<ul><li>x".repeat(20)}${"</li></ul>".repeat(20)}<p>${"a &lt;div&gt; ".repeat(500)}</p>` +
    `<img alt="${"#include <stdio.h> ".repeat(500)}" src="https://x/y" />${"<p>line</p>".repeat(3000)}</body></html>`).markdown;
  assert.equal(md.match(/line/g).length, 3000);
});

test("content: active markup and links that sign in to a server are dropped, in Markdown too", () => {
  const bad = ["[x](javascript:alert(1))", '<a href="&#106;avascript:alert(1)">x</a>', "<img src=x onerror=alert(1)>", "<svg onload=alert(1)></svg>", "<script>alert(1)</script>",
    '<iframe src="https://e"></iframe>', '<object data="file:///c:/x"></object>', '<a href="data:text/html,x">x</a>', '<a href="file://evil/share">x</a>', '<a href="\\\\evil\\share">x</a>',
    '<a href="//evil/share">x</a>',
    '<a href="file:////evil/share">x</a>', '<a href="file://///evil/share">x</a>', '<a href="file:\\\\evil\\share">x</a>', '<a href="file:///%5C%5Cevil/share">x</a>',
    '<a href="search-ms:query=x">x</a>',
    '<a href="file:///.//evil/share">x</a>', '<a href="file:///x/..//evil/share">x</a>', '<a href="file:/evil">x</a>', '<a href="fi\tle:////evil/share">x</a>', '<img data-render-src="javascript:x">'];
  for (const s of bad) {
    for (const f of ["markdown", "html"]) {
      const h = composeBody(s, f);
      if (f === "html" && s.startsWith("[")) continue;
      assert.doesNotMatch(h, /<(script|iframe|object)|\son\w+=|(href|src)="?(javascript|data:text|file:|search|\\\\|\/\/)/i, `${f}: ${s} -> ${h}`);
    }
  }
  for (const s of ['<a href="https://ok/a">x</a>', '<a href="onenote:#a&amp;base-path=x">x</a>', '<a href="file:///C:/a.pdf">x</a>', '<a href="mailto:a@b.c">x</a>', '<img src="data:image/png;base64,AA">']) {
    assert.match(sanitizeRawHtml(s), /(href|src)=/, s);
  }
});

test("content: a formula in an attribute cannot break out of it or hide a URL", () => {
  const h = composeBody('<a href="https://ok" title="$x$">y</a> and $z$', "markdown");
  assert.match(h, /title="(\$|&#x24;)x\1"/);
  assert.equal(h.match(/<math/g).length, 1);
  assert.doesNotMatch(composeBody('<a href="file:$//evil/share$">y</a>', "markdown"), /<math[^]*<\/a>/);
});

test("SSRF: private IPv4 addresses stay private in every IPv6 wrapping", () => {
  for (const [a, b, c, d] of [[127, 0, 0, 1], [10, 1, 2, 3], [169, 254, 169, 254], [192, 168, 1, 1], [172, 16, 0, 1], [100, 64, 0, 1]]) {
    const hex = ((a << 8) | b).toString(16) + ":" + ((c << 8) | d).toString(16);
    for (const ip of [`${a}.${b}.${c}.${d}`, `::ffff:${a}.${b}.${c}.${d}`, `::ffff:${hex}`, `64:ff9b::${hex}`, `64:ff9b:1::${hex}`, `2002:${hex}::1`, `::${hex}`]) assert.ok(isPrivateIp(ip), ip);
  }
  for (const ip of ["1.1.1.1", "2606:4700::1111", "::ffff:1.1.1.1", "64:ff9b::101:101"]) assert.ok(!isPrivateIp(ip), ip);
});

test("Graph: a redirect to plain HTTP is not followed", async (t) => {
  const urls = [];
  t.mock.method(globalThis, "fetch", async (u) => {
    urls.push(String(u));
    return new Response(null, { status: 302, headers: { location: "http://169.254.169.254/latest" } });
  });
  const graph = new GraphClient(loadConfig({ ONENOTE_CACHE_DIR: cache, ONENOTE_ACCESS_TOKEN: "t" }), { usesStaticToken: true, getToken: async () => "t" });
  await assert.rejects(graph.request("GET", "me/onenote/pages/x/content"), /plain HTTP/);
  assert.equal(urls.length, 1);
});

test("sketch functions: only arithmetic, no code and no endless nesting", () => {
  for (const s of ["constructor.constructor('return process')()", "__proto__(x)", "process.exit()", "x;y", "(".repeat(50_000), "-".repeat(50_000) + "x"]) assert.throws(() => compile(s)(1), Error, s.slice(0, 30));
});

test("targets: an element id cannot widen the selection to other elements", () => {
  assert.equal(targetSelector("p:{a}{1}"), '[id="p:{a}{1}"]');
  assert.equal(targetSelector("#x", "img"), 'img[data-id="x"]');
  for (const s of ['x"], *, [id="', "x\\", 'x\n"]']) assert.throws(() => targetSelector(s), /Invalid target/);
});

test("a quote in a tag or cell style cannot add an attribute after sanitizing", () => {
  const evil = "&quot; onclick=&quot;alert(1)";
  for (const html of [
    `<ul><li data-tag="to-do${evil}">a</li></ul>`,
    `<table><tr><th style="color:red${evil}">a</th></tr></table>`,
    `<table><tr><th align="left${evil}">a</th></tr></table>`,
  ]) assert.doesNotMatch(composeBody(html, "html"), /" onclick=/);
});
