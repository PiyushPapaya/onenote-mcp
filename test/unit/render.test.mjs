// Renderer tests: page export (positioned outlines + data: image + ink -> PDF) and the no-browser error path.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { renderPageFragment, wrapDocument, htmlToFile } from "../../dist/render/page-render.js";
import { prerenderDiagrams } from "../../dist/render/browser.js";

const PIX = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const HTML = `<html><head><title>Golden Page</title></head><body>
<div data-id="_default" style="position:absolute;left:48px;top:120px;width:300px"><p>Alpha outline</p><img src="${PIX}" width="40"/></div>
<div style="position:absolute;left:48px;top:700px"><p onclick="x()">Beta outline</p><img src="https://graph.microsoft.com/v1.0/me/onenote/resources/r1/$value" data-fullres-src="https://graph.microsoft.com/v1.0/me/onenote/resources/r1/$value"/></div>
</body></html>`;
const INK = `<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"><inkml:definitions><inkml:context xml:id="c0"><inkml:inkSource xml:id="s0"><inkml:traceFormat><inkml:channel name="X" type="integer" units="himetric"/><inkml:channel name="Y" type="integer" units="himetric"/></inkml:traceFormat></inkml:inkSource></inkml:context></inkml:definitions><inkml:trace>0 0, 5000 5000, 9000 1000</inkml:trace></inkml:ink>`;
const onenote = {
  getPageContent: async () => ({ html: HTML, inkml: INK, inkExpected: true, multipart: true }),
  getResource: async () => ({ data: Buffer.from(PIX.split(",")[1], "base64"), contentType: "image/png" }),
};
const hasChrome = fs.existsSync("C:/Program Files/Google/Chrome/Application/chrome.exe") || Boolean(process.env.ONENOTE_BROWSER);

test("fragment is flowed, sanitised, images inlined, ink appended", async () => {
  const r = await renderPageFragment(onenote, "p1");
  assert.doesNotMatch(r.html, /position:|onclick|graph\.microsoft\.com|Bearer/);
  assert.equal((r.html.match(/src="data:image\/png/g) ?? []).length, 2);
  assert.ok(r.html.indexOf("Alpha outline") < r.html.indexOf("Beta outline"));
  assert.ok(r.html.indexOf("Beta outline") < r.html.indexOf("<svg"));
  assert.match(r.html, /<path /);
});

test("PDF export: page count and image objects", { skip: !hasChrome && "no Chrome" }, async () => {
  const r = await renderPageFragment(onenote, "p1");
  const one = await htmlToFile(wrapDocument([r.html]), "pdf");
  assert.equal(one.subarray(0, 5).toString(), "%PDF-");
  const pages = (b) => (b.toString("latin1").match(/\/Type\s*\/Page\b/g) ?? []).length;
  assert.equal(pages(one), 1);
  assert.ok(/\/Subtype\s*\/Image/.test(one.toString("latin1")));
  const two = await htmlToFile(wrapDocument([r.html, r.html]), "pdf");
  assert.equal(pages(two), 2);
  const png = await htmlToFile(wrapDocument([r.html]), "png");
  assert.equal(png.subarray(1, 4).toString(), "PNG");
});

test("mermaid fence becomes an inline PNG", { skip: !hasChrome && "no Chrome" }, async () => {
  const out = await prerenderDiagrams("a\n```mermaid\ngraph TD; A-->B;\n```\nb");
  assert.match(out, /!\[mermaid diagram\]\(data:image\/png;base64,/);
});

test("no browser gives a clear error", async () => {
  const keep = process.env.ONENOTE_BROWSER;
  process.env.ONENOTE_BROWSER = "C:/does/not/exist.exe";
  try {
    await assert.rejects(htmlToFile("<p>x</p>", "pdf"), /No usable Chrome\/Edge browser found/);
  } finally {
    if (keep === undefined) delete process.env.ONENOTE_BROWSER; else process.env.ONENOTE_BROWSER = keep;
  }
});

test("positioned render keeps outline and ink positions; slicing respects tilePx", { skip: !hasChrome && "no Chrome" }, async () => {
  const sharp = (await import("sharp")).default;
  const { renderPositionedPage, slicePng } = await import("../../dist/render/page-render.js");
  const r = await renderPositionedPage(onenote, "p1");
  assert.equal(r.strokes, 1);
  const { data, info } = await sharp(r.png).raw().toBuffer({ resolveWithObject: true });
  assert.ok(info.height >= 700, `height ${info.height}`);
  // The ink runs from (0,0) to (189,189) px: pixels on that diagonal are dark.
  const dark = (x, y) => data[(y * info.width + x) * info.channels] < 128;
  let hits = 0;
  for (let d = 20; d < 180; d += 10) for (let e = -3; e <= 3; e++) if (dark(d + e, d)) { hits++; break; }
  assert.ok(hits >= 12, `ink pixels on the diagonal: ${hits}`);
  const t = await slicePng(r.png, { tilePx: 400, tileOffset: 0, maxTiles: 10, budget: { remaining: 5_000_000 } });
  assert.ok(t.total >= 2);
  for (const x of t.tiles) assert.ok(x.width <= 400 && x.height <= 401, `${x.width}x${x.height}`);
});

test("positioned render: an absurd position cannot make a giant screenshot", { skip: !hasChrome && "no Chrome" }, async () => {
  const sharp = (await import("sharp")).default;
  const { renderPositionedPage } = await import("../../dist/render/page-render.js");
  const far = { getPageContent: async () => ({ html: '<html><body><div style="position:absolute;left:99999px;top:900000px;width:100px"><p>x</p></div><p>top</p></body></html>', inkExpected: false }), getResource: async () => ({}) };
  const r = await renderPositionedPage(far, "p");
  const m = await sharp(r.png, { limitInputPixels: false }).metadata();
  assert.ok(m.width <= 6000 && m.height <= 20000, `${m.width}x${m.height}`);
  assert.match(r.notes.join(" "), /cut off/);
});
