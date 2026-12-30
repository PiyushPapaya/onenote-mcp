// Page -> self-contained flowed HTML for PDF/PNG export. Idea after 20001602056/onenote-mcp
// lib/export.js localizeResources/renderPage (MIT); code is new. Outline positioning is dropped, images are inlined
// as data: URIs (never a token in a URL), ink is drawn as an SVG under the content.
import * as cheerio from "../vendor/cheerio.js";
import sharp from "sharp";
import type { OneNote } from "../onenote/pages.js";
import { metafileToPng } from "../images/metafile.js";
import { parseInk, strokeBounds } from "../ink/parse.js";
import { windowSvg } from "../ink/render.js";
import { launchBrowser, offlineContext } from "./browser.js";

const CSS =
  "body{font-family:Segoe UI,Arial,sans-serif;font-size:11pt;margin:0}img,svg{max-width:100%;height:auto}" +
  "table{border-collapse:collapse}td,th{border:1px solid #999;padding:2px 6px}.ink{margin-top:12px}" +
  ".page+.page{break-before:page}h1.t{font-size:20pt;margin:0 0 8px}";

export interface RenderedPage { title: string; html: string; notes: string[] }

/** Drops active content and event handlers, optionally the outline positioning, and inlines images as data: URIs. */
async function cleanPage($: cheerio.CheerioAPI, onenote: OneNote, title: string, notes: string[], keepPosition: boolean): Promise<void> {
  $("script,iframe,object,embed,link,meta,form,title").remove();
  $("*").each((_, el: any) => {
    for (const a of Object.keys(el.attribs ?? {})) if (/^on/i.test(a)) $(el).removeAttr(a);
    if (el.attribs?.style && !keepPosition) {
      const s = el.attribs.style.replace(/(^|;)\s*(position|left|top|width|height)\s*:[^;]*/gi, "$1").replace(/^;+/, "");
      if (s.trim()) $(el).attr("style", s);
      else $(el).removeAttr("style");
    }
  });
  let n = 0;
  for (const img of $("img").toArray()) {
    const src = $(img).attr("data-fullres-src") || $(img).attr("src") || "";
    $(img).removeAttr("data-fullres-src").removeAttr("data-render-src");
    n++;
    if (/^data:/i.test(src)) { $(img).attr("src", src); continue; }
    try {
      const r = await onenote.getResource(src);
      const mf = /x-(emf|wmf)/i.exec(r.contentType)?.[1];
      const data = mf ? await metafileToPng(r.data, mf.toUpperCase()) : r.data;
      $(img).attr("src", `data:${mf ? "image/png" : r.contentType.split(";")[0]};base64,${data.toString("base64")}`);
    } catch (e) {
      notes.push(`${title} image ${n}: ${(e as Error).message}`);
      $(img).replaceWith(`<em>[image ${n} unavailable]</em>`);
    }
  }
}

export async function renderPageFragment(onenote: OneNote, pageId: string, withInk = true): Promise<RenderedPage> {
  const content = await onenote.getPageContent(pageId);
  const $ = cheerio.load(content.html);
  const notes: string[] = [];
  const title = $("title").first().text().trim() || "Untitled";
  await cleanPage($, onenote, title, notes, false);
  let ink = "";
  if (withInk && content.inkml) {
    const strokes = parseInk(content.inkml).strokes;
    const b = strokeBounds(strokes);
    if (b) {
      const m = 8;
      const area = { left: b.left - m, top: b.top - m, right: b.right + m, bottom: b.bottom + m };
      const boxes = strokes.map((s) => strokeBounds([s])!);
      ink = `<div class="ink">${windowSvg(strokes, boxes, area, 1).svg}</div>`;
    }
  } else if (withInk && content.inkExpected) {
    notes.push(`${title}: the page has ink but Graph returned no InkML part, so the ink is missing.`);
  }
  const esc = title.replace(/&/g, "&amp;").replace(/</g, "&lt;");
  return { title, html: `<section class="page"><h1 class="t">${esc}</h1>${$("body").html() ?? ""}${ink}</section>`, notes };
}

export const wrapDocument = (fragments: string[]) =>
  `<!doctype html><html><head><meta charset="utf-8"><style>${CSS}</style></head><body>${fragments.join("\n")}</body></html>`;

/** Renders one HTML document to a PDF (A4) or a full-page PNG with the system browser. */
export async function htmlToFile(html: string, format: "pdf" | "png"): Promise<Buffer> {
  const browser = await launchBrowser();
  try {
    const ctx = await offlineContext(browser, false);
    const page = await ctx.newPage();
    await page.setContent(html, { waitUntil: "load" });
    return format === "pdf"
      ? await page.pdf({ format: "A4", printBackground: true, margin: { top: "15mm", bottom: "15mm", left: "15mm", right: "15mm" } })
      : await page.screenshot({ fullPage: true, type: "png" });
  } finally {
    await browser.close();
  }
}

const POSITIONED_CSS =
  "body{margin:0;position:relative;background:#fff;font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt}" +
  "table{border-collapse:collapse}td,th{border:1px solid #999;padding:2px 6px}p{margin:0}" +
  ".t{position:absolute;left:48px;top:16px;font-size:20pt;margin:0}.ink{position:absolute}";

/** Size caps of the positioned screenshot (absurd positions must not make a giant image). */
const MAX_PAGE_W = 6000;
const MAX_PAGE_H = 20_000;

const px = (style: string | undefined, prop: string): number => {
  const m = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*(-?[\\d.]+)px`, "i").exec(style ?? "");
  return m ? Number(m[1]) : 0;
};

/**
 * The page as OneNote lays it out: outlines and images at their absolute positions with the ink drawn
 * over them at its page coordinates. Returns one full-page PNG (needs the system browser).
 */
export async function renderPositionedPage(onenote: OneNote, pageId: string): Promise<{ title: string; png: Buffer; notes: string[]; strokes: number }> {
  const content = await onenote.getPageContent(pageId);
  const $ = cheerio.load(content.html);
  const notes: string[] = [];
  const title = $("title").first().text().trim() || "Untitled";
  await cleanPage($, onenote, title, notes, true);
  let right = 600;
  $("[style]").each((_, el: any) => {
    const st = el.attribs.style as string;
    right = Math.max(right, px(st, "left") + Math.max(px(st, "width"), 200));
  });
  let ink = "";
  let strokes = 0;
  if (content.inkml) {
    const all = parseInk(content.inkml).strokes;
    strokes = all.length;
    const b = strokeBounds(all);
    if (b) {
      const area = { left: Math.floor(b.left), top: Math.floor(b.top), right: Math.ceil(b.right), bottom: Math.ceil(b.bottom) };
      const { svg } = windowSvg(all, all.map((s) => strokeBounds([s])!), area, 1, false);
      ink = `<div class="ink" style="left:${area.left}px;top:${area.top}px">${svg}</div>`;
      right = Math.max(right, area.right);
    }
  } else if (content.inkExpected) {
    notes.push("The page has ink but Graph returned no InkML part, so the ink is missing.");
  }
  const esc = title.replace(/&/g, "&amp;").replace(/</g, "&lt;");
  const html = `<!doctype html><html><head><meta charset="utf-8"><style>${POSITIONED_CSS}</style></head><body><h1 class="t">${esc}</h1>${$("body").html() ?? ""}${ink}</body></html>`;
  const browser = await launchBrowser();
  try {
    const width = Math.min(Math.ceil(right) + 48, MAX_PAGE_W);
    const ctx = await browser.newContext({ javaScriptEnabled: false, viewport: { width, height: 800 } });
    await ctx.route("**/*", (r) => (/^(data|about|blob):/i.test(r.request().url()) ? r.continue() : r.abort()));
    const page = await ctx.newPage();
    await page.setContent(html, { waitUntil: "load" });
    if (right + 48 > MAX_PAGE_W) notes.push(`Content right of ${MAX_PAGE_W} px is cut off.`);
    // The document height is unknown without JavaScript; the clip bounds the screenshot (shorter pages stay short).
    const png = await page.screenshot({ fullPage: true, type: "png", clip: { x: 0, y: 0, width, height: MAX_PAGE_H } });
    const h = (await sharp(png, { limitInputPixels: MAX_PAGE_W * MAX_PAGE_H }).metadata()).height ?? 0;
    if (h >= MAX_PAGE_H) notes.push(`Content below ${MAX_PAGE_H} px is cut off.`);
    return { title, png, notes, strokes };
  } finally {
    await browser.close();
  }
}

/** Cuts a tall PNG into tiles at most `tilePx` wide and high, within the shared byte budget. */
export async function slicePng(
  png: Buffer,
  o: { tilePx: number; tileOffset: number; maxTiles: number; budget: { remaining: number } },
): Promise<{ tiles: { index: number; png: Buffer; width: number; height: number }[]; total: number; nextOffset?: number }> {
  const meta = await sharp(png, { limitInputPixels: MAX_PAGE_W * MAX_PAGE_H }).metadata();
  const W = meta.width ?? 1;
  const H = meta.height ?? 1;
  const scale = Math.min(1, o.tilePx / W);
  const step = Math.max(40, Math.floor(o.tilePx / scale));
  const total = Math.max(1, Math.ceil(H / step));
  const end = Math.min(total, o.tileOffset + o.maxTiles);
  const tiles: { index: number; png: Buffer; width: number; height: number }[] = [];
  for (let k = o.tileOffset; k < end; k++) {
    const top = k * step;
    const h = Math.min(step, H - top);
    let w = Math.max(1, Math.round(W * scale));
    let out = await sharp(png, { limitInputPixels: MAX_PAGE_W * MAX_PAGE_H }).extract({ left: 0, top, width: W, height: h }).resize({ width: w }).png({ compressionLevel: 9, palette: true }).toBuffer();
    const share = o.budget.remaining / (end - k);
    while (out.length > share && w > 400) {
      w = Math.round(w * 0.75);
      out = await sharp(png, { limitInputPixels: MAX_PAGE_W * MAX_PAGE_H }).extract({ left: 0, top, width: W, height: h }).resize({ width: w }).png({ compressionLevel: 9, palette: true }).toBuffer();
    }
    if (out.length > o.budget.remaining) return { tiles, total, nextOffset: k };
    o.budget.remaining -= out.length;
    tiles.push({ index: k + 1, png: out, width: w, height: Math.round((h * w) / W) });
  }
  return { tiles, total, nextOffset: end < total ? end : undefined };
}
