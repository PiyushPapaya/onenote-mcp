// Desktop page content edits over COM (UpdatePageContent with one:Page XML). COM ids are NOT Graph ids.
import * as cheerio from "../vendor/cheerio.js";
import type { ComRunner } from "./bridge.js";
import { INLINE_MATH, texToDesktopMath } from "../content/compose.js";
import type { InkWord } from "../ink/handwriting.js";

const NS = "http://schemas.microsoft.com/office/onenote/2013/onenote";
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");

export interface PlacedImage {
  data: Buffer;
  format: "png" | "jpg";
  /** Position and size in points (1/72 inch) from the page's top-left corner. */
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Puts an image on a desktop page at a free x/y position (outside any outline). */
export async function insertImageAt(run: ComRunner, pageId: string, img: PlacedImage): Promise<void> {
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}"><one:Image format="${img.format}">` +
    `<one:Position x="${img.x}" y="${img.y}"/><one:Size width="${img.width}" height="${img.height}" isSetByUser="true"/>` +
    `<one:Data>${img.data.toString("base64")}</one:Data></one:Image></one:Page>`;
  await run("update_page", { xml });
}

export interface InkSpec {
  /** Strokes as [x, y] points in points (1/72 inch) from the page's top-left corner, by color (#rrggbb). */
  parts: { color: string; strokes: [number, number][][] }[];
  /** Pen width in points. */
  penWidth: number;
}

const r1 = (n: number) => Math.round(n * 10) / 10;
// ISF from WPF is in device-independent pixels (1/96 inch): 1 pt = 4/3 DIP.
const dip = (v: number) => (v * 4) / 3;

/** Draws real ink (an InkDrawing) on a desktop page; the ISF bytes come from WPF in the bridge. Returns the box in pt. */
export async function drawInk(run: ComRunner, pageId: string, ink: InkSpec) {
  const all = ink.parts.flatMap((p) => p.strokes.flat());
  const pad = ink.penWidth / 2;
  const x0 = Math.max(0, Math.min(...all.map((p) => p[0])) - pad);
  const y0 = Math.max(0, Math.min(...all.map((p) => p[1])) - pad);
  const w = Math.max(...all.map((p) => p[0])) + pad - x0;
  const h = Math.max(...all.map((p) => p[1])) + pad - y0;
  const isf = await run("ink_isf", {
    groups: ink.parts.map((p) => p.strokes.map((s) => s.map(([x, y]) => [dip(x - x0), dip(y - y0)]))),
    colors: ink.parts.map((p) => p.color),
    merge: true,
    width: dip(ink.penWidth),
  });
  const box = { x: r1(x0), y: r1(y0), width: r1(w), height: r1(h) };
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}"><one:InkDrawing>` +
    `<one:Position x="${box.x}" y="${box.y}"/><one:Size width="${box.width}" height="${box.height}"/>` +
    `<one:Data>${isf}</one:Data></one:InkDrawing></one:Page>`;
  await run("update_page", { xml });
  return box;
}

/** Writes handwriting: an outline at x/y whose InkParagraph holds an InkWord per word, so OneNote treats it as written words. */
export async function writeInk(run: ComRunner, pageId: string, lines: InkWord[][], x: number, y: number, color: string, penWidth: number): Promise<void> {
  const isf = (await run("ink_isf", {
    groups: lines.flat().map((w) => w.strokes.map((s) => s.map(([px, py, p]) => [dip(px), dip(py), p]))),
    color,
    width: dip(penWidth),
  })).split(/\r?\n/);
  // One paragraph for all lines: OneNote would stack several below each other and shift every line after the first.
  const words = isf.map((d) => `<one:InkWord><one:Data>${d}</one:Data></one:InkWord>`).join("");
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}"><one:Outline><one:Position x="${x}" y="${y}"/>` +
    `<one:OEChildren><one:OE><one:InkParagraph>${words}</one:InkParagraph></one:OE></one:OEChildren></one:Outline></one:Page>`;
  await run("update_page", { xml });
}

export interface PageStyle {
  /** #rrggbb, or "none" for OneNote's default (automatic). */
  pageColor?: string;
  lines?: "none" | "ruled" | "grid";
  lineSpacing?: number;
  lineColor?: string;
  /** Paper size in pt, or "auto" (no fixed size). */
  paper?: "auto" | { width: number; height: number; landscape: boolean };
}

/** Page color, rule lines and paper size (PageSettings). OneNote keeps the parts that are left out. */
export async function setPageStyle(run: ComRunner, pageId: string, st: PageStyle): Promise<void> {
  const color = st.pageColor === undefined ? "" : ` color="${st.pageColor === "none" ? "automatic" : st.pageColor}"`;
  let size = "";
  if (st.paper === "auto") size = "<one:PageSize><one:Automatic/></one:PageSize>";
  else if (st.paper)
    size =
      `<one:PageSize><one:Orientation landscape="${st.paper.landscape}"/>` +
      `<one:Dimensions width="${st.paper.width}" height="${st.paper.height}"/>` +
      `<one:Margins top="36" bottom="36" left="36" right="36"/></one:PageSize>`;
  let lines = "";
  if (st.lines === "none") lines = `<one:RuleLines visible="false"/>`;
  else if (st.lines) {
    const c = st.lineColor ?? "#9DC3E6";
    const sp = st.lineSpacing ?? 21.6;
    // OneNote's schema allows the margin line only without vertical lines.
    lines =
      `<one:RuleLines visible="true"><one:Horizontal color="${c}" spacing="${sp}"/>` +
      (st.lines === "grid" ? `<one:Vertical color="${c}" spacing="${sp}"/>` : `<one:Margin color="#F4B183"/>`) +
      `</one:RuleLines>`;
  }
  const inner = size + lines;
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}">` +
    `<one:PageSettings${color}${inner ? `>${inner}</one:PageSettings>` : "/>"}</one:Page>`;
  await run("update_page", { xml });
}

const html = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

export interface TextOptions {
  width?: number;
  /** Note tag name: To Do, Important and Question are OneNote's own; any other name makes a custom tag. */
  tag?: string;
  tagSymbol?: number;
  fontSize?: number;
  highlight?: string;
  color?: string;
}

const BUILTIN_TAGS: Record<string, [type: number, symbol: number]> = { "to do": [0, 3], important: [1, 13], question: [2, 15] };
const unXml = (s: string) =>
  s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");

/** A text block (Outline) at x/y, one paragraph per line, optionally tagged and styled; no width lets OneNote size it. */
export async function addTextAt(run: ComRunner, pageId: string, text: string, x: number, y: number, o: TextOptions = {}): Promise<void> {
  let tagDef = "";
  let tagEl = "";
  if (o.tag) {
    // Reuse the page's TagDef of the same name, else define the tag at the next free index. OneNote refuses a Tag
    // whose TagDef is not in the same update, so an existing one is sent again as it is.
    const defs = [...(await run("get_page", { id: pageId })).matchAll(/<one:TagDef\b[^>]*\/>/g)].map(([raw]) => ({
      raw,
      index: Number(/\bindex="(\d+)"/.exec(raw)?.[1] ?? -1),
      name: unXml(/\bname="([^"]*)"/.exec(raw)?.[1] ?? ""),
    }));
    const found = defs.find((d) => d.name === o.tag);
    let index = found?.index;
    if (found) tagDef = found.raw;
    else {
      index = Math.max(-1, ...defs.map((d) => d.index)) + 1;
      const [type, symbol] = BUILTIN_TAGS[o.tag.toLowerCase()] ?? [99, o.tagSymbol ?? 3];
      tagDef = `<one:TagDef index="${index}" type="${type}" symbol="${symbol}" fontColor="automatic" highlightColor="none" name="${esc(o.tag)}"/>`;
    }
    tagEl = `<one:Tag index="${index}" completed="false"/>`;
  }
  const css = [
    o.fontSize !== undefined && `font-size:${o.fontSize}pt`,
    o.highlight && `background:${o.highlight}`,
    o.color && `color:${o.color}`,
  ].filter(Boolean).join(";");
  const span = (t: string) => (!t ? "" : css ? `<span style="${css}">${html(t)}</span>` : html(t));
  // Text with $...$ LaTeX: the formulas become native math, the text around them stays styled.
  const wrap = (l: string) => {
    let out = "";
    let at = 0;
    for (const m of l.matchAll(INLINE_MATH)) {
      out += span(l.slice(at, m.index)) + texToDesktopMath(m[1]);
      at = m.index! + m[0].length;
    }
    return out + span(l.slice(at));
  };
  const oes = text.split(/\r?\n/).map((l) => `<one:OE>${tagEl}<one:T><![CDATA[${wrap(l)}]]></one:T></one:OE>`).join("");
  const size = o.width === undefined ? "" : `<one:Size width="${o.width}" height="15" isSetByUser="true"/>`;
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}">${tagDef}<one:Outline>` +
    `<one:Position x="${x}" y="${y}"/>${size}<one:OEChildren>${oes}</one:OEChildren></one:Outline></one:Page>`;
  await run("update_page", { xml });
}

export interface PageObject { kind: "text" | "ink" | "image"; id: string; x: number; y: number; width: number; height: number; text: string }

// Objects placed on the page itself: images and ink inside an outline belong to that outline.
const OBJECT_RE = /<one:(Outline|InkDrawing|Image)\b[^>]*>[\s\S]*?<\/one:\1>/g;
const num = (el: string, tag: string, attr: string) =>
  Math.round(parseFloat(new RegExp(`<one:${tag}\\b[^>]*\\b${attr}="([^"]*)"`).exec(el)?.[1] ?? "0") * 10) / 10;
const unHtml = (s: string) =>
  s.replace(/<[^>]*>/g, "").replace(/&nbsp;/g, " ").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'").replace(/&amp;/g, "&");
const objectId = (el: string) => /^<one:\w+\b[^>]*\bobjectID="([^"]*)"/.exec(el)?.[1] ?? "";

/** The page's text blocks, ink and images with their object ids, boxes and the start of their text. */
export function parseObjects(pageXml: string): PageObject[] {
  return [...pageXml.matchAll(OBJECT_RE)].map(([el, tag]) => {
    const words = (el.match(/<one:InkWord\b/g) ?? []).length;
    return {
      kind: tag === "Image" ? "image" : tag === "InkDrawing" || words ? "ink" : "text",
      id: objectId(el),
      x: num(el, "Position", "x"),
      y: num(el, "Position", "y"),
      width: num(el, "Size", "width"),
      height: num(el, "Size", "height"),
      text: [
        unHtml([...el.matchAll(/<one:T><!\[CDATA\[([\s\S]*?)\]\]><\/one:T>/g)].map((m) => m[1]).join(" ")),
        ...(words ? [`[${words} handwritten word(s)]`] : []),
        ...[...el.matchAll(/<one:(?:MediaFile|InsertedFile)\b[^>]*\bpreferredName="([^"]*)"/g)].map((m) => `[file ${unXml(m[1])}]`),
      ].join(" ").replace(/\s+/g, " ").trim(),
    };
  });
}

export interface Paragraph { id: string; author: string; modified: string; text: string }

/** Every paragraph with text, its last editor and time. OneNote names an editor only where it differs from the element around it. */
export function parseParagraphs(pageXml: string): Paragraph[] {
  const $ = cheerio.load(pageXml, { xmlMode: true });
  return $("one\\:OE").toArray().flatMap((oe) => {
    const text = unHtml($(oe).children("one\\:T").toArray().map((t) => $(t).text()).join(" ")).replace(/\s+/g, " ").trim();
    if (!text) return [];
    const by = $(oe).closest("[lastModifiedBy], [author]");
    return [{ id: oe.attribs.objectID ?? "", author: by.attr("lastModifiedBy") ?? by.attr("author") ?? "", modified: oe.attribs.lastModifiedTime ?? "", text }];
  });
}

async function findObject(run: ComRunner, pageId: string, id: string): Promise<string> {
  const el = [...(await run("get_page", { id: pageId })).matchAll(OBJECT_RE)].map((m) => m[0]).find((o) => objectId(o) === id);
  if (!el) throw new Error(`No object ${id} on this page. Get ids with action=objects.`);
  return el;
}

/** Moves (and resizes) an object: UpdatePageContent needs the whole element, so it is sent back with a new Position and Size. */
export async function moveObject(run: ComRunner, pageId: string, id: string, to: { x?: number; y?: number; width?: number; height?: number }): Promise<void> {
  const el = await findObject(run, pageId, id);
  const [w, h] = [num(el, "Size", "width"), num(el, "Size", "height")];
  const outline = el.startsWith("<one:Outline");
  if (outline && to.height !== undefined) throw new Error("A text or handwriting block has no free height; give width only.");
  // Images and drawings keep their aspect ratio when only one side is given.
  const width = to.width ?? (to.height !== undefined && h ? r1((w * to.height) / h) : undefined);
  const height = to.height ?? (!outline && width !== undefined && w ? r1((h * width) / w) : h);
  let moved = el.replace(/<one:Position\b[^>]*\/>/, `<one:Position x="${to.x ?? num(el, "Position", "x")}" y="${to.y ?? num(el, "Position", "y")}"/>`);
  if (width !== undefined) {
    const byUser = el.startsWith("<one:InkDrawing") ? "" : ' isSetByUser="true"';
    moved = moved.replace(/<one:Size\b[^>]*\/>/, `<one:Size width="${width}" height="${height}"${byUser}/>`);
  }
  await run("update_page", { xml: `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}">${moved}</one:Page>` });
}

export async function deleteObject(run: ComRunner, pageId: string, id: string): Promise<void> {
  await findObject(run, pageId, id);
  await run("delete_object", { id: pageId, object: id });
}

/** Embeds an audio or video file as a MediaFile (OneNote shows it with its player) in a block at x/y. */
export async function insertMediaAt(run: ComRunner, pageId: string, file: string, name: string, x: number, y: number): Promise<void> {
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}"><one:Outline><one:Position x="${x}" y="${y}"/>` +
    `<one:OEChildren><one:OE><one:MediaFile pathSource="${esc(file)}" preferredName="${esc(name)}"/></one:OE></one:OEChildren></one:Outline></one:Page>`;
  await run("update_page", { xml });
}

/** Embeds a PDF with a printout image per page (rendered by Windows in the bridge). Returns the number of pages. */
export async function insertPdfAt(run: ComRunner, pageId: string, file: string, name: string, x: number, y: number, max = 30): Promise<number> {
  const pages = (await run("pdf_pages", { file, max })).split(/\r?\n/).filter(Boolean).map((l) => l.trim().split(" "));
  const imgs = pages
    .map(([w, h, b64]) => `<one:OE><one:Image format="png" isPrintOut="true"><one:Size width="${w}" height="${h}" isSetByUser="true"/><one:Data>${b64}</one:Data></one:Image></one:OE>`)
    .join("");
  const xml =
    `<?xml version="1.0"?><one:Page xmlns:one="${NS}" ID="${esc(pageId)}"><one:Outline><one:Position x="${x}" y="${y}"/><one:OEChildren>` +
    `<one:OE><one:InsertedFile pathSource="${esc(file)}" preferredName="${esc(name)}"/></one:OE>${imgs}</one:OEChildren></one:Outline></one:Page>`;
  await run("update_page", { xml });
  return pages.length;
}
