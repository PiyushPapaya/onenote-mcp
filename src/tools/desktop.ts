// onenote_desktop: desktop OneNote over COM (Windows only, ONENOTE_COM=on). Works with COM ids from action=list;
// Graph ids of pages, sections and notebooks are translated first (toComId).
import fs from "node:fs/promises";
import path from "node:path";
import { z } from "zod";
import { comRunner, ComUnavailableError, type ComRunner } from "../com/bridge.js";
import {
  closeNotebook, createNode, createPage, deleteNode, extractRecognized, graphPageIds, setColor, listHierarchy, mergeSections, renameNode, reorderPages, setPageLevel,
  toComId, type Node,
} from "../com/hierarchy.js";
import {
  addTextAt, deleteObject, drawInk, insertImageAt, insertMediaAt, insertPdfAt, moveObject, parseObjects, parseParagraphs, setPageStyle, writeInk, type PageStyle,
} from "../com/page.js";
import { handwrite } from "../ink/handwriting.js";
import { findLetters, learnLetters, letterSheets, loadHand } from "../ink/own-hand.js";
import { parseInk } from "../ink/parse.js";
import { attachableFile } from "../content/attachable.js";
import { SKETCH_HELP, sketch } from "../ink/sketch.js";
import { captureImage } from "../images/capture.js";
import { normalizeForUpload } from "../images/model-image.js";
import { listBackups, openCopy } from "../com/backups.js";
import { copyPage } from "../com/templates.js";
import { isId, pickOne } from "../onenote/names.js";
import type { WriteHelpers } from "./write.js";

const ACTIONS = ["list", "recognized_text", "rename", "delete", "reorder", "merge_sections", "set_level", "publish", "insert_image", "write_ink", "learn_hand", "draw_ink", "sketch", "page_style", "add_text", "objects", "move_object", "delete_object", "insert_media", "insert_pdf", "create", "set_color", "close_notebook", "open", "current", "copy_page", "link", "paragraphs", "backups", "open_file"] as const;
const MEDIA = /\.(mp3|wav|wma|m4a|aac|ogg|flac|mp4|m4v|wmv|avi|mov|mkv|webm)$/i;
const PAPER: Record<string, [number, number]> = { a4: [595.3, 841.9], letter: [612, 792] };
const localFile = (src: string, what = "source") => {
  const s = src.trim();
  if (!/^[A-Za-z]:[\\/]/.test(s)) throw new Error(`${what} must be an absolute local path (C:\\...; no network paths).`);
  return s;
};
const hex = (v: string, what: string) => {
  if (!/^#[0-9a-f]{6}$/i.test(v)) throw new Error(`${what} must be #rrggbb.`);
  return v;
};
const PEN = 1.2;
/** "de" -> the names Windows gives its recognizers ("Microsoft-Handschrifterkennung - Deutsch"). */
const languagePattern = (code: string) => {
  const c = code.trim().toLowerCase().split("-")[0];
  const names = /^[a-z]{2,3}$/.test(c)
    ? [new Intl.DisplayNames([c], { type: "language" }).of(c), new Intl.DisplayNames(["en"], { type: "language" }).of(c)]
    : [code.trim()];
  return names.map((n) => n!.replace(/[^\p{L}\d ]/gu, ".")).join("|");
};
const FORMATS: Record<string, number> = { pdf: 3, xps: 4, docx: 5, mht: 2 };

export const comEnabled = (env: NodeJS.ProcessEnv = process.env, platform: string = process.platform) =>
  platform === "win32" && /^(on|true|1|yes)$/i.test(env.ONENOTE_COM ?? "");

const line = (n: Node) => `${"  ".repeat(n.level)}[${n.kind}] ${n.name}${n.inRecycleBin ? " (recycle bin)" : ""}${n.unread ? " (unread)" : ""}  id=${n.id}`;

/** What the `id` of an action can be, for looking it up by name. */
function kindsOf(action: (typeof ACTIONS)[number], create?: string): string[] {
  if (action === "create") return create === "page" ? ["Section"] : ["Notebook", "SectionGroup"];
  if (action === "reorder" || action === "merge_sections") return ["Section"];
  if (action === "set_color") return ["Section", "Notebook"];
  if (action === "close_notebook") return ["Notebook"];
  if (action === "list") return ["Notebook", "SectionGroup", "Section"];
  if (["rename", "delete", "open", "link", "publish"].includes(action)) return ["Notebook", "SectionGroup", "Section", "Page"];
  return ["Page"];
}

/** COM id of a COM or Graph id, or of a full name such as "Work / Meeting notes / Monday" in the open notebooks. */
async function byNameOrId(run: ComRunner, value: string, kinds: string[]): Promise<string> {
  // Ids of objects and paragraphs also start with a brace; other short ids are left to OneNote.
  if (isId(value) || /^\{/.test(value.trim())) return toComId(run, value);
  const path: string[] = [];
  const all = (await listHierarchy(run, "", kinds.includes("Page") ? "pages" : "sections")).map((n) => {
    path.length = n.level;
    path.push(n.name);
    return { id: n.id, kind: n.kind, path: [...path], recycled: n.inRecycleBin };
  });
  return pickOne(value, all.filter((n) => kinds.includes(n.kind) && !n.recycled), kinds.length === 1 ? kinds[0].toLowerCase() : "item", false).id;
}

export function registerDesktopTools(helpers: Pick<WriteHelpers, "tool" | "txt">, run: ComRunner = comRunner, force = false, handFile?: string, openedDir?: string, files?: { attachDirs: string[]; cacheDir: string }): void {
  if (!force && !comEnabled()) return;
  const { tool, txt } = helpers;
  const need = <T,>(v: T | undefined, what: string): T => {
    if (v === undefined || v === "") throw new Error(`${what} is required for this action.`);
    return v;
  };

  tool(
    "onenote_desktop",
    {
      title: "OneNote desktop (COM)",
      description:
        "Desktop OneNote. id = page unless noted; ids are COM ids from list, Graph ids or full names (Notebook / Section / Page). Sizes in pt from the page's top-left; colors #rrggbb. list (id, scope=pages) | current (page shown now) | open (show it) | link (onenote: link; target_id = paragraph or object) | paragraphs (ids, editor, time) | backups (name = filter) | open_file (path=.one file or folder; opens a copy) | rename (name) | delete (confirm; permanent skips the recycle bin) | reorder (id=section, page_ids in new order) | merge_sections (id into target_id, confirm) | set_level (level) | copy_page (to section target_id; name = title; keeps ink) | publish (path, format) | create (kind; id=parent, name; notebook: path=new local folder) | set_color (id=section or notebook, color) | close_notebook (files stay) | recognized_text (language; handwriting and image OCR) | write_ink (handwriting: text, x, y; hand, width, font_size, line_spacing, color, pen_width) | learn_hand (numbered letters of a page, then labels; for hand=own) | draw_ink (strokes, color, pen_width) | sketch (spec, x, y, width, height; plot, phasors, circuit; no spec: help) | page_style (page_color, lines, line_spacing, line_color, paper, landscape) | add_text (text, x, y; width, tag, tag_symbol, font_size, highlight, color) | insert_image (source, x, y; width/height) | insert_media (source, x, y) | insert_pdf (source, x, y; max 30 pages) | objects | move_object (target_id from objects; x, y, width, height) | delete_object (target_id, confirm)",
      inputSchema: {
        action: z.enum(ACTIONS),
        id: z.string().optional(),
        scope: z.enum(["children", "notebooks", "sections", "pages"]).optional(),
        name: z.string().optional(),
        kind: z.enum(["page", "section", "section_group", "notebook"]).optional(),
        target_id: z.string().optional(),
        page_ids: z.array(z.string()).optional(),
        level: z.number().int().min(1).max(3).optional(),
        path: z.string().optional().describe("absolute"),
        format: z.enum(["pdf", "xps", "docx", "mht"]).optional(),
        permanent: z.boolean().optional(),
        confirm: z.boolean().optional(),
        source: z.string().optional().describe("absolute; insert_image also clipboard or screenshot"),
        x: z.number().min(0).optional(),
        y: z.number().min(0).optional(),
        width: z.number().min(4).optional(),
        height: z.number().min(4).optional(),
        strokes: z.array(z.array(z.array(z.number()).length(2)).min(2)).min(1).optional().describe("[[x, y], ...] per stroke"),
        color: z.string().optional(),
        pen_width: z.number().min(0.25).max(50).optional().describe("default 1.2"),
        page_color: z.string().optional().describe("or none"),
        lines: z.enum(["none", "ruled", "grid"]).optional(),
        line_spacing: z.number().min(5).max(100).optional().describe("default 21.6; write_ink: 1.5 x font_size"),
        line_color: z.string().optional(),
        paper: z.enum(["auto", "a4", "letter", "custom"]).optional().describe("custom uses width/height"),
        landscape: z.boolean().optional(),
        text: z.string().min(1).optional().describe("a paragraph per line; $...$ LaTeX"),
        tag: z.string().min(1).max(100).optional().describe("To Do, Important, Question or a custom name"),
        tag_symbol: z.number().int().min(0).max(200).optional().describe("of a new custom tag"),
        font_size: z.number().min(6).max(72).optional(),
        highlight: z.string().optional(),
        hand: z.enum(["casual", "print", "cursive", "own"]).optional().describe("default casual; print reads best"),
        labels: z.record(z.string(), z.string()).optional().describe('{"12":"a"}'),
        spec: z.string().max(50_000).optional(),
        language: z.string().max(40).optional().describe("recognized_text: de (default), en, ..."),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false },
    },
    async (a) => {
      try {
        const kinds = kindsOf(a.action, a.kind);
        if (a.id) a.id = await byNameOrId(run, a.id, kinds);
        if (a.target_id) a.target_id = await byNameOrId(run, a.target_id, ["Section"]);
        if (a.page_ids) for (const [i, p] of a.page_ids.entries()) a.page_ids[i] = await byNameOrId(run, p, ["Page"]);
        switch (a.action) {
          case "list": {
            const nodes = await listHierarchy(run, a.id ?? "", a.scope ?? "pages");
            return { content: [txt(nodes.length ? nodes.map(line).join("\n") : "Nothing found.")] };
          }
          case "recognized_text": {
            const id = need(a.id, "id");
            const r = extractRecognized(await run("get_page", { id }));
            // OneNote's own text covers only ink it has recognized itself; the rest is read by Windows.
            const ink = r.unread ? (await run("recognize_ink", { id, language: languagePattern(a.language ?? "de") })).split(/\r?\n/).filter(Boolean) : r.ink;
            const parts = [
              ink.length
                ? `Recognized ink text:\n${ink.join("\n")}`
                : r.unread
                  ? "The ink on this page holds no readable handwriting (drawings?). Look at it with onenote_get_page_ink (Graph page id)."
                  : "No ink on this page.",
              ...(r.unread && ink.length ? ["Windows reads words, not formulas. For formulas and Greek letters look at the ink with onenote_get_page_ink (Graph page id)."] : []),
              ...(r.ocr.length ? [`Image OCR text:\n${r.ocr.join("\n")}`] : []),
            ];
            return { content: [txt(parts.join("\n\n"))] };
          }
          case "rename": {
            const n = await renameNode(run, need(a.id, "id"), need(a.name, "name"));
            return { content: [txt(`Renamed ${n.kind} to "${n.name}".`)] };
          }
          case "delete": {
            if (a.confirm !== true) throw new Error("Deleting needs confirm=true. Call action=list first and check the id.");
            const n = await deleteNode(run, need(a.id, "id"), a.permanent === true);
            return { content: [txt(`Deleted ${n.kind} "${n.name}" ${a.permanent ? "permanently" : "(moved to the recycle bin)"}.`)] };
          }
          case "reorder": {
            await reorderPages(run, need(a.id, "id"), need(a.page_ids, "page_ids"));
            return { content: [txt(`Reordered ${a.page_ids!.length} pages.`)] };
          }
          case "merge_sections": {
            if (a.confirm !== true) throw new Error("Merging needs confirm=true.");
            const r = await mergeSections(run, need(a.id, "id"), need(a.target_id, "target_id"));
            return {
              content: [
                txt(
                  r.left
                    ? `Copied ${r.moved} page(s) into the target section; OneNote also keeps them in the source section. Check the target, then delete the source with action=delete.`
                    : `Moved ${r.moved} page(s). The now empty source section was kept; delete it with action=delete.`,
                ),
              ],
            };
          }
          case "set_level": {
            await setPageLevel(run, need(a.id, "id"), need(a.level, "level"));
            return { content: [txt(`Page level set to ${a.level}.`)] };
          }
          case "insert_image": {
            const src = need(a.source, "source").trim();
            let raw: Buffer;
            if (/^(clipboard|screenshot)$/i.test(src)) raw = await captureImage(src.toLowerCase() as "clipboard" | "screenshot");
            else if (/^[A-Za-z]:[\\/]/.test(src)) raw = await fs.readFile(src);
            else throw new Error("source must be an absolute local image path (C:\\...; no network paths), clipboard or screenshot.");
            const img = await normalizeForUpload(raw);
            // Pixels to points (96 dpi -> 72), at most a 540 pt wide default; one given side keeps the aspect ratio.
            let w = a.width ?? (a.height ? (a.height * img.width) / img.height : Math.min(540, img.width * 0.75));
            let h = a.height ?? (w * img.height) / img.width;
            w = Math.round(w * 10) / 10;
            h = Math.round(h * 10) / 10;
            await insertImageAt(run, need(a.id, "id"), {
              data: img.data, format: img.contentType === "image/png" ? "png" : "jpg",
              x: need(a.x, "x"), y: need(a.y, "y"), width: w, height: h,
            });
            return { content: [txt(`Placed the image at x=${a.x}, y=${a.y} pt (${w}x${h} pt).`)] };
          }
          case "draw_ink": {
            const color = hex(a.color ?? "#000000", "color");
            const strokes = need(a.strokes, "strokes") as [number, number][][];
            if (strokes.flat(2).some((v) => v < 0)) throw new Error("Stroke points must not be negative.");
            const b = await drawInk(run, need(a.id, "id"), { parts: [{ color, strokes }], penWidth: a.pen_width ?? PEN });
            return { content: [txt(`Drew ${strokes.length} stroke(s) as ink in the box x=${b.x}, y=${b.y} pt (${b.width}x${b.height} pt).`)] };
          }
          case "sketch": {
            if (!a.spec) return { content: [txt(SKETCH_HELP)] };
            let spec: unknown;
            try {
              spec = JSON.parse(a.spec);
            } catch (e) {
              throw new Error(`spec is not valid JSON: ${(e as Error).message}`);
            }
            const [x, y] = [need(a.x, "x"), need(a.y, "y")];
            const parts = sketch(spec, { x, y, width: a.width ?? 360, height: a.height ?? 220 }, a.font_size);
            if (parts.some((p) => p.strokes.some((s) => s.some((q) => q[0] < 0 || q[1] < 0)))) throw new Error("The sketch would reach over the page's edge: give a bigger x or y.");
            const b = await drawInk(run, need(a.id, "id"), { parts, penWidth: a.pen_width ?? PEN });
            return { content: [txt(`Drew the sketch as ink in the box x=${b.x}, y=${b.y} pt (${b.width}x${b.height} pt).`)] };
          }
          case "learn_hand": {
            const file = need(handFile, "a cache folder");
            const inkml = await run("page_ink", { id: need(a.id, "id") });
            const letters = inkml ? findLetters(parseInk(inkml).strokes) : [];
            if (!letters.length) throw new Error("This page has no handwriting.");
            if (!a.labels) {
              // y (pt) starts further down the page.
              const from = a.y ? Math.max(0, letters.findIndex((l) => l.box.top >= (a.y! * 4) / 3)) : 0;
              const sheets = await letterSheets(letters, from, 2);
              return {
                content: [
                  txt(
                    `${letters.length} letter candidates on this page; shown: ${sheets[0].first}-${sheets[sheets.length - 1].last} (y in pt starts further down). ` +
                      `Name the clean single letters, digits and signs (black; grey ones are neighbours): call learn_hand again with labels, e.g. {"12":"a","8+9":"t"} (8 and 9 are one letter). Skip joined letters and anything unclear. ` +
                      `Several samples of a character make the writing livelier; confirm=true forgets the letters learned before. Learned so far: ${Object.keys(loadHand(file)).sort().join(" ") || "none"}.`,
                  ),
                  ...sheets.map((s) => ({ type: "image" as const, data: s.png.toString("base64"), mimeType: "image/png" })),
                ],
              };
            }
            const hand = a.confirm ? {} : loadHand(file);
            const learned = learnLetters(hand, letters, a.labels);
            await fs.writeFile(file, JSON.stringify(hand), { mode: 0o600 });
            const missing = [..."abcdefghijklmnopqrstuvwxyzäöüßABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"].filter((c) => !hand[c]);
            return { content: [txt(`Learned: ${learned.join(" ")}. write_ink with hand=own uses them.${missing.length ? ` Still from the casual style: ${missing.join("")}` : ""}`)] };
          }
          case "write_ink": {
            const size = a.font_size ?? 20;
            const own = a.hand === "own" ? loadHand(need(handFile, "a cache folder")) : undefined;
            if (own && !Object.keys(own).length) throw new Error("No own handwriting learned yet: use action=learn_hand with a page you wrote by hand.");
            const lines = handwrite(need(a.text, "text"), {
              style: !a.hand || a.hand === "own" ? "casual" : a.hand, own, size, width: a.width ?? 480, lineSpacing: a.line_spacing ?? size * 1.5,
            });
            if (!lines.length) throw new Error("text holds nothing to write.");
            await writeInk(run, need(a.id, "id"), lines, need(a.x, "x"), need(a.y, "y"), hex(a.color ?? "#000000", "color"), a.pen_width ?? PEN);
            return { content: [txt(`Wrote ${lines.flat().length} word(s) in ${lines.length} line(s) as handwriting at x=${a.x}, y=${a.y} pt. Check with action=recognized_text.`)] };
          }
          case "page_style": {
            if (a.page_color === undefined && !a.lines && !a.paper) throw new Error("Give page_color, lines or paper.");
            const st: PageStyle = { lines: a.lines, lineSpacing: a.line_spacing };
            if (a.page_color !== undefined) st.pageColor = a.page_color === "none" ? "none" : hex(a.page_color, "page_color");
            if (a.line_color !== undefined) st.lineColor = hex(a.line_color, "line_color");
            if (a.paper === "auto") st.paper = "auto";
            else if (a.paper) {
              let [w, h] = a.paper === "custom" ? [a.width, a.height] : PAPER[a.paper];
              if (w === undefined || h === undefined) throw new Error("paper=custom needs width and height in pt.");
              if (a.landscape) [w, h] = [Math.max(w, h), Math.min(w, h)];
              st.paper = { width: w, height: h, landscape: a.landscape === true };
            }
            await setPageStyle(run, need(a.id, "id"), st);
            return { content: [txt("Page style updated.")] };
          }
          case "add_text": {
            await addTextAt(run, need(a.id, "id"), need(a.text, "text"), need(a.x, "x"), need(a.y, "y"), {
              width: a.width, tag: a.tag, tagSymbol: a.tag_symbol, fontSize: a.font_size,
              highlight: a.highlight && hex(a.highlight, "highlight"), color: a.color && hex(a.color, "color"),
            });
            return { content: [txt(`Added a text block at x=${a.x}, y=${a.y} pt. Its id is listed by action=objects.`)] };
          }
          case "objects": {
            const list = parseObjects(await run("get_page", { id: need(a.id, "id") }));
            const out = list.map((o) => `[${o.kind}] ${o.id}  x=${o.x} y=${o.y} width=${o.width} height=${o.height}${o.text ? `  "${o.text.slice(0, 80)}"` : ""}`);
            return { content: [txt(out.length ? out.join("\n") : "No objects on this page.")] };
          }
          case "move_object": {
            if ([a.x, a.y, a.width, a.height].every((v) => v === undefined)) throw new Error("Give x, y, width or height.");
            await moveObject(run, need(a.id, "id"), need(a.target_id, "target_id"), { x: a.x, y: a.y, width: a.width, height: a.height });
            return { content: [txt("Moved or resized the object.")] };
          }
          case "delete_object": {
            if (a.confirm !== true) throw new Error("Deleting needs confirm=true. Check the id with action=objects first; this cannot be undone here.");
            await deleteObject(run, need(a.id, "id"), need(a.target_id, "target_id"));
            return { content: [txt("Deleted the object.")] };
          }
          case "insert_pdf": {
            const src = localFile(need(a.source, "source"));
            if (!/\.pdf$/i.test(src)) throw new Error("source must be a PDF file.");
            const real = await attachableFile(src, need(files, "a list of allowed folders"));
            if (!/\.pdf$/i.test(real)) throw new Error("source must be a PDF file.");
            const n = await insertPdfAt(run, need(a.id, "id"), real, path.basename(src), need(a.x, "x"), need(a.y, "y"));
            return { content: [txt(`Embedded ${path.basename(src)} with a printout of ${n} page(s) at x=${a.x}, y=${a.y} pt.`)] };
          }
          case "insert_media": {
            const src = localFile(need(a.source, "source"));
            if (!MEDIA.test(src)) throw new Error("source must be an audio or video file (mp3, wav, m4a, mp4, wmv, mov, ...).");
            const real = await attachableFile(src, need(files, "a list of allowed folders"));
            if (!MEDIA.test(real)) throw new Error("source must be an audio or video file (mp3, wav, m4a, mp4, wmv, mov, ...).");
            await insertMediaAt(run, need(a.id, "id"), real, path.basename(src), need(a.x, "x"), need(a.y, "y"));
            return { content: [txt(`Embedded ${path.basename(src)} with its player at x=${a.x}, y=${a.y} pt.`)] };
          }
          case "create": {
            const kind = need(a.kind, "kind");
            let newId: string;
            if (kind === "page") newId = await createPage(run, need(a.id, "id"), need(a.name, "name"));
            else if (kind === "notebook") {
              const dir = need(a.path, "path").trim();
              if (!/^[A-Za-z]:[\\/]/.test(dir)) throw new Error("path must be an absolute local folder (C:\\...; no network paths).");
              newId = await createNode(run, kind, dir, "");
            } else newId = await createNode(run, kind, need(a.id, "id"), need(a.name, "name"));
            return { content: [txt(`Created the ${kind.replace("_", " ")}: id=${newId}`)] };
          }
          case "set_color": {
            const n = await setColor(run, need(a.id, "id"), hex(need(a.color, "color"), "color"));
            return { content: [txt(`Set the color of ${n.kind} "${n.name}" to ${a.color}.`)] };
          }
          case "close_notebook": {
            const n = await closeNotebook(run, need(a.id, "id"));
            return { content: [txt(`Closed notebook "${n.name}"; its files stay where they are.`)] };
          }
          case "open": {
            await run("navigate", { id: need(a.id, "id") });
            return { content: [txt("Opened it in the OneNote window.")] };
          }
          case "current": {
            const seen = (await listHierarchy(run)).filter((n) => n.viewed);
            const page = seen.find((n) => n.kind === "Page");
            const graph = page ? (await graphPageIds(run, page.id))[0] : undefined;
            return { content: [txt(seen.length ? [...seen.map(line), ...(graph ? [`Graph page id: ${graph}`] : [])].join("\n") : "No page is open in a OneNote window.")] };
          }
          case "link": {
            const id = need(a.id, "id");
            const link = await run("link", { id, object: a.target_id ?? "" });
            const web = a.target_id ? "" : (await run("web_link", { id }));
            return { content: [txt([`OneNote app: ${link}`, ...(web ? [`Web: ${web}`] : [])].join("\n"))] };
          }
          case "paragraphs": {
            const out = parseParagraphs(await run("get_page", { id: need(a.id, "id") }))
              .map((p) => `${p.id}  ${p.modified.slice(0, 16)}  ${p.author || "?"}  "${p.text.slice(0, 80)}"`);
            return { content: [txt(out.length ? out.join("\n") : "No text on this page.")] };
          }
          case "backups": {
            const { folder, files } = await listBackups(run, a.name);
            const shown = files.slice(0, 60).map((f) => `${f.saved.toISOString().slice(0, 10)}  ${(f.bytes / 1e6).toFixed(1)} MB  ${f.file}`);
            if (files.length > shown.length) shown.push(`${files.length - shown.length} older ones not shown; narrow down with name.`);
            return { content: [txt(shown.length ? shown.join("\n") : `No backups found in ${folder}.`)] };
          }
          case "open_file": {
            const r = await openCopy(run, path.normalize(localFile(need(a.path, "path"), "path")), need(openedDir, "a download folder"));
            return {
              content: [txt(`Opened a copy as a notebook; the original stays as it is. Take pages over with copy_page, then close_notebook (id=${r.id}). Copy: ${r.folder}\n` +
                `${r.loaded ? "" : "OneNote is still loading it; use action=list in a moment.\n"}${r.nodes.map(line).join("\n")}`)],
            };
          }
          case "copy_page": {
            const id = await copyPage(run, need(a.id, "id"), need(a.target_id, "target_id"), a.name);
            return { content: [txt(`Copied the page: id=${id}`)] };
          }
          case "publish": {
            const file = path.normalize(need(a.path, "path"));
            if (!path.isAbsolute(file) || /^\\/.test(file)) throw new Error("path must be an absolute local path.");
            const format = a.format ?? "pdf";
            if (path.extname(file).toLowerCase() !== `.${format}`) throw new Error(`path must end in .${format}.`);
            if (await fs.stat(file).then(() => true, () => false)) throw new Error(`${file} already exists; OneNote would overwrite it. Pick a new file name.`);
            await run("publish", { id: need(a.id, "id"), path: file, format: FORMATS[format] });
            return { content: [txt(`Published to ${file}.`)] };
          }
        }
      } catch (e) {
        if (e instanceof ComUnavailableError) return { content: [txt(e.message)], isError: true };
        throw e;
      }
    },
  );
}
