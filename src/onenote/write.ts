import { GraphError } from "../graph/client.js";
import { composeInline } from "../content/compose.js";
import { loadFragment } from "../content/html.js";
import { planUpload, type Batch } from "../content/outgoing.js";
import { pageHasInk } from "../ink/detect.js";
import type { BinaryPart, OneNote, Page } from "./pages.js";

const HTML_UTF8 = "text/html; charset=utf-8";
const STALE_ID_CODES = new Set(["20120", "20134", "20141"]);

/**
 * Graph decodes the text of a formula twice: with a plain `&lt;` the formula vanishes, and in a table cell the page
 * becomes unreadable (404; seen on a real page 2026-12-24). Formulas that are escaped twice already stay as they are.
 */
export function escapeFormulas(html: string): string {
  return html.replace(/<math\b[\s\S]*?<\/math>/g, (m) => m.replace(/&lt;/g, "&amp;lt;").replace(/&amp;(?!(?:lt|amp);)/g, "&amp;amp;"));
}

/** Builds a multipart/form-data body (first part = Presentation or Commands). */
export function buildMultipart(first: BinaryPart, parts: BinaryPart[]): { body: Buffer; contentType: string } {
  const boundary = `onenote-mcp-${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
  const chunks: Buffer[] = [];
  for (const part of [first, ...parts]) {
    chunks.push(
      Buffer.from(`--${boundary}\r\nContent-Disposition: form-data; name="${part.name}"\r\nContent-Type: ${part.contentType}\r\n\r\n`, "utf8"),
      part.data,
      Buffer.from("\r\n", "utf8"),
    );
  }
  chunks.push(Buffer.from(`--${boundary}--\r\n`, "utf8"));
  return { body: Buffer.concat(chunks), contentType: `multipart/form-data; boundary=${boundary}` };
}

/** POST a page document to a section (html is already a full document). */
export async function createPageHtml(onenote: OneNote, sectionId: string, html: string, parts: BinaryPart[]): Promise<Page> {
  html = escapeFormulas(html);
  const path = onenote.at(sectionId, `sections/${encodeURIComponent(sectionId)}/pages`);
  const done = (p: Page) => {
    onenote.inherit(p.id, sectionId);
    onenote.createdHere.set(p.id, Date.now());
    onenote.createdTitles.set(p.id, { sectionId, title: loadFragment(html)("title").first().text() });
    onenote.graph.settle(p.id);
    onenote.onCreated?.(p.id, sectionId, html);
    return p;
  };
  if (!parts.length) return done(await onenote.graph.json<Page>("POST", path, { body: html, contentType: HTML_UTF8 }));
  const { body, contentType } = buildMultipart({ name: "Presentation", contentType: HTML_UTF8, data: Buffer.from(html, "utf8") }, parts);
  return done(await onenote.graph.json<Page>("POST", path, { body, contentType, timeoutMs: 180_000 }));
}

/** PATCH page content; commands are JSON, parts are sent as multipart when present. */
export async function patchContent(onenote: OneNote, pageId: string, commands: { content?: string; [key: string]: unknown }[], parts: BinaryPart[] = []): Promise<void> {
  commands = commands.map((c) => (typeof c.content === "string" ? { ...c, content: escapeFormulas(c.content) } : c));
  const path = onenote.at(pageId, `pages/${encodeURIComponent(pageId)}/content`);
  await onenote.beforeWrite?.(pageId, "update");
  try {
    if (!parts.length) {
      await onenote.graph.json<void>("PATCH", path, { json: commands });
    } else {
      const { body, contentType } = buildMultipart(
        { name: "Commands", contentType: "application/json", data: Buffer.from(JSON.stringify(commands), "utf8") },
        parts,
      );
      await onenote.graph.json<void>("PATCH", path, { body, contentType, timeoutMs: 180_000 });
    }
  } catch (err) {
    if (err instanceof GraphError && err.status === 400 && err.code && STALE_ID_CODES.has(err.code)) {
      throw new Error(`${err.message} Element ids change after every update: re-read the page with format=html_with_ids and use the new id.`);
    }
    throw err;
  } finally {
    onenote.invalidate(pageId);
  }
}

/** Content read with ids that bypasses the cache (generated ids change on every edit). */
export function freshIdsHtml(onenote: OneNote, pageId: string): Promise<string> {
  return onenote.graph.text(onenote.at(pageId, `pages/${encodeURIComponent(pageId)}/content`), { includeIDs: "true" });
}

/** Id of the lowest top-level outline (largest `top`), where append must go; `body` would hit the first one. */
export function lastOutlineIdIn(html: string): string | undefined {
  const $ = loadFragment(html);
  let best: { id: string; top: number } | undefined;
  $("body")
    .children("div[id]")
    .each((_, el) => {
      const top = Number(/(?:^|;)\s*top:\s*(-?[\d.]+)/i.exec($(el).attr("style") ?? "")?.[1] ?? 0);
      if (!best || top >= best.top) best = { id: $(el).attr("id")!, top };
    });
  return best?.id;
}

export async function lastOutlineId(onenote: OneNote, pageId: string): Promise<string | undefined> {
  return lastOutlineIdIn(await freshIdsHtml(onenote, pageId));
}

/** Appends follow-up batches to a page (fresh: just created, so it has no outline to look up yet). */
export async function appendBatches(onenote: OneNote, pageId: string, batches: Batch[], fresh: boolean): Promise<void> {
  for (const b of batches) {
    const target = fresh ? "body" : ((await lastOutlineId(onenote, pageId)) ?? "body");
    await patchContent(onenote, pageId, [{ target, action: "append", content: b.html }], b.parts);
  }
}

/** Creates a page; images that do not fit the byte budget follow as PATCH appends. */
export async function createPageFitted(
  onenote: OneNote,
  sectionId: string,
  buildDoc: (bodyHtml: string) => string,
  bodyHtml: string,
  parts: BinaryPart[],
): Promise<{ page: Page; followUps: number }> {
  const { first, more } = await planUpload(bodyHtml, parts);
  const page = await createPageHtml(onenote, sectionId, buildDoc(first.html), first.parts);
  try {
    await appendBatches(onenote, page.id, more, true);
  } catch (err) {
    throw new Error(`The page was created (id ${page.id}) but appending its remaining images failed: ${(err as Error).message} Do not create it again; add the images to that page.`);
  }
  return { page, followUps: more.length };
}

/** Sends one command; when it carries parts that do not fit, the surplus images are appended afterwards. */
export async function updateFitted(
  onenote: OneNote,
  pageId: string,
  command: Record<string, string>,
  parts: BinaryPart[],
): Promise<{ followUps: number }> {
  const { first, more } = await planUpload(command.content, parts);
  if (command.target === "body" && command.action === "append" && command.position !== "before") {
    command.target = (await lastOutlineId(onenote, pageId)) ?? "body";
  }
  await patchContent(onenote, pageId, [{ ...command, content: first.html }], first.parts);
  try {
    await appendBatches(onenote, pageId, more, false);
  } catch (err) {
    throw new Error(`The main content was already written, but appending the remaining images failed: ${(err as Error).message} Do not repeat the whole update.`);
  }
  return { followUps: more.length };
}

// ---------------------------------------------------------------- guards, delete, rewrite

/** Refuses a body rewrite that would drop images or files (they cannot be re-submitted), unless forced. */
export function assertNoLostImages(html: string, force: boolean): void {
  if (force) return;
  const $ = loadFragment(html);
  const n = $("body img, body object").length;
  if (n) {
    throw new Error(
      `A body rewrite would lose ${n} image/file element(s): OneNote cannot take existing images back in a rewrite. ` +
        "Edit the element directly instead, or pass force: true to accept the loss.",
    );
  }
}

/** Refuses to replace or delete a container that holds more images/files than the new content, unless forced. */
export async function assertNoLostMedia(onenote: OneNote, pageId: string, target: string, newHtml: string, force: boolean): Promise<void> {
  if (force) return;
  const $ = loadFragment(await freshIdsHtml(onenote, pageId));
  const el = $("[id]").filter((_, e) => (target.startsWith("#") ? $(e).attr("data-id") === target.slice(1) : $(e).attr("id") === target));
  const lost = el.find("img, object").length - loadFragment(newHtml)("img, object").length;
  if (lost > 0) throw new Error(`Element ${target} contains ${lost} image/file element(s) that would be lost. Edit the inner element instead, or pass force: true to accept the loss.`);
}

export async function assertNoLostInk(onenote: OneNote, pageId: string, force: boolean): Promise<void> {
  if (force) return;
  if (await pageHasInk(onenote, pageId)) {
    throw new Error("This page has handwriting (ink). A body rewrite would delete it because ink is not part of the HTML. Pass force: true to accept the loss.");
  }
}

/** Replaces the whole body with `edit(bodyInnerHtml)`; aborts if the page changed while we worked. */
export async function rewriteBody(onenote: OneNote, pageId: string, edit: ($: ReturnType<typeof loadFragment>) => void, force: boolean): Promise<void> {
  const before = (await onenote.getPageMeta(pageId)).lastModifiedDateTime;
  const html = await freshIdsHtml(onenote, pageId);
  assertNoLostImages(html, force);
  await assertNoLostInk(onenote, pageId, force);
  const $ = loadFragment(html);
  edit($);
  $("[id]").removeAttr("id");
  const body = $("body").html() ?? "";
  const after = (await onenote.getPageMeta(pageId)).lastModifiedDateTime;
  if (before !== after) throw new Error("The page changed while it was being edited; nothing was written. Re-read it and try again.");
  await patchContent(onenote, pageId, [{ target: "body", action: "replace", content: body }]);
}

export type DeleteMethod = "native" | "replace" | "rewrite";

/** Deletes one element: native PATCH delete, else replace with an empty paragraph, else body rewrite (force only). */
export async function deleteElement(onenote: OneNote, pageId: string, target: string, force: boolean): Promise<DeleteMethod> {
  try {
    await patchContent(onenote, pageId, [{ target, action: "delete" }]);
    return "native";
  } catch (err) {
    if (!(err instanceof GraphError) || err.status !== 400 || (err.code && STALE_ID_CODES.has(err.code))) throw err;
  }
  try {
    await patchContent(onenote, pageId, [{ target, action: "replace", content: "<p>&nbsp;</p>" }]);
    return "replace";
  } catch (err) {
    if (!(err instanceof GraphError) || err.status !== 400 || (err.code && STALE_ID_CODES.has(err.code))) throw err;
  }
  if (!force) {
    throw new Error("OneNote refused to delete that element. As a last resort the whole body can be rewritten, which needs force: true (it drops any images and handwriting on the page).");
  }
  await rewriteBody(
    onenote,
    pageId,
    ($) => {
      const el = $(targetSelector(target));
      if (!el.length) throw new Error(`Element ${target} not found on the page.`);
      el.remove();
    },
    force,
  );
  return "rewrite";
}

// ---------------------------------------------------------------- element edits by id

/** CSS selector for a target id. A quote or backslash could widen it to other elements. */
export function targetSelector(target: string, tag = ""): string {
  if (/["\\\n]/.test(target)) throw new Error(`Invalid target "${target}".`);
  return target.startsWith("#") ? `${tag}[data-id="${target.slice(1)}"]` : `${tag}[id="${target}"]`;
}

function findElement($: ReturnType<typeof loadFragment>, target: string) {
  const el = $(targetSelector(target));
  if (!el.length) throw new Error(`Element ${target} not found on the page. Re-read it with format=html_with_ids.`);
  return el.first();
}

function outer($: ReturnType<typeof loadFragment>, el: ReturnType<typeof findElement>): string {
  const clone = el.clone();
  clone.find("[id]").removeAttr("id");
  clone.removeAttr("id");
  return $.html(clone);
}

/** Flips a to-do tag on the target paragraph/list item (or the first to-do inside it). */
export async function toggleTodo(onenote: OneNote, pageId: string, target: string): Promise<"done" | "open"> {
  const $ = loadFragment(await freshIdsHtml(onenote, pageId));
  let el = findElement($, target);
  if (!/to-do/.test(el.attr("data-tag") ?? "")) {
    const inner = el.find('[data-tag*="to-do"]').first();
    if (!inner.length) throw new Error(`Element ${target} is not a to-do item.`);
    el = inner;
  }
  const tags = (el.attr("data-tag") ?? "").split(",");
  const done = tags.includes("to-do:completed");
  el.attr("data-tag", tags.map((t) => (t === "to-do" || t === "to-do:completed" ? (done ? "to-do" : "to-do:completed") : t)).join(","));
  const id = el.attr("id");
  await patchContent(onenote, pageId, [{ target: id ?? target, action: "replace", content: outer($, el) }]);
  return done ? "open" : "done";
}

export type TableOp =
  | { op: "read" }
  | { op: "set_cells"; edits: { row: number; col: number; text: string }[] }
  | { op: "add_row"; after_row?: number; cells?: string[] }
  | { op: "remove_row"; row: number };

/** Reads or edits a table by element id (1-based rows/cols); cells take inline markdown with math; only the table element is replaced. */
export async function editTable(onenote: OneNote, pageId: string, target: string, op: TableOp): Promise<string> {
  const $ = loadFragment(await freshIdsHtml(onenote, pageId));
  const el = findElement($, target);
  const table = el.is("table") ? el : el.find("table").first();
  if (!table.length) throw new Error(`Element ${target} is not a table.`);
  const rows = table.find("tr").toArray();
  const grid = () => rows.map((r) => $(r).find("td, th").toArray().map((c) => $(c).text().trim().replace(/\|/g, "\\|")));
  const render = () => grid().map((r) => `| ${r.join(" | ")} |`).join("\n");
  if (op.op === "read") return render();

  const rowAt = (n: number) => {
    if (!Number.isInteger(n) || n < 1 || n > rows.length) throw new Error(`Row must be between 1 and ${rows.length}.`);
    return $(rows[n - 1]);
  };
  if (op.op === "set_cells") {
    for (const e of op.edits) {
      const cells = rowAt(e.row).find("td, th");
      if (!Number.isInteger(e.col) || e.col < 1 || e.col > cells.length) throw new Error(`Column must be between 1 and ${cells.length}.`);
      cells.eq(e.col - 1).html(composeInline(e.text));
    }
  } else if (op.op === "remove_row") {
    if (rows.length === 1) throw new Error("A table must keep at least one row.");
    rowAt(op.row).remove();
  } else {
    const at = rowAt(op.after_row ?? rows.length);
    const n = at.find("td, th").length;
    const cells = Array.from({ length: n }, (_, i) => `<td>${composeInline(op.cells?.[i] ?? "")}</td>`).join("");
    at.after(`<tr>${cells}</tr>`);
  }
  table.attr("border", "1");
  const id = table.attr("id");
  await patchContent(onenote, pageId, [{ target: id ?? target, action: "replace", content: outer($, table) }]);
  return "Table updated.";
}
