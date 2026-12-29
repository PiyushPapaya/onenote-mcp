import fs from "node:fs/promises";
import path from "node:path";
import { z } from "zod";
import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import type { CallToolResult } from "@modelcontextprotocol/sdk/types.js";
import type { Config } from "../config.js";
import { attachableFile } from "../content/attachable.js";
import { composeBody, type MathMode } from "../content/compose.js";
import { exportPages } from "../content/export.js";
import { exportRendered } from "../render/export.js";
import { prerenderDiagrams } from "../render/browser.js";
import { buildPageDocument, escapeHtml, loadFragment } from "../content/html.js";
import { maxUploadBytes, prepareOutgoingHtml } from "../content/outgoing.js";
import type { OneNote } from "../onenote/pages.js";
import { isId, Names, NotFoundError } from "../onenote/names.js";
import {
  copyPage,
  copySection,
  createSectionGroup,
  deletePage,
  mergeSections,
  movePage,
  operationStatus,
  type CopyResult,
} from "../onenote/structure.js";
import {
  assertNoLostMedia,
  createPageFitted,
  deleteElement,
  editTable,
  freshIdsHtml,
  toggleTodo,
  patchContent, updateFitted,
  targetSelector,
} from "../onenote/write.js";

type Block = CallToolResult["content"][number];
type Shape = Record<string, z.ZodType>;
export type ToolFn = <S extends Shape>(
  name: string,
  config: {
    title: string;
    description: string;
    inputSchema: S;
    annotations: { readOnlyHint?: boolean; destructiveHint?: boolean; idempotentHint?: boolean };
  },
  handler: (args: z.infer<z.ZodObject<S>>) => Promise<CallToolResult>,
) => void;
export interface WriteHelpers {
  tool: ToolFn;
  txt: (text: string) => Block;
  webUrl: (x: { links?: { oneNoteWebUrl?: { href?: string } } }) => string | undefined;
}

const MIME: Record<string, string> = {
  pdf: "application/pdf",
  doc: "application/msword",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  xls: "application/vnd.ms-excel",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ppt: "application/vnd.ms-powerpoint",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  txt: "text/plain",
  csv: "text/csv",
  zip: "application/zip",
  json: "application/json",
};

const safe = (s: string, fb: string) => {
  const clean = s.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").replace(/\s+/g, " ").trim().slice(0, 80).replace(/[. ]+$/, "");
  // Windows device names are special even with an extension.
  return /^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i.test(clean) ? `_${clean}` : clean || fb;
};

export function registerWriteTools(
  _server: McpServer,
  deps: { cfg: Config; onenote: OneNote; names?: Names },
  helpers: WriteHelpers,
): void {
  const { cfg, onenote, names = new Names(onenote) } = deps;
  const { tool, txt, webUrl } = helpers;

  const contentFormat = z
    .enum(["markdown", "html"])
    .default("markdown")
    .describe(
      "markdown (headings, lists, tables, code, links, images, $math$, to-dos, [!important] style tags) or sanitised html.",
    );
  const mathOpt = z
    .enum(["mathml", "unicode"])
    .default("mathml")
    .describe("$math$ output: mathml (native) or unicode.");

  const imageHelp =
    "Images: ![x](/abs/path.png), ![x](https://...) or ![x](onenote-image://PAGE_ID/N); requests stay under 3.5 MB (big images re-encoded). " +
    "```mermaid / ```svg fences become images (needs Chrome/Edge).";

  async function sectionFrom(a: { section_id?: string; notebook_name?: string; section_name?: string; create?: boolean }, label = "section") {
    if (a.section_id) return { id: a.section_id, displayName: undefined as string | undefined, created: false };
    if (!a.section_name) throw new Error(`Pass ${label}_id, or ${label}_name (and notebook_name).`);
    const notebook = a.notebook_name ? (isId(a.notebook_name) ? a.notebook_name : (await names.find(a.notebook_name, "notebook", { loose: true })).id) : undefined;
    try {
      const s = await names.find(a.section_name, "section", { within: notebook });
      return { id: s.id, displayName: s.path[s.path.length - 1], created: false };
    } catch (err) {
      if (!a.create || !notebook || !(err instanceof NotFoundError)) throw err;
      const s = await onenote.createSection({ notebookId: notebook, name: a.section_name.trim() });
      return { id: s.id, displayName: s.displayName, created: true };
    }
  }

  tool(
    "onenote_create_page",
    {
      title: "Create a OneNote page",
      description:
        "Creates a new page (e.g. a report) in a section, given by section_name (plus notebook_name) or section_id. " +
        ` ${imageHelp}`,
      inputSchema: {
        title: z.string().min(1),
        content: z.string(),
        content_format: contentFormat,
        math: mathOpt,
        created: z.string().optional(),
        section_id: z.string().optional(),
        notebook_name: z.string().optional(),
        section_name: z.string().optional(),
        create_section_if_missing: z
          .boolean()
          .default(false),
        if_exists: z.enum(["create", "append"]).default("create").describe("append: add to the section's page with this title, if there is one"),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false },
    },
    async (a) => {
      const section = await sectionFrom({ ...a, create: a.create_section_if_missing });
      let when = new Date();
      if (a.created) {
        when = new Date(a.created);
        if (Number.isNaN(when.getTime())) throw new Error(`"created" is not a valid date: ${a.created}`);
      }
      const bodyHtml = composeBody(a.content_format === "markdown" ? await prerenderDiagrams(a.content) : a.content, a.content_format, a.math as MathMode);
      const prepared = await prepareOutgoingHtml(bodyHtml, { onenote });
      const existing = a.if_exists === "append" && !section.created ? await onenote.findPage(section.id, a.title) : undefined;
      if (existing) {
        const { followUps } = await updateFitted(onenote, existing.id, { target: "body", action: "append", content: prepared.html }, prepared.parts);
        return {
          content: [txt([
            `Appended to the existing page "${existing.title?.trim() || a.title}".`,
            `Page id: ${existing.id}`,
            followUps ? `${followUps} extra request(s) appended the images that did not fit.` : "",
            ...prepared.notes,
          ].filter(Boolean).join("\n"))],
        };
      }
      const { page, followUps } = await createPageFitted(onenote, section.id, (b) => buildPageDocument(a.title, b, when), prepared.html, prepared.parts);

      const lines = [
        `Created page "${a.title}"${section.displayName ? ` in section "${section.displayName}"` : ""}.`,
        section.created ? `Created new section "${section.displayName}".` : "",
        `Page id: ${page.id}`,
        webUrl(page) ? `Open in OneNote: ${webUrl(page)}` : "",
        followUps ? `Some images did not fit one request and were appended at the end of the page (${followUps} follow-up request(s)).` : "",
        ...prepared.notes,
      ].filter(Boolean);
      return { content: [txt(lines.join("\n"))] };
    },
  );

  tool(
    "onenote_update_page",
    {
      title: "Update a OneNote page",
      description:
        "Edits a page. action=append (default, end of page), prepend, insert/replace/delete/toggle_todo (target = element id from get_page format=html_with_ids), " +
        `target=title + replace renames. Images and fences as in onenote_create_page. Body rewrites that would lose images/ink need force=true.`,
      inputSchema: {
        page_id: z.string().min(1).describe("id, title, or Notebook / Section / Title"),
        content: z.string().default(""),
        content_format: contentFormat,
        math: mathOpt,
        action: z.enum(["append", "prepend", "insert", "replace", "delete", "toggle_todo"]).default("append"),
        target: z
          .string()
          .default("body")
          .describe("body | title | a generated element id (e.g. p:{...}{40}) | #data-id"),
        position: z.enum(["before", "after"]).optional().describe("append: first/last; insert: before/after."),
        force: z.boolean().default(false).describe("Allow a body rewrite that loses images/ink."),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false },
    },
    async (a) => {
      const target = a.target.trim();
      if (a.action === "toggle_todo") {
        const s = await toggleTodo(onenote, a.page_id, target);
        return { content: [txt(`To-do ${target} is now ${s === "done" ? "checked" : "unchecked"}.`)] };
      }
      if (a.action === "delete") {
        if (target === "body" || target === "title") throw new Error("action=delete needs a specific element id (format=html_with_ids).");
        await assertNoLostMedia(onenote, a.page_id, target, "", a.force);
        const how = await deleteElement(onenote, a.page_id, target, a.force);
        const via = { native: "native delete", replace: "replaced with an empty paragraph", rewrite: "body rewrite" }[how];
        return { content: [txt(`Deleted element ${target} (${via}).`)] };
      }
      if (target === "title") {
        if (a.action !== "replace") throw new Error("The title can only be changed with action=replace.");
        const title = a.content.replace(/<[^>]*>/g, "").trim();
        if (!title) throw new Error("New title is empty.");
        await patchContent(onenote, a.page_id, [{ target: "title", action: "replace", content: title }]);
        return { content: [txt(`Page title changed to "${title}".`)] };
      }
      if (target === "body" && (a.action === "insert" || a.action === "replace")) {
        throw new Error(`action=${a.action} needs a specific element target; get IDs with onenote_get_page format=html_with_ids.`);
      }
      if (!a.content) throw new Error("content is required.");

      const bodyHtml = composeBody(a.content_format === "markdown" ? await prerenderDiagrams(a.content) : a.content, a.content_format, a.math as MathMode);
      const prepared = await prepareOutgoingHtml(bodyHtml, { onenote });
      if (a.action === "replace") await assertNoLostMedia(onenote, a.page_id, target, prepared.html, a.force);
      const command: Record<string, string> = { target, action: a.action, content: prepared.html };
      if (a.position) command.position = a.position;
      const { followUps } = await updateFitted(onenote, a.page_id, command, prepared.parts);

      const where =
        a.action === "append" && target === "body" && a.position !== "before"
          ? "Appended to the end of the page"
          : a.action === "prepend" || (a.action === "append" && a.position === "before")
            ? "Added to the top of the target"
            : a.action === "replace"
              ? `Replaced element ${target}`
              : `Inserted ${a.position ?? "after"} ${target}`;
      return { content: [txt([`${where}.`, followUps ? `${followUps} extra request(s) appended the images that did not fit.` : "", ...prepared.notes].filter(Boolean).join("\n"))] };
    },
  );

  tool(
    "onenote_insert_image",
    {
      title: "Insert or edit an image",
      description:
        "insert: before/after target element (html_with_ids; body = end, position=before = top). replace: swap image target for source. resize: target to width/height (one keeps aspect). edit: apply edit to target (rotate, flip, crop, tones in this order; also with insert/replace). " +
        "source: abs path, https, data:, onenote-image://PAGE/N, clipboard, screenshot. Delete via onenote_update_page.",
      inputSchema: {
        page_id: z.string().min(1),
        action: z.enum(["insert", "replace", "resize", "edit"]).default("insert"),
        source: z.string().optional(),
        target: z.string().default("body"),
        position: z.enum(["before", "after"]).optional(),
        width: z.number().int().min(16).max(4000).optional(),
        height: z.number().int().min(16).max(4000).optional(),
        alt: z.string().optional(),
        caption: z.string().optional(),
        edit: z.object({
          crop: z.object({ x: z.number().min(0).max(1), y: z.number().min(0).max(1), width: z.number().gt(0).max(1), height: z.number().gt(0).max(1) }).optional().describe("fractions 0-1"),
          rotate: z.union([z.literal(90), z.literal(180), z.literal(270)]).optional(),
          flip: z.enum(["horizontal", "vertical"]).optional(),
          grayscale: z.boolean().optional(),
          brightness: z.number().min(0.2).max(3).optional().describe("1 = same"),
          contrast: z.number().min(0.2).max(3).optional(),
        }).optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false },
    },
    async (a) => {
      const target = a.target.trim();
      let source = a.source?.trim();
      let alt = a.alt;
      let width = a.width;
      if (a.action === "edit" && !(a.edit && Object.keys(a.edit).length)) throw new Error("action=edit needs edit (crop, rotate, flip, grayscale, brightness or contrast).");
      if (a.action !== "insert") {
        if (target === "body" || target === "title") throw new Error(`action=${a.action} needs the image's element id (get_page format=html_with_ids).`);
        const $ = loadFragment(await freshIdsHtml(onenote, a.page_id));
        const el = $(targetSelector(target, "img"));
        if (!el.length) throw new Error(`No image with id ${target} on the page. Re-read it with format=html_with_ids.`);
        if (a.action === "resize" || a.action === "edit") {
          if (a.action === "resize" && !a.width && !a.height) throw new Error("action=resize needs width or height.");
          source = `onenote-image://${a.page_id}/${$("body img").index(el.first()) + 1}`;
          alt ??= el.attr("alt");
          if (a.action === "edit" && !a.width && !a.height) {
            // Same scale on the page as before: a crop makes the picture smaller, a quarter turn swaps its sides.
            const shown = Number(el.attr(a.edit!.rotate === 90 || a.edit!.rotate === 270 ? "height" : "width"));
            if (shown) width = Math.max(16, Math.round(shown * (a.edit!.crop?.width ?? 1)));
          }
        }
      }
      if (!source) throw new Error(`action=${a.action} needs source.`);

      const $f = loadFragment("<img>");
      const $img = $f("img");
      $img.attr("src", /^(clipboard|screenshot)$/i.test(source) ? `${source}:` : source);
      if (alt) $img.attr("alt", alt);
      if (width) $img.attr("width", String(width));
      if (a.height) $img.attr("height", String(a.height));
      let html = $f.html($img);
      if (a.caption) html += `<p style="font-size:9pt;color:#595959;font-style:italic">${escapeHtml(a.caption)}</p>`;

      const prepared = await prepareOutgoingHtml(html, { onenote, allowCapture: true, edit: a.edit });
      const command: Record<string, string> =
        a.action !== "insert"
          ? { target, action: "replace", content: prepared.html }
          : target === "body"
            ? { target, action: "append", content: prepared.html, ...(a.position === "before" ? { position: "before" } : {}) }
            : { target, action: "insert", content: prepared.html, position: a.position ?? "after" };
      await updateFitted(onenote, a.page_id, command, prepared.parts);
      const where =
        a.action === "resize" ? `Resized image ${target}` : a.action === "edit" ? `Edited image ${target}` : a.action === "replace" ? `Replaced image ${target}`
          : target === "body" ? (a.position === "before" ? "Inserted the image at the top of the page" : "Appended the image to the end of the page")
            : `Inserted the image ${command.position} ${target}`;
      return { content: [txt([`${where}.`, ...prepared.notes].join("\n"))] };
    },
  );

  tool(
    "onenote_edit_table",
    {
      title: "Edit a OneNote table",
      description:
        "Reads or edits a table by element id (get_page format=html_with_ids). action=read | set_cell (row, col, text, or edits for several cells) | add_row (after_row, cells) | remove_row (row); 1-based. Cells take **bold**, links and $LaTeX$.",
      inputSchema: {
        page_id: z.string().min(1),
        table_id: z.string().min(1),
        action: z.enum(["read", "set_cell", "add_row", "remove_row"]),
        row: z.number().int().min(1).max(9999).optional(),
        col: z.number().int().min(1).max(9999).optional(),
        text: z.string().optional(),
        edits: z.array(z.object({ row: z.number().int().min(1), col: z.number().int().min(1), text: z.string() })).min(1).max(500).optional(),
        after_row: z.number().int().min(1).max(9999).optional(),
        cells: z.array(z.string()).optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false },
    },
    async (a) => {
      let op;
      if (a.action === "read") op = { op: "read" as const };
      else if (a.action === "set_cell") {
        const one = a.row && a.col && a.text !== undefined ? [{ row: a.row, col: a.col, text: a.text }] : [];
        const edits = [...one, ...(a.edits ?? [])];
        if (!edits.length) throw new Error("set_cell needs row, col and text, or edits.");
        op = { op: "set_cells" as const, edits };
      } else if (a.action === "remove_row") {
        if (!a.row) throw new Error("remove_row needs row.");
        op = { op: "remove_row" as const, row: a.row };
      } else op = { op: "add_row" as const, after_row: a.after_row, cells: a.cells };
      return { content: [txt(await editTable(onenote, a.page_id, a.table_id, op))] };
    },
  );

  tool(
    "onenote_attach_file",
    {
      title: "Attach a file to a OneNote page",
      description:
        "Appends a local file (PDF, Office, ...) to the end of a page; max about 3.5 MB. preview=true also renders PDF pages as images.",
      inputSchema: {
        page_id: z.string().min(1),
        file_path: z.string().min(1).describe("Absolute path in the download folder or another allowed one."),
        name: z.string().optional(),
        preview: z.boolean().default(false),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false },
    },
    async (a) => {
      const real = await attachableFile(a.file_path, cfg);
      const stat = await fs.stat(real);
      if (stat.size > maxUploadBytes() - 20_000) {
        throw new Error(`${path.basename(a.file_path)} is ${(stat.size / 1e6).toFixed(1)} MB; Microsoft Graph accepts at most ~${(maxUploadBytes() / 1e6).toFixed(1)} MB per request, so nothing was sent.`);
      }
      const ext = path.extname(a.file_path).slice(1).toLowerCase();
      const type = MIME[ext] ?? "application/octet-stream";
      const name = a.name ?? path.basename(a.file_path);
      const data = await fs.readFile(real);
      const preview = a.preview && type === "application/pdf" ? `<p><img data-render-src="name:file1" width="700" alt="${escapeHtml(name)}" /></p>` : "";
      const html = `<p><object data-attachment="${escapeHtml(name)}" data="name:file1" type="${type}"></object></p>${preview}`;
      await updateFitted(onenote, a.page_id, { target: "body", action: "append", content: html }, [{ name: "file1", contentType: type, data }]);
      return { content: [txt(`Attached "${name}" (${(data.length / 1024).toFixed(0)} KB)${preview ? " with a rendered preview" : ""} at the end of the page.`)] };
    },
  );

  tool(
    "onenote_create_section",
    {
      title: "Create a OneNote section, section group or notebook",
      description:
        "Creates a section (default) or section group inside a notebook or section group, or a notebook (kind).",
      inputSchema: {
        name: z.string().min(1).max(128).describe("max 50, notebook 128"),
        kind: z.enum(["section", "section_group", "notebook"]).default("section"),
        notebook_id: z.string().optional(),
        section_group_id: z.string().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false },
    },
    async (a) => {
      if (a.kind === "notebook") {
        const nb = await onenote.createNotebook(a.name);
        return { content: [txt(`Created notebook "${nb.displayName}".\nid: ${nb.id}${webUrl(nb) ? `\nOpen: ${webUrl(nb)}` : ""}`)] };
      }
      if (a.name.length > 50) throw new Error("The name may have at most 50 characters.");
      if (!a.notebook_id && !a.section_group_id) throw new Error("Pass notebook_id or section_group_id.");
      const opts = { notebookId: a.notebook_id, sectionGroupId: a.section_group_id, name: a.name };
      if (a.kind === "section_group") {
        const g = await createSectionGroup(onenote, opts);
        return { content: [txt(`Created section group "${g.displayName}".\nid: ${g.id}`)] };
      }
      const s = await onenote.createSection(opts);
      return { content: [txt(`Created section "${s.displayName}".\nid: ${s.id}`)] };
    },
  );

  tool(
    "onenote_delete_page",
    {
      title: "Delete a OneNote page",
      description: "Deletes a page (it goes to the OneNote recycle bin). Requires confirm=true.",
      inputSchema: { page_id: z.string().min(1), confirm: z.boolean().default(false) },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: true },
    },
    async (a) => {
      if (!a.confirm) throw new Error("Deleting a page needs confirm: true.");
      await deletePage(onenote, a.page_id);
      return { content: [txt(`Deleted page ${a.page_id}.`)] };
    },
  );

  const dest = {
    to_section_id: z.string().optional(),
    to_notebook_name: z.string().optional(),
    to_section_name: z.string().optional(),
    allow_ink_loss: z
      .boolean()
      .default(false)
      .describe("Allow a manual copy that drops ink."),
  };
  const toSection = (a: { to_section_id?: string; to_notebook_name?: string; to_section_name?: string }) =>
    sectionFrom({ section_id: a.to_section_id, notebook_name: a.to_notebook_name, section_name: a.to_section_name }, "to_section");

  const describeCopy = (r: CopyResult, label: string) =>
    [
      r.status === "completed" ? `${label} done. New id: ${r.id ?? "(unknown)"}` : `${label} still running. Check with onenote_copy_move action=status operation_id=${r.operation}`,
      ...r.notes,
    ].join("\n");

  tool(
    "onenote_copy_move",
    {
      title: "Copy or move OneNote pages",
      description:
        "copy: page_id to a section, or section_id to a notebook/section group (notebook_id or group_id). move: copies page_id, then deletes the original (NEW id). move_all: every page of section_id (Graph cannot delete the empty section). status: a long copy, by operation_id. " +
        "Personal accounts re-create pages by hand: ink is lost, needs allow_ink_loss, and the original then stays (onenote_desktop copy_page keeps ink).",
      inputSchema: {
        action: z.enum(["copy", "move", "move_all", "status"]).default("copy"),
        operation_id: z.string().optional(),
        page_id: z.string().optional(),
        section_id: z.string().optional(),
        notebook_id: z.string().optional(),
        group_id: z.string().optional(),
        rename_as: z.string().optional(),
        ...dest,
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false },
    },
    async (a) => {
      if (a.action === "status") {
        if (!a.operation_id) throw new Error("status needs operation_id.");
        return { content: [txt(describeCopy(await operationStatus(onenote, a.operation_id), "Copy"))] };
      }
      if (a.action === "move_all") {
        if (!a.section_id || a.page_id) throw new Error("move_all needs section_id (the source) and no page_id.");
        const to = await toSection(a);
        const r = await mergeSections(onenote, a.section_id, to.id, a.allow_ink_loss);
        return {
          content: [txt([
            `Moved ${r.moved} page(s).`,
            r.kept.length ? `Kept in the source (not deletable): ${r.kept.join(", ")}` : "",
            r.failed ? `Stopped at ${r.failed}` : r.kept.length ? "" : "The source section is now empty; Graph cannot delete sections, remove it in OneNote.",
          ].filter(Boolean).join("\n"))],
          isError: !!r.failed,
        };
      }
      if (a.action === "move") {
        if (!a.page_id || a.section_id) throw new Error("move needs page_id and no section_id (all pages of a section: action=move_all).");
        const to = await toSection(a);
        const r = await movePage(onenote, { pageId: a.page_id, sectionId: to.id, allowInkLoss: a.allow_ink_loss });
        return { content: [txt(`${describeCopy(r, "Move")}\n${r.deleted ? "Original deleted." : "Original kept."}`)] };
      }
      if (a.section_id) {
        if (!a.notebook_id && !a.group_id) throw new Error("Copying a section needs notebook_id or group_id.");
        const r = await copySection(onenote, { sectionId: a.section_id, notebookId: a.notebook_id, groupId: a.group_id, renameAs: a.rename_as, allowInkLoss: a.allow_ink_loss });
        return { content: [txt(describeCopy(r, "Section copy"))] };
      }
      if (!a.page_id) throw new Error("Pass page_id or section_id.");
      const to = await toSection(a);
      const r = await copyPage(onenote, { pageId: a.page_id, sectionId: to.id, groupId: a.group_id, allowInkLoss: a.allow_ink_loss });
      return { content: [txt(describeCopy(r, "Copy"))] };
    },
  );

  tool(
    "onenote_export",
    {
      title: "Export OneNote pages to Markdown or Word",
      description:
        "Exports a page or section to the download folder. md = Markdown + images; docx needs pandoc; pdf/png need Chrome/Edge (a section becomes one PDF; ink drawn under the text).",
      inputSchema: {
        target: z.enum(["page", "section"]).default("page"),
        id: z.string().min(1),
        format: z.enum(["md", "docx", "pdf", "png"]).default("md"),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false },
    },
    async (a) => {
      if (!isId(a.id)) a.id = (await names.find(a.id, a.target, { loose: true })).id;
      let pages: { id: string; title: string }[];
      let base: string;
      if (a.target === "page") {
        const m = await onenote.getPageMeta(a.id);
        pages = [{ id: a.id, title: m.title ?? "Untitled" }];
        base = safe(m.title ?? "page", "page");
      } else {
        const list = await onenote.listPages({ sectionId: a.id, limit: 500, order: "created_asc" });
        pages = list.map((p) => ({ id: p.id, title: p.title ?? "Untitled" }));
        base = safe(list[0]?.parentSection?.displayName ?? "section", "section");
        if (!pages.length) throw new Error("The section has no pages.");
      }
      const r = a.format === "pdf" || a.format === "png"
        ? await exportRendered(onenote, pages, cfg.downloadDir, base, a.format)
        : await exportPages(onenote, pages, cfg.downloadDir, base, a.format);
      return { content: [txt([`Exported ${pages.length} page(s):`, ...r.files.map((f) => `- ${f}`), ...r.notes].join("\n"))] };
    },
  );
}
