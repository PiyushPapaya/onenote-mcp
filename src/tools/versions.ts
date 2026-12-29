// onenote_versions: local snapshots taken before every change the server makes to a page.
import { z } from "zod";
import type { Auth } from "../auth/msal.js";
import type { Config } from "../config.js";
import { parsePageHtml } from "../content/html.js";
import { parseInk } from "../ink/parse.js";
import { recreatePage } from "../onenote/structure.js";
import type { OneNote } from "../onenote/pages.js";
import { accountDir } from "../storage.js";
import { openVersions, type VersionInfo } from "../versions/store.js";
import type { WriteHelpers } from "./write.js";

const MAX_CHARS = 20_000;

const line = (v: VersionInfo) =>
  `- version ${v.id}: "${v.title || "(untitled)"}" captured ${v.capturedAt} (${v.reason}; page modified ${v.pageModified ?? "?"}, ` +
  `${v.resources} file(s)${v.ink ? ", ink" : ""})  page id: ${v.pageId}`;

export function registerVersionTools(deps: { cfg: Config; auth: Auth; onenote: OneNote }, helpers: Pick<WriteHelpers, "tool" | "txt" | "webUrl">): void {
  const { cfg, auth, onenote } = deps;
  if (cfg.versionDays <= 0) return;
  const { tool, txt, webUrl } = helpers;
  const store = () => openVersions(accountDir(cfg, auth.accountId), cfg.versionDays);

  onenote.beforeWrite = async (pageId, reason) => {
    if (Date.now() - (onenote.createdHere.get(pageId) ?? 0) < 10 * 60_000) return;
    try {
      await store().snapshot(onenote, pageId, `before ${reason}`, true);
    } catch (err) {
      throw new Error(`The page was not changed: the version snapshot before the ${reason} failed (${err instanceof Error ? err.message : String(err)}).`);
    }
  };

  tool(
    "onenote_versions",
    {
      title: "Page versions",
      description:
        `Local page versions, saved before every change made here (kept ${cfg.versionDays} days). action=list (page_id; none: all pages) | read (version_id) | restore (version_id; as a new page, optional section_id; ink is not restorable) | snapshot (page_id).`,
      inputSchema: {
        action: z.enum(["list", "read", "restore", "snapshot"]),
        page_id: z.string().optional(),
        version_id: z.number().int().min(1).max(1e9).optional(),
        section_id: z.string().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false },
    },
    async (a) => {
      const s = store();
      if (a.action === "list") {
        const list = s.list(a.page_id);
        if (!list.length) return { content: [txt(a.page_id ? "No versions of this page yet." : "No versions yet.")] };
        const head = a.page_id ? `${list.length} version(s), newest first:` : `Newest version of ${list.length} page(s):`;
        return { content: [txt(`${head}\n${list.map(line).join("\n")}`)] };
      }
      if (a.action === "snapshot") {
        if (!a.page_id) throw new Error("page_id is required for action=snapshot.");
        const r = await s.snapshot(onenote, a.page_id, "manual");
        return { content: [txt(r.saved ? `Saved:\n${line(r.version!)}` : `Unchanged since the newest version:\n${line(r.version!)}`)] };
      }
      if (a.version_id === undefined) throw new Error(`version_id is required for action=${a.action}.`);
      const v = s.get(a.version_id);
      if (!v) throw new Error(`Version ${a.version_id} not found. List versions with action=list.`);
      const { html, inkml } = s.html(v.id);
      if (a.action === "read") {
        const md = parsePageHtml(html).markdown;
        const strokes = inkml ? (parseInk(inkml)?.strokes.length ?? 0) : 0;
        const more = md.length > MAX_CHARS ? `\n\n[cut at ${MAX_CHARS} of ${md.length} characters]` : "";
        return { content: [txt(`${line(v)}${strokes ? `\nHandwriting: ${strokes} strokes (stored, not shown).` : ""}\n\n${md.slice(0, MAX_CHARS)}${more}`)] };
      }
      const sectionId = a.section_id ?? v.sectionId;
      if (!sectionId) throw new Error("The section of this version is unknown: pass section_id.");
      const r = await recreatePage(onenote, html, sectionId, async (url) => {
        const res = s.resource(url);
        if (!res) throw new Error("not in the snapshot");
        return res;
      });
      const notes = [...r.notes, ...(v.ink ? ["The handwriting (ink) of this version cannot be written back through Graph."] : [])];
      const link = webUrl(r.page);
      return {
        content: [txt(`Restored version ${v.id} as a new page "${r.page.title ?? v.title}" (page id: ${r.page.id})${link ? `\n${link}` : ""}${notes.length ? `\n${notes.join("\n")}` : ""}`)],
      };
    },
  );
}
