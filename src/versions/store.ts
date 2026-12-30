// Local page versions: Graph has no page history, so the server snapshots a page
// (HTML, InkML, images and files) before it changes or deletes it, and can restore a snapshot as a new page.
// Origin: idea and retention rule from 20001602056/onenote-mcp lib/versions.js (MIT); storage here is SQLite.
import { createHash } from "node:crypto";
import { DatabaseSync } from "node:sqlite";
import path from "node:path";
import * as cheerio from "../vendor/cheerio.js";
import type { OneNote } from "../onenote/pages.js";

const DAY = 86_400_000;
/** A page written several times in one tool call is snapshotted once. */
const SAME_CALL_MS = 120_000;

const SCHEMA = `
CREATE TABLE IF NOT EXISTS versions (
  id INTEGER PRIMARY KEY, page_id TEXT NOT NULL, title TEXT NOT NULL DEFAULT '', section_id TEXT,
  page_modified TEXT, captured_at TEXT NOT NULL, reason TEXT NOT NULL, sha256 TEXT NOT NULL,
  html TEXT NOT NULL, inkml TEXT
);
CREATE INDEX IF NOT EXISTS versions_page ON versions(page_id, id);
CREATE TABLE IF NOT EXISTS version_resources (version_id INTEGER NOT NULL, url TEXT NOT NULL, PRIMARY KEY (version_id, url));
CREATE TABLE IF NOT EXISTS resources (url TEXT PRIMARY KEY, content_type TEXT NOT NULL, data BLOB NOT NULL);
`;

export interface VersionInfo {
  id: number;
  pageId: string;
  title: string;
  sectionId?: string;
  pageModified?: string;
  capturedAt: string;
  reason: string;
  bytes: number;
  resources: number;
  ink: boolean;
}

/** Image and attachment URLs of a page's HTML. */
export function resourceUrls(html: string): string[] {
  const $ = cheerio.load(html);
  const urls = new Set<string>();
  $("img").each((_, el) => {
    const u = $(el).attr("data-fullres-src") ?? $(el).attr("src");
    if (u && /^https?:/.test(u)) urls.add(u);
  });
  $("object").each((_, el) => {
    const u = $(el).attr("data");
    if (u && /^https?:/.test(u)) urls.add(u);
  });
  return [...urls];
}

export class VersionStore {
  readonly db: DatabaseSync;
  private recent = new Map<string, number>();

  constructor(file: string, readonly retentionDays: number) {
    this.db = new DatabaseSync(file);
    this.db.exec("PRAGMA journal_mode = WAL; PRAGMA busy_timeout = 3000;");
    this.db.exec(SCHEMA);
  }

  /**
   * Stores the page as it is now. Skipped when the content equals the newest version, or when `reason` is
   * an automatic pre-update snapshot taken again within the same tool call. A delete always gets its snapshot:
   * it is the last state of the page.
   */
  async snapshot(onenote: OneNote, pageId: string, reason: string, auto = false): Promise<{ saved: boolean; version?: VersionInfo }> {
    const now = Date.now();
    if (auto && reason !== "before delete" && now - (this.recent.get(pageId) ?? 0) < SAME_CALL_MS) return { saved: false };
    const [meta, content] = await Promise.all([onenote.getPageMeta(pageId), onenote.getPageContent(pageId)]);
    const sha256 = createHash("sha256").update(content.html).update(content.inkml ?? "").digest("hex");
    const latest = this.db.prepare("SELECT id, sha256 FROM versions WHERE page_id = ? ORDER BY id DESC LIMIT 1").get(pageId) as
      | { id: number; sha256: string }
      | undefined;
    this.recent.set(pageId, now);
    if (latest?.sha256 === sha256) return { saved: false, version: this.get(latest.id) };

    const urls = resourceUrls(content.html);
    const have = this.db.prepare("SELECT 1 FROM resources WHERE url = ?");
    const put = this.db.prepare("INSERT OR IGNORE INTO resources(url, content_type, data) VALUES(?, ?, ?)");
    for (const url of urls) {
      if (have.get(url)) continue;
      try {
        const r = await onenote.getResource(url);
        put.run(url, r.contentType, r.data);
      } catch {
        // Restore reports the missing resource; the HTML snapshot is still worth keeping.
      }
    }
    const title = cheerio.load(content.html)("title").first().text() || meta.title || "";
    const id = Number(
      this.db
        .prepare("INSERT INTO versions(page_id, title, section_id, page_modified, captured_at, reason, sha256, html, inkml) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?)")
        .run(pageId, title, meta.parentSection?.id ?? null, meta.lastModifiedDateTime ?? null, new Date(now).toISOString(), reason, sha256, content.html, content.inkml ?? null)
        .lastInsertRowid,
    );
    const link = this.db.prepare("INSERT OR IGNORE INTO version_resources(version_id, url) VALUES(?, ?)");
    for (const url of urls) link.run(id, url);
    this.prune();
    return { saved: true, version: this.get(id) };
  }

  /** Versions of a page, newest first; without pageId, the newest version of every page. */
  list(pageId?: string, limit = 30): VersionInfo[] {
    const rows = pageId
      ? this.db.prepare("SELECT id FROM versions WHERE page_id = ? ORDER BY id DESC LIMIT ?").all(pageId, limit)
      : this.db.prepare("SELECT MAX(id) AS id FROM versions GROUP BY page_id ORDER BY id DESC LIMIT ?").all(limit);
    return (rows as { id: number }[]).map((r) => this.get(r.id)!);
  }

  get(id: number): VersionInfo | undefined {
    const r = this.db
      .prepare(
        "SELECT id, page_id, title, section_id, page_modified, captured_at, reason, LENGTH(html) AS bytes, inkml IS NOT NULL AS ink, " +
          "(SELECT COUNT(*) FROM version_resources WHERE version_id = versions.id) AS n FROM versions WHERE id = ?",
      )
      .get(id) as Record<string, string | number | null> | undefined;
    if (!r) return undefined;
    return {
      id: Number(r.id),
      pageId: String(r.page_id),
      title: String(r.title),
      sectionId: (r.section_id as string | null) ?? undefined,
      pageModified: (r.page_modified as string | null) ?? undefined,
      capturedAt: String(r.captured_at),
      reason: String(r.reason),
      bytes: Number(r.bytes),
      resources: Number(r.n),
      ink: Boolean(r.ink),
    };
  }

  html(id: number): { html: string; inkml?: string } {
    const r = this.db.prepare("SELECT html, inkml FROM versions WHERE id = ?").get(id) as { html: string; inkml: string | null } | undefined;
    if (!r) throw new Error(`Version ${id} not found. List versions with onenote_versions action=list.`);
    return { html: r.html, inkml: r.inkml ?? undefined };
  }

  resource(url: string): { data: Buffer; contentType: string } | undefined {
    const r = this.db.prepare("SELECT content_type, data FROM resources WHERE url = ?").get(url) as { content_type: string; data: Uint8Array } | undefined;
    return r && { data: Buffer.from(r.data), contentType: r.content_type };
  }

  /** Drops versions older than the retention period; the newest version of each page is always kept. */
  prune(): number {
    const cutoff = new Date(Date.now() - this.retentionDays * DAY).toISOString();
    const n = Number(
      this.db
        .prepare("DELETE FROM versions WHERE captured_at < ? AND id NOT IN (SELECT MAX(id) FROM versions GROUP BY page_id)")
        .run(cutoff).changes,
    );
    if (n) {
      this.db.exec("DELETE FROM version_resources WHERE version_id NOT IN (SELECT id FROM versions)");
      this.db.exec("DELETE FROM resources WHERE url NOT IN (SELECT url FROM version_resources)");
    }
    return n;
  }
}

const open = new Map<string, VersionStore>();

/** Opens <accountDir>/versions.sqlite. One handle per file. */
export function openVersions(accountDir: string, retentionDays: number): VersionStore {
  const file = path.join(accountDir, "versions.sqlite");
  let s = open.get(file);
  if (!s) {
    s = new VersionStore(file, retentionDays);
    open.set(file, s);
  }
  return s;
}
