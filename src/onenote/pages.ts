import { LruCache } from "./cache.js";
import { completeMath } from "../content/desktop-math.js";
import type { DiskCache } from "./disk-cache.js";
import { GraphClient, GraphError, odataString, type Query } from "../graph/client.js";
import { assertSaneHtml, parsePageHtml, type ParsedPage } from "../content/html.js";
import { LocationMap } from "../graph/locations.js";
import { splitPageContent, type PageContent } from "../ink/fetch.js";

export interface Link {
  href?: string;
}

export interface Notebook {
  id: string;
  displayName: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  isDefault?: boolean;
  isShared?: boolean;
  /** OneNote location the notebook was listed from (me, groups/<id>, sites/<id>). */
  location?: string;
  links?: { oneNoteClientUrl?: Link; oneNoteWebUrl?: Link };
  sections?: Section[];
  sectionGroups?: SectionGroup[];
}

export interface SectionGroup {
  id: string;
  displayName: string;
  sections?: Section[];
  sectionGroups?: SectionGroup[];
  parentNotebook?: { id: string; displayName?: string };
}

export interface Section {
  id: string;
  displayName: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  isDefault?: boolean;
  links?: { oneNoteClientUrl?: Link; oneNoteWebUrl?: Link };
  parentNotebook?: { id: string; displayName?: string };
  parentSectionGroup?: { id: string; displayName?: string } | null;
}

export interface Page {
  id: string;
  title?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
  level?: number;
  order?: number;
  contentUrl?: string;
  links?: { oneNoteClientUrl?: Link; oneNoteWebUrl?: Link };
  parentSection?: { id: string; displayName?: string };
  parentNotebook?: { id: string; displayName?: string };
}

export interface PageFilter {
  sectionId?: string;
  notebookId?: string;
  titleContains?: string;
  modifiedSince?: string;
  modifiedBefore?: string;
  limit: number;
  order?: "modified_desc" | "modified_asc" | "created_desc" | "created_asc" | "title";
}

/** A page's content as handed to the search index. */
export type FetchedPage = Omit<PageContent, "multipart">;

export interface BinaryPart {
  name: string;
  contentType: string;
  data: Buffer;
}

const PAGE_SELECT = "id,title,createdDateTime,lastModifiedDateTime,links,contentUrl";

const ORDER_BY: Record<NonNullable<PageFilter["order"]>, string> = {
  modified_desc: "lastModifiedDateTime desc",
  modified_asc: "lastModifiedDateTime asc",
  created_desc: "createdDateTime desc",
  created_asc: "createdDateTime asc",
  title: "title asc",
};

/** Runs `fn` over items with bounded concurrency, preserving order. */
export async function mapLimit<T, R>(items: T[], limit: number, fn: (item: T, i: number) => Promise<R>): Promise<R[]> {
  const out = new Array<R>(items.length);
  let next = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (next < items.length) {
      const i = next++;
      out[i] = await fn(items[i], i);
    }
  });
  await Promise.all(workers);
  return out;
}

function toIsoDate(value: string, field: string): string {
  const d = new Date(value);
  if (Number.isNaN(d.getTime())) throw new Error(`${field} must be an ISO date or date-time, got "${value}"`);
  return d.toISOString();
}

/** How long after a write of this process the disk cache is not used for the page. */
const WRITE_LAG_MS = 24 * 60 * 60_000;

/** How long metadata from a list or an earlier read is good enough for reading the page. */
const SEEN_FRESH_MS = 60_000;

export class OneNote {
  private htmlCache = new LruCache<string>(40_000_000, 5 * 60_000);
  private parsedCache = new LruCache<ParsedPage>(40_000_000, 5 * 60_000);
  private resourceCache = new LruCache<{ data: Buffer; contentType: string }>(150_000_000, 15 * 60_000);

  /** Persistent cache of the signed-in account (set by the server; absent in tests). */
  diskCache?: () => DiskCache | undefined;
  /** Runs before the server changes or deletes a page (version snapshots); a throw cancels the write. */
  beforeWrite?: (pageId: string, reason: string) => Promise<void>;
  /** Pages this process created, with the time: nothing to snapshot while they are being filled. */
  readonly createdHere = new Map<string, number>();
  /** Section and title of those pages: Graph lists a new page without its title for some minutes. */
  readonly createdTitles = new Map<string, { sectionId: string; title: string }>();
  /** Hooks of the search index (search/live.ts): a page was fetched, created, changed or deleted. */
  onRead?: (page: Page, content: FetchedPage, withInk: boolean) => void;
  onCreated?: (pageId: string, sectionId: string, html: string) => void;
  onChanged?: (pageId: string, deleted: boolean) => void;
  indexedByTitle?: (sectionId: string, title: string) => string[];
  /**
   * Pages this process changed, with the time. Graph keeps lastModifiedDateTime unchanged for a long time after
   * an API write (seen on a real page 2026-12-17: still the creation time 14 min after a PATCH), so for these pages the disk
   * cache, keyed on lastModified, is skipped.
   */
  private writtenHere = new Map<string, number>();

  /** Newest metadata of the pages listed or opened, for `onRead`. */
  private seen = new Map<string, Page>();
  /** When that metadata came from Graph. */
  private seenAt = new Map<string, number>();

  private locs = new LocationMap();
  /** Problems with non-default locations from the last cross-location listing. */
  locationErrors: string[] = [];

  /** `locations[0]` is the default (the client's own base path); the others are reached by absolute URL. */
  constructor(
    readonly graph: GraphClient,
    readonly locations: string[] = ["me"],
  ) {}

  private get defaultLocation(): string {
    return this.locations[0];
  }

  /** Path of `rel` under a location. */
  under(location: string, rel: string): string {
    return location === this.defaultLocation ? rel : this.graph.urlAt(location, rel);
  }

  /** Path of `rel` in the location where item `id` was seen (default location if unknown). */
  at(id: string | undefined, rel: string): string {
    return this.under(id ? this.locs.of(id, this.defaultLocation) : this.defaultLocation, rel);
  }

  /** A new item lives in the same location as its parent. */
  inherit(id: string | undefined, parentId: string | undefined): void {
    if (id && parentId) this.locs.remember(id, this.locs.of(parentId, this.defaultLocation));
  }

  private rememberTree(node: { id?: string; sections?: Section[]; sectionGroups?: SectionGroup[] }, loc: string): void {
    for (const s of node.sections ?? []) this.locs.remember(s.id, loc);
    for (const g of node.sectionGroups ?? []) {
      this.locs.remember(g.id, loc);
      this.rememberTree(g, loc);
    }
  }

  /** Runs a collection query in every location; a failing secondary location is reported, not fatal. */
  private async collectEverywhere<T extends { id: string }>(
    rel: string,
    query: Query | undefined,
    limit: number,
    tree = false,
    altQuery?: Query,
  ): Promise<T[]> {
    this.locationErrors = [];
    const out: T[] = [];
    let firstErr: unknown;
    let ok = 0;
    for (const loc of this.locations) {
      try {
        let items: T[];
        try {
          items = await this.graph.collect<T>(this.under(loc, rel), query, limit);
        } catch (err) {
          if (!altQuery || !(err instanceof GraphError) || err.status !== 400) throw err;
          items = await this.graph.collect<T>(this.under(loc, rel), altQuery, limit);
        }
        for (const it of items) {
          this.locs.remember(it.id, loc);
          if (tree) this.rememberTree(it, loc);
          (it as { location?: string }).location = loc;
        }
        out.push(...items);
        ok++;
      } catch (err) {
        firstErr ??= err;
        this.locationErrors.push(`${loc}: ${err instanceof Error ? err.message : String(err)}`);
      }
    }
    if (!ok && firstErr) throw firstErr;
    return out;
  }

  // ---------- Structure ----------

  async listNotebooks(expandTree: boolean): Promise<Notebook[]> {
    if (!expandTree) return this.collectEverywhere<Notebook>("notebooks", { $top: 100 }, 1000);
    return this.collectEverywhere<Notebook>(
      "notebooks",
      { $expand: "sections,sectionGroups($expand=sections,sectionGroups($levels=max;$expand=sections))" },
      1000,
      true,
      // Some tenants reject $levels; fall back to two levels of nesting.
      { $expand: "sections,sectionGroups($expand=sections)" },
    );
  }

  async listSections(opts: { notebookId?: string; sectionGroupId?: string; nameContains?: string }): Promise<Section[]> {
    const query: Query = { $top: 100 };
    if (opts.nameContains) {
      query.$filter = `contains(tolower(displayName),${odataString(opts.nameContains.toLowerCase())})`;
    }
    if (opts.sectionGroupId) {
      return this.graph.collect<Section>(this.at(opts.sectionGroupId, `sectionGroups/${encodeURIComponent(opts.sectionGroupId)}/sections`), query, 2000);
    }
    if (opts.notebookId) {
      // Include sections nested inside section groups.
      const notebook = await this.getNotebookTree(opts.notebookId);
      const all = flattenSections(notebook);
      const needle = opts.nameContains?.toLowerCase();
      return needle ? all.filter((s) => s.displayName.toLowerCase().includes(needle)) : all;
    }
    return this.collectEverywhere<Section>("sections", { ...query, $expand: "parentNotebook,parentSectionGroup" }, 2000);
  }

  async getNotebookTree(notebookId: string): Promise<Notebook> {
    const id = encodeURIComponent(notebookId);
    try {
      return await this.graph.get<Notebook>(this.at(notebookId, `notebooks/${id}`), {
        $expand: "sections,sectionGroups($expand=sections,sectionGroups($levels=max;$expand=sections))",
      });
    } catch (err) {
      if (!(err instanceof GraphError) || err.status !== 400) throw err;
      return this.graph.get<Notebook>(this.at(notebookId, `notebooks/${id}`), { $expand: "sections,sectionGroups($expand=sections)" });
    }
  }

  async createNotebook(name: string): Promise<Notebook> {
    this.tree = undefined;
    return this.graph.json<Notebook>("POST", "notebooks", { json: { displayName: name } });
  }

  async createSection(opts: { notebookId?: string; sectionGroupId?: string; name: string }): Promise<Section> {
    const pid = opts.sectionGroupId ?? opts.notebookId!;
    const parent = opts.sectionGroupId
      ? `sectionGroups/${encodeURIComponent(pid)}`
      : `notebooks/${encodeURIComponent(pid)}`;
    const s = await this.graph.json<Section>("POST", this.at(pid, `${parent}/sections`), { json: { displayName: opts.name } });
    this.inherit(s.id, pid);
    this.tree = undefined;
    return s;
  }

  private tree?: { at: number; notebooks: Promise<Notebook[]> };

  /**
   * Every notebook with its sections, for looking up names. Kept for half an hour, because Graph needs
   * seconds for this list; a name that is not in it makes `Names` ask for a fresh one.
   */
  notebookTree(fresh = false): Promise<Notebook[]> {
    // Two lookups in a row that find nothing share one fresh list.
    if (!this.tree || Date.now() - this.tree.at > (fresh ? 5_000 : 30 * 60_000)) {
      const notebooks = this.listNotebooks(true);
      const entry = { at: Date.now(), notebooks };
      this.tree = entry;
      notebooks.catch(() => {
        if (this.tree === entry) this.tree = undefined;
      });
    }
    return this.tree.notebooks;
  }

  // ---------- Pages ----------

  private pageQuery(f: PageFilter, top: number): Query {
    const filters: string[] = [];
    if (f.titleContains) filters.push(`contains(tolower(title),${odataString(f.titleContains.toLowerCase())})`);
    if (f.modifiedSince) filters.push(`lastModifiedDateTime ge ${toIsoDate(f.modifiedSince, "modified_since")}`);
    if (f.modifiedBefore) filters.push(`lastModifiedDateTime lt ${toIsoDate(f.modifiedBefore, "modified_before")}`);
    return {
      $select: PAGE_SELECT,
      $expand: "parentSection,parentNotebook",
      $orderby: ORDER_BY[f.order ?? "modified_desc"],
      $filter: filters.join(" and ") || undefined,
      $top: Math.min(100, Math.max(1, top)),
    };
  }

  /** sectionPages for many sections; password-protected (403) sections are skipped, not fatal. */
  private async pagesOfSections(sections: { id: string }[], f: PageFilter): Promise<Page[]> {
    const perSection = await mapLimit(sections, 4, (s) =>
      this.sectionPages(s.id, f).catch((err) => {
        if (err instanceof GraphError && err.status === 403) return [] as Page[];
        throw err;
      }),
    );
    return sortPages(perSection.flat(), f.order ?? "modified_desc").slice(0, f.limit);
  }

  /** Collects the pages of one section and remembers their location. */
  private async sectionPages(sectionId: string, f: PageFilter): Promise<Page[]> {
    const pages = await this.graph.collect<Page>(
      this.at(sectionId, `sections/${encodeURIComponent(sectionId)}/pages`),
      this.pageQuery(f, f.limit),
      f.limit,
    );
    const loc = this.locs.of(sectionId, this.defaultLocation);
    for (const p of pages) {
      this.locs.remember(p.id, loc);
      this.remember(p);
    }
    return pages;
  }

  async listPages(f: PageFilter): Promise<Page[]> {
    if (f.sectionId) return this.sectionPages(f.sectionId, f);
    if (f.notebookId) {
      // Querying section-by-section avoids the cross-notebook limits on /pages.
      const tree = await this.getNotebookTree(f.notebookId);
      const sections = flattenSections(tree);
      return this.pagesOfSections(sections, f);
    }
    let all: Page[];
    try {
      all = await this.collectEverywhere<Page>("pages", this.pageQuery(f, f.limit), f.limit);
    } catch (err) {
      // Accounts with many sections reject the cross-section /pages query.
      if (!(err instanceof GraphError) || !["20266", "10013"].includes(err.code ?? "")) throw err;
      // Newest pages live in the most recently modified sections, so f.limit sections suffice.
      // Any other filter or order would need every section (~1 request each): refuse instead.
      if (f.titleContains || f.modifiedBefore || (f.order ?? "modified_desc") !== "modified_desc") {
        throw new GraphError(
          `${err.message} For a search over all notebooks use onenote_search with the local index (run onenote_sync_index once).`,
          err.status, err.code, err.requestId,
        );
      }
      const since = f.modifiedSince ? toIsoDate(f.modifiedSince, "modified_since") : "";
      const sections = (await this.listSections({}))
        .filter((s) => !since || (s.lastModifiedDateTime ?? "") >= since)
        .sort((x, y) => (y.lastModifiedDateTime ?? "").localeCompare(x.lastModifiedDateTime ?? ""))
        .slice(0, f.limit);
      return this.pagesOfSections(sections, f);
    }
    return this.locations.length > 1 ? sortPages(all, f.order ?? "modified_desc").slice(0, f.limit) : all;
  }

  /** The newest page of a section with exactly this title (upper and lower case do not matter). */
  async findPage(sectionId: string, title: string): Promise<Page | undefined> {
    const clean = (t?: string) => t?.trim().toLowerCase() ?? "";
    const wanted = clean(title);
    const listed = await this.listPages({ sectionId, titleContains: title.trim(), limit: 50, order: "created_desc" });
    const hit = listed.find((p) => clean(p.title) === wanted);
    if (hit) return hit;
    const own = [...this.createdTitles].filter(([, p]) => p.sectionId === sectionId && clean(p.title) === wanted).map(([id]) => id).reverse();
    for (const id of new Set([...own, ...(this.indexedByTitle?.(sectionId, title) ?? [])])) {
      try {
        const p = await this.getPageMeta(id);
        // Renamed or moved since then? An empty title only means that Graph does not know it yet.
        if ((!clean(p.title) || clean(p.title) === wanted) && (!p.parentSection || p.parentSection.id === sectionId)) return p;
      } catch (err) {
        if (!(err instanceof GraphError && err.status === 404)) throw err;
      }
    }
    return undefined;
  }

  /** Metadata incl. level/order (pagelevel=true). */
  async getPageMeta(pageId: string): Promise<Page> {
    const page = await this.graph.get<Page>(this.at(pageId, `pages/${encodeURIComponent(pageId)}`), {
      $select: PAGE_SELECT,
      $expand: "parentSection,parentNotebook",
      pagelevel: "true",
    });
    this.remember({ ...page, id: pageId });
    return page;
  }

  private remember(page: Page): void {
    this.seen.set(page.id, page);
    this.seenAt.set(page.id, Date.now());
  }

  /**
   * Metadata and content of a page that is to be read. Graph needs about 3 s for the metadata and 1.5 s for the content,
   * so metadata from a list of the last minute is used again, and otherwise both are fetched at the same time.
   */
  async openPage<T>(pageId: string, content: (meta?: Promise<Page>) => Promise<T>): Promise<{ meta: Page; content: T }> {
    const known = Date.now() - (this.seenAt.get(pageId) ?? -Infinity) < SEEN_FRESH_MS ? this.seen.get(pageId) : undefined;
    if (known) return { meta: known, content: await content(Promise.resolve(known)) };
    const meta = this.getPageMeta(pageId);
    const [m, c] = await Promise.all([meta, content(meta)]);
    return { meta: m, content: c };
  }

  /** Whether metadata that was fetched together with the content fits it: the page did not change meanwhile (a minute for clocks that differ). */
  private fitsContent(meta: Page, started: number): boolean {
    return Date.parse(meta.lastModifiedDateTime ?? "") < started - 60_000;
  }

  /** Plain-text preview (<= 300 chars) of a page, or undefined when Graph has none. */
  async getPagePreview(pageId: string): Promise<string | undefined> {
    const r = await this.graph.get<{ previewText?: string }>(this.at(pageId, `pages/${encodeURIComponent(pageId)}/preview`));
    return r.previewText?.trim() || undefined;
  }

  /** Page XML, and InkML, of a page from desktop OneNote (Graph page id), set when ONENOTE_COM=on. */
  desktopXml?: (pageId: string) => Promise<string>;
  desktopInk?: (pageId: string) => Promise<string>;

  /** Graph page id -> modified time in desktop OneNote, which also moves when only ink was changed (ONENOTE_COM=on). */
  desktopPageTimes?: () => Promise<Map<string, string>>;

  /**
   * One combined fetch: HTML (with element ids) plus the InkML part. No Accept header, so the answer keeps its
   * multipart Content-Type (R2). Never served from a cache: an ink-only edit may not bump lastModified (R12).
   */
  async getPageContent(pageId: string, desktop = true): Promise<PageContent> {
    const res = await this.graph.request("GET", this.at(pageId, `pages/${encodeURIComponent(pageId)}/content`), {
      query: { includeIDs: "true", includeInkML: "true" },
    });
    const content = splitPageContent(Buffer.from(await res.arrayBuffer()), res.headers.get("content-type") ?? "");
    assertSaneHtml(content.html);
    // Without desktop OneNote something may be missing, so the answer does not go into the caches either.
    if (!desktop && this.desktopXml) return content;
    // Desktop OneNote has what Graph leaves out: some formulas, and ink that is held as written words (InkWord).
    const xml = await this.desktopXml?.(pageId).catch(() => undefined);
    if (content.inkExpected && (!content.inkml || xml?.includes("<one:InkWord"))) {
      content.inkml = (await this.desktopInk?.(pageId).catch(() => undefined)) || content.inkml;
    }
    if (xml) content.html = completeMath(content.html, xml);
    this.htmlCache.set(`${pageId}|true`, content.html, content.html.length * 2);
    this.htmlCache.set(`${pageId}|false`, content.html, content.html.length * 2);
    this.parsedCache.delete(pageId);
    return content;
  }

  /** getPageContent for a tool that shows the page: the index gets it, too. */
  async readPageContent(pageId: string, meta?: Promise<Page>): Promise<PageContent> {
    // Metadata from before the fetch: should the page change in between, the next sync notices.
    const before = this.seen.get(pageId);
    const started = Date.now();
    const content = await this.getPageContent(pageId);
    const now = await meta;
    const page = now && this.fitsContent(now, started) ? now : before;
    if (page) this.onRead?.(page, content, true);
    return content;
  }

  /** Page HTML. With the page's current metadata a copy from the disk cache is used when it is still valid. */
  async getPageHtml(pageId: string, includeIds = false, meta?: Page | Promise<Page>): Promise<string> {
    const key = `${pageId}|${includeIds}`;
    const cached = this.htmlCache.get(key);
    if (cached !== undefined) return cached;
    const recent = Date.now() - (this.writtenHere.get(pageId) ?? -Infinity) < WRITE_LAG_MS;
    const disk = meta && !recent ? this.diskCache?.() : undefined;
    // Only a page that may be on disk has to wait for its metadata.
    const known = meta instanceof Promise && !disk?.hasHtml(pageId, includeIds) ? undefined : await meta;
    const stored = known?.lastModifiedDateTime ? disk?.getHtml(pageId, includeIds, known.lastModifiedDateTime) : undefined;
    if (stored !== undefined) {
      this.htmlCache.set(key, stored, stored.length * 2);
      return stored;
    }
    const started = Date.now();
    let html = await this.graph.text(
      this.at(pageId, `pages/${encodeURIComponent(pageId)}/content`),
      includeIds ? { includeIDs: "true" } : undefined,
    );
    assertSaneHtml(html);
    const xml = await this.desktopXml?.(pageId).catch(() => undefined);
    if (xml) html = completeMath(html, xml);
    this.htmlCache.set(key, html, html.length * 2);
    const now = known ?? (await meta);
    if (!now?.lastModifiedDateTime || !(known || this.fitsContent(now, started))) return html;
    // Without an answer from desktop OneNote formulas may be missing: ask again next time.
    if (xml || !this.desktopXml) disk?.setHtml(pageId, includeIds, now.lastModifiedDateTime, html);
    this.onRead?.(now, { html, inkExpected: /InkNode is not supported/i.test(html) }, false);
    return html;
  }

  async getParsedPage(pageId: string, meta?: Page | Promise<Page>): Promise<ParsedPage> {
    const cached = this.parsedCache.get(pageId);
    if (cached) return cached;
    const parsed = parsePageHtml(await this.getPageHtml(pageId, false, meta));
    this.parsedCache.set(pageId, parsed, parsed.markdown.length * 2 + 4096);
    return parsed;
  }

  async getResource(url: string): Promise<{ data: Buffer; contentType: string }> {
    const cached = this.resourceCache.get(url);
    if (cached) return cached;
    const disk = this.diskCache?.();
    let res = disk?.getResource(url);
    if (!res) {
      res = await this.graph.bytes(url);
      disk?.setResource(url, res);
    }
    this.resourceCache.set(url, res, res.data.length);
    return res;
  }

  clearCaches(): void {
    this.seenAt.clear();
    this.tree = undefined;
    this.htmlCache.clear();
    this.parsedCache.clear();
    this.resourceCache.clear();
  }

  invalidate(pageId: string, deleted = false): void {
    this.onChanged?.(pageId, deleted);
    if (deleted) {
      this.seen.delete(pageId);
      this.createdTitles.delete(pageId);
    }
    this.seenAt.delete(pageId);
    this.writtenHere.set(pageId, Date.now());
    this.diskCache?.()?.forgetHtml(pageId);
    this.htmlCache.delete(`${pageId}|false`);
    this.htmlCache.delete(`${pageId}|true`);
    this.parsedCache.delete(pageId);
  }
}

export function flattenSections(node: { sections?: Section[]; sectionGroups?: SectionGroup[] }, trail: string[] = []): (Section & { path: string })[] {
  const out: (Section & { path: string })[] = [];
  for (const s of node.sections ?? []) out.push({ ...s, path: [...trail, s.displayName].join(" / ") });
  for (const g of node.sectionGroups ?? []) out.push(...flattenSections(g, [...trail, g.displayName]));
  return out;
}

export function sortPages(pages: Page[], order: NonNullable<PageFilter["order"]>): Page[] {
  const by = (p: Page, k: "lastModifiedDateTime" | "createdDateTime") => (p[k] ? Date.parse(p[k]!) : 0);
  const sorted = [...pages];
  switch (order) {
    case "modified_asc":
      return sorted.sort((a, b) => by(a, "lastModifiedDateTime") - by(b, "lastModifiedDateTime"));
    case "created_desc":
      return sorted.sort((a, b) => by(b, "createdDateTime") - by(a, "createdDateTime"));
    case "created_asc":
      return sorted.sort((a, b) => by(a, "createdDateTime") - by(b, "createdDateTime"));
    case "title":
      return sorted.sort((a, b) => (a.title ?? "").localeCompare(b.title ?? ""));
    default:
      return sorted.sort((a, b) => by(b, "lastModifiedDateTime") - by(a, "lastModifiedDateTime"));
  }
}
