// Lets every tool take names where it needs an id: "Work / Meeting notes", or just the title of a page.
// One clear match is used. Anything else is an error that lists the closest ones, so that Claude can choose or ask.
import type { OneNote, Page, Section, SectionGroup } from "./pages.js";
import { mapLimit } from "./pages.js";

export type Kind = "notebook" | "group" | "section" | "page";

/** Something that has a name. `path` runs from the notebook to its own name. */
export interface Named {
  id: string;
  kind: Kind;
  path: string[];
  /** Ids of the notebook, groups and section it is in. */
  parents: string[];
  modified?: string;
}

/** A page of the local index; `sectionId` leads to its full path. */
export interface IndexedTitle { id: string; title: string; sectionId?: string; notebook?: string; section?: string; modified?: string }

const LABEL: Record<Kind, string> = { notebook: "notebook", group: "section group", section: "section", page: "page" };
/** A scope with more sections than this is not listed section by section (one request each). */
const MAX_SECTIONS = 25;
/** Pages per list, the most that Graph gives in one request. */
const LISTED = 100;

/** Graph ids ("1-<guid>...", "0-<hex>!...") and the ids of desktop OneNote ("{...}"). */
export const isId = (v: string): boolean => /^(\{[0-9a-f-]+\}|\d-([0-9a-f]{4,}!|[0-9a-f]{8}-[0-9a-f]{4}-|(?=\S*\d)[\w!.-]{24,}$))/i.test(v.trim());

const same = (s: string) => s.trim().toLowerCase();
/** Ignores accents, punctuation and emoji, which people leave out when they name a page. */
const plain = (s: string) => s.normalize("NFKD").replace(/\p{M}/gu, "").replace(/ß/g, "ss").toLowerCase().replace(/[^\p{L}\p{N}]+/gu, " ").trim();

/** "a / b / c" read as every pair of folders and name, longest name first: a title may contain a slash itself. */
function readings(query: string): { folders: string[]; name: string }[] {
  const out = [{ folders: [] as string[], name: query.trim() }];
  const folders: string[] = [];
  let start = 0;
  for (const m of query.matchAll(/\s*[/\\>›→]\s*/g)) {
    const part = query.slice(start, m.index).trim();
    start = m.index + m[0].length;
    if (part) folders.push(part);
    const name = query.slice(start).trim();
    if (name && folders.length) out.push({ folders: [...folders], name });
  }
  return out;
}

function fits(query: string, path: string[], equal: (wanted: string, name: string) => boolean): boolean {
  return readings(query).some(({ folders, name }) => {
    if (!equal(name, path[path.length - 1])) return false;
    let next = 0;
    for (const above of path.slice(0, -1)) if (next < folders.length && equal(folders[next], above)) next++;
    return next === folders.length;
  });
}

/** 0 to 1: the share of letter pairs that two names have in common. */
export function similarity(a: string, b: string): number {
  const pairs = (s: string) => Array.from({ length: Math.max(0, s.length - 1) }, (_, i) => s.slice(i, i + 2));
  const x = pairs(plain(a)), y = pairs(plain(b));
  if (!x.length || !y.length) return 0;
  const total = x.length + y.length;
  let shared = 0;
  for (const p of x) {
    const i = y.indexOf(p);
    if (i >= 0) { shared++; y.splice(i, 1); }
  }
  return (2 * shared) / total;
}

const contains = (wanted: string, name: string) => plain(wanted) !== "" && ` ${plain(name)}`.includes(` ${plain(wanted)}`);
const TESTS: ((wanted: string, name: string) => boolean)[] = [
  (w, n) => same(w) === same(n),
  (w, n) => plain(w) !== "" && plain(w) === plain(n),
  contains,
  (w, n) => similarity(w, n) >= 0.8,
];

/** The matches of the strictest test that finds any. `loose` also takes a part of the name and small typing errors. */
export function matches<T extends { path: string[] }>(query: string, items: T[], loose: boolean): T[] {
  for (const test of loose ? TESTS : TESTS.slice(0, 2)) {
    const hits = items.filter((i) => fits(query, i.path, test));
    if (hits.length) return hits;
  }
  return [];
}

function closest<T extends { path: string[] }>(query: string, items: T[], limit = 8): T[] {
  const score = (i: T) => Math.max(...readings(query).map(({ name }) => {
    const own = i.path[i.path.length - 1];
    return contains(name, own) || contains(own, name) ? 1 : similarity(name, own);
  }));
  return items.map((i) => ({ i, s: score(i) })).filter((x) => x.s >= 0.4).sort((a, b) => b.s - a.s).slice(0, limit).map((x) => x.i);
}

const ASK = "If one of these is clearly meant, call the tool again with its id. Otherwise ask the user in one short question, using the names.";

export const describePath = (path: string[]) => path.map((p) => p.trim() || "(untitled)").join(" / ");
const list = (items: Pick<Named, "id" | "path" | "modified">[]) =>
  items.map((i) => `- ${describePath(i.path)}${i.modified ? ` | modified ${i.modified.slice(0, 10)}` : ""}\n  id: ${i.id}`).join("\n");

/** Nothing has this name (as opposed to: several have it, or the list could not be loaded). */
export class NotFoundError extends Error {}

/** One match, or an error that says what there is instead. */
export function pickOne<T extends { id: string; path: string[]; modified?: string }>(query: string, items: T[], what: string, loose: boolean): T {
  const hits = matches(query, items, loose);
  if (hits.length === 1) return hits[0];
  if (hits.length) throw new Error(`"${query}" fits ${hits.length} ${what}s:\n${list(hits.slice(0, 10))}\n${ASK}`);
  const near = closest(query, items);
  throw new NotFoundError(near.length ? `No ${what} is called exactly "${query}". Similar:\n${list(near)}\n${ASK}` : `No ${what} called "${query}" was found.`);
}

export class Names {
  constructor(
    private readonly onenote: OneNote,
    /** Titles in the local search index (none without an index). */
    private readonly indexed: () => IndexedTitle[] = () => [],
  ) {}

  /** Notebooks, section groups and sections. */
  private async containers(fresh = false): Promise<Named[]> {
    const out: Named[] = [];
    const walk = (node: { sections?: Section[]; sectionGroups?: SectionGroup[] }, path: string[], parents: string[]): void => {
      for (const s of node.sections ?? []) out.push({ id: s.id, kind: "section", path: [...path, s.displayName], parents, modified: s.lastModifiedDateTime });
      for (const g of node.sectionGroups ?? []) {
        out.push({ id: g.id, kind: "group", path: [...path, g.displayName], parents });
        walk(g, [...path, g.displayName], [...parents, g.id]);
      }
    };
    for (const n of await this.onenote.notebookTree(fresh)) {
      out.push({ id: n.id, kind: "notebook", path: [n.displayName], parents: [] });
      walk(n, [n.displayName], [n.id]);
    }
    return out;
  }

  /** The item that `query` names. `within`: id of a notebook, group or section it must be in. */
  async find(query: string, kind: Kind, opts: { loose?: boolean; within?: string } = {}): Promise<Named> {
    if (kind === "page") return this.findPage(query, opts.loose ?? false, opts.within);
    const inside = (all: Named[]) => all.filter((c) => c.kind === kind && (!opts.within || c.parents.includes(opts.within)));
    let all = await this.containers();
    // Unknown name? Perhaps it was created a moment ago in another app.
    if (!matches(query, inside(all), opts.loose ?? false).length && !matches(query, all, false).length) all = await this.containers(true);
    try {
      return pickOne(query, inside(all), LABEL[kind], opts.loose ?? false);
    } catch (err) {
      const above = kind === "section" ? matches(query, all.filter((c) => c.kind !== "section"), true) : [];
      const sections = above.length === 1 && !matches(query, inside(all), false).length ? all.filter((c) => c.kind === "section" && c.parents.includes(above[0].id)) : [];
      if (!sections.length) throw err;
      throw new NotFoundError(`"${describePath(above[0].path)}" is a ${LABEL[above[0].kind]}. Its sections:\n${list(sections.slice(0, 40))}\n${ASK}`);
    }
  }

  private async findPage(query: string, loose: boolean, within?: string): Promise<Named> {
    const all = await this.containers();
    const byId = new Map(all.map((c) => [c.id, c]));
    const page = (id: string, title: string, sectionId?: string, modified?: string, fallback: string[] = []): Named => {
      const s = sectionId ? byId.get(sectionId) : undefined;
      return { id, kind: "page", path: [...(s?.path ?? fallback), title], parents: s ? [...s.parents, s.id] : sectionId ? [sectionId] : [], modified };
    };
    const inside = (p: Named) => !within || p.parents.includes(within);

    const known = new Map<string, Named>();
    for (const p of this.indexed()) known.set(p.id, page(p.id, p.title, p.sectionId, p.modified, [p.notebook, p.section].filter((x): x is string => Boolean(x))));
    for (const [id, p] of this.onenote.createdTitles) known.set(id, page(id, p.title, p.sectionId));
    const candidates = [...known.values()].filter(inside);
    const local = matches(query, candidates, false);
    if (local.length > 1) return pickOne(query, candidates, "page", false);
    if (local.length === 1) {
      if (loose) return local[0];
      // The index can be behind. Before a write, Graph must show the page under this name, and no second one.
      const live = (await this.live(local[0], query)).map((p) => page(p.id, p.title ?? "", p.parentSection?.id ?? p.sectionId, p.lastModifiedDateTime, placeOf(p))).filter(inside);
      if (matches(query, live, false).length) return pickOne(query, live, "page", false);
      if (await this.stillThere(local[0])) return local[0];
    }

    // Not in the index: ask Microsoft Graph, in the notebook or section that the query starts with, if it does.
    const found = new Map(candidates.filter((c) => c !== local[0]).map((c) => [c.id, c]));
    const scopes = within
      ? [{ sections: all.filter((c) => c.kind === "section" && (c.id === within || c.parents.includes(within))), name: query }]
      : readings(query).slice(1).map(({ folders, name }) => {
          const above = new Set(matches(folders.join(" / "), all, true).map((c) => c.id));
          return { sections: all.filter((c) => c.kind === "section" && (above.has(c.id) || c.parents.some((p) => above.has(p)))), name };
        });
    const scope = scopes.reverse().find((s) => s.sections.length);
    if (scope && scope.sections.length <= MAX_SECTIONS) {
      const pages = await mapLimit(scope.sections, 4, async (s) => (await this.pagesOf(s.id, readings(query).map((r) => r.name), loose)).map((p) => page(p.id, p.title ?? "", s.id, p.lastModifiedDateTime)));
      for (const p of pages.flat()) if (!known.has(p.id) || p.path[p.path.length - 1]) found.set(p.id, p);
    } else {
      const titleContains = scope?.name ?? query.trim();
      const pages = await this.onenote.listPages({ titleContains, limit: 50 }).catch((err: unknown) => {
        if (found.size) return [];
        throw new Error(`The page "${query}" could not be looked up by its title alone (${(err as Error).message}) Name its notebook and section too, e.g. "Work / Meeting notes / ${query}".`);
      });
      for (const p of pages) found.set(p.id, page(p.id, p.title ?? "", p.parentSection?.id, p.lastModifiedDateTime, placeOf(p)));
    }
    return pickOne(query, [...found.values()].filter(inside), "page", loose);
  }

  /** The pages of a section. A write must know them all, so for it a list that failed or was cut off is not enough. */
  private async pagesOf(sectionId: string, titles: string[], loose: boolean): Promise<Page[]> {
    const pages = await this.onenote.listPages({ sectionId, limit: LISTED }).catch((err: unknown) => {
      if (loose) return [];
      throw err;
    });
    if (loose || pages.length < LISTED) return pages;
    const more = await Promise.all(titles.map((titleContains) => this.onenote.listPages({ sectionId, titleContains, limit: LISTED })));
    return [...pages, ...more.flat()];
  }

  /** What Graph lists under the title of a page from the index: in its section, and everywhere if only the title was given. */
  private async live(hit: Named, query: string): Promise<(Page & { sectionId?: string })[]> {
    const titleContains = hit.path[hit.path.length - 1];
    const sectionId = hit.parents[hit.parents.length - 1];
    const onlyTitle = matches(query, [{ path: [titleContains] }], false).length > 0;
    const [near, far] = await Promise.all([
      sectionId ? this.onenote.listPages({ sectionId, titleContains, limit: LISTED }) : [],
      // Large accounts: Graph refuses this query. Then the index has to do, and the answer names the page that was used.
      onlyTitle ? this.onenote.listPages({ titleContains, limit: LISTED }).catch(() => []) : [],
    ]);
    const all = [...near.map((p) => ({ ...p, sectionId })), ...far];
    return [...new Map(all.map((p) => [p.id, p])).values()];
  }

  /** Graph shows a new page without its title for some minutes; it must still be in its section. */
  private async stillThere(p: Named): Promise<boolean> {
    const now = await this.onenote.getPageMeta(p.id).catch(() => undefined);
    return Boolean(now) && !now!.title?.trim() && (!now!.parentSection || now!.parentSection.id === p.parents[p.parents.length - 1]);
  }
}

const placeOf = (p: Page) => [p.parentNotebook?.displayName, p.parentSection?.displayName].filter((x): x is string => Boolean(x));

const KEYS: Record<string, Kind> = {
  notebook_id: "notebook", section_group_id: "group", group_id: "group", section_id: "section", to_section_id: "section", page_id: "page", page_ids: "page",
};

/** Replaces the names among the arguments of a tool by ids. Returns the paths of what was found, for the answer. */
export async function resolveNames(names: Names, args: Record<string, unknown>, loose: boolean): Promise<string[]> {
  const used: string[] = [];
  const id = async (value: string, kind: Kind, within?: string) => {
    if (!value.trim() || isId(value)) return value;
    const hit = await names.find(value, kind, { loose, within });
    used.push(describePath(hit.path));
    return hit.id;
  };
  for (const [key, kind] of Object.entries(KEYS)) {
    const value = args[key];
    // A section is looked up in the notebook or group given next to it, unless that one is the destination of a copy.
    const parent = args.action === "copy" ? undefined : key === "section_id" ? (args.section_group_id ?? args.notebook_id) : key === "section_group_id" ? args.notebook_id : undefined;
    const within = parent as string | undefined;
    if (typeof value === "string") args[key] = await id(value, kind, within);
    else if (Array.isArray(value)) args[key] = await mapLimit(value as string[], 4, (v) => id(v, kind));
  }
  return used;
}
