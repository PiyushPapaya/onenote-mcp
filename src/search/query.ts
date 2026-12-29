// bm25 full-text query over page_fts with notebook/section/tag scope, plus tag listing.
import type { DatabaseSync } from "node:sqlite";

export interface Hit {
  id: string;
  title: string;
  notebook?: string;
  section?: string;
  lastModified?: string;
  where: "title" | "body" | "ink" | "tag";
  snippet: string;
}

export interface Scope {
  notebookId?: string;
  sectionId?: string;
  tag?: string;
}

interface Row {
  id: string;
  title: string;
  notebook: string | null;
  section: string | null;
  last_modified: string | null;
  sb?: string;
  si?: string;
  st?: string;
  text?: string;
}

/** Turns free text into an FTS5 expression: every word must match (prefix match on the last word). */
export function ftsExpression(query: string): string | undefined {
  const words = query.match(/[\p{L}\p{N}_]+/gu);
  if (!words?.length) return undefined;
  return words.map((w, i) => `"${w}"${i === words.length - 1 ? "*" : ""}`).join(" ");
}

/** Any of the longer words, for when no page has all of them. */
function anyWord(query: string): string | undefined {
  const words = (query.match(/[\p{L}\p{N}_]+/gu) ?? []).filter((w) => w.length > 3);
  return words.length ? words.map((w) => `"${w}"*`).join(" OR ") : undefined;
}

export function indexedPages(db: DatabaseSync): number {
  return (db.prepare("SELECT COUNT(*) AS n FROM pages").get() as { n: number }).n;
}

export function lastSync(db: DatabaseSync): string | undefined {
  return (db.prepare("SELECT value FROM sync_state WHERE key = 'last_sync'").get() as { value: string } | undefined)?.value;
}

function scopeSql(scope: Scope, params: (string | number)[]): string {
  let sql = "";
  if (scope.sectionId) {
    sql += " AND p.section_id = ?";
    params.push(scope.sectionId);
  }
  if (scope.notebookId) {
    sql += " AND p.notebook_id = ?";
    params.push(scope.notebookId);
  }
  if (scope.tag) {
    sql += " AND EXISTS (SELECT 1 FROM tags t WHERE t.page_id = p.id AND t.tag = ?)";
    params.push(scope.tag.toLowerCase());
  }
  return sql;
}

/** Marks around a match in a snippet. Not brackets: page text is full of them ([Image 1], [ ] to-dos). */
const [ON, OFF] = ["\u0001", "\u0002"];

const toHit = (r: Row, where?: Hit["where"]): Hit => {
  const inTitle = r.st?.includes(ON);
  const inBody = r.sb?.includes(ON);
  const inInk = r.si?.includes(ON);
  const w = where ?? (inBody ? "body" : inInk ? "ink" : inTitle ? "title" : "body");
  const snippet = w === "body" ? r.sb : w === "ink" ? r.si : w === "tag" ? r.text : r.st;
  return {
    id: r.id,
    title: r.title,
    notebook: r.notebook ?? undefined,
    section: r.section ?? undefined,
    lastModified: r.last_modified ?? undefined,
    where: w,
    snippet: (snippet ?? "").replaceAll(ON, "[").replaceAll(OFF, "]").replace(/\s+/g, " ").trim(),
  };
};

/** Ranked search. With no query and a tag in scope, lists the pages carrying the tag. `any`: one matching word is enough. */
export function searchIndex(db: DatabaseSync, query: string, scope: Scope, limit: number, any = false): Hit[] {
  const expr = any ? anyWord(query) : ftsExpression(query);
  const params: (string | number)[] = [];
  if (!expr) {
    if (!scope.tag) return [];
    const sql =
      "SELECT p.id, p.title, p.notebook, p.section, p.last_modified, (SELECT text FROM tags t WHERE t.page_id = p.id AND t.tag = ? LIMIT 1) AS text FROM pages p WHERE 1=1" +
      scopeSql(scope, params) +
      " ORDER BY p.last_modified DESC LIMIT ?";
    return (db.prepare(sql).all(scope.tag.toLowerCase(), ...params, limit) as unknown as Row[]).map((r) => toHit(r, "tag"));
  }
  const sql =
    "SELECT p.id, p.title, p.notebook, p.section, p.last_modified, " +
    "snippet(page_fts, 0, char(1), char(2), '…', 12) AS st, snippet(page_fts, 1, char(1), char(2), '…', 18) AS sb, snippet(page_fts, 2, char(1), char(2), '…', 18) AS si " +
    "FROM page_fts JOIN pages p ON p.docid = page_fts.rowid WHERE page_fts MATCH ?" +
    scopeSql(scope, params) +
    " ORDER BY bm25(page_fts, 8.0, 1.0, 1.0) LIMIT ?";
  return (db.prepare(sql).all(expr, ...params, limit) as unknown as Row[]).map((r) => toHit(r));
}

/** Lower case without accents; keeps the length of ordinary text, so that positions fit the original. */
const fold = (s: string) => s.toLowerCase().normalize("NFD").replace(/\p{M}+/gu, "");

/**
 * Pages that hold every word somewhere inside their words ("werte" in "Grenzwerte", "grenzwert satz" in "Grenzwertsatz"),
 * which the word index cannot find. Reads all indexed text, newest pages first.
 */
export function searchInsideWords(db: DatabaseSync, query: string, scope: Scope, limit: number, skip: Set<string>): Hit[] {
  const words: string[] = fold(query).match(/[\p{L}\p{N}_]+/gu) ?? [];
  if (!words.length || words.some((w) => w.length < 3)) return [];
  const params: (string | number)[] = [];
  const rows = db
    .prepare(
      "SELECT p.id, p.title, p.notebook, p.section, p.last_modified, f.title AS st, f.body AS sb, f.ink AS si FROM pages p JOIN page_fts f ON f.rowid = p.docid WHERE 1=1" +
        scopeSql(scope, params) + " ORDER BY p.last_modified DESC",
    )
    .iterate(...params) as unknown as Iterable<Row>;
  const inTitle: Hit[] = [];
  const others: Hit[] = [];
  for (const r of rows) {
    if (skip.has(r.id)) continue;
    const fields = ([["title", r.st], ["body", r.sb], ["ink", r.si]] as const).map(([where, text]) => ({ where, text: text ?? "", folded: fold(text ?? "") }));
    if (!words.every((w) => fields.some((f) => f.folded.includes(w)))) continue;
    const f = fields.find((x) => x.folded.includes(words[0]))!;
    const at = f.folded.indexOf(words[0]);
    const end = at + words[0].length;
    const snippet = `${at > 60 ? "…" : ""}${f.text.slice(Math.max(0, at - 60), at)}${ON}${f.text.slice(at, end)}${OFF}${f.text.slice(end, end + 60)}${f.text.length > end + 60 ? "…" : ""}`;
    (words.every((w) => fields[0].folded.includes(w)) ? inTitle : others).push(toHit({ ...r, st: snippet, sb: snippet, si: snippet }, f.where));
    if (inTitle.length >= limit) break;
  }
  return [...inTitle, ...others].slice(0, limit);
}

/** Pages with handwriting that nobody has transcribed yet, newest first. */
export function untranscribed(db: DatabaseSync, scope: Scope, limit: number): { total: number; pages: Hit[] } {
  const params: (string | number)[] = [];
  const where = "FROM pages p WHERE p.ink_pending = 1" + scopeSql(scope, params);
  const total = (db.prepare(`SELECT COUNT(*) AS n ${where}`).get(...params) as { n: number }).n;
  const rows = db.prepare(`SELECT p.id, p.title, p.notebook, p.section, p.last_modified ${where} ORDER BY p.last_modified DESC LIMIT ?`).all(...params, limit);
  return { total, pages: (rows as unknown as Row[]).map((r) => toHit(r)) };
}

export interface TagSummary {
  tag: string;
  open: number;
  done: number;
  pages: number;
}

export function listTags(db: DatabaseSync, scope: Scope): TagSummary[] {
  const params: (string | number)[] = [];
  const sql =
    "SELECT t.tag AS tag, SUM(t.done = 0) AS open, SUM(t.done = 1) AS done, COUNT(DISTINCT t.page_id) AS pages " +
    "FROM tags t JOIN pages p ON p.id = t.page_id WHERE 1=1" +
    scopeSql({ ...scope, tag: undefined }, params) +
    " GROUP BY t.tag ORDER BY (open + done) DESC";
  return db.prepare(sql).all(...params) as unknown as TagSummary[];
}

/** Tagged items (e.g. open to-dos) with their page. */
export function tagItems(db: DatabaseSync, tag: string, scope: Scope, limit: number): { pageId: string; title: string; text: string; done: boolean }[] {
  const params: (string | number)[] = [];
  const sql =
    "SELECT p.id AS pageId, p.title AS title, t.text AS text, t.done AS done FROM tags t JOIN pages p ON p.id = t.page_id WHERE t.tag = ?" +
    scopeSql({ ...scope, tag: undefined }, params) +
    " ORDER BY t.done, p.last_modified DESC LIMIT ?";
  return (db.prepare(sql).all(tag.toLowerCase(), ...params, limit) as unknown as { pageId: string; title: string; text: string; done: number }[]).map((r) => ({
    ...r,
    done: Boolean(r.done),
  }));
}
