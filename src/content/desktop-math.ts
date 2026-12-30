// Graph leaves some equations out of a page's HTML (e.g. a sum with a binomial coefficient), without any sign.
// The desktop page XML has them: they are put back into the HTML where they stand in the text.
import * as cheerio from "../vendor/cheerio.js";

/** Stands for a formula that both sides have. */
const MATH = "\ue000";
const CONTEXT = 60;
const decode = (s: string) => cheerio.load(s, null, false).root().text();
const norm = (s: string) => s.normalize("NFKC").replace(/[\s\u200b-\u200f\u2061-\u2064\ue000]/gu, "");

/** Text of a formula to compare; Graph sends some brackets as attributes, so they do not count. */
const formulaNorm = (s: string) => norm(s).replace(/[()[\]{}]/g, "");

interface Formula {
  mathml: string;
  norm: string;
  /** Text of the page before the formula, and where its paragraph starts in it. */
  at: number;
  paragraph: number;
}

/** Formulas of the desktop page XML with their place in its text; `text` skips the formulas that Graph lacks. */
function desktopFormulas(pageXml: string): { tokens: (string | Formula)[]; formulas: Formula[] } {
  const tokens: (string | Formula)[] = [];
  const formulas: Formula[] = [];
  for (const [, body] of pageXml.matchAll(/<one:T\b[^>]*><!\[CDATA\[([\s\S]*?)\]\]><\/one:T>/g)) {
    tokens.push("\n");
    body.replace(/&nbsp;/g, "\u00a0").split(/<!--\[if mathML\]>([\s\S]*?)<!\[endif\]-->/).forEach((part, i) => {
      if (i % 2 === 0) return tokens.push(norm(decode(part)));
      // OneNote cuts some formulas short in the middle of an element: the XML parser closes what is open.
      const mathml = cheerio.load(part, { xml: true }).xml();
      const f = { mathml, norm: formulaNorm(decode(mathml)), at: 0, paragraph: 0 };
      if (!/<\/math>\s*$/.test(part)) f.mathml = mathml.replace(/<\/math>\s*$/, "<mtext>[...]</mtext></math>");
      if (f.norm) formulas.push(f), tokens.push(f);
    });
  }
  return { tokens, formulas };
}

/** Indexes of `a` that have no partner in `b` (longest common subsequence; near matches in the same gap count too). */
function missing(a: string[], b: string[]): Set<number> {
  const len = Array.from({ length: a.length + 1 }, () => new Array<number>(b.length + 1).fill(0));
  for (let i = a.length - 1; i >= 0; i--)
    for (let j = b.length - 1; j >= 0; j--) len[i][j] = a[i] === b[j] ? len[i + 1][j + 1] + 1 : Math.max(len[i + 1][j], len[i][j + 1]);
  const out = new Set<number>();
  let gapA: number[] = [];
  let gapB: number[] = [];
  const close = () => {
    // The same formula may be exported a little differently: each leftover of Graph stands for the most similar one here.
    for (const j of gapB) {
      const prefix = (i: number) => [...a[i]].findIndex((c, k) => c !== b[j][k]) >>> 0;
      gapA.sort((x, y) => prefix(x) - prefix(y));
      gapA.pop();
    }
    for (const i of gapA) out.add(i);
    gapA = [];
    gapB = [];
  };
  let i = 0;
  let j = 0;
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i] === b[j]) close(), i++, j++;
    else if (j >= b.length || (i < a.length && len[i + 1][j] >= len[i][j + 1])) gapA.push(i++);
    else gapB.push(j++);
  }
  close();
  return out;
}

/** The text of Graph's HTML, one entry per character with its place in the source, and its formulas. */
function graphText(html: string): { text: string; start: number[]; end: number[]; formulas: string[] } {
  const $ = cheerio.load(html, { sourceCodeLocationInfo: true });
  let text = "";
  const start: number[] = [];
  const end: number[] = [];
  const formulas: string[] = [];
  const add = (s: string, from: number, to: number) => {
    for (let k = 0; k < s.length; k++) start.push(from), end.push(to);
    text += s;
  };
  const walk = (node: any): void => {
    for (const c of node.children ?? []) {
      const loc = c.sourceCodeLocation;
      if (c.type === "text" && loc) {
        let at = loc.startOffset;
        const raw = html.slice(at, loc.endOffset).match(/&(?:#\w+|\w+);|[\s\S]/gu) ?? [];
        for (const r of raw) add(norm(r.length > 1 && r[0] === "&" ? decode(r) : r), at, (at += r.length));
      } else if (c.name === "math" && loc) {
        formulas.push(formulaNorm($(c).text()));
        add(MATH, loc.startOffset, loc.endOffset);
      } else walk(c);
    }
  };
  walk($("body")[0] ?? { children: [] });
  return { text, start, end, formulas };
}

const count = (s: string, part: string): number => s.split(part).length - 1;
/** Position of the n-th (0-based) occurrence, or of the last one if there are fewer; -1 if there is none. */
function nth(s: string, part: string, n: number): number {
  let at = s.indexOf(part);
  while (n-- > 0) {
    const next = s.indexOf(part, at + 1);
    if (next < 0) break;
    at = next;
  }
  return at;
}

/** Page HTML from Graph plus the formulas that only the desktop page XML has. */
export function completeMath(html: string, pageXml: string): string {
  const { tokens, formulas } = desktopFormulas(pageXml);
  if (!formulas.length) return html;
  const graph = graphText(html);
  const gone = missing(formulas.map((f) => f.norm), graph.formulas);
  if (!gone.size) return html;

  let text = "";
  let paragraph = 0;
  for (const t of tokens) {
    if (t === "\n") paragraph = text.length;
    else if (typeof t === "string") text += t;
    else {
      t.at = text.length;
      t.paragraph = paragraph;
      if (!gone.has(formulas.indexOf(t))) text += MATH;
    }
  }

  const inserts: { at: number; s: string }[] = [];
  for (const i of gone) {
    const f = formulas[i];
    const before = text.slice(Math.max(f.paragraph, f.at - CONTEXT), f.at);
    const after = text.slice(f.at, f.at + CONTEXT / 3);
    const prior = text.slice(Math.max(0, f.at - CONTEXT), f.at);
    let at = -1;
    if (before) {
      const p = nth(graph.text, before, count(text.slice(0, f.at - 1), before));
      if (p >= 0) at = graph.end[p + before.length - 1];
    }
    if (at < 0 && after) {
      const p = nth(graph.text, after, count(text.slice(0, f.at), after));
      if (p >= 0) at = graph.start[p];
    }
    if (at < 0 && prior) {
      const p = nth(graph.text, prior, count(text.slice(0, f.at - 1), prior));
      if (p >= 0) at = graph.end[p + prior.length - 1];
    }
    // No text to hold on to: at the end of the page.
    if (at < 0) at = html.search(/<\/body>/i);
    if (at < 0) at = html.length;
    inserts.push({ at, s: ` ${f.mathml} ` });
  }
  // From the end, so that earlier places stay valid; formulas for the same place keep their order.
  let out = html;
  for (const { at, s } of inserts.map((x, k) => ({ ...x, k })).sort((x, y) => y.at - x.at || y.k - x.k)) out = out.slice(0, at) + s + out.slice(at);
  return out;
}
