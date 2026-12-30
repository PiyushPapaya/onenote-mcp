import * as cheerio from "../vendor/cheerio.js";
import temml from "temml";
import { Marked } from "marked";
import { adaptHtmlForOneNote, escapeHtml, loadFragment, markdownToOneNoteHtml } from "./html.js";

export type MathMode = "mathml" | "unicode";

/** OneNote note tags accepted in data-tag. Custom tags are not supported by OneNote. */
export const NOTE_TAGS: Record<string, string> = {
  "to-do": "to-do",
  todo: "to-do",
  "to-do:completed": "to-do:completed",
  done: "to-do:completed",
  important: "important",
  question: "question",
  critical: "critical",
  idea: "idea",
  remember: "remember-for-later",
  "remember-for-later": "remember-for-later",
  definition: "definition",
  highlight: "highlight",
  contact: "contact",
  address: "address",
  phone: "phone-number",
  "phone-number": "phone-number",
  website: "web-site-to-visit",
  "web-site-to-visit": "web-site-to-visit",
  password: "password",
  project: "project",
};

// ---------------------------------------------------------------- math

/** Replaces $$…$$ and $…$ (outside code) with placeholders; returns the placeholders' TeX. */
function shieldMath(md: string): { text: string; items: { tex: string; display: boolean }[] } {
  const items: { tex: string; display: boolean }[] = [];
  const ph = (tex: string, display: boolean) => {
    items.push({ tex: tex.trim(), display });
    return `MATHPH${items.length - 1}X`;
  };
  // Split off fenced and inline code so their dollars stay untouched.
  const pieces = md.split(/(```[\s\S]*?```|~~~[\s\S]*?~~~|`[^`\n]*`)/g);
  const text = pieces
    .map((piece, i) => {
      if (i % 2 === 1) return piece;
      return piece
        .replace(/\$\$([\s\S]+?)\$\$/g, (_, t: string) => ph(t, true))
        .replace(/(?<![\\$\w])\$(?!\s)([^$\n]+?)(?<![\s\\])\$(?!\d)/g, (_, t: string) => ph(t, false));
    })
    .join("");
  return { text, items };
}

export function texToMathml(tex: string, display: boolean): string {
  const out = temml.renderToString(tex, { displayMode: display, xml: true, throwOnError: true });
  // temml adds class/style attributes OneNote does not need.
  return out.replace(/\s(?:class|style)="[^"]*"/g, "");
}

const LAYOUT = new Set(["msup", "msub", "msubsup", "mfrac", "msqrt", "mroot", "munder", "mover", "munderover"]);
/** Sum, product and integral signs: what follows is their operand, without which OneNote shows an empty box. */
const NARY = /^[\u220f-\u2211\u222b-\u2233\u22c0-\u22c3]/;

/** Removes temml's layout hints, invisible operators and grouping rows, which OneNote mis-stores. */
function cleanMath($: cheerio.CheerioAPI): void {
  // OneNote mis-stores temml's layout hints and invisible operators (seen on a real page: f(x) = e^{-x^2} vanished).
  $("*").each((_, el) => {
    for (const at of ["form", "stretchy", "lspace", "rspace", "fence", "movablelimits", "separator", "symmetric", "largeop"]) $(el).removeAttr(at);
  });
  $("mo").filter((_, el) => /^[\u2061-\u2064]$/.test($(el).text())).remove();
  $("mrow").filter((_, el) => $(el).children().length === 0 && !$(el).text().trim()).each((_, el) => {
    if (!LAYOUT.has((el.parent as { name?: string } | null)?.name ?? "")) $(el).remove();
  });
  // Live check: OneNote draws \overline (an enclosure) as a box and drops \underline; as an accent both are a line.
  $('menclose[notation="top"], menclose[notation="bottom"]').each((_, el) => {
    const inner = $(el).children().length === 1 ? $(el).html() : `<mrow>${$(el).html()}</mrow>`;
    $(el).replaceWith($(el).attr("notation") === "top" ? `<mover>${inner}<mo>\u00af</mo></mover>` : `<munder>${inner}<mo>_</mo></munder>`);
  });
  $("mo").filter((_, el) => !$(el).text()).remove();
  $("mover > mo").filter((_, el) => $(el).text() === "\u203e").text("\u00af");
  // A row inside a row is only grouping: flatten it (arguments of msup/mfrac/... keep their mrow).
  let changed = true;
  while (changed) {
    changed = false;
    $("mrow").each((_, el) => {
      const parent = (el.parent as { name?: string } | null)?.name ?? "";
      if (parent === "mrow" || parent === "math") {
        $(el).replaceWith($(el).contents());
        changed = true;
        return false;
      }
    });
  }
}

/** Brackets around a script, fraction or matrix become one element: sent in pieces they came out with empty boxes. */
function fenceBrackets($: cheerio.CheerioAPI, math: cheerio.Cheerio<any>): void {
  const open: any[] = [];
  for (const el of math.children().toArray()) {
    const last = el.name === "mo" ? $(el) : $(el).is("msup, msub, msubsup") ? $(el).children().first() : null;
    const text = last?.text().trim() ?? "";
    if (el.name === "mo" && /^[([{]$/.test(text)) open.push(el);
    if (!/^[)\]}]$/.test(text)) continue;
    const from = open.pop();
    // In "(...)^n" the closing bracket is the base of the power; that arrives intact.
    if (!from || el.name !== "mo") continue;
    const inner = $(from).nextUntil(el);
    if (!inner.is([...LAYOUT, "mtable", "mfenced"].join())) continue;
    const xml = inner.toArray().map((x) => $.xml(x)).join("");
    inner.add(el).remove();
    $(from).replaceWith(`<mfenced open="${$(from).text().trim()}" close="${text}"><mrow>${xml}</mrow></mfenced>`);
  }
}

/**
 * Graph's MathML import loses or garbles a script, fraction or root that is not alone in its formula ("E = m c^2" became
 * "E = m", "x = \frac{\pi}{2} + k\pi" a box; seen in tests with real pages 2026-12-17 and 2026-12-24). OneNote joins adjacent <math> elements
 * into one equation, so each of them gets its own.
 */
export function splitMathForOneNote(mathml: string): string {
  const $ = cheerio.load(mathml, { xml: true });
  const math = $("math").first();
  if (!math.length) return mathml;
  cleanMath($);
  fenceBrackets($, math);
  const groups: string[][] = [[]];
  let nary = false;
  for (const part of math.children().toArray()) {
    const layout = LAYOUT.has(part.name) || part.name === "mfenced";
    // A matrix with its opening bracket must be the start of a formula, too.
    if ((layout && !nary) || $(part).next().is("mtable")) groups.push([]);
    groups.at(-1)!.push($.xml(part));
    nary = NARY.test($(part).text().trim());
    if (layout && !nary) groups.push([]);
  }
  const attrs = Object.entries((math[0] as { attribs?: Record<string, string> }).attribs ?? {})
    .map(([k, v]) => ` ${k}="${v.replace(/"/g, "&quot;")}"`)
    .join("");
  return groups.filter((g) => g.length).map((g) => `<math${attrs}>${escapeTwice(g.join(""))}</math>`).join("");
}

/**
 * Graph decodes the text of a formula twice (seen on a real page 2026-12-24): with a plain `&lt;` the whole formula vanished, and
 * at the start of a table cell the page could no longer be read (404). It would also let \text{<img>} become markup.
 */
function escapeTwice(mathml: string): string {
  return mathml.replace(/&(?=(?:amp|lt);)/g, "&amp;");
}

/**
 * LaTeX as MathML for the desktop page XML (COM), in OneNote's own `<!--[if mathML]>` form. COM keeps formulas that
 * Graph's import breaks (seen on a real page 2026-12-18: a square root inside a fraction), so no splitting is needed.
 */
export function texToDesktopMath(tex: string): string {
  let mathml: string;
  try {
    mathml = texToMathml(tex, false);
  } catch (err) {
    throw new Error(`Invalid LaTeX "${tex}": ${(err as Error).message.split("\n")[0]}`);
  }
  const $ = cheerio.load(mathml, { xml: true });
  $("annotation, annotation-xml").remove();
  cleanMath($);
  return `<!--[if mathML]>${$.xml($("math").first())}<![endif]-->`;
}

/** Inline `$...$` math in plain text (not `$5 and $10`): the same rule as in page markdown. */
export const INLINE_MATH = /(?<![\\$\w])\$(?!\s)([^$\n]+?)(?<![\s\\])\$(?!\d)/g;

function mathToUnicode(tex: string, display: boolean): string {
  const mathml = texToMathml(tex, display);
  const $ = cheerio.load(mathml, { xml: true });
  $("annotation, annotation-xml").remove();
  return $.root().text();
}

function unshieldMath(html: string, items: { tex: string; display: boolean }[], mode: MathMode): string {
  // OneNote drops a plain space after a formula, so it becomes a non-breaking one.
  return html.replace(/MATHPH(\d+)X( ?)/g, (all, n: string, space: string) => {
    const item = items[Number(n)];
    if (!item) return all;
    try {
      if (mode === "unicode") return escapeHtml(mathToUnicode(item.tex, item.display)) + space;
      return splitMathForOneNote(texToMathml(item.tex, item.display)) + (space && "&#160;");
    } catch (err) {
      throw new Error(`Invalid LaTeX "${item.tex}": ${(err as Error).message.split("\n")[0]}`);
    }
  });
}

// ---------------------------------------------------------------- tags

/** `[!important] text` or `[!important,question] text` at the start of a p/li/heading sets data-tag. */
function applyTagSyntax(html: string): string {
  const $ = loadFragment(html);
  $("p, li, h1, h2, h3, h4, h5, h6").each((_, el) => {
    const $el = $(el);
    const first = $el.contents().first()[0];
    if (!first || first.type !== "text") return;
    const m = /^\s*\[!([a-z:,\- ]+)\]\s*/i.exec(first.data);
    if (!m) return;
    const tags = m[1]
      .split(",")
      .map((t) => NOTE_TAGS[t.trim().toLowerCase()])
      .filter(Boolean);
    if (!tags.length) return;
    first.data = first.data.slice(m[0].length);
    const existing = ($el.attr("data-tag") ?? "").split(",").filter(Boolean);
    $el.attr("data-tag", [...new Set([...existing, ...tags])].join(","));
  });
  // OneNote drops data-tag on list items (seen on a real page 2026-12-17) but keeps it on paragraphs.
  $("ul, ol").each((_, list) => {
    const $list = $(list);
    const items = $list.children("li").toArray();
    if (!items.some((li) => $(li).attr("data-tag"))) return;
    const out: string[] = [];
    let run: string[] = [];
    const flush = () => {
      if (run.length) out.push(`<${list.tagName}>${run.join("")}</${list.tagName}>`);
      run = [];
    };
    for (const li of items) {
      const tag = $(li).attr("data-tag");
      if (!tag) {
        run.push($.html(li));
        continue;
      }
      flush();
      out.push(`<p data-tag="${escapeHtml(tag)}">${$(li).html() ?? ""}</p>`);
    }
    flush();
    $list.replaceWith(out.join(""));
  });
  return $.html();
}

// ---------------------------------------------------------------- sanitizer

const DROP_TAGS = "script, style, iframe, frame, frameset, object, embed, form, input, button, select, textarea, link, meta, base, applet, noscript";

const URL_ATTR = /^(href|src|srcset|poster|data|data-render-src|data-fullres-src|xlink:href|action|formaction)$/i;
// A link to file://server or \\\\server makes Windows sign in to that server when it is clicked. Of file: links only those with a drive letter (file:///C:/...) stay.
const UNSAFE_URL = { link: /^(javascript:|vbscript:|data:|search(-ms)?:|file:(?!\/\/\/[a-z]:[\\/])|[\\/]{2})/i, source: /^(javascript|vbscript):/i };

/** Cleans user-supplied HTML: drops active content and event/script attributes. */
export function sanitizeRawHtml(html: string, math: { tex: string; display: boolean }[] = []): string {
  const $ = loadFragment(html);
  $(DROP_TAGS).remove();
  $("*").each((_, el) => {
    if (el.type !== "tag") return;
    for (const [name, raw] of Object.entries(el.attribs ?? {})) {
      // A formula in an attribute goes back to its source: MathML would end the attribute, and hide a URL from the check.
      const value = raw.replace(/MATHPH(\d+)X/g, (all, n: string) => {
        const mark = math[+n]?.display ? "$$" : "$";
        return math[+n] ? mark + math[+n].tex + mark : all;
      });
      if (value !== raw) $(el).attr(name, value);
      if (/^on/i.test(name)) $(el).removeAttr(name);
      else if (UNSAFE_URL[/href$/i.test(name) ? "link" : "source"].test(value.replace(/[\x00-\x20]/g, "")) && URL_ATTR.test(name)) {
        $(el).removeAttr(name);
      }
    }
  });
  return $.html();
}

// ---------------------------------------------------------------- entry

/** Markdown or raw HTML → the body fragment OneNote accepts (math, tags, sanitizing included). */
export function composeBody(content: string, format: "markdown" | "html", math: MathMode = "mathml"): string {
  if (format === "html") return applyTagSyntax(adaptHtmlForOneNote(sanitizeRawHtml(content)));
  const shield = shieldMath(content);
  const html = sanitizeRawHtml(markdownToOneNoteHtml(shield.text), shield.items);
  return applyTagSyntax(unshieldMath(html, shield.items, math));
}

/** Markdown only: raw HTML is shown as text, an image as its description. */
const plainMarkdown = new Marked({
  renderer: {
    html: (t) => escapeHtml(t.text),
    image: (t) => escapeHtml(t.text),
    // After a <code>, <pre>, <kbd> or <script> tag marked passes text on unescaped: switch that off, then render as usual.
    text: (t) => {
      if ("escaped" in t) t.escaped = false;
      return false;
    },
  },
});

/** One line of Markdown with math (a table cell): markup in it stays visible text, a line end becomes <br>. */
export function composeInline(text: string): string {
  const shield = shieldMath(text);
  const html = sanitizeRawHtml(plainMarkdown.parseInline(shield.text, { gfm: true, breaks: true, async: false }) as string, shield.items);
  return unshieldMath(html, shield.items, "mathml");
}

const TRANSCRIPT_TAGS = new Set("p br b strong i em del s u sub sup span cite code pre blockquote a ul ol li h1 h2 h3 h4 h5 h6 table tr td hr div".split(" "));
const TRANSCRIPT_ATTRS = new Set(["href", "style", "border", "data-tag", "value"]);

/**
 * A handwriting transcript as page HTML: Markdown and math only. Its text comes from page content, which may hold
 * anything, so markup in it stays visible text and only known elements and attributes get through.
 */
export function composeTranscript(text: string): string {
  const shield = shieldMath(`*Handwriting transcript*\n\n${text}`);
  const $ = loadFragment(markdownToOneNoteHtml(shield.text.replace(/(\S)\n(?=\S)/g, "$1  \n"), plainMarkdown));
  $.root().find("*").addBack().contents().each((_, el) => {
    if (el.type === "text") return;
    if (el.type !== "tag" || !TRANSCRIPT_TAGS.has(el.name)) return void $(el).remove();
    for (const [name, value] of Object.entries(el.attribs)) {
      // A formula placeholder inside a link would put markup into the attribute.
      if (!TRANSCRIPT_ATTRS.has(name) || /MATHPH/.test(value) || (name === "href" && !/^(https?:|mailto:)/i.test(value)) ||
        (name === "style" && /[(\\]|position/i.test(value))) $(el).removeAttr(name);
    }
  });
  return applyTagSyntax(unshieldMath($.html(), shield.items, "mathml"));
}
