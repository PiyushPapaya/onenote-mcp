// LaTeX -> handwritten formula: the MathML tree from temml is laid out with pen strokes instead of a math font.
import * as cheerio from "../vendor/cheerio.js";
import type { Element } from "domhandler";
import { texToMathml } from "../content/compose.js";
import { type Box, line, type Pen, place, row, scaleY } from "./pen.js";

const FENCES = new Set([..."()[]{}|‖∥⟨⟩⌊⌋⌈⌉∣"]);
const BIG = new Set([..."∑∏∫∮"]);
const RELATIONS = new Set([..."=≠<>≤≥≪≫≈∼≡≅∝→←↔⇒⇐⇔↦∈∉∋⊂⊃⊆⊇⊥∥:"]);
const BINARY = new Set([..."+−±∓×÷⋅·∘∗∪∩∖∧∨"]);
const INVISIBLE = /[\u2061-\u2064\u200b\ufe00-\ufe0f]/g;
/** Marks over a letter: MathML writes them as mover. */
const ACCENTS = new Set([..."→ˆ^¯‾_~˜˙¨ˇ"]);

const kids = (el: Element) => el.children.filter((c): c is Element => c.type === "tag");
const textOf = (el: Element): string => el.children.map((c) => (c.type === "text" ? c.data : c.type === "tag" ? textOf(c) : "")).join("");
const isRow = (el: Element) => ["math", "mrow", "mstyle", "mpadded", "semantics", "mtd", "menclose", "msqrt"].includes(el.name);
/** The single element inside nested rows, e.g. <mrow><mo>∑</mo></mrow>. */
const core = (el: Element): Element => (isRow(el) && el.name !== "msqrt" && kids(el).length === 1 ? core(kids(el)[0]) : el);

export function mathBox(tex: string, pen: Pen, size: number): Box {
  let xml: string;
  try {
    xml = texToMathml(tex, true);
  } catch (err) {
    throw new Error(`Invalid LaTeX "${tex}": ${(err as Error).message.split("\n")[0]}`);
  }
  const $ = cheerio.load(xml, { xml: true });
  $("annotation, annotation-xml").remove();
  return layout($("math").get(0) as Element, pen, size);
}

function layout(el: Element, pen: Pen, size: number): Box {
  const c = kids(el);
  const small = Math.max(size * 0.68, pen.minSize);
  const gap = size * 0.09;
  const axis = size * 0.26;
  switch (el.name) {
    case "mi":
    case "mn":
    case "mtext":
    case "ms": {
      const s = textOf(el).replace(INVISIBLE, "");
      return pen.text(s, size);
    }
    case "mo":
      return operator(el, pen, size);
    case "mspace": {
      const em = /^(-?[\d.]+)em$/.exec(el.attribs.width ?? "")?.[1];
      return { width: Math.max(0, Number(em ?? 0) * size * 0.7), up: 0, down: 0, strokes: [] };
    }
    case "mphantom": {
      const b = rowOf(c, pen, size);
      return { ...b, strokes: [] };
    }
    case "msup":
    case "msub":
    case "msubsup": {
      const base = layout(c[0], pen, size);
      const sub = el.name === "msup" ? undefined : layout(c[1], pen, small);
      const sup = el.name === "msub" ? undefined : layout(c[el.name === "msup" ? 1 : 2], pen, small);
      const prime = sup && /^[′″‴]+$/.test(textOf(c[c.length - 1]).trim());
      const out = [place(base, 0, 0)];
      const tall = BIG.has(textOf(core(c[0])).trim());
      const x = base.width + gap * 0.5;
      if (sup) out.push(place(sup, x, prime ? size * 0.05 : -Math.max(size * 0.42, base.up - (tall ? sup.up * 0.6 : small * 0.35))));
      if (sub) out.push(place(sub, x, Math.max(size * 0.2, base.down + (tall ? sub.up * 0.4 : size * 0.08))));
      return row(out);
    }
    case "munder":
    case "mover":
    case "munderover": {
      const mark = el.name === "mover" ? textOf(c[1]).trim() : "";
      const base = layout(c[0], pen, size);
      if (mark && ACCENTS.has(mark)) return row([place(base, 0, 0), accent(mark, base, pen, size)]);
      const under = el.name === "mover" ? undefined : layout(c[1], pen, small);
      const over = el.name === "munder" ? undefined : layout(c[el.name === "mover" ? 1 : 2], pen, small);
      const width = Math.max(base.width, under?.width ?? 0, over?.width ?? 0);
      const out = [place(base, (width - base.width) / 2, 0)];
      if (under) out.push(place(under, (width - under.width) / 2, base.down + gap + under.up));
      if (over) out.push(place(over, (width - over.width) / 2, -(base.up + gap + over.down)));
      return { ...row(out), width };
    }
    case "mfrac": {
      const top = layout(c[0], pen, size * 0.9);
      const bottom = layout(c[1], pen, size * 0.9);
      const bar = !/^0/.test(el.attribs.linethickness ?? "");
      const width = Math.max(top.width, bottom.width) + size * 0.24;
      const out = [
        place(top, (width - top.width) / 2, -(axis + gap * 1.3 + top.down)),
        place(bottom, (width - bottom.width) / 2, -axis + gap * 1.3 + bottom.up),
      ];
      if (bar) out.push(line(pen, [[size * 0.04, -axis], [width - size * 0.04, -axis]]));
      return { ...row(out), width: width + gap * 0.5 };
    }
    case "msqrt":
    case "mroot": {
      const inner = el.name === "msqrt" ? rowOf(c, pen, size) : layout(c[0], pen, size);
      const index = el.name === "mroot" ? layout(c[1], pen, Math.max(size * 0.5, pen.minSize)) : undefined;
      const top = -Math.max(inner.up, size * 0.6) - gap * 1.2;
      const low = Math.max(inner.down, size * 0.05);
      const shift = index ? Math.max(0, index.width - size * 0.18) : 0;
      const x = shift + size * 0.42;
      const middle = (top + low) / 2;
      const out = [
        line(pen, [[shift, middle + size * 0.06], [shift + size * 0.1, middle], [shift + size * 0.22, low], [x - size * 0.02, top], [x + inner.width + gap, top]]),
        place(inner, x + gap * 0.6, 0),
      ];
      if (index) out.push(place(index, shift + size * 0.12 - index.width, middle - gap));
      return { ...row(out), width: x + inner.width + gap * 2 };
    }
    case "mtable":
      return table(c, pen, size);
    case "menclose": {
      const inner = rowOf(c, pen, size);
      const y = /top/.test(el.attribs.notation ?? "") ? -inner.up - gap : /bottom/.test(el.attribs.notation ?? "") ? inner.down + gap : undefined;
      return y === undefined ? inner : row([place(inner, 0, 0), line(pen, [[0, y], [inner.width, y]])]);
    }
    default:
      return rowOf(c, pen, size);
  }
}

function operator(el: Element, pen: Pen, size: number): Box {
  const s = textOf(el).replace(INVISIBLE, "").trim();
  if (!s) return { width: 0, up: 0, down: 0, strokes: [] };
  if (BIG.has(s)) {
    const b = pen.text(s, size * 1.45);
    return shift(b, size * 0.14);
  }
  const b = pen.text(s, size);
  // A sign (-x) stands close to its operand, a binary operator and a relation get room.
  const unary = el.attribs.form === "prefix" || el.attribs.lspace === "0em";
  const room = RELATIONS.has(s) ? 0.16 : BINARY.has(s) && !unary ? 0.1 : /^[,;]$/.test(s) ? 0.02 : 0;
  return row([place({ ...b, width: b.width + room * 2 * size }, room * size, 0)], b.width + room * 2 * size);
}

const shift = (b: Box, dy: number): Box => row([place(b, 0, dy)]);

/** A row; its fences grow to the height of what stands beside them. */
function rowOf(els: Element[], pen: Pen, size: number): Box {
  const fence = (el: Element) => (el.name === "mo" || el.name === "mi") && FENCES.has(textOf(el).trim());
  const boxes = els.map((el) => (fence(el) ? undefined : layout(el, pen, size)));
  const inner = boxes.filter((b): b is Box => !!b);
  const up = Math.max(size * 0.68, ...inner.map((b) => b.up));
  const down = Math.max(size * 0.12, ...inner.map((b) => b.down));
  let x = 0;
  const out = els.map((el, i) => {
    let b = boxes[i];
    if (!b) {
      b = pen.text(textOf(el).trim(), size);
      if (up + down > size * 1.15) b = scaleY(b, up + size * 0.05, down + size * 0.05);
    }
    const placed = place(b, x, 0);
    x += b.width;
    return placed;
  });
  return row(out, x);
}

function accent(mark: string, base: Box, pen: Pen, size: number): Box {
  const y = -base.up - size * 0.12;
  const mid = base.width / 2;
  const w = Math.max(base.width * 0.8, size * 0.3);
  const [l, r] = [mid - w / 2, mid + w / 2];
  const t = size * 0.08;
  if (mark === "→") return row([line(pen, [[l, y], [r, y]]), line(pen, [[r - t, y - t], [r, y], [r - t, y + t]])]);
  if (mark === "ˆ" || mark === "^") return line(pen, [[mid - t * 1.6, y + t * 0.5], [mid, y - t], [mid + t * 1.6, y + t * 0.5]]);
  if (mark === "ˇ") return line(pen, [[mid - t * 1.6, y - t], [mid, y + t * 0.5], [mid + t * 1.6, y - t]]);
  if (mark === "~" || mark === "˜") return line(pen, [[l, y + t * 0.4], [mid - w / 5, y - t * 0.4], [mid + w / 5, y + t * 0.4], [r, y - t * 0.4]]);
  const point = (x: number) => line(pen, [[x, y], [x + size * 0.02, y + size * 0.02], [x, y + size * 0.03], [x, y]]);
  if (mark === "˙") return point(mid);
  if (mark === "¨") return row([point(mid - t), point(mid + t)]);
  return line(pen, [[l, y], [r, y]]);
}

function table(rows: Element[], pen: Pen, size: number): Box {
  const cells = rows.map((r) => kids(r).map((d) => layout(d, pen, size)));
  const cols = Math.max(0, ...cells.map((r) => r.length));
  const widths = Array.from({ length: cols }, (_, k) => Math.max(0, ...cells.map((r) => r[k]?.width ?? 0)));
  const ups = cells.map((r) => Math.max(size * 0.68, ...r.map((b) => b.up)));
  const downs = cells.map((r) => Math.max(size * 0.12, ...r.map((b) => b.down)));
  const rowGap = size * 0.35;
  const colGap = size * 0.6;
  const height = ups.reduce((s, u, i) => s + u + downs[i], 0) + rowGap * Math.max(0, rows.length - 1);
  const out: Box[] = [];
  let y = -size * 0.26 - height / 2;
  cells.forEach((r, i) => {
    y += ups[i];
    let x = size * 0.1;
    r.forEach((b, k) => {
      out.push(place(b, x + (widths[k] - b.width) / 2, y));
      x += widths[k] + colGap;
    });
    y += downs[i] + rowGap;
  });
  return row(out, widths.reduce((s, w) => s + w, 0) + colGap * Math.max(0, cols - 1) + size * 0.2);
}
