// Typed text -> pen strokes that look handwritten: words, and formulas between $...$, laid out in lines.
import { INLINE_MATH } from "../content/compose.js";
import { mathBox } from "./handwriting-math.js";
import { type Box, type HandStyle, type OwnLetters, Pen, place, row } from "./pen.js";

/** x and y in pt, pressure 0..1. */
export type InkPoint = [x: number, y: number, pressure: number];
export interface InkWord { text: string; strokes: InkPoint[][] }
export interface HandwritingOptions {
  style: HandStyle;
  /** Letter size in pt, like a font size. */
  size: number;
  /** Wrap width in pt. */
  width: number;
  /** Distance between baselines in pt; a line with a tall formula takes as many of these steps as it needs. */
  lineSpacing: number;
  /** Letters that replace the style's own. */
  own?: OwnLetters;
}

// Characters the fonts lack, written with ones they have.
const SUBSTITUTES: Record<string, string> = {
  "‘": "'", "’": "'", "‚": ",", "„": '"', "«": '"', "»": '"', "‑": "-", "•": "-", "\t": " ", "\u00a0": " ",
};

/** Lays the text out in lines of ink words; coordinates start at 0/0 (top-left of the first line). */
export function handwrite(text: string, o: HandwritingOptions): InkWord[][] {
  const clean = [...text.normalize("NFC").replace(/\r\n?/g, "\n")].map((c) => SUBSTITUTES[c] ?? c).join("");
  const pen = new Pen(o.style, clean, o.size, o.own);
  const missing = [...new Set([...clean.replace(INLINE_MATH, "")].filter((c) => c !== "\n" && !pen.has(c)))];
  if (missing.length) throw new Error(`No handwriting glyph for: ${missing.join(" ")}. Use add_text for these characters.`);

  const rows: { text: string; box: Box; x: number }[][] = [];
  for (const paragraph of clean.split("\n")) {
    let current: (typeof rows)[number] = [];
    rows.push(current);
    let x = 0;
    for (const unit of units(paragraph)) {
      let width = 0;
      const parts = unit.map((p) => {
        const b = place(p.math ? mathBox(p.s, pen, o.size) : pen.text(p.s, o.size), width, 0);
        width = b.width;
        return b;
      });
      if (current.length && x + width > o.width) {
        current = [];
        rows.push(current);
        x = 0;
      }
      current.push({ text: unit.map((p) => p.s).join(""), box: row(parts, width), x });
      x += width + pen.spaceWidth(o.size);
    }
  }

  const lines: InkWord[][] = [];
  // A letter may reach left of its start (f): the whole text moves right by that much.
  const left = Math.max(0, ...rows.flatMap((r) => r.flatMap((w) => w.box.strokes.flatMap((s) => s.map((p) => -(p[0] + w.x))))));
  let baseline = 0;
  let below = 0;
  rows.forEach((r, i) => {
    const up = Math.max(0, ...r.map((w) => w.box.up));
    if (i === 0) baseline = Math.max(o.size * 1.1, up);
    else baseline += o.lineSpacing * Math.max(1, Math.ceil((below + up + o.size * 0.1) / o.lineSpacing));
    below = Math.max(0, ...r.map((w) => w.box.down));
    if (r.length) lines.push(r.map((w) => ({ text: w.text, strokes: place(w.box, w.x + left, baseline).strokes.map(press) })));
  });
  return lines;
}

/** Splits a paragraph at spaces; text that touches a formula ("$x$,") stays with it. */
function units(paragraph: string): { s: string; math: boolean }[][] {
  const out: { s: string; math: boolean }[][] = [];
  let open = false;
  const add = (s: string, math: boolean) => {
    if (open) out[out.length - 1].push({ s, math });
    else out.push([{ s, math }]);
    open = true;
  };
  const words = (s: string) => {
    for (const w of s.split(/( +)/)) {
      if (!w) continue;
      if (/^ +$/.test(w)) open = false;
      else add(w, false);
    }
  };
  let at = 0;
  for (const m of paragraph.matchAll(INLINE_MATH)) {
    words(paragraph.slice(at, m.index));
    add(m[1], true);
    at = m.index! + m[0].length;
  }
  words(paragraph.slice(at));
  return out;
}

/** The pen lands and lifts lightly. */
const press = (s: [number, number][]): InkPoint[] =>
  s.map(([x, y], i) => [x, y, 0.5 - 0.18 * Math.max(0, 1 - Math.min(i, s.length - 1 - i) / 3)]);
