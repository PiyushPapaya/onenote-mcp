// The pen: single characters and lines as slightly irregular strokes, and boxes to put them together.
import { GREEK, INK_FONTS, type Glyph } from "./ink-fonts.js";
import { MATH_ALIASES, MATH_GLYPHS } from "./math-glyphs.js";

export type HandStyle = keyof typeof INK_FONTS;
/** The user's own letters (own-hand.ts), several samples per character. */
export type OwnLetters = Record<string, Glyph[]>;
export type XY = [x: number, y: number];
/** Strokes in pt around a base line at y = 0 (y grows downwards); up and down are the extents above and below it. */
export interface Box { width: number; up: number; down: number; strokes: XY[][] }

/** Small repeatable random numbers in -1..1 (mulberry32), seeded by the text: the same text gives the same ink. */
function jitter(seed: string): () => number {
  let a = 2166136261;
  for (let i = 0; i < seed.length; i++) a = Math.imul(a ^ seed.charCodeAt(i), 16777619);
  return () => {
    a = (a + 0x6d2b79f5) | 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 2147483648 - 1;
  };
}

/** Rounds a polyline (Catmull-Rom) but keeps its sharp corners. */
function round(pts: XY[]): XY[] {
  if (pts.length < 3) return pts;
  const corner = pts.map((p, i) => {
    if (i === 0 || i === pts.length - 1) return true;
    const a = Math.atan2(p[1] - pts[i - 1][1], p[0] - pts[i - 1][0]);
    const b = Math.atan2(pts[i + 1][1] - p[1], pts[i + 1][0] - p[0]);
    const turn = Math.abs(a - b);
    return Math.min(turn, 2 * Math.PI - turn) > 1.2;
  });
  const out: XY[] = [pts[0]];
  for (let i = 0; i < pts.length - 1; i++) {
    const p1 = pts[i];
    const p2 = pts[i + 1];
    const p0 = corner[i] ? p1 : pts[i - 1];
    const p3 = corner[i + 1] ? p2 : pts[i + 2];
    const n = 4;
    for (let k = 1; k <= n; k++) {
      const t = k / n;
      const at = (d: 0 | 1) =>
        0.5 * (2 * p1[d] + (p2[d] - p0[d]) * t + (2 * p0[d] - 5 * p1[d] + 4 * p2[d] - p3[d]) * t * t + (3 * p1[d] - p0[d] - 3 * p2[d] + p3[d]) * t ** 3);
      out.push([at(0), at(1)]);
    }
  }
  return out;
}

export class Pen {
  readonly minSize: number;
  private readonly font: Record<string, Glyph>;
  private readonly rnd: () => number;

  constructor(style: HandStyle, seed: string, size: number, private readonly own: OwnLetters = {}) {
    this.font = INK_FONTS[style];
    this.rnd = jitter(seed);
    this.minSize = size * 0.5;
  }

  /** The characters that stand for `ch` in the fonts, undefined if there are none. */
  private glyph(ch: string): Glyph[] | undefined {
    const find = (c: string): Glyph | undefined => this.font[c] ?? GREEK[c] ?? MATH_GLYPHS[c];
    const mine = Object.hasOwn(this.own, ch) ? this.own[ch] : undefined;
    if (mine) return [mine[Math.floor(((this.rnd() + 1) / 2) * mine.length) % mine.length]];
    const direct = find(ch);
    if (direct) return [direct];
    // Bold, italic and similar letters of math alphabets fall back to the plain letter (NFKC).
    for (const alias of [MATH_ALIASES[ch], ch.normalize("NFKC")]) {
      const all = alias ? [...alias].map((c) => find(c) ?? find(MATH_ALIASES[c] ?? "")) : [];
      if (all.length && all.every(Boolean)) return all as Glyph[];
    }
    return undefined;
  }

  has(ch: string): boolean {
    return !!this.glyph(ch);
  }

  /** Characters side by side; each differs a little in size, slant, height and gap. */
  text(s: string, size: number): Box {
    const strokes: XY[][] = [];
    const scale = size / 1000;
    let x = 0;
    for (const ch of s) {
      const glyphs = this.glyph(ch);
      if (!glyphs) throw new Error(`No handwriting glyph for: ${ch}. Use add_text for this character.`);
      for (const [advance, ...glyph] of glyphs) {
        const k = scale * (1 + this.rnd() * 0.035);
        const slant = this.rnd() * 0.035;
        const dy = this.rnd() * size * 0.014;
        for (const g of glyph) {
          const n = g.split(" ").map(Number);
          const pts: XY[] = [];
          for (let i = 0; i < n.length; i += 2) pts.push([x + (n[i] + n[i + 1] * slant) * k, dy - n[i + 1] * k]);
          strokes.push(round(pts));
        }
        x += advance * scale * (1 + this.rnd() * 0.03);
      }
    }
    return measure(strokes, x);
  }

  spaceWidth(size: number): number {
    return (this.font[" "][0] / 1000) * size * 0.8 * (1 + this.rnd() * 0.12);
  }

  wobble(p: XY, size: number): XY {
    return [p[0] + this.rnd() * size, p[1] + this.rnd() * size];
  }
}

export function measure(strokes: XY[][], width: number): Box {
  const ys = strokes.flat().map((p) => p[1]);
  return { width, up: ys.length ? Math.max(0, -Math.min(...ys)) : 0, down: ys.length ? Math.max(0, Math.max(...ys)) : 0, strokes };
}

/** A drawn line through the points (fraction bar, root, accent); its ends wobble a little. */
export function line(pen: Pen, pts: XY[]): Box {
  const p = pts.map((q) => pen.wobble(q, 0.25));
  return measure([p], Math.max(...p.map((q) => q[0])));
}

export const place = (b: Box, dx: number, dy: number): Box =>
  measure(b.strokes.map((s) => s.map(([x, y]): XY => [x + dx, y + dy])), b.width + dx);

/** Placed boxes as one; width defaults to the furthest right end. */
export const row = (boxes: Box[], width = Math.max(0, ...boxes.map((b) => b.width))): Box => measure(boxes.flatMap((b) => b.strokes), width);

/** Stretches a box vertically to reach from `up` above to `down` below the base line. */
export function scaleY(b: Box, up: number, down: number): Box {
  const height = b.up + b.down || 1;
  return measure(b.strokes.map((s) => s.map(([x, y]): XY => [x, -up + ((y + b.up) / height) * (up + down)])), b.width);
}
