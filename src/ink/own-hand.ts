// The user's own handwriting as a pen style: letters are cut out of a handwritten page, named by the model that looks at
// the numbered sheet, and kept as glyphs (one file in the cache folder, never sent anywhere).
import fs from "node:fs";
import sharp from "sharp";
import { INK_FONTS, type Glyph } from "./ink-fonts.js";
import type { InkBox, InkStroke } from "./parse.js";
import { strokeBounds } from "./parse.js";

export type OwnHand = Record<string, Glyph[]>;
export interface Letter { n: number; strokes: InkStroke[]; box: InkBox }

const VARIANTS = 6;
const COLUMNS = 12;
const PER_SHEET = 96;
const CELL = 110;

export function loadHand(file: string): OwnHand {
  try {
    return JSON.parse(fs.readFileSync(file, "utf8")) as OwnHand;
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code === "ENOENT") return {};
    throw new Error(`Could not read ${file}: ${(err as Error).message}`);
  }
}

const height = (b: InkBox) => b.bottom - b.top;
const width = (b: InkBox) => b.right - b.left;
const overlap = (a0: number, a1: number, b0: number, b1: number) => Math.min(a1, b1) - Math.max(a0, b0);

/** Groups the strokes of a page into single letters (dots and cross bars join their letter), numbered in reading order. */
export function findLetters(strokes: InkStroke[]): Letter[] {
  const all = strokes.filter((s) => !s.highlighter && s.points.length > 1).map((s) => ({ strokes: [s], box: strokeBounds([s])! }));
  if (!all.length) return [];
  const sizes = all.map((g) => Math.max(height(g.box), width(g.box))).sort((a, b) => a - b);
  const typical = sizes[Math.floor(sizes.length * 0.6)];
  // Underlines, frames and drawings are no letters.
  const groups = all.filter((g) => Math.max(height(g.box), width(g.box)) < typical * 4);
  /** A dot stands above its letter (i, j, ä), often a little beside it. */
  const dots = (d: InkBox, b: InkBox) =>
    Math.max(height(d), width(d)) < typical * 0.3 && height(b) > typical * 0.4 && height(b) < typical * 2 && d.bottom <= b.top + typical * 0.1 &&
    b.top - d.bottom < typical * 0.7 && overlap(d.left, d.right, b.left - typical * 0.25, b.right + typical * 0.25) > 0;
  const belongs = (a: InkBox, b: InkBox) => {
    if (dots(a, b) || dots(b, a)) return true;
    const dx = overlap(a.left, a.right, b.left, b.right);
    const dy = overlap(a.top, a.bottom, b.top, b.bottom);
    const narrow = Math.max(1, Math.min(width(a), width(b)));
    return dx / narrow > 0.55 && dy > -typical * 0.45 && Math.max(a.bottom, b.bottom) - Math.min(a.top, b.top) < typical * 3;
  };
  for (let i = 0; i < groups.length; i++) {
    // Strokes of one letter are written one after the other, dots a little later.
    for (let k = i + 1; k < Math.min(groups.length, i + 12); k++) {
      if (!belongs(groups[i].box, groups[k].box)) continue;
      groups[i] = { strokes: [...groups[i].strokes, ...groups[k].strokes], box: strokeBounds([...groups[i].strokes, ...groups[k].strokes])! };
      groups.splice(k, 1);
      k = i;
    }
  }
  const line = typical * 2;
  return groups
    .sort((a, b) => Math.round((a.box.top + a.box.bottom) / 2 / line) - Math.round((b.box.top + b.box.bottom) / 2 / line) || a.box.left - b.box.left)
    .map((g, i) => ({ n: i + 1, ...g }));
}

/** Numbered pictures of the letters, their neighbours in grey. */
export async function letterSheets(letters: Letter[], from: number, sheets: number): Promise<{ png: Buffer; first: number; last: number }[]> {
  const out: { png: Buffer; first: number; last: number }[] = [];
  const tall = letters.map((l) => Math.max(height(l.box), width(l.box))).sort((a, b) => a - b);
  const scale = (CELL * 0.55) / (tall[Math.floor(tall.length * 0.9)] || 1);
  const path = (s: InkStroke) => s.points.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(" ");
  for (let at = from; at < letters.length && out.length < sheets; at += PER_SHEET) {
    const part = letters.slice(at, at + PER_SHEET);
    const cells = part.map((l, i) => {
      const [x, y] = [(i % COLUMNS) * CELL, Math.floor(i / COLUMNS) * CELL];
      const [cx, cy] = [(l.box.left + l.box.right) / 2, (l.box.top + l.box.bottom) / 2];
      const r = CELL / 2 / scale;
      const near = letters.filter((o) => o !== l && o.box.right > cx - r && o.box.left < cx + r && o.box.bottom > cy - r && o.box.top < cy + r);
      const draw = (g: Letter, color: string, w: number) =>
        g.strokes.map((s) => `<polyline points="${path(s)}" fill="none" stroke="${color}" stroke-width="${w / scale}" stroke-linecap="round"/>`).join("");
      return (
        `<svg x="${x}" y="${y}" width="${CELL}" height="${CELL}" viewBox="${cx - r} ${cy - r} ${2 * r} ${2 * r}">` +
        `${near.map((o) => draw(o, "#c4c4c4", 1.5)).join("")}${draw(l, "#000", 2.4)}</svg>` +
        `<rect x="${x}" y="${y}" width="${CELL}" height="${CELL}" fill="none" stroke="#9ab"/><text x="${x + 4}" y="${y + 15}" font-size="14" font-family="Arial" fill="#c00">${l.n}</text>`
      );
    });
    const [w, h] = [COLUMNS * CELL, Math.ceil(part.length / COLUMNS) * CELL];
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><rect width="${w}" height="${h}" fill="#fff"/>${cells.join("")}</svg>`;
    out.push({ png: await sharp(Buffer.from(svg)).png({ palette: true }).toBuffer(), first: part[0].n, last: part[part.length - 1].n });
  }
  return out;
}

type P = [number, number];
/** Ramer-Douglas-Peucker: drops points that lie closer than `eps` to the line. */
function simplify(p: P[], eps: number): P[] {
  if (p.length < 3) return p;
  const [a, b] = [p[0], p[p.length - 1]];
  const len = Math.hypot(b[0] - a[0], b[1] - a[1]);
  let far = 0;
  let at = 0;
  for (let i = 1; i < p.length - 1; i++) {
    const d = len ? Math.abs((b[0] - a[0]) * (a[1] - p[i][1]) - (a[0] - p[i][0]) * (b[1] - a[1])) / len : Math.hypot(p[i][0] - a[0], p[i][1] - a[1]);
    if (d > far) [far, at] = [d, i];
  }
  return far <= eps ? [a, b] : [...simplify(p.slice(0, at + 1), eps).slice(0, -1), ...simplify(p.slice(at), eps)];
}

/** Lowest and highest point of a character in the built-in print style, the reference for size and base line. */
function extent(ch: string): [number, number] | undefined {
  const g = INK_FONTS.print[ch];
  if (!g || g.length < 2) return undefined;
  const ys = g.slice(1).flatMap((s) => String(s).split(" ").map(Number).filter((_, i) => i % 2));
  return [Math.min(...ys), Math.max(...ys)];
}

/** Adds named letters to the hand. Returns the characters that were learned. */
export function learnLetters(hand: OwnHand, letters: Letter[], labels: Record<string, string>): string[] {
  const named = Object.entries(labels).map(([n, ch]) => {
    // "8+9": two candidates that are one letter (a t and its cross bar).
    const parts = n.split("+").map((k) => letters[Number(k) - 1]);
    if (parts.some((p) => !p)) throw new Error(`There is no letter number ${n} on this page (1 to ${letters.length}).`);
    const strokes = parts.flatMap((p) => p.strokes);
    const letter = { strokes, box: strokeBounds(strokes)! };
    if ([...ch].length !== 1 || /\s/.test(ch)) throw new Error(`Letter ${n}: name one character, not "${ch}".`);
    return { letter, ch, ref: extent(ch) };
  });
  // One scale for all letters of the page keeps their own proportions; flat signs (-, =) say nothing about it.
  const scales = named.filter((l) => l.ref && l.ref[1] - l.ref[0] > 300 && height(l.letter.box) > 1).map((l) => (l.ref![1] - l.ref![0]) / height(l.letter.box)).sort((a, b) => a - b);
  if (!scales.length) throw new Error("Name at least one normal letter or digit, for the size.");
  const scale = scales[Math.floor(scales.length / 2)];
  for (const { letter, ch, ref } of named) {
    const { box } = letter;
    const h = height(box) * scale;
    const [low, high] = ref ?? [0, h];
    // Letters stand on the base line; the others keep the middle of the reference (g, p, -, ').
    const bottom = Math.abs(low) < 60 ? 0 : (low + high) / 2 - h / 2;
    const side = 45;
    const glyph: Glyph = [
      Math.round(width(box) * scale + 2 * side),
      ...letter.strokes.map((s) =>
        simplify(s.points.map((p): P => [Math.round((p.x - box.left) * scale + side), Math.round((box.bottom - p.y) * scale + bottom)]), 5).flat().join(" "),
      ),
    ];
    hand[ch] = [...(hand[ch] ?? []), glyph].slice(-VARIANTS);
  }
  return [...new Set(named.map((l) => l.ch))].sort();
}
