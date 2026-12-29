// Strokes -> SVG -> PNG tiles (sharp). One viewBox window per tile so no tile can exceed the raster limits.
// Origin: byte-fit loop idea from dovrosenberg/onenote-mcp src/ink.ts fitInkToByteBudget (MIT); pressure outline
// after cable729/inkterop svg.py outline_polygon (see NOTICE). Tiling is new.
import sharp from "sharp";
import { strokeBounds, type InkBox, type InkStroke } from "./parse.js";

/** Hard limit of one raster edge (libvips/librsvg); tiles stay far below it. */
export const MAX_RASTER_PX = 32767;
const MIN_TILE_BYTES = 12_000;
const MIN_FIT_WIDTH = 400;
const TILE_OVERLAP_PX = 24;
const MARGIN_PX = 12;
const CAP_STEPS = 6;
/** Thinnest half width of a pen stroke (page px): light strokes such as a quick "=" would vanish otherwise. */
const MIN_HALF_WIDTH = 0.45;
/** Empty space (page px at 96 dpi, ~8 cm) that separates a stray stroke group from the notes. */
const STRAY_GAP_PX = 300;

export interface InkTile {
  /** 1-based tile number and total tiles of the whole ink area. */
  index: number;
  total: number;
  png: Buffer;
  width: number;
  height: number;
  /** Area of the page this tile covers, px at 96 dpi. */
  box: InkBox;
}

export interface TileOptions {
  /** Longest edge of one tile in output px (ONENOTE_INK_TILE_PX). */
  tilePx: number;
  maxTiles: number;
  tileOffset: number;
  /** Shared response byte budget; decremented by the bytes used. */
  budget: { remaining: number };
  /** Crop as fractions of the ink bounds. */
  region?: { x: number; y: number; width: number; height: number };
}

export interface TileResult {
  tiles: InkTile[];
  total: number;
  /** Tiles not returned because of the budget or maxTiles (index of the first missing one, 0-based). */
  nextOffset?: number;
  bounds: InkBox;
  /** Stray strokes left out because they lie far away from the rest. */
  ignored: number;
}

const f = (n: number): string => n.toFixed(1);

function outline(s: InkStroke): string {
  // Drop repeated points so normals are defined.
  const pts = s.points.filter((p, i) => i === 0 || Math.hypot(p.x - s.points[i - 1].x, p.y - s.points[i - 1].y) > 0.05);
  const r = (i: number): number => Math.max(MIN_HALF_WIDTH, (s.width / 2) * (0.4 + 0.6 * (pts[i].p ?? 1)));
  if (pts.length === 1) return `<circle cx="${f(pts[0].x)}" cy="${f(pts[0].y)}" r="${f(r(0))}" fill="${s.color}"/>`;
  const left: string[] = [];
  const right: string[] = [];
  const dirs: [number, number][] = [];
  for (let i = 0; i < pts.length; i++) {
    const a = pts[Math.max(0, i - 1)];
    const b = pts[Math.min(pts.length - 1, i + 1)];
    const len = Math.hypot(b.x - a.x, b.y - a.y) || 1;
    dirs.push([(b.x - a.x) / len, (b.y - a.y) / len]);
  }
  for (let i = 0; i < pts.length; i++) {
    const [dx, dy] = dirs[i];
    left.push(`${f(pts[i].x - dy * r(i))},${f(pts[i].y + dx * r(i))}`);
    right.push(`${f(pts[i].x + dy * r(i))},${f(pts[i].y - dx * r(i))}`);
  }
  const cap = (i: number, sign: 1 | -1): string[] => {
    const [dx, dy] = dirs[i];
    const base = Math.atan2(dy, dx);
    const out: string[] = [];
    for (let k = 1; k < CAP_STEPS; k++) {
      const a = base + sign * (-Math.PI / 2 + (Math.PI * k) / CAP_STEPS);
      out.push(`${f(pts[i].x + Math.cos(a) * r(i))},${f(pts[i].y + Math.sin(a) * r(i))}`);
    }
    return out;
  };
  // left side forward, end cap, right side backward, start cap
  const poly = [...left, ...cap(pts.length - 1, 1), ...right.reverse(), ...cap(0, -1).reverse()];
  return `<polygon points="${poly.join(" ")}" fill="${s.color}"/>`;
}

function strokeElement(s: InkStroke): string {
  const op = s.opacity < 1 ? ` opacity="${s.opacity.toFixed(2)}"` : "";
  if (s.pressure) return op ? `<g${op}>${outline(s)}</g>` : outline(s);
  if (s.points.length === 1) return `<circle cx="${f(s.points[0].x)}" cy="${f(s.points[0].y)}" r="${f(s.width / 2)}" fill="${s.color}"${op}/>`;
  const d = s.points.map((p, i) => `${i ? "L" : "M"}${f(p.x)},${f(p.y)}`).join(" ");
  const cap = s.highlighter ? "butt" : "round";
  return `<path d="${d}" fill="none" stroke="${s.color}" stroke-width="${f(s.width)}" stroke-linecap="${cap}" stroke-linejoin="round"${op}/>`;
}

function strokeBox(s: InkStroke): InkBox {
  return strokeBounds([s])!;
}

/**
 * Indices of strokes in small groups cut off from the main ink by a wide empty gap on one axis
 * (e.g. one accidental stroke far to the right). Rendering them would shrink the real notes.
 */
function strayStrokes(boxes: InkBox[]): Set<number> {
  const stray = new Set<number>();
  for (const [lo, hi] of [["left", "right"], ["top", "bottom"]] as const) {
    const idx = boxes.map((_, i) => i).filter((i) => !stray.has(i)).sort((a, b) => boxes[a][lo] - boxes[b][lo]);
    const groups: number[][] = [];
    let end = -Infinity;
    for (const i of idx) {
      if (boxes[i][lo] - end > STRAY_GAP_PX) groups.push([]);
      groups[groups.length - 1].push(i);
      end = Math.max(end, boxes[i][hi]);
    }
    const maxStray = Math.max(3, Math.floor(idx.length * 0.02));
    for (const g of groups) if (groups.length > 1 && g.length <= maxStray && g.length * 10 <= idx.length) g.forEach((i) => stray.add(i));
  }
  return stray;
}

/** SVG of one window (`box`) of the page, rendered at `scale` output px per page px. */
export function windowSvg(
  strokes: InkStroke[],
  boxes: InkBox[],
  box: InkBox,
  scale: number,
  background = true,
): { svg: string; width: number; height: number } {
  const w = box.right - box.left;
  const h = box.bottom - box.top;
  const width = Math.max(1, Math.min(MAX_RASTER_PX, Math.round(w * scale)));
  const height = Math.max(1, Math.min(MAX_RASTER_PX, Math.round(h * scale)));
  const inside = strokes.filter((_, i) => {
    const b = boxes[i];
    return b.right >= box.left && b.left <= box.right && b.bottom >= box.top && b.top <= box.bottom;
  });
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${f(box.left)} ${f(box.top)} ${f(w)} ${f(h)}" width="${width}" height="${height}">` +
    `${background ? `<rect x="${f(box.left)}" y="${f(box.top)}" width="${f(w)}" height="${f(h)}" fill="#ffffff"/>` : ""}${inside.map(strokeElement).join("")}</svg>`;
  return { svg, width, height };
}

async function rasterize(svg: string): Promise<Buffer> {
  return sharp(Buffer.from(svg), { limitInputPixels: false }).png({ compressionLevel: 9, palette: true }).toBuffer();
}

/** Renders ink tiles. Tall pages are split vertically; each tile is one viewBox window. */
export async function renderInkTiles(allStrokes: InkStroke[], opts: TileOptions): Promise<TileResult | undefined> {
  const stray = strayStrokes(allStrokes.map(strokeBox));
  const strokes = allStrokes.filter((_, i) => !stray.has(i));
  const all = strokeBounds(strokes);
  if (!all) return undefined;
  let area: InkBox = { left: all.left - MARGIN_PX, top: all.top - MARGIN_PX, right: all.right + MARGIN_PX, bottom: all.bottom + MARGIN_PX };
  if (opts.region) {
    const r = opts.region;
    const w = area.right - area.left;
    const h = area.bottom - area.top;
    area = { left: area.left + r.x * w, top: area.top + r.y * h, right: area.left + (r.x + r.width) * w, bottom: area.top + (r.y + r.height) * h };
  }
  const boxes = strokes.map(strokeBox);
  const aw = area.right - area.left;
  const ah = area.bottom - area.top;
  // Output scale: fit the width into tilePx (up to 2x enlargement for small ink); tile height in page px follows.
  const scale = Math.min(opts.tilePx / aw, 2);
  const tileH = Math.max(40, opts.tilePx / scale);
  const total = Math.max(1, Math.ceil((ah - TILE_OVERLAP_PX) / (tileH - TILE_OVERLAP_PX)));
  const tiles: InkTile[] = [];
  const end = Math.min(total, opts.tileOffset + opts.maxTiles);
  let nextOffset: number | undefined = end < total ? end : undefined;

  for (let k = opts.tileOffset; k < end; k++) {
    const left = end - k;
    if (opts.budget.remaining < MIN_TILE_BYTES) {
      nextOffset = k;
      break;
    }
    const share = Math.max(MIN_TILE_BYTES, Math.floor(opts.budget.remaining / left));
    const top = area.top + k * (tileH - TILE_OVERLAP_PX);
    const box: InkBox = { left: area.left, right: area.right, top, bottom: Math.min(area.bottom, top + tileH) };
    let s = scale;
    let img = windowSvg(strokes, boxes, box, s);
    let png = await rasterize(img.svg);
    while (png.length > share && img.width > MIN_FIT_WIDTH) {
      s *= 0.75;
      img = windowSvg(strokes, boxes, box, s);
      png = await rasterize(img.svg);
    }
    if (png.length > opts.budget.remaining) {
      nextOffset = k;
      break;
    }
    opts.budget.remaining -= png.length;
    tiles.push({ index: k + 1, total, png, width: img.width, height: img.height, box });
  }
  return { tiles, total, nextOffset, bounds: all, ignored: stray.size };
}
