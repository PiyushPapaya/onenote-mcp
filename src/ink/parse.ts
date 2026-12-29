// InkML -> strokes in px at 96 dpi.
// Origin: structure after dovrosenberg/onenote-mcp src/ink.ts (MIT): namespace prefixes stripped, channel order
// read from <traceFormat>, trace groups walked. Units, resolution, transforms, brushes and pressure are new.
import { XMLParser } from "fast-xml-parser";
import { createHash } from "node:crypto";

export interface InkPoint {
  x: number;
  y: number;
  /** Pressure 0..1, when the trace has a force channel. */
  p?: number;
}

export interface InkStroke {
  points: InkPoint[];
  /** Pen width in px (already scaled by the context transform). */
  width: number;
  color: string;
  opacity: number;
  highlighter: boolean;
  /** Pressure should modulate the width. */
  pressure: boolean;
}

export interface InkBox {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface ParsedInk {
  strokes: InkStroke[];
  /** Hash of the stroke geometry; stable across re-fetches of the same ink (R12). */
  inkHash: string;
}

const PX_PER_INCH = 96;
/** Pixels per one unit of an InkML unit name. */
const PX_PER_UNIT: Record<string, number> = {
  himetric: PX_PER_INCH / 2540,
  cm: PX_PER_INCH / 2.54,
  mm: PX_PER_INCH / 25.4,
  in: PX_PER_INCH,
  pt: PX_PER_INCH / 72,
  px: 1,
};
const DEFAULT_WIDTH_PX = 2;
const MAX_DEPTH = 50;

type Rec = Record<string, unknown>;
type Matrix = [number, number, number, number, number, number];

interface Channel {
  name: string;
  units?: string;
  max?: number;
}
interface Ctx {
  channels: Channel[];
  /** px per raw unit for X/Y */
  scale: number;
  matrix?: Matrix;
  brushRef?: string;
}
interface Brush {
  width?: number;
  widthUnits?: string;
  color: string;
  transparency: number;
  maskPen: boolean;
  ignorePressure: boolean;
}

const xml = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  removeNSPrefix: true,
  textNodeName: "#text",
  parseTagValue: false,
});

const arr = (v: unknown): unknown[] => (v === undefined || v === null ? [] : Array.isArray(v) ? v : [v]);
const rec = (v: unknown): Rec | undefined => (v && typeof v === "object" && !Array.isArray(v) ? (v as Rec) : undefined);
const attr = (r: Rec | undefined, name: string): string | undefined => {
  const v = r?.[`@_${name}`];
  return typeof v === "string" ? v : undefined;
};
const refId = (v: string | undefined): string | undefined => v?.replace(/^#/, "");

/** Converts a raw channel value to px. `resolution` = device steps per `resUnit`; else raw is in `units`. */
function channelScale(ch: Channel | undefined, resolution: number | undefined, resUnit: string | undefined): number {
  if (resolution && resolution > 0 && resUnit && PX_PER_UNIT[resUnit] !== undefined) return PX_PER_UNIT[resUnit] / resolution;
  if (ch?.units && PX_PER_UNIT[ch.units] !== undefined) return PX_PER_UNIT[ch.units];
  return PX_PER_UNIT.himetric; // OneNote's own default when nothing is declared
}

function readContexts(defs: Rec | undefined): Map<string, Ctx> {
  const out = new Map<string, Ctx>();
  const matrices = new Map<string, Matrix>();
  for (const ct of arr(defs?.canvasTransform)) {
    const m = readMatrix(rec(ct));
    const id = attr(rec(ct), "id");
    if (m && id) matrices.set(id, m);
  }
  const sources = new Map<string, Rec>();
  for (const s of arr(defs?.inkSource)) {
    const id = attr(rec(s), "id");
    if (id && rec(s)) sources.set(id, rec(s)!);
  }
  arr(defs?.context).forEach((c, i) => {
    const r = rec(c);
    if (!r) return;
    const src = rec(r.inkSource) ?? sources.get(refId(attr(r, "inkSourceRef")) ?? "");
    const tf = rec(src?.traceFormat);
    const channels: Channel[] = arr(tf?.channel).flatMap((c2) => {
      const cr = rec(c2);
      const name = attr(cr, "name");
      if (!name) return [];
      const max = Number(attr(cr, "max"));
      return [{ name, units: attr(cr, "units"), max: Number.isFinite(max) ? max : undefined }];
    });
    // <channelProperties><channelProperty channel="X" name="resolution" value="1000" units="1/cm"/>
    let resolution: number | undefined;
    let resUnit: string | undefined;
    for (const cp of arr(rec(src?.channelProperties)?.channelProperty)) {
      const p = rec(cp);
      if (attr(p, "channel") === "X" && attr(p, "name") === "resolution") {
        resolution = Number(attr(p, "value"));
        resUnit = attr(p, "units")?.replace(/^1\//, "");
      }
    }
    const xCh = channels.find((c3) => c3.name === "X");
    const matrix = readMatrix(rec(r.canvasTransform)) ?? matrices.get(refId(attr(r, "canvasTransformRef")) ?? "");
    const ctx: Ctx = { channels, scale: channelScale(xCh, resolution, resUnit), matrix, brushRef: refId(attr(r, "brushRef")) };
    const id = attr(r, "id");
    if (id) out.set(id, ctx);
    if (i === 0) out.set("", ctx); // default context
  });
  return out;
}

/** <canvasTransform><mapping type="affine"><matrix>a b e, c d f, 0 0 1</matrix> (row-major 3x3 or 2x3). */
function readMatrix(ct: Rec | undefined): Matrix | undefined {
  const m = rec(ct?.mapping);
  const raw = rec(m?.matrix)?.["#text"] ?? m?.matrix;
  if (typeof raw !== "string") return undefined;
  const n = raw.split(/[\s,]+/).filter(Boolean).map(Number);
  if (n.length < 6 || n.some((v) => !Number.isFinite(v))) return undefined;
  return [n[0], n[1], n[2], n[3], n[4], n[5]];
}

function readBrushes(defs: Rec | undefined): Map<string, Brush> {
  const out = new Map<string, Brush>();
  for (const b of arr(defs?.brush)) {
    const r = rec(b);
    const id = attr(r, "id");
    if (!r || !id) continue;
    const brush: Brush = { color: "#000000", transparency: 0, maskPen: false, ignorePressure: false };
    for (const bp of arr(r.brushProperty)) {
      const p = rec(bp);
      const name = attr(p, "name");
      const value = attr(p, "value") ?? "";
      if (name === "width") {
        const w = Number(value);
        if (Number.isFinite(w) && w > 0) {
          brush.width = w;
          brush.widthUnits = attr(p, "units");
        }
      } else if (name === "color") brush.color = normalizeColor(value);
      else if (name === "transparency") brush.transparency = Math.min(255, Math.max(0, Number(value) || 0));
      else if (name === "rasterOp") brush.maskPen = /mask/i.test(value);
      else if (name === "ignorePressure") brush.ignorePressure = /^true$/i.test(value);
    }
    out.set(id, brush);
  }
  return out;
}

function normalizeColor(v: string): string {
  const m = /^#?([0-9a-f]{6})([0-9a-f]{2})?$/i.exec(v.trim());
  return m ? `#${m[1].toLowerCase()}` : "#000000";
}

/** Decodes one trace body into rows of channel values. Handles ' (first difference) and " (second difference). */
export function decodeTrace(text: string, channels: number): number[][] {
  const prev = new Array<number>(channels).fill(0);
  const vel = new Array<number>(channels).fill(0);
  const rows: number[][] = [];
  for (const pointText of text.trim().split(",")) {
    const tokens = pointText.match(/[!'"*?]?\s*-?[\d.]+(?:e[+-]?\d+)?|[*?]/gi) ?? [];
    const row: number[] = [];
    for (let c = 0; c < channels; c++) {
      const tok = tokens[c]?.replace(/\s+/g, "");
      if (tok === undefined) {
        row.push(NaN);
        continue;
      }
      const kind = /^[!'"*?]/.test(tok) ? tok[0] : "!";
      const num = Number(tok.replace(/^[!'"*?]/, ""));
      let v: number;
      if (kind === "'") {
        vel[c] = num;
        v = prev[c] + num;
      } else if (kind === '"') {
        vel[c] += num;
        v = prev[c] + vel[c];
      } else if (kind === "*") {
        v = prev[c] + vel[c];
      } else if (kind === "?") {
        v = NaN;
      } else {
        v = num;
        vel[c] = 0;
      }
      if (Number.isFinite(v)) prev[c] = v;
      row.push(v);
    }
    rows.push(row);
  }
  return rows;
}

/** Parses every <ink> root in `text` (a bare InkML document or a larger body). */
export function parseInk(text: string): ParsedInk {
  const clean = text.replace(/<!--[\s\S]*?-->/g, "");
  const strokes: InkStroke[] = [];
  for (const root of clean.matchAll(/<(\w+:)?ink[\s>][\s\S]*?<\/(\w+:)?ink>/gi)) {
    let parsed: Rec | undefined;
    try {
      parsed = rec(rec(xml.parse(root[0]))?.ink);
    } catch {
      continue; // never echo the markup: it is the user's handwriting
    }
    if (parsed) {
      try {
        for (const s of strokesOf(parsed)) strokes.push(s);
      } catch {
        continue; // e.g. trace groups nested too deeply: keep the strokes of the other roots
      }
    }
  }
  return { strokes, inkHash: hashStrokes(strokes) };
}

function strokesOf(ink: Rec): InkStroke[] {
  const defs = rec(ink.definitions);
  const contexts = readContexts(defs);
  const brushes = readBrushes(defs);
  // Context / brush defined inline next to the traces (outside <definitions>) count too.
  for (const [k, v] of readContexts(ink)) if (!contexts.has(k)) contexts.set(k, v);
  for (const [k, v] of readBrushes(ink)) if (!brushes.has(k)) brushes.set(k, v);
  const out: InkStroke[] = [];
  walk(ink, undefined, undefined, 0);
  return out;

  function walk(node: Rec, ctxRef: string | undefined, brushRef: string | undefined, depth: number): void {
    if (depth > MAX_DEPTH) throw new Error("Ink trace groups nest too deeply.");
    const cRef = refId(attr(node, "contextRef")) ?? ctxRef;
    const bRef = refId(attr(node, "brushRef")) ?? brushRef;
    for (const t of arr(node.trace)) {
      const r = rec(t);
      const body = typeof t === "string" ? t : (r?.["#text"] as string | undefined);
      if (typeof body !== "string" || !body.trim()) continue;
      const stroke = makeStroke(body, refId(attr(r, "contextRef")) ?? cRef, refId(attr(r, "brushRef")) ?? bRef);
      if (stroke) out.push(stroke);
    }
    for (const g of arr(node.traceGroup)) {
      const r = rec(g);
      if (r) walk(r, cRef, bRef, depth + 1);
    }
  }

  function makeStroke(body: string, ctxId: string | undefined, brushId: string | undefined): InkStroke | undefined {
    const ctx = contexts.get(ctxId ?? "") ?? contexts.get("") ?? { channels: [], scale: PX_PER_UNIT.himetric };
    const names = ctx.channels.length ? ctx.channels.map((c) => c.name) : ["X", "Y"];
    const xi = Math.max(0, names.indexOf("X"));
    const yi = names.indexOf("Y") === -1 ? 1 : names.indexOf("Y");
    const fi = names.indexOf("F");
    const fMax = ctx.channels[fi]?.max;
    const rows = decodeTrace(body, Math.max(names.length, 2));
    const m = ctx.matrix;
    const points: InkPoint[] = [];
    for (const row of rows) {
      const rx = row[xi] * ctx.scale;
      const ry = row[yi] * ctx.scale;
      if (!Number.isFinite(rx) || !Number.isFinite(ry)) continue;
      const pt: InkPoint = m ? { x: m[0] * rx + m[1] * ry + m[2], y: m[3] * rx + m[4] * ry + m[5] } : { x: rx, y: ry };
      if (fi >= 0 && Number.isFinite(row[fi])) pt.p = row[fi]; // normalised below
      points.push(pt);
    }
    if (!points.length) return undefined;

    const brush = brushes.get(brushId ?? ctx.brushRef ?? "");
    const unitScale = brush?.widthUnits && PX_PER_UNIT[brush.widthUnits] !== undefined ? PX_PER_UNIT[brush.widthUnits] : ctx.scale;
    let width = brush?.width !== undefined ? brush.width * unitScale : DEFAULT_WIDTH_PX;
    if (m) width *= Math.sqrt(Math.abs(m[0] * m[4] - m[1] * m[3])) || 1;
    width = Math.max(0.5, width);

    const hasForce = fi >= 0 && points.some((p) => p.p !== undefined);
    if (hasForce) {
      let top = 1;
      for (const p of points) if ((p.p ?? 0) > top) top = p.p!;
      const max = fMax && fMax > 0 ? fMax : top;
      for (const p of points) if (p.p !== undefined) p.p = Math.min(1, Math.max(0, p.p / max));
    }
    const transparency = brush?.transparency ?? 0;
    const highlighter = Boolean(brush?.maskPen) || transparency > 0;
    const opacity = transparency > 0 ? 1 - transparency / 255 : brush?.maskPen ? 0.4 : 1;
    return {
      points,
      width,
      color: brush?.color ?? "#000000",
      opacity: Math.max(0.05, opacity),
      highlighter,
      pressure: hasForce && !brush?.ignorePressure && !highlighter,
    };
  }
}

function hashStrokes(strokes: InkStroke[]): string {
  const h = createHash("sha256");
  for (const s of strokes) {
    h.update(`${s.color}|${s.width.toFixed(2)}|`);
    for (const p of s.points) h.update(`${p.x.toFixed(1)},${p.y.toFixed(1)};`);
    h.update("\n");
  }
  return h.digest("hex").slice(0, 32);
}

/** Bounds of the stroke centrelines padded by half the pen width, or undefined when empty. */
export function strokeBounds(strokes: InkStroke[]): InkBox | undefined {
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  for (const s of strokes) {
    const pad = s.width / 2;
    for (const p of s.points) {
      left = Math.min(left, p.x - pad);
      top = Math.min(top, p.y - pad);
      right = Math.max(right, p.x + pad);
      bottom = Math.max(bottom, p.y + pad);
    }
  }
  return left === Infinity ? undefined : { left, top, right, bottom };
}
