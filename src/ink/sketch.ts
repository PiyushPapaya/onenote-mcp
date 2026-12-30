// Sketches as pen strokes: function graphs, phasor diagrams and circuits. Labels are LaTeX, written by hand.
import { mathBox } from "./handwriting-math.js";
import { type Box, Pen, place, type XY } from "./pen.js";
import { compile } from "./expression.js";

export interface SketchPart { color: string; strokes: XY[][] }
export interface SketchBox { x: number; y: number; width: number; height: number }

export const SKETCH_HELP = `spec is JSON; labels are LaTeX without $, colors #rrggbb. One of:
plot: {"functions":["sin(x)",{"f":"x^2/4","label":"f","color":"#c00000","dashed":true}],"x":[-6,6],"y":[-2,2],"x_label":"x","y_label":"y","points":[{"x":1,"y":2,"label":"P"}]}
  y is optional. Known: + - * / ^, sin cos tan asin acos atan sinh cosh tanh exp ln log sqrt abs sign floor, pi, e; the variable is x or t.
phasors: {"phasors":[{"label":"U","r":5,"deg":0},{"label":"I","r":3,"deg":-40,"color":"#c00000"},{"label":"U_L","r":2,"deg":90,"from":"U"}]}
  from sets the start to the tip of an earlier phasor. Give all phasors of one drawing in comparable lengths.
circuit: {"parts":[{"type":"V","from":[0,2],"to":[0,0],"label":"U_0"},{"type":"wire","from":[0,2],"to":[1,2]},{"type":"R","from":[1,2],"to":[3,2],"label":"R_1","u":"U_1","i":"I"},{"type":"C","from":[3,2],"to":[3,0]},{"type":"wire","from":[0,0],"to":[3,0]},{"type":"ground","from":[0,0]}]}
  Grid units, y grows upwards. type: wire R C L V I Z D switch lamp fuse motor (from, to), ground node terminal (from only). u: voltage arrow, i: current arrow, both in the direction from -> to.
  Parts need a length of 1.5 to 2 units; draw every connection as a wire. Crossing wires connect only at a node.`;

const INK = "#000000";
const COLORS = ["#1f4e9e", "#c00000", "#2e7d32", "#7b3fa0", "#b35c00"];
const num = (v: unknown, what: string): number => {
  if (typeof v !== "number" || !Number.isFinite(v)) throw new Error(`${what} must be a number.`);
  return v;
};
const pair = (v: unknown, what: string): XY => {
  if (!Array.isArray(v) || v.length !== 2) throw new Error(`${what} must be [number, number].`);
  return [num(v[0], what), num(v[1], what)];
};
const list = (v: unknown, what: string, max: number): any[] => {
  if (!Array.isArray(v) || !v.length || v.length > max) throw new Error(`${what} must be a list of 1 to ${max} entries.`);
  return v;
};
const hex = (v: unknown, fallback: string): string => {
  if (v === undefined) return fallback;
  if (typeof v !== "string" || !/^#[0-9a-f]{6}$/i.test(v)) throw new Error("color must be #rrggbb.");
  return v;
};

/** Collects strokes by color. */
class Paper {
  readonly parts = new Map<string, XY[][]>();
  constructor(readonly pen: Pen, readonly size: number) {}

  add(color: string, ...strokes: XY[][]): void {
    const all = this.parts.get(color) ?? [];
    all.push(...strokes.filter((s) => s.length > 1));
    this.parts.set(color, all);
  }

  /** A line drawn by hand: its middle is off by a hair. */
  line(color: string, a: XY, b: XY): void {
    const mid = this.pen.wobble([(a[0] + b[0]) / 2, (a[1] + b[1]) / 2], Math.min(0.5, Math.hypot(b[0] - a[0], b[1] - a[1]) / 80));
    this.add(color, [a, mid, b]);
  }

  arrow(color: string, a: XY, b: XY, head = 7): void {
    this.line(color, a, b);
    const w = Math.atan2(b[1] - a[1], b[0] - a[0]);
    const end = (d: number): XY => [b[0] - head * Math.cos(w + d), b[1] - head * Math.sin(w + d)];
    this.add(color, [end(0.42), b, end(-0.42)]);
  }

  circle(color: string, c: XY, r: number): void {
    this.add(color, Array.from({ length: 33 }, (_, i): XY => [c[0] + r * Math.cos((i / 32) * 2 * Math.PI), c[1] + r * Math.sin((i / 32) * 2 * Math.PI)]));
  }

  dot(color: string, c: XY, r = 1.8): void {
    this.circle(color, c, r);
    this.circle(color, c, r * 0.4);
  }

  /** A label whose box touches `p` from the direction (dx, dy): -1 left/above, 0 centred, 1 right/below. */
  label(color: string, tex: unknown, p: XY, dx: number, dy: number, size = this.size): void {
    if (tex === undefined || tex === "") return;
    const b: Box = mathBox(String(tex), this.pen, size);
    const x = p[0] + ((dx - 1) / 2) * b.width;
    const y = p[1] + ((dy - 1) / 2) * (b.up + b.down) + b.up;
    this.add(color, ...place(b, x, y).strokes);
  }
}

const dashed = (s: XY[], on = 6, off = 4): XY[][] => {
  const out: XY[][] = [];
  let cur: XY[] = [s[0]];
  let left = on;
  let pen = true;
  for (let i = 1; i < s.length; i++) {
    let [a, b] = [s[i - 1], s[i]];
    let d = Math.hypot(b[0] - a[0], b[1] - a[1]);
    while (d > left) {
      const t = left / d;
      const m: XY = [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t];
      if (pen) out.push([...cur, m]);
      cur = [m];
      pen = !pen;
      d -= left;
      left = pen ? on : off;
      a = m;
    }
    left -= d;
    if (pen) cur.push(b);
  }
  if (pen && cur.length > 1) out.push(cur);
  return out;
};

export function sketch(spec: any, box: SketchBox, fontSize = 13): SketchPart[] {
  const paper = new Paper(new Pen("print", JSON.stringify(spec), fontSize), fontSize);
  if (spec?.functions) plot(spec, box, paper);
  else if (spec?.phasors) phasors(spec, box, paper);
  else if (spec?.parts) circuit(spec, box, paper);
  else throw new Error(`Give functions, phasors or parts.\n${SKETCH_HELP}`);
  return [...paper.parts].map(([color, strokes]) => ({ color, strokes })).filter((p) => p.strokes.length);
}

/** 1, 2 or 5 times a power of ten, for about `n` ticks. */
function tickStep(span: number, n: number): number {
  const raw = span / n;
  const p = 10 ** Math.floor(Math.log10(raw));
  return p * (raw / p < 1.5 ? 1 : raw / p < 3.5 ? 2 : raw / p < 7.5 ? 5 : 10);
}

function plot(spec: any, box: SketchBox, paper: Paper): void {
  const fns = list(spec.functions, "functions", 8).map((f: any, i: number) => {
    const o = typeof f === "string" ? { f } : f;
    return { f: compile(String(o?.f ?? "")), label: o.label, dashed: o.dashed === true, color: hex(o.color, COLORS[i % COLORS.length]) };
  });
  const [x0, x1] = pair(spec.x ?? [-5, 5], "x");
  if (x1 <= x0) throw new Error("x must be [from, to] with from < to.");
  const n = Math.max(100, Math.round(box.width));
  const xs = Array.from({ length: n + 1 }, (_, i) => x0 + ((x1 - x0) * i) / n);
  const points = spec.points === undefined ? [] : list(spec.points, "points", 50).map((p: any) => ({ x: num(p?.x, "point x"), y: num(p?.y, "point y"), label: p.label }));
  let y0: number;
  let y1: number;
  if (spec.y !== undefined) [y0, y1] = pair(spec.y, "y");
  else {
    // Poles would flatten everything else: the outer 3 % of the values do not count.
    const v = fns.flatMap((f) => xs.map(f.f)).filter(Number.isFinite).sort((a, b) => a - b);
    if (!v.length) throw new Error("The functions have no values in this x range.");
    const cut = Math.floor(v.length * 0.03);
    const wild = v[v.length - 1] - v[0] > 4 * (v[v.length - 1 - cut] - v[cut]);
    y0 = Math.min(0, wild ? v[cut] : v[0], ...points.map((p) => p.y));
    y1 = Math.max(0, wild ? v[v.length - 1 - cut] : v[v.length - 1], ...points.map((p) => p.y));
    if (y0 === y1) y1 = y0 + 1;
    const pad = (y1 - y0) * 0.08;
    if (y0 < 0) y0 -= pad;
    y1 += pad;
  }
  if (y1 <= y0) throw new Error("y must be [from, to] with from < to.");
  const X = (x: number) => box.x + ((x - x0) / (x1 - x0)) * box.width;
  const Y = (y: number) => box.y + box.height - ((y - y0) / (y1 - y0)) * box.height;
  const ax = Math.min(Math.max(0, x0), x1);
  const ay = Math.min(Math.max(0, y0), y1);

  paper.arrow(INK, [box.x - 4, Y(ay)], [box.x + box.width + 10, Y(ay)]);
  paper.arrow(INK, [X(ax), box.y + box.height + 4], [X(ax), box.y - 10]);
  paper.label(INK, spec.x_label ?? "x", [box.x + box.width + 12, Y(ay) + 3], 1, 1);
  paper.label(INK, spec.y_label ?? "y", [X(ax) + 6, box.y - 12], 1, 0);
  const small = paper.size * 0.75;
  const text = (v: number) => String(Number(v.toPrecision(6)));
  const sx = tickStep(x1 - x0, Math.min(10, box.width / 35));
  for (let k = Math.ceil(x0 / sx); k * sx <= x1; k++) {
    if (Math.abs(k * sx - ax) < sx / 2) continue;
    paper.line(INK, [X(k * sx), Y(ay) - 2.5], [X(k * sx), Y(ay) + 2.5]);
    paper.label(INK, text(k * sx), [X(k * sx), Y(ay) + 5], 0, 1, small);
  }
  const sy = tickStep(y1 - y0, Math.min(8, box.height / 25));
  for (let k = Math.ceil(y0 / sy); k * sy <= y1; k++) {
    if (Math.abs(k * sy - ay) < sy / 2) continue;
    paper.line(INK, [X(ax) - 2.5, Y(k * sy)], [X(ax) + 2.5, Y(k * sy)]);
    paper.label(INK, text(k * sy), [X(ax) - 5, Y(k * sy)], -1, 0, small);
  }

  for (const f of fns) {
    let run: XY[] = [];
    const runs = [run];
    let last: number | undefined;
    /** Where the curve crosses the edge of the picture between the previous x and this one. */
    const edge = (a: number, b: number, x: number): XY => {
      const limit = Math.max(a, b) > y1 ? y1 : y0;
      return [X(x - ((x1 - x0) / n) * ((b - limit) / (b - a))), Y(limit)];
    };
    for (const x of xs) {
      const y = f.f(x);
      const inside = Number.isFinite(y) && y >= y0 && y <= y1;
      // A pole jumps from one side of the picture to the other.
      const jump = last !== undefined && Math.abs(y - last) > (y1 - y0) * 0.6;
      if (inside && !jump) {
        // Up to the edge of the picture where the curve comes in.
        if (!run.length && last !== undefined && Number.isFinite(last) && (last < y0 || last > y1)) run.push(edge(last, y, x));
        run.push([X(x), Y(y)]);
      } else {
        if (run.length && Number.isFinite(y) && !inside && !jump) run.push(edge(last!, y, x));
        runs.push((run = inside ? [[X(x), Y(y)]] : []));
      }
      last = Number.isFinite(y) ? y : undefined;
    }
    const drawn = runs.filter((r) => r.length > 1);
    paper.add(f.color, ...(f.dashed ? drawn.flatMap((r) => dashed(r)) : drawn));
    const end = drawn[drawn.length - 1]?.at(-1);
    if (end) paper.label(f.color, f.label, [end[0] + 4, end[1] - 4], end[0] > box.x + box.width - 20 ? -1 : 1, -1);
  }
  for (const p of points) {
    paper.dot(INK, [X(p.x), Y(p.y)]);
    paper.label(INK, p.label, [X(p.x) + 4, Y(p.y) - 4], 1, -1);
  }
}

function phasors(spec: any, box: SketchBox, paper: Paper): void {
  const tips = new Map<string, XY>();
  const all = list(spec.phasors, "phasors", 30).map((p: any, i: number) => {
    const w = (num(p?.deg, "deg") * Math.PI) / 180;
    const r = num(p.r, "r");
    const start: XY | undefined = p.from === undefined ? [0, 0] : tips.get(String(p.from));
    if (!start) throw new Error(`from: no earlier phasor with the label ${p.from}.`);
    const tip: XY = [start[0] + r * Math.cos(w), start[1] + r * Math.sin(w)];
    if (p.label !== undefined) tips.set(String(p.label), tip);
    return { start, tip, chained: p.from !== undefined, label: p.label, color: hex(p.color, COLORS[i % COLORS.length]) };
  });
  const xs = [0, ...all.map((p) => p.tip[0])];
  const ys = [0, ...all.map((p) => p.tip[1])];
  const [x0, x1, y0, y1] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
  // Room for the labels at the tips.
  const pad = paper.size * 1.8;
  const k = Math.min((box.width - 2 * pad) / (x1 - x0 || 1e-9), (box.height - 2 * pad) / (y1 - y0 || 1e-9));
  if (!(k > 0) || !Number.isFinite(k)) throw new Error("The phasors have no length, or the box is too small.");
  const at = (p: XY): XY => [box.x + pad + (p[0] - x0) * k, box.y + pad + (y1 - p[1]) * k];
  for (const s of dashed([at([x0, 0]), at([x1, 0])], 4, 4)) paper.add("#808080", s);
  paper.dot(INK, at([0, 0]), 1.5);
  for (const p of all) {
    const [a, b] = [at(p.start), at(p.tip)];
    paper.arrow(p.color, a, b, 8);
    const w = Math.atan2(b[1] - a[1], b[0] - a[0]);
    // A chained phasor often ends where another one does: its label stands beside its middle.
    if (p.chained) {
      const side: XY = Math.abs(Math.cos(w)) < 0.7 ? [1, 0] : [0, -1];
      paper.label(p.color, p.label, [(a[0] + b[0]) / 2 + side[0] * 6, (a[1] + b[1]) / 2 + side[1] * 6], side[0], side[1]);
    } else paper.label(p.color, p.label, [b[0] + 5 * Math.cos(w), b[1] + 5 * Math.sin(w)], Math.round(Math.cos(w) * 1.3), Math.round(Math.sin(w) * 1.3));
  }
}

const TWO_ENDS = ["wire", "R", "C", "L", "V", "I", "Z", "D", "switch", "lamp", "fuse", "motor"];
const ONE_END = ["ground", "node", "terminal"];

function circuit(spec: any, box: SketchBox, paper: Paper): void {
  const parts = list(spec.parts, "parts", 200).map((p: any) => {
    if (!TWO_ENDS.includes(p?.type) && !ONE_END.includes(p?.type)) throw new Error(`type must be one of ${[...TWO_ENDS, ...ONE_END].join(", ")}.`);
    const from = pair(p.from, "from");
    const to = TWO_ENDS.includes(p.type) ? pair(p.to, "to") : from;
    if (TWO_ENDS.includes(p.type) && from[0] === to[0] && from[1] === to[1]) throw new Error(`${p.type}: from and to are the same point.`);
    return { ...p, from, to, color: hex(p.color, INK) };
  });
  const xs = parts.flatMap((p) => [p.from[0], p.to[0]]);
  const ys = parts.flatMap((p) => [p.from[1], p.to[1]]);
  const [x0, x1, y0, y1] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
  const pad = paper.size * 2.4;
  const u = Math.min((box.width - 2 * pad) / (x1 - x0 || 1), (box.height - 2 * pad) / (y1 - y0 || 1), 60);
  if (u < 14) throw new Error("The box is too small for this circuit: give more width and height.");
  const at = (p: XY): XY => [box.x + pad + (p[0] - x0) * u, box.y + pad + (y1 - p[1]) * u];
  // Half length and half height of a symbol.
  const h = Math.min(18, u * 0.45);
  const w = h * 0.42;

  for (const p of parts) {
    const c = p.color;
    const [a, b] = [at(p.from), at(p.to)];
    if (p.type === "node") paper.dot(c, a);
    else if (p.type === "terminal") paper.circle(c, a, 2.4);
    else if (p.type === "ground") {
      paper.line(c, a, [a[0], a[1] + 8]);
      [8, 5, 2].forEach((r, i) => paper.line(c, [a[0] - r, a[1] + 8 + i * 3], [a[0] + r, a[1] + 8 + i * 3]));
    }
    if (ONE_END.includes(p.type)) {
      paper.label(c, p.label, p.type === "ground" ? [a[0] + 11, a[1] + 10] : [a[0], a[1] - 5], p.type === "ground" ? 1 : 0, p.type === "ground" ? 0 : -1);
      continue;
    }

    const len = Math.hypot(b[0] - a[0], b[1] - a[1]);
    const d: XY = [(b[0] - a[0]) / len, (b[1] - a[1]) / len];
    // The side for labels: above a horizontal part, right of a vertical one.
    let s: XY = [d[1], -d[0]];
    if (s[1] > 1e-6 || (Math.abs(s[1]) <= 1e-6 && s[0] < 0)) s = [-s[0], -s[1]];
    const mid: XY = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
    /** along the part, and across it towards the label side; from the middle. */
    const q = (t: number, v: number): XY => [mid[0] + d[0] * t + s[0] * v, mid[1] + d[1] * t + s[1] * v];
    const round = ["V", "I", "lamp", "motor"].includes(p.type);
    const half = p.type === "wire" ? 0 : p.type === "C" ? 3 : round ? h * 0.75 : p.type === "D" ? w * 1.2 : h;
    if (half * 2 > len) throw new Error(`${p.type} at [${p.from}] is too short for its symbol: use a length of 1.5 to 2 units.`);
    const ends = () => (paper.line(c, a, q(-half, 0)), paper.line(c, q(half, 0), b));
    switch (p.type) {
      case "wire":
        paper.line(c, a, b);
        break;
      case "R":
      case "Z":
      case "fuse":
        if (p.type === "fuse") paper.line(c, a, b);
        else ends();
        paper.add(c, [q(-h, -w), q(h, -w), q(h, w), q(-h, w), q(-h, -w)]);
        break;
      case "C":
        ends();
        for (const t of [-3, 3]) paper.line(c, q(t, -h * 0.7), q(t, h * 0.7));
        break;
      case "L": {
        ends();
        const r = h / 4;
        const arc: XY[] = [];
        for (let k = 0; k < 4; k++) for (let i = 0; i <= 10; i++) arc.push(q(-h + r + 2 * r * k - r * Math.cos((i / 10) * Math.PI), r * 1.3 * Math.sin((i / 10) * Math.PI)));
        paper.add(c, arc);
        break;
      }
      case "V":
        // Ideal voltage source: the wire goes through the circle; current source: a bar across it.
        paper.line(c, a, b);
        paper.circle(c, mid, half);
        break;
      case "I":
        ends();
        paper.circle(c, mid, half);
        paper.line(c, q(0, -half), q(0, half));
        break;
      case "motor": {
        ends();
        paper.circle(c, mid, half);
        // Keep the M upright even on vertical or reversed leads.
        const [x, y] = mid, r = half * 0.48;
        paper.add(c, [[x - r, y + r], [x - r, y - r], [x, y], [x + r, y - r], [x + r, y + r]]);
        break;
      }
      case "lamp":
        ends();
        paper.circle(c, mid, half);
        for (const k of [-1, 1]) paper.line(c, q(-half * 0.7, -half * 0.7 * k), q(half * 0.7, half * 0.7 * k));
        break;
      case "D":
        ends();
        paper.add(c, [q(-half, -w), q(-half, w), q(half, 0), q(-half, -w)]);
        paper.line(c, q(half, -w), q(half, w));
        break;
      case "switch":
        ends();
        paper.line(c, q(-h, 0), q(h * 0.9, h * 0.75));
        paper.dot(c, q(-h, 0), 1.4);
        paper.dot(c, q(h, 0), 1.4);
        break;
    }
    const top = p.type === "wire" ? 0 : round ? half : p.type === "C" ? h * 0.7 : p.type === "switch" ? h * 0.8 : w;
    const [lx, ly] = [Math.round(s[0]), Math.round(s[1])];
    paper.label(c, p.label, q(0, top + 4), lx, ly);
    // Voltage arrow on the other side of the part, current arrow on the wire before it.
    if (p.u !== undefined) {
      const v = -(top + 6);
      paper.arrow("#1f4e9e", q(-h, v), q(h, v), 6);
      paper.label("#1f4e9e", p.u, q(0, v - 3), -lx, -ly);
    }
    if (p.i !== undefined) {
      const t = -(half + len / 2) / 2;
      const head = q(t + 3, 0);
      const e = (k: number): XY => [head[0] - d[0] * 6 + s[0] * 2.8 * k, head[1] - d[1] * 6 + s[1] * 2.8 * k];
      paper.add("#c00000", [e(1), head, e(-1), e(1)]);
      paper.label("#c00000", p.i, q(t, 5), lx, ly);
    }
  }
}
