// A small formula reader for plots: numbers, one variable (x or t), + - * / ^, functions and implicit products (2x, 3sin(x)).
const FUNCTIONS: Record<string, (v: number) => number> = {
  sin: Math.sin, cos: Math.cos, tan: Math.tan, asin: Math.asin, acos: Math.acos, atan: Math.atan, sinh: Math.sinh, cosh: Math.cosh, tanh: Math.tanh,
  exp: Math.exp, ln: Math.log, log: Math.log10, sqrt: Math.sqrt, abs: Math.abs, sign: Math.sign, floor: Math.floor,
};
const CONSTANTS: Record<string, number> = { pi: Math.PI, e: Math.E };
type Fn = (x: number) => number;

export function compile(source: string): Fn {
  const names = [...Object.keys(FUNCTIONS), ...Object.keys(CONSTANTS), "x", "t"].sort((a, b) => b.length - a.length).join("|");
  const tokens = source.replace(/\*\*/g, "^").replace(/π/g, "pi").match(new RegExp(`\\d+(?:\\.\\d+)?|\\.\\d+|${names}|[-+*/^()]|\\S`, "g")) ?? [];
  let i = 0;
  const fail = (): never => {
    throw new Error(`Cannot read the function "${source}"${tokens[i] ? ` at "${tokens[i]}"` : ": it ends too early"}.`);
  };
  const sum = (): Fn => {
    let a = product();
    while (tokens[i] === "+" || tokens[i] === "-") {
      const [op, l, r] = [tokens[i++], a, product()];
      a = op === "+" ? (x) => l(x) + r(x) : (x) => l(x) - r(x);
    }
    return a;
  };
  const product = (): Fn => {
    let a = signed();
    for (;;) {
      const op = tokens[i];
      if (op === "*" || op === "/") i++;
      // No sign between two factors: 2x, (x+1)(x-1).
      else if (op === undefined || /^[-+)^]$/.test(op)) return a;
      const [l, r] = [a, signed()];
      a = op === "/" ? (x) => l(x) / r(x) : (x) => l(x) * r(x);
    }
  };
  const signed = (): Fn => {
    if (tokens[i] === "-") {
      i++;
      const v = signed();
      return (x) => -v(x);
    }
    if (tokens[i] === "+") i++;
    return power();
  };
  const power = (): Fn => {
    const base = atom();
    if (tokens[i] !== "^") return base;
    i++;
    const exponent = signed();
    return (x) => base(x) ** exponent(x);
  };
  const atom = (): Fn => {
    const t = tokens[i];
    if (t === undefined) return fail();
    if (t === "(") {
      i++;
      const v = sum();
      if (tokens[i] !== ")") fail();
      i++;
      return v;
    }
    if (/^[\d.]/.test(t) && Number.isFinite(Number(t))) return i++, () => Number(t);
    if (t === "x" || t === "t") return i++, (x) => x;
    if (Object.hasOwn(CONSTANTS, t)) return i++, () => CONSTANTS[t];
    if (Object.hasOwn(FUNCTIONS, t)) {
      i++;
      if (tokens[i] !== "(") fail();
      const v = atom();
      return (x) => FUNCTIONS[t](v(x));
    }
    return fail();
  };
  const f = sum();
  if (i < tokens.length) fail();
  return f;
}
