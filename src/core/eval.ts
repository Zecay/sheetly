// Formula evaluator: AST -> value. Ranges are lazy RangeVal objects.
import { MAX_COLS, MAX_ROWS, cellKey } from './addr';
import type { Node, SRef } from './parser';
import { readDate, readNumber } from './typed';
import { E, FErr, Value, compareText, isErr } from './values';

export interface CellLike {
  v: Value;
}
export interface SheetLike {
  id: number;
  name: string;
  cells: Map<number, CellLike>;
  maxRow: number; // upper bound of used rows (0-based)
  maxCol: number;
}
export interface NameDef {
  name: string;
  refers: string; // formula text, no "="
  scope?: number; // sheet id for a sheet-scoped name; undefined = workbook scope
  hidden?: boolean; // kept from a file, not listed
}
export interface WbLike {
  sheetByName(name: string): SheetLike | undefined;
  getName(name: string, sheet?: { id: number }): NameDef | undefined;
  nameAst(def: NameDef): Node | null;
  /** The cells a table reference stands for, or null when there is no such table. */
  tableNode?(ref: SRef, sheet: { id: number }, r: number, c: number): Node | null;
  /** Size of the array spilled from a cell, if any. */
  spillSize?(sheet: SheetLike, r: number, c: number): { rows: number; cols: number } | undefined;
}

export interface RangeVal {
  k: 'rng';
  sheet: SheetLike;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}
export interface ArrVal {
  k: 'arr';
  rows: Value[][];
  areas?: RangeVal[]; // a union such as (A1:A2,D1:D2); rows then lists its filled cells
}
export type Arg = Value | RangeVal | ArrVal;

export interface Ctx {
  wb: WbLike;
  sheet: SheetLike;
  row: number;
  col: number;
  vars?: Map<string, Arg>; // names bound by LET
  single?: boolean; // inside @( ): a range means the cell in this row or column
}

export function isRange(a: Arg): a is RangeVal {
  return typeof a === 'object' && a !== null && (a as RangeVal).k === 'rng';
}
export function isArr(a: Arg): a is ArrVal {
  return typeof a === 'object' && a !== null && (a as ArrVal).k === 'arr';
}

export function getCellValue(sheet: SheetLike, r: number, c: number): Value {
  const cell = sheet.cells.get(cellKey(r, c));
  return cell ? cell.v : null;
}

/** The operators between references: A1:INDEX(...), A1:B5 B2:C9 and (A1:A2,D1:D2). */
export const REF_OPS = new Set(['_RANGE', '_ISECT', '_UNION']);

export function rangeDims(r: RangeVal): { rows: number; cols: number } {
  return { rows: r.r2 - r.r1 + 1, cols: r.c2 - r.c1 + 1 };
}

/** Clamp a range to the sheet's used extent (for iterating whole-column refs). */
export function clampRange(r: RangeVal): RangeVal {
  const r2 = Math.min(r.r2, Math.max(r.r1, r.sheet.maxRow));
  const c2 = Math.min(r.c2, Math.max(r.c1, r.sheet.maxCol));
  return r2 === r.r2 && c2 === r.c2 ? r : { ...r, r2, c2 };
}

/** Visit existing (non-empty) cells of a range. */
export function forEachCell(r: RangeVal, cb: (v: Value, row: number, col: number) => void): void {
  const area = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);
  if (area <= r.sheet.cells.size || area <= 64) {
    for (let row = r.r1; row <= r.r2; row++)
      for (let col = r.c1; col <= r.c2; col++) {
        const cell = r.sheet.cells.get(cellKey(row, col));
        if (cell && cell.v !== null) cb(cell.v, row, col);
      }
  } else {
    // clamped dense walk is cheaper than scanning every cell when the range is mostly outside the data
    const cr = clampRange(r);
    const carea = (cr.r2 - cr.r1 + 1) * (cr.c2 - cr.c1 + 1);
    if (carea <= r.sheet.cells.size) {
      for (let row = cr.r1; row <= cr.r2; row++)
        for (let col = cr.c1; col <= cr.c2; col++) {
          const cell = r.sheet.cells.get(cellKey(row, col));
          if (cell && cell.v !== null) cb(cell.v, row, col);
        }
    } else {
      const found: [number, number, Value][] = [];
      for (const [k, cell] of r.sheet.cells) {
        if (cell.v === null) continue;
        const row = Math.floor(k / MAX_COLS);
        const col = k % MAX_COLS;
        if (row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) found.push([row, col, cell.v]);
      }
      found.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      for (const [row, col, v] of found) cb(v, row, col);
    }
  }
}

/** Dense 2-D values of an arg (clamped to used extent for ranges). */
export function toMatrix(a: Arg): Value[][] {
  if (isArr(a)) return a.rows;
  if (isRange(a)) {
    const cr = clampRange(a);
    const out: Value[][] = [];
    for (let r = cr.r1; r <= cr.r2; r++) {
      const row: Value[] = [];
      for (let c = cr.c1; c <= cr.c2; c++) row.push(getCellValue(cr.sheet, r, c));
      out.push(row);
    }
    return out;
  }
  return [[a]];
}

// ---------------- coercion ----------------

export const parseNumberText = (s: string): number | null => readNumber(s)?.v ?? null;
/** Parse date/time text to a serial, or null. */
export const parseDateText = (s: string): number | null => readDate(s)?.v ?? null;

export function toNum(v: Value): number | FErr {
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (v instanceof FErr) return v;
  const n = parseNumberText(v);
  if (n !== null) return n;
  const d = parseDateText(v);
  if (d !== null) return d;
  return E.VALUE;
}

export function toStr(v: Value): string | FErr {
  if (v === null) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numToStr(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return v;
}

export function numToStr(n: number): string {
  if (!Number.isFinite(n) || (Number.isInteger(n) && Math.abs(n) < 1e15)) return String(n);
  const [m, exp] = parseFloat(n.toPrecision(15)).toExponential().split('e');
  const e = Number(exp);
  const sign = m[0] === '-' ? '-' : '';
  const digits = m.replace(/[-.]/g, '');
  const plain = e < 0 ? '0.' + '0'.repeat(-e - 1) + digits : digits.length <= e + 1 ? digits.padEnd(e + 1, '0') : digits.slice(0, e + 1) + '.' + digits.slice(e + 1);
  if (plain.length <= 20) return sign + plain; // Excel writes up to 20 characters before it uses E
  return `${m}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
}

export function toBool(v: Value): boolean | FErr {
  if (v === null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v instanceof FErr) return v;
  const u = v.toUpperCase();
  if (u === 'TRUE') return true;
  if (u === 'FALSE') return false;
  return E.VALUE;
}

/** Implicit intersection: turn a range/array arg into one scalar value. */
export function scalar(a: Arg, ctx: Ctx): Value {
  if (isRange(a)) {
    if (a.r1 === a.r2 && a.c1 === a.c2) return getCellValue(a.sheet, a.r1, a.c1);
    if (a.c1 === a.c2 && ctx.row >= a.r1 && ctx.row <= a.r2) return getCellValue(a.sheet, ctx.row, a.c1);
    if (a.r1 === a.r2 && ctx.col >= a.c1 && ctx.col <= a.c2) return getCellValue(a.sheet, a.r1, ctx.col);
    return E.VALUE;
  }
  if (isArr(a)) return a.rows.length ? a.rows[0][0] ?? null : null;
  return a;
}

// ---------------- comparison ----------------

function typeRank(v: Value): number {
  if (v === null) return 0;
  if (typeof v === 'number') return 1;
  if (typeof v === 'string') return 2;
  return 3; // boolean
}

/** Excel comparison: returns negative/0/positive. Empty compares as 0 or "". */
export function compareValues(a: Value, b: Value): number {
  if (a === null && b === null) return 0;
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'number') {
    const y = b as number;
    if (a === y) return 0;
    // Excel compares 15 digits, so 1.1*3 = 3.3
    if (Math.abs(a - y) < Math.abs(a) * 1e-14 && a.toPrecision(15) === y.toPrecision(15)) return 0;
    return a < y ? -1 : 1;
  }
  if (typeof a === 'string') {
    return compareText(a, b as string);
  }
  return (a === b ? 0 : a ? 1 : -1);
}

// ---------------- evaluation ----------------

export type FuncImpl = (args: Arg[], ctx: Ctx) => Arg;
export type LazyImpl = (args: Node[], ctx: Ctx, ev: (n: Node) => Arg) => Arg;

export interface FuncDef {
  name: string;
  min: number;
  max: number; // Infinity allowed
  sig: string; // e.g. "number1, [number2], ..."
  desc: string;
  fn?: FuncImpl;
  lazy?: LazyImpl;
  volatile?: boolean;
  noScalar?: boolean; // arguments are passed through as ranges/arrays
  /** Arguments that take one value; given a range or array there, the function runs once per element. */
  lift?: 'all' | number[];
  /** As above, but only for arrays: a range there is #VALUE!. */
  liftArrays?: boolean;
  /** Reads cells its formula text does not mention (INDIRECT, OFFSET). */
  dynamic?: boolean;
  /** Returns an array that spills. */
  array?: boolean;
}

export type FuncTable = Map<string, FuncDef>;
export const FUNCS: FuncTable = new Map();

function resolveSheet(ctx: Ctx, name?: string): SheetLike | undefined {
  if (name === undefined) return ctx.sheet;
  return ctx.wb.sheetByName(name);
}

export function evalNode(n: Node, ctx: Ctx, depth = 0): Arg {
  if (depth > 1000) return E.VALUE;
  switch (n.k) {
    case 'num':
    case 'str':
    case 'bool':
      return n.v;
    case 'err':
      return n.v;
    case 'missing':
      return null;
    case 'array':
      return { k: 'arr', rows: n.rows };
    case 'ref': {
      const sh = resolveSheet(ctx, n.sheet);
      if (!sh) return E.REF;
      return getCellValue(sh, n.a.r, n.a.c);
    }
    case 'range': {
      const sh = resolveSheet(ctx, n.sheet);
      if (!sh) return E.REF;
      return {
        k: 'rng',
        sheet: sh,
        r1: Math.min(n.a.r, n.b.r),
        c1: Math.min(n.a.c, n.b.c),
        r2: Math.max(n.a.r, n.b.r),
        c2: Math.max(n.a.c, n.b.c),
      };
    }
    case 'name': {
      const bound = ctx.vars?.get(n.name.toLowerCase());
      if (bound !== undefined) return bound;
      const def = ctx.wb.getName(n.name, ctx.sheet);
      if (!def) {
        const t = ctx.wb.tableNode?.({ table: n.name, items: [] }, ctx.sheet, ctx.row, ctx.col);
        return t ? evalNode(t, ctx, depth + 1) : E.NAME;
      }
      const ast = ctx.wb.nameAst(def);
      if (!ast) return E.NAME;
      return evalNode(ast, ctx, depth + 1);
    }
    case 'sref': {
      const t = ctx.wb.tableNode?.(n.ref, ctx.sheet, ctx.row, ctx.col);
      return t ? evalNode(t, ctx, depth + 1) : E.REF;
    }
    case 'un': {
      const x = evalNode(n.x, ctx, depth + 1);
      if (n.op === '+') return x;
      return mapUnary(x, ctx, (v) => {
        const nn = toNum(v);
        return nn instanceof FErr ? nn : -nn;
      });
    }
    case 'pct': {
      const x = evalNode(n.x, ctx, depth + 1);
      return mapUnary(x, ctx, (v) => {
        const nn = toNum(v);
        return nn instanceof FErr ? nn : nn / 100;
      });
    }
    case 'bin': {
      // walk the left spine iteratively so long chains (1+1+1+...) don't cost depth
      const spine: Extract<Node, { k: 'bin' }>[] = [];
      let cur: Node = n;
      while (cur.k === 'bin') {
        spine.push(cur);
        cur = cur.l;
      }
      let acc = evalNode(cur, ctx, depth + 1);
      for (let i = spine.length - 1; i >= 0; i--) {
        const b = spine[i];
        let right = evalNode(b.r, ctx, depth + 1);
        if (ctx.single) {
          acc = scalar(acc, ctx);
          right = scalar(right, ctx);
        }
        acc = binary(b.op, acc, right, ctx);
      }
      return acc;
    }
    case 'call': {
      const def = FUNCS.get(n.name);
      if (!def) return E.NAME;
      if (n.args.length < def.min || n.args.length > def.max) return E.VALUE;
      if (n.name === 'SINGLE') return scalar(evalNode(n.args[0], { ...ctx, single: true }, depth + 1), ctx);
      const single = ctx.single;
      if (single && !def.lift) ctx = { ...ctx, single: false };
      if (def.lazy) return def.lazy(n.args, ctx, (x) => evalArg(x, ctx, depth + 1));
      const args = n.args.map((a) => evalArg(a, ctx, depth + 1));
      return (def.lift && !single ? liftCall(def, args, ctx) : null) ?? def.fn!(args, ctx);
    }
  }
}

/** Evaluate a function argument: a single cell stays a reference, because functions treat A1 and its value differently. */
export function evalArg(n: Node, ctx: Ctx, depth = 0): Arg {
  let ref: Node | null = n;
  if (n.k === 'name' && !ctx.vars?.has(n.name.toLowerCase())) {
    const def = ctx.wb.getName(n.name, ctx.sheet);
    ref = def ? ctx.wb.nameAst(def) : null;
  }
  if (ref?.k === 'sref') ref = ctx.wb.tableNode?.(ref.ref, ctx.sheet, ctx.row, ctx.col) ?? null;
  if (ref?.k === 'ref') {
    const sh = resolveSheet(ctx, ref.sheet);
    if (!sh) return E.REF;
    return { k: 'rng', sheet: sh, r1: ref.a.r, c1: ref.a.c, r2: ref.a.r, c2: ref.a.c };
  }
  return evalNode(n, ctx, depth);
}

const MAX_ARRAY = 1_000_000; // cells a result may fill
const MAX_WORK = 4_000_000; // cells an array inside a formula may have
const MAX_SHAPE = 32_000_000; // the same when nearly all of its rows are one shared empty row
const isWhole = (r: RangeVal) => (r.r1 === 0 && r.r2 === MAX_ROWS - 1) || (r.c1 === 0 && r.c2 === MAX_COLS - 1);

/** True for a range or array of several cells. Whole columns and rows keep meaning "the cell in my row". */
export function isMulti(a: Arg): a is RangeVal | ArrVal {
  if (isRange(a)) return (a.r1 !== a.r2 || a.c1 !== a.c2) && !isWhole(a);
  return isArr(a) && (a.rows.length > 1 || (a.rows[0]?.length ?? 0) > 1);
}

/** Run f for every element of the arguments, stretching single rows, columns and values to fit. */
export function mapArrays(args: Arg[], lifted: boolean[], f: (args: Arg[]) => Value): Arg {
  let rows = 1;
  let cols = 1;
  const mats = args.map((a, i) => {
    if (!lifted[i]) return null;
    if (isRange(a) && (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1) > MAX_WORK) return null;
    const m = toMatrixFull(a);
    rows = Math.max(rows, m.length);
    cols = Math.max(cols, m[0]?.length ?? 1);
    return m;
  });
  if (rows * cols > MAX_WORK || mats.some((m, i) => lifted[i] && !m)) return E.VALUE;
  // a function that goes through a huge array again for each of a million cells would never end
  if (args.some((a, i) => !lifted[i] && isArr(a) && rows * cols * a.rows.length * (a.rows[0]?.length ?? 0) > 1e11)) return E.VALUE;
  const out = mapRows(rows, mats, (r) => {
    const row: Value[] = [];
    for (let c = 0; c < cols; c++) {
      let miss = false;
      const one = args.map((a, i) => {
        const m = mats[i];
        if (!m) return a;
        const v = m[m.length === 1 ? 0 : r]?.[m[0].length === 1 ? 0 : c];
        if (v === undefined) miss = true;
        return v ?? null;
      });
      row.push(miss ? E.NA : f(one));
    }
    return row;
  })!;
  return { k: 'arr', rows: out };
}

function liftCall(def: FuncDef, args: Arg[], ctx: Ctx): Arg | null {
  const lifted = args.map((a, i) => (def.lift === 'all' || def.lift!.includes(i)) && isMulti(a) && !(def.liftArrays && isRange(a)));
  if (!lifted.includes(true)) return null;
  return mapArrays(args, lifted, (one) => scalar(def.fn!(one, ctx), ctx));
}

function mapUnary(x: Arg, ctx: Ctx, f: (v: Value) => Value): Arg {
  if (isRange(x) || isArr(x)) {
    if (isRange(x) && (x.r2 - x.r1 + 1) * (x.c2 - x.c1 + 1) > MAX_WORK) return E.VALUE;
    const m = toMatrixFull(x);
    if (m.length === 1 && m[0].length === 1) return f(m[0][0]);
    return { k: 'arr', rows: mapRows(m.length, [m], (i) => m[i].map(f))! };
  }
  return f(x);
}

function binScalar(op: string, a: Value, b: Value): Value {
  if (a instanceof FErr) return a;
  if (b instanceof FErr && !'+-*/^'.includes(op)) return b; // there the left side is read first: "a"+#N/A is #VALUE!
  switch (op) {
    case '+':
    case '-':
    case '*':
    case '/':
    case '^': {
      const x = toNum(a);
      if (x instanceof FErr) return x;
      const y = toNum(b);
      if (y instanceof FErr) return y;
      switch (op) {
        case '+': return fix(x + y);
        case '-': return fix(x - y);
        case '*': return x * y;
        case '/': return y === 0 ? E.DIV0 : x / y;
        default: {
          if (x === 0 && y === 0) return E.NUM;
          if (x === 0 && y < 0) return E.DIV0;
          const r = Math.pow(x, y);
          return Number.isNaN(r) || !isFinite(r) ? E.NUM : r;
        }
      }
    }
    case '&': {
      const x = toStr(a);
      if (x instanceof FErr) return x;
      const y = toStr(b);
      if (y instanceof FErr) return y;
      return x.length + y.length > 32767 ? (x + y).slice(0, 32767) : x + y; // what a cell can hold
    }
    default: {
      const c = compareValues(a, b);
      switch (op) {
        case '=': return c === 0;
        case '<>': return c !== 0;
        case '<': return c < 0;
        case '>': return c > 0;
        case '<=': return c <= 0;
        case '>=': return c >= 0;
      }
      return E.VALUE;
    }
  }
}

/** Remove float noise from add/subtract like Excel does near zero (0.1+0.2-0.3). */
function fix(x: number): number {
  if (x === 0 || !isFinite(x)) return x;
  const r = parseFloat(x.toPrecision(15));
  return r;
}

function binary(op: string, l: Arg, r: Arg, ctx: Ctx): Arg {
  const lArr = isRange(l) || isArr(l);
  const rArr = isRange(r) || isArr(r);
  if (!lArr && !rArr) return binScalar(op, l as Value, r as Value);
  const tooBig = (a: Arg) => isRange(a) && (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1) > MAX_WORK;
  if ((lArr && tooBig(l)) || (rArr && tooBig(r))) return E.VALUE;
  const lm = lArr ? toMatrixFull(l) : null;
  const rm = rArr ? toMatrixFull(r) : null;
  // 1x1 ranges act as scalars
  const lv = lm && lm.length === 1 && lm[0].length === 1 ? lm[0][0] : null;
  const rv = rm && rm.length === 1 && rm[0].length === 1 ? rm[0][0] : null;
  if (lm && rm) {
    if (lv !== null || (lm.length === 1 && lm[0].length === 1)) return mapUnary(r, ctx, (v) => binScalar(op, lm[0][0], v));
    if (rm.length === 1 && rm[0].length === 1) return mapUnary(l, ctx, (v) => binScalar(op, v, rm[0][0]));
    const rows = Math.max(lm.length, rm.length);
    const cols = Math.max(lm[0].length, rm[0].length);
    if (rows * cols > MAX_SHAPE) return E.VALUE; // a whole column times a whole row
    const out = mapRows(rows, [lm, rm], (i) => {
      const row: Value[] = [];
      for (let j = 0; j < cols; j++) {
        const a = lm[lm.length === 1 ? 0 : i]?.[lm[0].length === 1 ? 0 : j];
        const b = rm[rm.length === 1 ? 0 : i]?.[rm[0].length === 1 ? 0 : j];
        row.push(a === undefined || b === undefined ? E.NA : binScalar(op, a, b));
      }
      return row;
    }, MAX_WORK / cols);
    return out ? { k: 'arr', rows: out } : E.VALUE;
  }
  if (lm) {
    if (lm.length === 1 && lm[0].length === 1) return binScalar(op, lm[0][0], r as Value);
    return { k: 'arr', rows: mapRows(lm.length, [lm], (i) => lm[i].map((v) => binScalar(op, v, r as Value)))! };
  }
  const rmm = rm!;
  if (rmm.length === 1 && rmm[0].length === 1) return binScalar(op, l as Value, rmm[0][0]);
  return { k: 'arr', rows: mapRows(rmm.length, [rmm], (i) => rmm[i].map((v) => binScalar(op, l as Value, v)))! };
}

/** Like toMatrix but never clamps below the requested shape for ranges (needed for elementwise ops). */
export function toMatrixFull(a: Arg): Value[][] {
  if (!isRange(a)) return toMatrix(a);
  const cols = a.c2 - a.c1 + 1;
  const cr = clampRange(a);
  const out: Value[][] = [];
  // rows below the data are one shared row, so work done on it once can be reused (see mapRows)
  const blank: Value[] = new Array(cols).fill(null);
  for (let r = a.r1; r <= a.r2; r++) {
    if (r > cr.r2) {
      out.push(blank);
      continue;
    }
    const row: Value[] = [];
    for (let c = a.c1; c <= a.c2; c++) row.push(c > cr.c2 ? null : getCellValue(a.sheet, r, c));
    out.push(row);
  }
  return out;
}

/** Build rows from the rows of some matrices, once for each run of the very same rows. */
function mapRows(count: number, mats: (Value[][] | null)[], make: (r: number) => Value[], most = Infinity): Value[][] | null {
  const out: Value[][] = [];
  for (let r = 0; r < count; r++) {
    const same = r > 0 && mats.every((m) => !m || m.length === 1 || m[r] === m[r - 1]);
    if (!same && --most < 0) return null;
    out.push(same ? out[r - 1] : make(r));
  }
  return out;
}

const finish = (v: Value | undefined): Value => (v === null || v === undefined ? 0 : typeof v === 'number' && !Number.isFinite(v) ? E.NUM : v);

export function evaluate(ast: Node, ctx: Ctx): Value {
  const res = evalNode(ast, ctx);
  return finish(isRange(res) || isArr(res) ? scalar(res, ctx) : res);
}

/** Like evaluate, but a result of several cells comes back as an array to spill. */
export function evaluateArray(ast: Node, ctx: Ctx): Value | ArrVal {
  const res = evalNode(ast, ctx);
  if (isMulti(res)) {
    const size = isRange(res) ? (res.r2 - res.r1 + 1) * (res.c2 - res.c1 + 1) : res.rows.length * res.rows[0].length;
    if (size > MAX_ARRAY) return E.SPILL;
    return { k: 'arr', rows: toMatrixFull(res).map((row) => row.map(finish)) };
  }
  return finish(isRange(res) || isArr(res) ? scalar(res, ctx) : res);
}

/** Names that stand for more than one cell, looked up while deciding how to save a formula. */
type NameNode = (name: string) => Node | null;

/** As arrayish, for an operand: a whole column is calculated cell by cell there, while on its own it means the cell in this row. */
function manyCells(n: Node, names?: NameNode): boolean {
  const x = n.k === 'name' ? names?.(n.name) : n;
  return (x?.k === 'range' && !!x.whole) || arrayish(n, names);
}

/** Could this expression give more than one cell? */
export function arrayish(n: Node, names?: NameNode): boolean {
  switch (n.k) {
    case 'range':
      return !n.whole && (n.a.r !== n.b.r || n.a.c !== n.b.c);
    case 'array':
      return true;
    case 'name': {
      const x = names?.(n.name);
      return !!x && x.k === 'range' && arrayish(x);
    }
    case 'un':
    case 'pct':
      return manyCells(n.x, names);
    case 'bin': {
      let cur: Node = n;
      while (cur.k === 'bin') {
        if (manyCells(cur.r, names)) return true;
        cur = cur.l;
      }
      return manyCells(cur, names);
    }
    case 'call': {
      const def = FUNCS.get(n.name);
      if (def?.array || n.name === 'ANCHORARRAY' || REF_OPS.has(n.name)) return true;
      if (n.name === 'ROW' || n.name === 'COLUMN') {
        const a = n.args[0];
        if (a?.k !== 'range') return !!a && arrayish(a, names);
        return n.name === 'ROW' ? a.a.r !== a.b.r && a.whole !== 'col' : a.a.c !== a.b.c && a.whole !== 'row';
      }
      if (def?.lift) return n.args.some((a, i) => (def.lift === 'all' || def.lift!.includes(i)) && arrayish(a, names));
      if (['IF', 'IFERROR', 'IFNA', 'LET', 'IFS', 'SWITCH', 'CHOOSE', 'ISFORMULA', 'FORMULATEXT'].includes(n.name)) return n.args.some((a) => arrayish(a, names));
      return false;
    }
    default:
      return false;
  }
}

/** True when older Excel rules (one cell per range) would give another result, so files must mark the formula as an array. */
export function needsArray(n: Node, names?: NameNode, top = true): boolean {
  if ((top || (n.k !== 'range' && n.k !== 'name' && !(n.k === 'call' && REF_OPS.has(n.name)))) && arrayish(n, names)) return true;
  if (n.k === 'call' && n.name === 'TYPE' && n.args.some((a) => arrayish(a, names))) return true; // tells a range from a value
  if (!top && n.k === 'call' && (n.name === 'INDIRECT' || n.name === 'OFFSET')) return true; // only known once calculated
  if (n.k === 'call' && (n.name === 'SUMPRODUCT' || n.name === 'SINGLE')) return false; // these always worked on whole arrays
  if (n.k === 'un' || n.k === 'pct') return needsArray(n.x, names, false);
  if (n.k === 'bin') {
    let cur: Node = n;
    while (cur.k === 'bin') {
      if (needsArray(cur.r, names, false)) return true;
      cur = cur.l;
    }
    return needsArray(cur, names, false);
  }
  return n.k === 'call' && n.args.some((a) => a.k !== 'array' && needsArray(a, names, false));
}

// ---------------- dependency collection ----------------

export interface DepRef {
  sheet?: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export function collectRefs(n: Node, out: DepRef[], names: string[], volatile: { v: boolean; dyn?: boolean }): void {
  switch (n.k) {
    case 'ref':
      out.push({ sheet: n.sheet, r1: n.a.r, c1: n.a.c, r2: n.a.r, c2: n.a.c });
      break;
    case 'range':
      out.push({
        sheet: n.sheet,
        r1: Math.min(n.a.r, n.b.r),
        c1: Math.min(n.a.c, n.b.c),
        r2: Math.max(n.a.r, n.b.r),
        c2: Math.max(n.a.c, n.b.c),
      });
      break;
    case 'name':
      names.push(n.name);
      break;
    case 'un':
    case 'pct':
      collectRefs(n.x, out, names, volatile);
      break;
    case 'bin': {
      let cur: Node = n;
      while (cur.k === 'bin') {
        collectRefs(cur.r, out, names, volatile);
        cur = cur.l;
      }
      collectRefs(cur, out, names, volatile);
      break;
    }
    case 'call': {
      const def = FUNCS.get(n.name);
      if (def && def.volatile) volatile.v = true;
      if (def && def.dynamic) volatile.dyn = true;
      const place = n.name === 'ROW' || n.name === 'COLUMN' || n.name === 'ROWS' || n.name === 'COLUMNS'; // where cells are, not what is in them
      for (const a of n.args) if (!(place && (a.k === 'ref' || a.k === 'range'))) collectRefs(a, out, names, volatile);
      break;
    }
    default:
      break;
  }
}

export { MAX_ROWS };
export { isErr };
