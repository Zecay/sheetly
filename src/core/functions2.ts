// More worksheet functions: dynamic arrays, statistics, finance, text, dates, references.
import { MAX_COLS, MAX_ROWS, a1 } from './addr';
import { Arg, ArrVal, Ctx, FUNCS, FuncDef, compareValues, evalArg, evalNode, isArr, isRange, scalar, toBool, toMatrix, toStr } from './eval';
import { INF, collectNums, dateArg, def, lazy, needRange, num, roundTo, str, sv } from './functions';
import { ParseError, parseFormula, quoteSheet } from './parser';
import { E, FErr, Value, serialToYmd, weekdayOf, ymdToSerial } from './values';

const arr = (rows: Value[][]): Arg => (rows.length && rows[0].length ? { k: 'arr', rows } : E.CALC);
/** Optional number argument; a skipped one (also "f(1,,2)") takes the default. */
const opt = (a: Arg | undefined, c: Ctx, d: number): number | FErr => (a === undefined || a === null ? d : num(a, c));
/** All numbers, or the first error among them. */
function nums(list: (Arg | undefined)[], c: Ctx, defaults: number[] = []): number[] | FErr {
  const out: number[] = [];
  for (let i = 0; i < list.length; i++) {
    const n = opt(list[i], c, defaults[i] ?? 0);
    if (n instanceof FErr) return n;
    out.push(n);
  }
  return out;
}
/** A function of plain numbers. */
function defNum(name: string, sig: string, desc: string, f: (...n: number[]) => number | FErr, min = 1, max = min, defaults: number[] = []) {
  def(name, min, max, sig, desc, (a, c) => {
    const n = nums(Array.from({ length: max }, (_, i) => a[i]), c, defaults);
    if (n instanceof FErr) return n;
    const r = f(...n);
    return typeof r === 'number' && !Number.isFinite(r) ? E.NUM : r;
  });
}

// ---------- math ----------

defNum('ASIN', 'number', 'Returns the arcsine of a number.', Math.asin);
defNum('ACOS', 'number', 'Returns the arccosine of a number.', Math.acos);
defNum('SINH', 'number', 'Returns the hyperbolic sine of a number.', Math.sinh);
defNum('COSH', 'number', 'Returns the hyperbolic cosine of a number.', Math.cosh);
defNum('TANH', 'number', 'Returns the hyperbolic tangent of a number.', Math.tanh);
defNum('ATAN2', 'x_num, y_num', 'Returns the arctangent from x- and y-coordinates.', (x, y) => (x === 0 && y === 0 ? E.DIV0 : Math.atan2(y, x)), 2);
defNum('QUOTIENT', 'numerator, denominator', 'Returns the integer portion of a division.', (x, y) => (y === 0 ? E.DIV0 : Math.trunc(x / y)), 2);
defNum('EVEN', 'number', 'Rounds a number up to the nearest even integer, away from zero.', (x) => Math.sign(x) * Math.ceil(Math.abs(x) / 2) * 2);
defNum('ODD', 'number', 'Rounds a number up to the nearest odd integer, away from zero.', (x) => (x === 0 ? 1 : Math.sign(x) * (Math.ceil((Math.abs(x) - 1) / 2) * 2 + 1)));
defNum('MROUND', 'number, multiple', 'Rounds a number to the desired multiple.', (x, m) => (m === 0 ? 0 : x * m < 0 ? E.NUM : parseFloat((roundTo(x / m, 0, 'near') * m).toPrecision(15))), 2);
const ceilMath = (x: number, s: number, mode: number) => (s === 0 ? 0 : parseFloat(((x < 0 && mode ? Math.floor : Math.ceil)(parseFloat((x / Math.abs(s)).toPrecision(15))) * Math.abs(s)).toPrecision(15)));
const floorMath = (x: number, s: number, mode: number) => (s === 0 ? 0 : parseFloat(((x < 0 && mode ? Math.ceil : Math.floor)(parseFloat((x / Math.abs(s)).toPrecision(15))) * Math.abs(s)).toPrecision(15)));
defNum('CEILING.MATH', 'number, [significance], [mode]', 'Rounds a number up to the nearest integer or multiple of significance.', ceilMath, 1, 3, [0, 1, 0]);
defNum('FLOOR.MATH', 'number, [significance], [mode]', 'Rounds a number down to the nearest integer or multiple of significance.', floorMath, 1, 3, [0, 1, 0]);
const factorial = (n: number): number | FErr => {
  if (n < 0) return E.NUM;
  if (n > 170) return E.NUM;
  let r = 1;
  for (let i = 2; i <= Math.floor(n); i++) r *= i;
  return r;
};
defNum('FACT', 'number', 'Returns the factorial of a number.', factorial);
const combin = (n: number, k: number): number | FErr => {
  n = Math.trunc(n);
  k = Math.trunc(k);
  if (n < 0 || k < 0 || k > n) return E.NUM;
  let r = 1;
  for (let i = 1; i <= Math.min(k, n - k); i++) r = (r * (n - i + 1)) / i;
  return Math.round(r) === r || r > 1e15 ? r : Math.round(r);
};
defNum('COMBIN', 'number, number_chosen', 'Returns the number of combinations for a given number of items.', combin, 2);
defNum('PERMUT', 'number, number_chosen', 'Returns the number of permutations for a given number of items.', (n, k) => {
  n = Math.trunc(n);
  k = Math.trunc(k);
  if (n < 0 || k < 0 || k > n) return E.NUM;
  let r = 1;
  for (let i = 0; i < k && Number.isFinite(r); i++) r *= n - i;
  return r;
}, 2);
const gcd2 = (a: number, b: number): number => (b ? gcd2(b, a % b) : a);
for (const [name, desc] of [['GCD', 'Returns the greatest common divisor.'], ['LCM', 'Returns the least common multiple.']]) {
  def(name, 1, INF, 'number1, [number2], ...', desc, (a, c) => {
    const n = collectNums(a, c);
    if (n instanceof FErr) return n;
    if (n.some((x) => x < 0)) return E.NUM;
    const ints = n.map(Math.floor);
    return name === 'GCD' ? ints.reduce(gcd2, 0) : ints.reduce((x, y) => (x && y ? (x / gcd2(x, y)) * y : 0), 1);
  });
}
def('SUBTOTAL', 2, INF, 'function_num, ref1, [ref2], ...', 'Returns a subtotal in a list. 9 = sum, 1 = average, 2 = count, 3 = counta, 4 = max, 5 = min. Rows hidden by a filter are left out.', (a, c) => subtotal(a[0], a.slice(1), c, 0), { volatile: true });
def('AGGREGATE', 3, INF, 'function_num, options, ref1, ...', 'Returns an aggregate in a list, with the option to ignore hidden rows and errors.', (a, c) => {
  const o = num(a[1], c);
  return o instanceof FErr ? o : subtotal(a[0], a.slice(2), c, o);
}, { volatile: true });
const SUBTOTALS = ['AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'STDEV.S', 'STDEV.P', 'SUM', 'VAR.S', 'VAR.P', 'MEDIAN', 'MODE', 'LARGE', 'SMALL'];
function subtotal(fnArg: Arg, refs: Arg[], c: Ctx, options: number): Arg {
  const code = num(fnArg, c);
  if (code instanceof FErr) return code;
  const name = SUBTOTALS[(Math.trunc(code) > 100 ? Math.trunc(code) - 100 : Math.trunc(code)) - 1];
  if (!name) return E.VALUE;
  const skipErr = options === 2 || options === 3 || options === 6 || options === 7;
  const withK = name === 'LARGE' || name === 'SMALL';
  const data = withK ? refs.slice(0, 1) : refs;
  const vals: Value[] = [];
  for (const ref of data) {
    if (!isRange(ref)) {
      for (const row of toMatrix(ref)) vals.push(...row);
      continue;
    }
    const sheet = ref.sheet as typeof ref.sheet & { rows?: { sizes: Map<number, number> } };
    const r2 = Math.min(ref.r2, sheet.maxRow);
    const c2 = Math.min(ref.c2, sheet.maxCol);
    for (let r = ref.r1; r <= r2; r++) {
      if (sheet.rows?.sizes.get(r) === 0) continue;
      for (let cc = ref.c1; cc <= c2; cc++) {
        const cell = sheet.cells.get(r * MAX_COLS + cc) as { v: Value; f?: string } | undefined;
        if (!cell || cell.v === null || (cell.f && /\b(SUBTOTAL|AGGREGATE)\s*\(/i.test(cell.f))) continue; // no double counting
        if (skipErr && cell.v instanceof FErr) continue;
        vals.push(cell.v);
      }
    }
  }
  const list: ArrVal = { k: 'arr', rows: vals.length ? vals.map((v) => [v]) : [[null]] };
  return FUNCS.get(name)!.fn!(withK ? [list, refs[1] ?? 1] : [list], c);
}

// matrices
function numMatrix(a: Arg): number[][] | FErr {
  const m = toMatrix(a);
  for (const row of m) for (const v of row) if (typeof v !== 'number') return v instanceof FErr ? v : E.VALUE;
  return m as number[][];
}
def('MMULT', 2, 2, 'array1, array2', 'Returns the matrix product of two arrays.', (a) => {
  const x = numMatrix(a[0]);
  const y = numMatrix(a[1]);
  if (x instanceof FErr) return x;
  if (y instanceof FErr) return y;
  if (x[0].length !== y.length) return E.VALUE;
  return arr(x.map((row) => y[0].map((_, j) => row.reduce((s, v, k) => s + v * y[k][j], 0))));
}, { array: true });
/** Gauss-Jordan elimination: determinant and inverse. */
function invert(m: number[][]): { det: number; inv: number[][] } {
  const n = m.length;
  const w = m.map((row, i) => [...row, ...row.map((_, j) => (i === j ? 1 : 0))]);
  let det = 1;
  for (let i = 0; i < n; i++) {
    let p = i;
    for (let r = i + 1; r < n; r++) if (Math.abs(w[r][i]) > Math.abs(w[p][i])) p = r;
    if (Math.abs(w[p][i]) < 1e-14) return { det: 0, inv: [] };
    if (p !== i) {
      [w[p], w[i]] = [w[i], w[p]];
      det = -det;
    }
    det *= w[i][i];
    const d = w[i][i];
    for (let j = 0; j < 2 * n; j++) w[i][j] /= d;
    for (let r = 0; r < n; r++) {
      if (r === i) continue;
      const k = w[r][i];
      if (k) for (let j = 0; j < 2 * n; j++) w[r][j] -= k * w[i][j];
    }
  }
  return { det: parseFloat(det.toPrecision(14)), inv: w.map((row) => row.slice(n).map((v) => parseFloat(v.toPrecision(14)))) };
}
for (const name of ['MDETERM', 'MINVERSE']) {
  def(name, 1, 1, 'array', name === 'MDETERM' ? 'Returns the matrix determinant of an array.' : 'Returns the matrix inverse of an array.', (a) => {
    const m = numMatrix(a[0]);
    if (m instanceof FErr) return m;
    if (m.length !== m[0].length || m.length > 200) return E.VALUE;
    const { det, inv } = invert(m);
    return name === 'MDETERM' ? det : det === 0 ? E.NUM : arr(inv);
  }, { array: name === 'MINVERSE' });
}

// ---------- statistics ----------

function defList(name: string, desc: string, f: (n: number[]) => number | FErr) {
  def(name, 1, INF, 'number1, [number2], ...', desc, (a, c) => {
    const n = collectNums(a, c);
    return n instanceof FErr ? n : f(n);
  });
}
const mean = (n: number[]) => n.reduce((s, x) => s + x, 0) / n.length;
const devsq = (n: number[]) => {
  const m = mean(n);
  return n.reduce((s, x) => s + (x - m) ** 2, 0);
};
defList('GEOMEAN', 'Returns the geometric mean.', (n) => (!n.length || n.some((x) => x <= 0) ? E.NUM : Math.exp(mean(n.map(Math.log)))));
defList('HARMEAN', 'Returns the harmonic mean.', (n) => (!n.length || n.some((x) => x <= 0) ? E.NUM : n.length / n.reduce((s, x) => s + 1 / x, 0)));
defList('AVEDEV', 'Returns the average of the absolute deviations from the mean.', (n) => (n.length ? mean(n.map((x) => Math.abs(x - mean(n)))) : E.NUM));
defList('DEVSQ', 'Returns the sum of squares of deviations.', (n) => (n.length ? devsq(n) : E.NUM));
defList('SKEW', 'Returns the skewness of a distribution.', (n) => {
  if (n.length < 3) return E.DIV0;
  const s = Math.sqrt(devsq(n) / (n.length - 1));
  const m = mean(n);
  return s === 0 ? E.DIV0 : (n.length / ((n.length - 1) * (n.length - 2))) * n.reduce((t, x) => t + ((x - m) / s) ** 3, 0);
});
defList('KURT', 'Returns the kurtosis of a data set.', (n) => {
  const k = n.length;
  if (k < 4) return E.DIV0;
  const s2 = devsq(n) / (k - 1);
  const m = mean(n);
  if (s2 === 0) return E.DIV0;
  return ((k * (k + 1)) / ((k - 1) * (k - 2) * (k - 3))) * n.reduce((t, x) => t + (x - m) ** 4 / s2 ** 2, 0) - (3 * (k - 1) ** 2) / ((k - 2) * (k - 3));
});
const isNumCell = (v: Value) => typeof v === 'number';
for (const [name, base] of [['AVERAGEA', 'AVERAGE'], ['MAXA', 'MAX'], ['MINA', 'MIN']])
  def(name, 1, INF, 'value1, [value2], ...', `Like ${base}, but text counts as 0 and TRUE as 1.`, (a, c) => {
    const vals: Value[][] = [];
    for (const x of a) for (const row of toMatrix(x)) for (const v of row) if (v !== null) vals.push([typeof v === 'string' ? 0 : typeof v === 'boolean' ? (v ? 1 : 0) : v]);
    return vals.length ? FUNCS.get(base)!.fn!([{ k: 'arr', rows: vals }], c) : base === 'AVERAGE' ? E.DIV0 : 0;
  });

/** k-th percentile of a sorted list, inclusive or exclusive of the ends. */
function percentile(s: number[], p: number, exc: boolean): number | FErr {
  const n = s.length;
  if (!n) return E.NUM;
  const pos = exc ? p * (n + 1) - 1 : p * (n - 1);
  if (exc ? p <= 0 || p >= 1 || pos < 0 || pos > n - 1 : p < 0 || p > 1) return E.NUM;
  const i = Math.floor(pos + 1e-12);
  return i + 1 < n ? s[i] + (pos - i) * (s[i + 1] - s[i]) : s[n - 1];
}
for (const [name, exc, quart] of [
  ['PERCENTILE', false, false], ['PERCENTILE.INC', false, false], ['PERCENTILE.EXC', true, false],
  ['QUARTILE', false, true], ['QUARTILE.INC', false, true], ['QUARTILE.EXC', true, true],
] as [string, boolean, boolean][])
  def(name, 2, 2, quart ? 'array, quart' : 'array, k', quart ? 'Returns the quartile of a data set.' : 'Returns the k-th percentile of values in a range.', (a, c) => {
    const n = collectNums([a[0]], c);
    const k = num(a[1], c);
    if (n instanceof FErr) return n;
    if (k instanceof FErr) return k;
    return percentile(n.sort((x, y) => x - y), quart ? Math.trunc(k) / 4 : k, exc);
  });
for (const [name, exc] of [['PERCENTRANK', false], ['PERCENTRANK.INC', false], ['PERCENTRANK.EXC', true]] as [string, boolean][])
  def(name, 2, 3, 'array, x, [significance]', 'Returns the rank of a value in a data set as a percentage.', (a, c) => {
    const s = collectNums([a[0]], c);
    const x = num(a[1], c);
    const sig = opt(a[2], c, 3);
    if (s instanceof FErr) return s;
    if (x instanceof FErr) return x;
    if (sig instanceof FErr) return sig;
    s.sort((p, q) => p - q);
    if (!s.length || x < s[0] || x > s[s.length - 1]) return E.NA;
    let i = 0;
    while (i < s.length - 1 && s[i + 1] <= x) i++;
    while (i > 0 && s[i - 1] === x) i--;
    const pos = s[i] === x ? i : i + (x - s[i]) / (s[i + 1] - s[i]);
    return roundTo(exc ? (pos + 1) / (s.length + 1) : s.length === 1 ? 1 : pos / (s.length - 1), sig, 'down');
  });
FUNCS.set('RANK.EQ', { ...FUNCS.get('RANK')!, name: 'RANK.EQ' });
def('RANK.AVG', 2, 3, 'number, ref, [order]', 'Returns the rank of a number in a list, averaging ties.', (a, c) => {
  const top = FUNCS.get('RANK')!.fn!(a, c);
  if (typeof top !== 'number') return top;
  const n = collectNums([a[1]], c) as number[];
  const x = num(a[0], c);
  return top + (n.filter((v) => v === x).length - 1) / 2;
});
FUNCS.set('MODE.SNGL', { ...FUNCS.get('MODE')!, name: 'MODE.SNGL' });
def('FREQUENCY', 2, 2, 'data_array, bins_array', 'Returns a frequency distribution as a vertical array.', (a, c) => {
  const d = collectNums([a[0]], c);
  const b = collectNums([a[1]], c);
  if (d instanceof FErr) return d;
  if (b instanceof FErr) return b;
  const order = b.map((v, i) => [v, i]).sort((x, y) => x[0] - y[0]);
  const out = new Array<number>(b.length + 1).fill(0);
  for (const x of d) out[order.find(([v]) => x <= v)?.[1] ?? b.length]++;
  return arr(out.map((v) => [v]));
}, { array: true });

/** Pairs of numbers from two equally sized ranges. */
function pairs(x: Arg, y: Arg): { x: number[]; y: number[] } | FErr {
  const a = toMatrix(x).flat();
  const b = toMatrix(y).flat();
  if (isRange(x) && isRange(y) ? (x.r2 - x.r1 + 1) * (x.c2 - x.c1 + 1) !== (y.r2 - y.r1 + 1) * (y.c2 - y.c1 + 1) : a.length !== b.length) return E.NA;
  const out = { x: [] as number[], y: [] as number[] };
  for (let i = 0; i < Math.min(a.length, b.length); i++) {
    if (a[i] instanceof FErr) return a[i] as FErr;
    if (b[i] instanceof FErr) return b[i] as FErr;
    if (isNumCell(a[i]) && isNumCell(b[i])) {
      out.x.push(a[i] as number);
      out.y.push(b[i] as number);
    }
  }
  return out;
}
function fit(p: { x: number[]; y: number[] }) {
  const mx = mean(p.x);
  const my = mean(p.y);
  let sxy = 0;
  for (let i = 0; i < p.x.length; i++) sxy += (p.x[i] - mx) * (p.y[i] - my);
  return { mx, my, sxy, sxx: devsq(p.x), syy: devsq(p.y), n: p.x.length };
}
function defPair(name: string, sig: string, desc: string, f: (s: ReturnType<typeof fit>) => number | FErr, yFirst = true) {
  def(name, 2, 2, sig, desc, (a) => {
    const p = yFirst ? pairs(a[1], a[0]) : pairs(a[0], a[1]);
    if (p instanceof FErr) return p;
    if (!p.x.length) return E.DIV0;
    const r = f(fit(p));
    return typeof r === 'number' && !Number.isFinite(r) ? E.DIV0 : r;
  });
}
const YX = 'known_ys, known_xs';
defPair('CORREL', 'array1, array2', 'Returns the correlation coefficient between two data sets.', (s) => s.sxy / Math.sqrt(s.sxx * s.syy));
defPair('PEARSON', 'array1, array2', 'Returns the Pearson correlation coefficient.', (s) => s.sxy / Math.sqrt(s.sxx * s.syy));
defPair('RSQ', YX, 'Returns the square of the correlation coefficient.', (s) => s.sxy ** 2 / (s.sxx * s.syy));
defPair('SLOPE', YX, 'Returns the slope of the linear regression line.', (s) => s.sxy / s.sxx);
defPair('INTERCEPT', YX, 'Returns the intercept of the linear regression line.', (s) => s.my - (s.sxy / s.sxx) * s.mx);
defPair('COVARIANCE.P', 'array1, array2', 'Returns population covariance.', (s) => s.sxy / s.n);
defPair('COVARIANCE.S', 'array1, array2', 'Returns sample covariance.', (s) => s.sxy / (s.n - 1));
for (const name of ['FORECAST', 'FORECAST.LINEAR'])
  def(name, 3, 3, 'x, known_ys, known_xs', 'Predicts a value along a linear trend.', (a, c) => {
    const x = num(a[0], c);
    const p = pairs(a[2], a[1]);
    if (x instanceof FErr) return x;
    if (p instanceof FErr) return p;
    if (!p.x.length) return E.DIV0;
    const s = fit(p);
    return s.sxx === 0 ? E.DIV0 : s.my + (s.sxy / s.sxx) * (x - s.mx);
  });

// normal distribution
/** Standard normal cumulative distribution (West's algorithm, about 1e-15). */
function phi(z: number): number {
  const x = Math.abs(z);
  let p = 0;
  if (x <= 37) {
    const e = Math.exp((-x * x) / 2);
    if (x < 7.07106781186547) {
      const a = ((((((3.52624965998911e-2 * x + 0.700383064443688) * x + 6.37396220353165) * x + 33.912866078383) * x + 112.079291497871) * x + 221.213596169931) * x + 220.206867912376);
      const b = (((((((8.83883476483184e-2 * x + 1.75566716318264) * x + 16.064177579207) * x + 86.7807322029461) * x + 296.564248779674) * x + 637.333633378831) * x + 793.826512519948) * x + 440.413735824752);
      p = (e * a) / b;
    } else p = e / (x + 1 / (x + 2 / (x + 3 / (x + 4 / (x + 0.65))))) / 2.506628274631;
  }
  return z > 0 ? 1 - p : p;
}
/** Inverse of phi: bisection is slow but exact enough and simple. */
function phiInv(p: number): number {
  let lo = -40;
  let hi = 40;
  for (let i = 0; i < 200; i++) {
    const m = (lo + hi) / 2;
    if (phi(m) < p) lo = m;
    else hi = m;
  }
  return parseFloat(((lo + hi) / 2).toPrecision(12));
}
for (const name of ['NORM.DIST', 'NORMDIST'])
  defNum(name, 'x, mean, standard_dev, cumulative', 'Returns the normal distribution.', (x, m, s, cum) => (s <= 0 ? E.NUM : cum ? phi((x - m) / s) : Math.exp(-((x - m) ** 2) / (2 * s * s)) / (s * Math.sqrt(2 * Math.PI))), 4);
defNum('NORM.S.DIST', 'z, cumulative', 'Returns the standard normal distribution.', (z, cum) => (cum ? phi(z) : Math.exp((-z * z) / 2) / Math.sqrt(2 * Math.PI)), 2);
defNum('NORMSDIST', 'z', 'Returns the standard normal cumulative distribution.', phi);
for (const name of ['NORM.INV', 'NORMINV']) defNum(name, 'probability, mean, standard_dev', 'Returns the inverse of the normal distribution.', (p, m, s) => (p <= 0 || p >= 1 || s <= 0 ? E.NUM : m + s * phiInv(p)), 3);
for (const name of ['NORM.S.INV', 'NORMSINV']) defNum(name, 'probability', 'Returns the inverse of the standard normal distribution.', (p) => (p <= 0 || p >= 1 ? E.NUM : phiInv(p)));
defNum('STANDARDIZE', 'x, mean, standard_dev', 'Returns a normalized value.', (x, m, s) => (s <= 0 ? E.NUM : (x - m) / s), 3);
for (const name of ['BINOM.DIST', 'BINOMDIST'])
  defNum(name, 'number_s, trials, probability_s, cumulative', 'Returns the binomial distribution probability.', (k, n, p, cum) => {
    k = Math.trunc(k);
    n = Math.trunc(n);
    if (k < 0 || k > n || p < 0 || p > 1 || n > 1000) return E.NUM;
    let t = 0;
    for (let i = cum ? 0 : k; i <= k; i++) t += (combin(n, i) as number) * p ** i * (1 - p) ** (n - i);
    return t;
  }, 4);
for (const name of ['POISSON.DIST', 'POISSON'])
  defNum(name, 'x, mean, cumulative', 'Returns the Poisson distribution.', (x, m, cum) => {
    x = Math.trunc(x);
    if (x < 0 || m < 0) return E.NUM;
    let term = Math.exp(-m);
    let t = cum || x === 0 ? term : 0;
    for (let i = 1; i <= x; i++) {
      term *= m / i;
      if (cum || i === x) t += term;
    }
    return t;
  }, 3);

// ---------- finance ----------

/** Future value of a payment stream; the base of the other loan functions. */
const fv = (r: number, n: number, pmt: number, pv: number, due: number) => (r === 0 ? -(pv + pmt * n) : -(pv * (1 + r) ** n + (pmt * (1 + r * due) * ((1 + r) ** n - 1)) / r));
const pmtOf = (r: number, n: number, pv: number, f: number, due: number) => (r === 0 ? -(pv + f) / n : (-(pv * (1 + r) ** n + f) * r) / ((1 + r * due) * ((1 + r) ** n - 1)));
const type = (t: number) => (t ? 1 : 0);
defNum('PMT', 'rate, nper, pv, [fv], [type]', 'Returns the periodic payment for a loan.', (r, n, pv, f, t) => (n === 0 ? E.NUM : pmtOf(r, n, pv, f, type(t))), 3, 5);
defNum('FV', 'rate, nper, pmt, [pv], [type]', 'Returns the future value of an investment.', (r, n, p, pv, t) => fv(r, n, p, pv, type(t)), 3, 5);
defNum('PV', 'rate, nper, pmt, [fv], [type]', 'Returns the present value of an investment.', (r, n, p, f, t) => (r === 0 ? -(f + p * n) : -(f + (p * (1 + r * type(t)) * ((1 + r) ** n - 1)) / r) / (1 + r) ** n), 3, 5);
defNum('NPER', 'rate, pmt, pv, [fv], [type]', 'Returns the number of periods for an investment.', (r, p, pv, f, t) => {
  if (r === 0) return p === 0 ? E.NUM : -(pv + f) / p;
  const k = p * (1 + r * type(t));
  return Math.log((k - f * r) / (k + pv * r)) / Math.log(1 + r);
}, 3, 5);
const ipmt = (r: number, per: number, n: number, pv: number, f: number, t: number): number | FErr => {
  if (per < 1 || per > n) return E.NUM;
  const p = pmtOf(r, n, pv, f, t);
  if (t && per === 1) return 0;
  const i = fv(r, per - 1, p, pv, t) * r;
  return t ? i / (1 + r) : i;
};
defNum('IPMT', 'rate, per, nper, pv, [fv], [type]', 'Returns the interest payment for a period.', (r, per, n, pv, f, t) => ipmt(r, per, n, pv, f, type(t)), 4, 6);
defNum('PPMT', 'rate, per, nper, pv, [fv], [type]', 'Returns the payment on the principal for a period.', (r, per, n, pv, f, t) => {
  const i = ipmt(r, per, n, pv, f, type(t));
  return i instanceof FErr ? i : pmtOf(r, n, pv, f, type(t)) - i;
}, 4, 6);
for (const [name, principal] of [['CUMIPMT', false], ['CUMPRINC', true]] as [string, boolean][])
  defNum(name, 'rate, nper, pv, start_period, end_period, type', principal ? 'Returns the cumulative principal paid between two periods.' : 'Returns the cumulative interest paid between two periods.', (r, n, pv, s, e, t) => {
    if (r <= 0 || n <= 0 || pv <= 0 || s < 1 || e < s || e > n || n > 100000) return E.NUM;
    let sum = 0;
    const p = pmtOf(r, n, pv, 0, type(t));
    for (let k = Math.ceil(s); k <= e; k++) {
      const i = ipmt(r, k, n, pv, 0, type(t)) as number;
      sum += principal ? p - i : i;
    }
    return sum;
  }, 6);
/** Newton's method, then a scan with bisection when that wanders off. */
function solve(f: (r: number) => number, guess: number): number | FErr {
  let r = guess;
  for (let i = 0; i < 60; i++) {
    const y = f(r);
    const d = (f(r + 1e-6) - y) / 1e-6;
    const next = r - y / d;
    if (!Number.isFinite(next) || next <= -1) break;
    if (Math.abs(next - r) < 1e-11) return next;
    r = next;
  }
  const marks = [-0.99, -0.9, -0.5, -0.2, -0.05, 0.0001, 0.05, 0.1, 0.25, 0.5, 1, 2, 5, 10, 100];
  for (let i = 0; i + 1 < marks.length; i++) {
    let [lo, hi] = [marks[i], marks[i + 1]];
    let ylo = f(lo);
    if (!(ylo * f(hi) <= 0)) continue;
    for (let k = 0; k < 200; k++) {
      const m = (lo + hi) / 2;
      const y = f(m);
      if (ylo * y <= 0) hi = m;
      else [lo, ylo] = [m, y];
    }
    return (lo + hi) / 2;
  }
  return E.NUM;
}
defNum('RATE', 'nper, pmt, pv, [fv], [type], [guess]', 'Returns the interest rate per period.', (n, p, pv, f, t, g) => solve((r) => f - fv(r, n, p, pv, type(t)), g), 3, 6, [0, 0, 0, 0, 0, 0.1]);
def('NPV', 2, INF, 'rate, value1, [value2], ...', 'Returns the net present value of an investment.', (a, c) => {
  const r = num(a[0], c);
  const v = collectNums(a.slice(1), c);
  if (r instanceof FErr) return r;
  if (v instanceof FErr) return v;
  return v.reduce((s, x, i) => s + x / (1 + r) ** (i + 1), 0);
});
def('IRR', 1, 2, 'values, [guess]', 'Returns the internal rate of return for a series of cash flows.', (a, c) => {
  const v = collectNums([a[0]], c);
  const g = opt(a[1], c, 0.1);
  if (v instanceof FErr) return v;
  if (g instanceof FErr) return g;
  if (!v.some((x) => x > 0) || !v.some((x) => x < 0)) return E.NUM;
  return solve((r) => v.reduce((s, x, i) => s + x / (1 + r) ** i, 0), g);
});
function dated(a: Arg, b: Arg, c: Ctx): { v: number[]; t: number[] } | FErr {
  const v = collectNums([a], c);
  const d = collectNums([b], c);
  if (v instanceof FErr) return v;
  if (d instanceof FErr) return d;
  if (v.length !== d.length || !v.length || d.some((x) => x < d[0])) return E.NUM;
  return { v, t: d.map((x) => (Math.floor(x) - Math.floor(d[0])) / 365) };
}
def('XNPV', 3, 3, 'rate, values, dates', 'Returns the net present value for cash flows on given dates.', (a, c) => {
  const r = num(a[0], c);
  const s = dated(a[1], a[2], c);
  if (r instanceof FErr) return r;
  if (s instanceof FErr) return s;
  return r <= -1 ? E.NUM : s.v.reduce((t, x, i) => t + x / (1 + r) ** s.t[i], 0);
});
def('XIRR', 2, 3, 'values, dates, [guess]', 'Returns the internal rate of return for cash flows on given dates.', (a, c) => {
  const s = dated(a[0], a[1], c);
  const g = opt(a[2], c, 0.1);
  if (s instanceof FErr) return s;
  if (g instanceof FErr) return g;
  if (!s.v.some((x) => x > 0) || !s.v.some((x) => x < 0)) return E.NUM;
  return solve((r) => s.v.reduce((t, x, i) => t + x / (1 + r) ** s.t[i], 0), g);
});
defNum('EFFECT', 'nominal_rate, npery', 'Returns the effective annual interest rate.', (r, n) => (r <= 0 || n < 1 ? E.NUM : (1 + r / Math.trunc(n)) ** Math.trunc(n) - 1), 2);
defNum('NOMINAL', 'effect_rate, npery', 'Returns the annual nominal interest rate.', (r, n) => (r <= 0 || n < 1 ? E.NUM : Math.trunc(n) * ((1 + r) ** (1 / Math.trunc(n)) - 1)), 2);
defNum('SLN', 'cost, salvage, life', 'Returns the straight-line depreciation of an asset for one period.', (cost, s, life) => (life === 0 ? E.DIV0 : (cost - s) / life), 3);
defNum('SYD', 'cost, salvage, life, per', "Returns the sum-of-years' digits depreciation of an asset.", (cost, s, life, per) => (life <= 0 || per < 1 || per > life ? E.NUM : ((cost - s) * (life - per + 1) * 2) / (life * (life + 1))), 4);
defNum('DDB', 'cost, salvage, life, period, [factor]', 'Returns double-declining balance depreciation.', (cost, s, life, per, k) => {
  if (cost < 0 || s < 0 || life <= 0 || per < 1 || per > life || k <= 0 || life > 100000) return E.NUM;
  let book = cost;
  let d = 0;
  for (let i = 1; i <= per; i++) {
    d = Math.max(0, Math.min((book * k) / life, book - s));
    book -= d;
  }
  return d;
}, 4, 5, [0, 0, 0, 0, 2]);

// ---------- text ----------

def('UNICHAR', 1, 1, 'number', 'Returns the Unicode character for a number.', (a, c) => {
  const n = num(a[0], c);
  if (n instanceof FErr) return n;
  return n < 1 || n > 0x10ffff || (n >= 0xd800 && n < 0xe000) ? E.VALUE : String.fromCodePoint(Math.floor(n));
});
def('UNICODE', 1, 1, 'text', 'Returns the Unicode number of the first character.', (a, c) => {
  const s = str(a[0], c);
  return s instanceof FErr ? s : s ? s.codePointAt(0)! : E.VALUE;
});
for (const [name, dollar] of [['FIXED', false], ['DOLLAR', true]] as [string, boolean][])
  def(name, 1, dollar ? 2 : 3, dollar ? 'number, [decimals]' : 'number, [decimals], [no_commas]', dollar ? 'Converts a number to text in currency format.' : 'Formats a number as text with a fixed number of decimals.', (a, c) => {
    const x = num(a[0], c);
    const d = opt(a[1], c, 2);
    if (x instanceof FErr) return x;
    if (d instanceof FErr) return d;
    if (d > 127) return E.VALUE;
    const plain = !dollar && a[2] !== undefined && toBool(sv(a[2], c)) === true;
    const r = roundTo(Math.abs(x), Math.trunc(d), 'near');
    const [i, f] = r.toFixed(Math.min(100, Math.max(0, Math.trunc(d)))).split('.');
    const t = (dollar ? '$' : '') + (plain ? i : i.replace(/\B(?=(\d{3})+$)/g, ',')) + (f ? '.' + f : '');
    return x < 0 && r !== 0 ? (dollar ? `(${t})` : '-' + t) : t;
  });
for (const [name, before] of [['TEXTBEFORE', true], ['TEXTAFTER', false]] as [string, boolean][])
  def(name, 2, 6, 'text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found]', `Returns the text ${before ? 'before' : 'after'} a delimiter.`, (a, c) => {
    const s = str(a[0], c);
    const inst = opt(a[2], c, 1);
    const ci = opt(a[3], c, 0);
    const end = opt(a[4], c, 0);
    if (s instanceof FErr) return s;
    if (inst instanceof FErr) return inst;
    if (ci instanceof FErr) return ci;
    if (end instanceof FErr) return end;
    if (inst === 0) return E.VALUE;
    const ds = delims(a[1]);
    if (ds instanceof FErr) return ds;
    const hits = findDelims(s, ds, !!ci);
    if (end) {
      if (inst > 0) hits.push([s.length, s.length]);
      else hits.unshift([0, 0]);
    }
    const h = inst > 0 ? hits[Math.trunc(inst) - 1] : hits[hits.length + Math.trunc(inst)];
    if (!h) return a[5] === undefined ? E.NA : a[5];
    return before ? s.slice(0, h[0]) : s.slice(h[1]);
  });
function delims(a: Arg): string[] | FErr {
  const out: string[] = [];
  for (const row of toMatrix(a))
    for (const v of row) {
      const s = toStr(v);
      if (s instanceof FErr) return s;
      out.push(s);
    }
  return out;
}
function findDelims(s: string, ds: string[], ci: boolean): [number, number][] {
  const real = ds.filter(Boolean);
  if (!real.length) return [[0, 0]];
  const re = new RegExp(real.sort((x, y) => y.length - x.length).map((d) => d.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|'), ci ? 'gi' : 'g');
  return Array.from(s.matchAll(re), (m) => [m.index!, m.index! + m[0].length] as [number, number]);
}
def('TEXTSPLIT', 2, 6, 'text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with]', 'Splits text into columns and rows using delimiters.', (a, c) => {
  const s = str(a[0], c);
  if (s instanceof FErr) return s;
  const cd = a[1] === null ? [] : delims(a[1]);
  const rd = a[2] === undefined || a[2] === null ? [] : delims(a[2]);
  if (cd instanceof FErr) return cd;
  if (rd instanceof FErr) return rd;
  const skip = a[3] !== undefined && toBool(sv(a[3], c)) === true;
  const ci = opt(a[4], c, 0) === 1;
  const pad: Value = a[5] === undefined ? E.NA : sv(a[5], c);
  const cut = (t: string, ds: string[]) => {
    if (!ds.length) return [t];
    const out: string[] = [];
    let p = 0;
    for (const [x, y] of findDelims(t, ds, ci)) {
      out.push(t.slice(p, x));
      p = y;
    }
    out.push(t.slice(p));
    return skip ? out.filter(Boolean) : out;
  };
  const rows = cut(s, rd).map((r) => cut(r, cd));
  const w = Math.max(0, ...rows.map((r) => r.length));
  return arr(rows.map((r) => Array.from({ length: w }, (_, i) => (i < r.length ? r[i] : pad))));
}, { array: true });

// ---------- dates ----------

function holidaySet(a: Arg | undefined, c: Ctx): Set<number> | FErr {
  if (a === undefined || a === null) return new Set();
  const n = collectNums([a], c);
  return n instanceof FErr ? n : new Set(n.map(Math.floor));
}
/** Which weekdays (0 = Sunday) are days off: code 1-7, 11-17 or "0000011" (Monday first). */
function weekend(a: Arg | undefined, c: Ctx): boolean[] | FErr {
  const off = new Array<boolean>(7).fill(false);
  const v = a === undefined ? null : sv(a, c);
  if (v instanceof FErr) return v;
  if (typeof v === 'string') {
    if (!/^[01]{7}$/.test(v) || v === '1111111') return E.VALUE;
    for (let i = 0; i < 7; i++) off[(i + 1) % 7] = v[i] === '1';
    return off;
  }
  const k = v === null ? 1 : Number(v);
  if (k >= 1 && k <= 7) off[(k + 5) % 7] = off[(k + 6) % 7] = true;
  else if (k >= 11 && k <= 17) off[k - 11] = true;
  else return E.NUM;
  return off;
}
function networkdays(s: Arg, e: Arg, we: boolean[] | FErr, hol: Set<number> | FErr, c: Ctx): Value {
  let a = dateArg(s, c);
  let b = dateArg(e, c);
  if (a instanceof FErr) return a;
  if (b instanceof FErr) return b;
  if (we instanceof FErr) return we;
  if (hol instanceof FErr) return hol;
  a = Math.floor(a);
  b = Math.floor(b);
  const sign = b < a ? -1 : 1;
  if (b < a) [a, b] = [b, a];
  let n = Math.floor((b - a + 1) / 7) * we.filter((x) => !x).length;
  for (let d = b - ((b - a + 1) % 7) + 1; d <= b; d++) if (!we[weekdayOf(d)]) n++;
  for (const h of hol) if (h >= a && h <= b && !we[weekdayOf(h)]) n--;
  return n * sign;
}
function workday(s: Arg, days: Arg, we: boolean[] | FErr, hol: Set<number> | FErr, c: Ctx): Value {
  const a = dateArg(s, c);
  const n = num(days, c);
  if (a instanceof FErr) return a;
  if (n instanceof FErr) return n;
  if (we instanceof FErr) return we;
  if (hol instanceof FErr) return hol;
  let left = Math.min(Math.abs(Math.trunc(n)), 3_000_000);
  const step = n < 0 ? -1 : 1;
  let d = Math.floor(a);
  while (left > 0) {
    d += step;
    if (!we[weekdayOf(d)] && !hol.has(d)) left--;
    if (d < 0) return E.NUM;
  }
  return d;
}
def('NETWORKDAYS', 2, 3, 'start_date, end_date, [holidays]', 'Returns the number of whole workdays between two dates.', (a, c) => networkdays(a[0], a[1], weekend(undefined, c), holidaySet(a[2], c), c));
def('NETWORKDAYS.INTL', 2, 4, 'start_date, end_date, [weekend], [holidays]', 'Returns the number of workdays between two dates with custom weekends.', (a, c) => networkdays(a[0], a[1], weekend(a[2], c), holidaySet(a[3], c), c));
def('WORKDAY', 2, 3, 'start_date, days, [holidays]', 'Returns the date a number of workdays before or after a date.', (a, c) => workday(a[0], a[1], weekend(undefined, c), holidaySet(a[2], c), c));
def('WORKDAY.INTL', 2, 4, 'start_date, days, [weekend], [holidays]', 'Returns the date a number of workdays away, with custom weekends.', (a, c) => workday(a[0], a[1], weekend(a[2], c), holidaySet(a[3], c), c));
function isoWeek(n: number): number {
  const thu = Math.floor(n) - ((weekdayOf(n) + 6) % 7) + 3;
  return Math.floor((thu - ymdToSerial(serialToYmd(thu).y, 1, 1)) / 7) + 1;
}
def('ISOWEEKNUM', 1, 1, 'date', 'Returns the ISO week number of the year for a date.', (a, c) => {
  const n = dateArg(a[0], c);
  return n instanceof FErr ? n : isoWeek(n);
});
def('WEEKNUM', 1, 2, 'serial_number, [return_type]', 'Returns the week number of a date in the year.', (a, c) => {
  const n = dateArg(a[0], c);
  const t = opt(a[1], c, 1);
  if (n instanceof FErr) return n;
  if (t instanceof FErr) return t;
  if (t === 21) return isoWeek(n);
  const first = t === 1 ? 0 : t === 2 ? 1 : t >= 11 && t <= 17 ? (t - 10) % 7 : -1; // weekday that starts a week
  if (first < 0) return E.NUM;
  const jan1 = ymdToSerial(serialToYmd(n).y, 1, 1);
  return Math.floor((Math.floor(n) - jan1 + ((weekdayOf(jan1) - first + 7) % 7)) / 7) + 1;
});
function days360(a: number, b: number, eu: boolean): number {
  const s = serialToYmd(a);
  const e = serialToYmd(b);
  const lastFeb = (x: typeof s) => x.m === 2 && x.d === new Date(Date.UTC(x.y, 2, 0)).getUTCDate();
  if (eu) {
    s.d = Math.min(s.d, 30);
    e.d = Math.min(e.d, 30);
  } else {
    if (lastFeb(s)) {
      if (lastFeb(e)) e.d = 30;
      s.d = 30;
    }
    if (e.d === 31 && s.d >= 30) e.d = 30;
    if (s.d === 31) s.d = 30;
  }
  return (e.y - s.y) * 360 + (e.m - s.m) * 30 + e.d - s.d;
}
defNum('DAYS360', 'start_date, end_date, [method]', 'Returns the number of days between two dates based on a 360-day year.', (a, b, m) => days360(a, b, !!m), 2, 3);
defNum('YEARFRAC', 'start_date, end_date, [basis]', 'Returns the fraction of the year between two dates.', (a, b, basis) => {
  a = Math.floor(a);
  b = Math.floor(b);
  if (a > b) [a, b] = [b, a];
  if (basis === 0) return days360(a, b, false) / 360;
  if (basis === 4) return days360(a, b, true) / 360;
  if (basis === 2) return (b - a) / 360;
  if (basis === 3) return (b - a) / 365;
  if (basis !== 1) return E.NUM;
  const y1 = serialToYmd(a).y;
  const s = serialToYmd(a);
  const e = serialToYmd(b);
  const y2 = e.y;
  // within one year of each other: that year's length, else the average over the years touched
  if (y1 === y2 || (y2 === y1 + 1 && (e.m < s.m || (e.m === s.m && e.d <= s.d)))) {
    let leap = false;
    for (let y = y1; y <= y2; y++) {
      if (new Date(Date.UTC(y, 2, 0)).getUTCDate() !== 29) continue;
      const feb29 = ymdToSerial(y, 2, 29);
      if (y1 === y2 || (feb29 >= a && feb29 <= b)) leap = true;
    }
    return (b - a) / (leap ? 366 : 365);
  }
  return (b - a) / ((ymdToSerial(y2 + 1, 1, 1) - ymdToSerial(y1, 1, 1)) / (y2 - y1 + 1));
}, 2, 3);

// ---------- information & references ----------

def('ERROR.TYPE', 1, 1, 'error_val', 'Returns a number corresponding to an error type.', (a, c) => {
  const v = sv(a[0], c);
  const i = v instanceof FErr ? ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'].indexOf(v.code) : -1;
  return i >= 0 ? i + 1 : v === E.SPILL ? 9 : v === E.CALC ? 14 : E.NA;
});
def('TYPE', 1, 1, 'value', 'Returns a number indicating the data type of a value.', (a, c) => {
  if (isArr(a[0]) || (isRange(a[0]) && (a[0].r1 !== a[0].r2 || a[0].c1 !== a[0].c2))) return 64;
  const v = sv(a[0], c);
  return v instanceof FErr ? 16 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 1;
});
lazy('ISREF', 1, 1, 'value', 'Returns TRUE if the value is a reference.', (a, _c, ev) => isRange(ev(a[0])));
lazy('ISFORMULA', 1, 1, 'reference', 'Returns TRUE if the cell contains a formula.', (a, _c, ev) => {
  const r = ev(a[0]);
  return isRange(r) ? formulaAt(r) !== undefined : E.VALUE;
});
lazy('FORMULATEXT', 1, 1, 'reference', 'Returns a formula as text.', (a, _c, ev) => {
  const r = ev(a[0]);
  const f = isRange(r) ? formulaAt(r) : undefined;
  return f === undefined ? E.NA : '=' + f;
});
function formulaAt(r: Extract<Arg, { k: 'rng' }>): string | undefined {
  return (r.sheet.cells.get(r.r1 * MAX_COLS + r.c1) as { f?: string } | undefined)?.f;
}
def('ADDRESS', 2, 5, 'row_num, column_num, [abs_num], [a1], [sheet_text]', 'Returns a cell address as text.', (a, c) => {
  const n = nums([a[0], a[1], a[2]], c, [0, 0, 1]);
  if (n instanceof FErr) return n;
  const [r, k, abs] = n.map(Math.trunc);
  if (r < 1 || k < 1 || r > MAX_ROWS || k > MAX_COLS || abs < 1 || abs > 4) return E.VALUE;
  const useA1 = a[3] === undefined || a[3] === null || toBool(sv(a[3], c)) !== false;
  const sheet = a[4] === undefined ? '' : str(a[4], c);
  if (sheet instanceof FErr) return sheet;
  const absR = abs === 1 || abs === 2;
  const absC = abs === 1 || abs === 3;
  return (sheet ? quoteSheet(sheet) + '!' : '') + (useA1 ? a1(r - 1, k - 1, absR, absC) : `R${absR ? r : `[${r}]`}C${absC ? k : `[${k}]`}`);
});
def('INDIRECT', 1, 2, 'ref_text, [a1]', 'Returns the reference specified by a text string.', (a, c) => {
  const s = str(a[0], c);
  if (s instanceof FErr) return s;
  if (a[1] !== undefined && toBool(sv(a[1], c)) === false) return E.REF; // R1C1 text is not supported
  try {
    const n = parseFormula(s);
    if (n.k !== 'ref' && n.k !== 'range' && n.k !== 'name') return E.REF;
    const r = evalArg(n, { ...c, vars: undefined });
    return isRange(r) ? r : E.REF;
  } catch (e) {
    if (e instanceof ParseError) return E.REF;
    throw e;
  }
}, { volatile: true });
def('OFFSET', 3, 5, 'reference, rows, cols, [height], [width]', 'Returns a reference offset from a given reference.', (a, c) => {
  const r = a[0];
  if (!isRange(r)) return E.VALUE;
  const n = nums([a[1], a[2], a[3], a[4]], c, [0, 0, r.r2 - r.r1 + 1, r.c2 - r.c1 + 1]);
  if (n instanceof FErr) return n;
  const [dr, dc, h, w] = n.map(Math.trunc);
  if (!h || !w) return E.REF;
  const r1 = r.r1 + dr + (h < 0 ? h + 1 : 0);
  const c1 = r.c1 + dc + (w < 0 ? w + 1 : 0);
  const r2 = r1 + Math.abs(h) - 1;
  const c2 = c1 + Math.abs(w) - 1;
  return r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS ? E.REF : { k: 'rng', sheet: r.sheet, r1, c1, r2, c2 };
}, { volatile: true });
def('HYPERLINK', 1, 2, 'link_location, [friendly_name]', 'Creates a link. Ctrl+click (or click) the cell to open it.', (a, c) => (a[1] === undefined ? str(a[0], c) : sv(a[1], c)));
def('SINGLE', 1, 1, 'value', 'The one value of a range that lies in the row or column of the formula (written @).', (a, c) => sv(a[0], c));
def('ANCHORARRAY', 1, 1, 'reference', 'Everything spilled from a cell (written A1#).', (a, c) => {
  const r = a[0];
  if (!isRange(r)) return E.REF;
  const sp = c.wb.spillSize?.(r.sheet, r.r1, r.c1);
  return sp ? { k: 'rng', sheet: r.sheet, r1: r.r1, c1: r.c1, r2: r.r1 + sp.rows - 1, c2: r.c1 + sp.cols - 1 } : E.REF;
});
def('SHEETS', 0, 0, '', 'Returns the number of sheets.', (_a, c) => (c.wb as unknown as { sheets?: unknown[] }).sheets?.length ?? 1);
lazy('LET', 3, INF, 'name1, value1, calculation_or_name2, ...', 'Gives names to results so a formula can reuse them.', (a, c) => {
  if (a.length % 2 === 0) return E.VALUE;
  const vars = new Map(c.vars);
  const inner: Ctx = { ...c, vars };
  for (let i = 0; i + 1 < a.length; i += 2) {
    const n = a[i];
    if (n.k !== 'name') return E.NAME;
    vars.set(n.name.toLowerCase(), evalArg(a[i + 1], inner));
  }
  return evalNode(a[a.length - 1], inner);
});

// ---------- dynamic arrays ----------

const DYN = { array: true };
def('SEQUENCE', 1, 4, 'rows, [columns], [start], [step]', 'Generates a list of sequential numbers.', (a, c) => {
  const n = nums([a[0], a[1], a[2], a[3]], c, [1, 1, 1, 1]);
  if (n instanceof FErr) return n;
  const [r, k] = [Math.trunc(n[0]), Math.trunc(n[1])];
  if (r < 1 || k < 1) return E.CALC;
  if (r * k > 1_000_000) return E.NUM;
  return arr(Array.from({ length: r }, (_, i) => Array.from({ length: k }, (_, j) => n[2] + n[3] * (i * k + j))));
}, DYN);
def('RANDARRAY', 0, 5, '[rows], [columns], [min], [max], [whole_number]', 'Returns an array of random numbers.', (a, c) => {
  const n = nums([a[0], a[1], a[2], a[3]], c, [1, 1, 0, 1]);
  if (n instanceof FErr) return n;
  const [r, k, lo, hi] = n;
  const whole = a[4] !== undefined && toBool(sv(a[4], c)) === true;
  if (r < 1 || k < 1 || lo > hi || r * k > 1_000_000) return E.VALUE;
  const one = () => (whole ? Math.floor(Math.random() * (Math.floor(hi) - Math.ceil(lo) + 1)) + Math.ceil(lo) : lo + Math.random() * (hi - lo));
  return arr(Array.from({ length: Math.trunc(r) }, () => Array.from({ length: Math.trunc(k) }, one)));
}, { array: true, volatile: true });
def('TRANSPOSE', 1, 1, 'array', 'Turns rows into columns and columns into rows.', (a) => {
  const m = toMatrix(a[0]);
  return arr(m[0].map((_, j) => m.map((row) => row[j])));
}, DYN);
def('FILTER', 2, 3, 'array, include, [if_empty]', 'Filters a range based on criteria you define.', (a, c) => {
  const m = toMatrix(a[0]);
  const inc = toMatrix(a[1]);
  const flag = (v: Value | undefined) => toBool(v ?? null);
  const byRow = inc[0].length === 1 && (inc.length >= m.length || m.length === 1);
  const byCol = !byRow && inc.length === 1 && inc[0].length === m[0].length;
  if (!byRow && !byCol) return E.VALUE;
  const keep: boolean[] = [];
  for (let i = 0; i < (byRow ? m.length : m[0].length); i++) {
    const b = flag(byRow ? inc[i]?.[0] : inc[0][i]);
    if (b instanceof FErr) return b;
    keep.push(b);
  }
  const out = byRow ? m.filter((_, i) => keep[i]) : m.map((row) => row.filter((_, j) => keep[j]));
  return out.length && out[0].length ? arr(out) : a[2] === undefined ? E.CALC : scalar(a[2], c);
}, DYN);
const flip = (m: Value[][]) => m[0].map((_, j) => m.map((row) => row[j]));
/** Sort order Excel uses: numbers, text, booleans, errors; blanks last either way. */
function orderOf(a: Value, b: Value, dir: number): number {
  if (a === null || b === null) return a === b ? 0 : a === null ? 1 : -1;
  const ea = a instanceof FErr;
  const eb = b instanceof FErr;
  if (ea || eb) return ea && eb ? 0 : (ea ? 1 : -1) * dir;
  return compareValues(a, b) * dir;
}
def('SORT', 1, 4, 'array, [sort_index], [sort_order], [by_col]', 'Sorts the contents of a range or array.', (a, c) => {
  const byCol = a[3] !== undefined && toBool(sv(a[3], c)) === true;
  const m = byCol ? flip(toMatrix(a[0])) : toMatrix(a[0]);
  const idx = a[1] === undefined || a[1] === null ? [1] : collectNums([a[1]], c);
  const ord = a[2] === undefined || a[2] === null ? [1] : collectNums([a[2]], c);
  if (idx instanceof FErr) return idx;
  if (ord instanceof FErr) return ord;
  if (idx.some((i) => i < 1 || i > m[0].length) || ord.some((o) => o !== 1 && o !== -1)) return E.VALUE;
  const out = m.slice().sort((x, y) => {
    for (let k = 0; k < idx.length; k++) {
      const d = orderOf(x[Math.trunc(idx[k]) - 1], y[Math.trunc(idx[k]) - 1], ord[k] ?? ord[0]);
      if (d) return d;
    }
    return 0;
  });
  return arr(byCol ? flip(out) : out);
}, DYN);
def('SORTBY', 2, INF, 'array, by_array1, [sort_order1], ...', 'Sorts a range based on the values in another range.', (a, c) => {
  const m = toMatrix(a[0]);
  const keys: { v: Value[]; dir: number }[] = [];
  for (let i = 1; i < a.length; i += 2) {
    const v = toMatrix(a[i]).flat();
    const o = opt(a[i + 1], c, 1);
    if (o instanceof FErr) return o;
    if (o !== 1 && o !== -1) return E.VALUE;
    keys.push({ v, dir: o });
  }
  const across = m.length === 1 && m[0].length > 1;
  const src = across ? flip(m) : m;
  if (keys.some((k) => k.v.length !== src.length)) return E.VALUE;
  const order = src.map((_, i) => i).sort((x, y) => {
    for (const k of keys) {
      const d = orderOf(k.v[x], k.v[y], k.dir);
      if (d) return d;
    }
    return x - y;
  });
  const out = order.map((i) => src[i]);
  return arr(across ? flip(out) : out);
}, DYN);
def('UNIQUE', 1, 3, 'array, [by_col], [exactly_once]', 'Returns the unique values from a range or array.', (a, c) => {
  const byCol = a[1] !== undefined && toBool(sv(a[1], c)) === true;
  const once = a[2] !== undefined && toBool(sv(a[2], c)) === true;
  const m = byCol ? flip(toMatrix(a[0])) : toMatrix(a[0]);
  const seen = new Map<string, { row: Value[]; n: number }>();
  for (const row of m) {
    const k = JSON.stringify(row.map((v) => (v instanceof FErr ? ['e', v.code] : typeof v === 'string' ? v.toLowerCase() : v)));
    const s = seen.get(k);
    if (s) s.n++;
    else seen.set(k, { row, n: 1 });
  }
  const out = Array.from(seen.values()).filter((s) => !once || s.n === 1).map((s) => s.row);
  return out.length ? arr(byCol ? flip(out) : out) : E.CALC;
}, DYN);
for (const [name, take] of [['TAKE', true], ['DROP', false]] as [string, boolean][])
  def(name, 2, 3, 'array, rows, [columns]', take ? 'Returns rows or columns from the start or end of an array.' : 'Leaves out rows or columns from the start or end of an array.', (a, c) => {
    const n = nums([a[1], a[2]], c, take ? [Infinity, Infinity] : [0, 0]);
    if (n instanceof FErr) return n;
    const cut = <T>(l: T[], k: number): T[] => (take ? (k >= 0 ? l.slice(0, k) : l.slice(Math.max(0, l.length + k))) : k >= 0 ? l.slice(k) : l.slice(0, Math.max(0, l.length + k)));
    const rows = cut(toMatrix(a[0]), Number.isFinite(n[0]) ? Math.trunc(n[0]) : n[0]);
    return arr(rows.map((r) => cut(r, Number.isFinite(n[1]) ? Math.trunc(n[1]) : n[1])));
  }, DYN);
for (const [name, rowsWise] of [['CHOOSEROWS', true], ['CHOOSECOLS', false]] as [string, boolean][])
  def(name, 2, INF, `array, ${rowsWise ? 'row' : 'col'}_num1, ...`, `Returns the chosen ${rowsWise ? 'rows' : 'columns'} of an array.`, (a, c) => {
    const m = rowsWise ? toMatrix(a[0]) : flip(toMatrix(a[0]));
    const n = collectNums(a.slice(1), c);
    if (n instanceof FErr) return n;
    const out: Value[][] = [];
    for (const k of n.map(Math.trunc)) {
      const row = m[k > 0 ? k - 1 : m.length + k];
      if (!k || !row) return E.VALUE;
      out.push(row);
    }
    return arr(rowsWise ? out : flip(out));
  }, DYN);
for (const [name, down] of [['VSTACK', true], ['HSTACK', false]] as [string, boolean][])
  def(name, 1, INF, 'array1, [array2], ...', down ? 'Stacks arrays on top of each other.' : 'Puts arrays side by side.', (a) => {
    const ms = a.map((x) => (down ? toMatrix(x) : flip(toMatrix(x))));
    const w = Math.max(...ms.map((m) => m[0].length));
    const out = ms.flatMap((m) => m.map((row) => Array.from({ length: w }, (_, i) => (i < row.length ? row[i] : E.NA) as Value)));
    return arr(down ? out : flip(out));
  }, DYN);
for (const name of ['TOCOL', 'TOROW'])
  def(name, 1, 3, 'array, [ignore], [scan_by_column]', `Returns an array as one ${name === 'TOCOL' ? 'column' : 'row'}.`, (a, c) => {
    const ig = opt(a[1], c, 0);
    if (ig instanceof FErr) return ig;
    const m = a[2] !== undefined && toBool(sv(a[2], c)) === true ? flip(toMatrix(a[0])) : toMatrix(a[0]);
    const list = m.flat().filter((v) => !((ig === 1 || ig === 3) && v === null) && !((ig === 2 || ig === 3) && v instanceof FErr));
    return arr(name === 'TOCOL' ? list.map((v) => [v]) : list.length ? [list] : []);
  }, DYN);

// ---------- which arguments run once per element ----------

const LIFT_ALL = `ABS SIGN INT TRUNC MOD POWER SQRT EXP LN LOG10 LOG SIN COS TAN ATAN DEGREES RADIANS ROUND ROUNDUP ROUNDDOWN CEILING FLOOR
NOT ISNUMBER ISTEXT ISNONTEXT ISLOGICAL ISBLANK ISERROR ISERR ISNA ISEVEN ISODD LEFT RIGHT MID LEN UPPER LOWER PROPER TRIM CLEAN EXACT REPT
CHAR CODE VALUE FIND SEARCH SUBSTITUTE REPLACE TEXT NUMBERVALUE DATE TIME YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY DATEVALUE TIMEVALUE DAYS
EDATE EOMONTH DATEDIF ASIN ACOS SINH COSH TANH ATAN2 QUOTIENT EVEN ODD MROUND CEILING.MATH FLOOR.MATH FACT COMBIN PERMUT UNICHAR UNICODE
FIXED DOLLAR ISOWEEKNUM WEEKNUM DAYS360 YEARFRAC NORM.DIST NORMDIST NORM.S.DIST NORMSDIST NORM.INV NORMINV NORM.S.INV NORMSINV STANDARDIZE
BINOM.DIST BINOMDIST POISSON.DIST POISSON PMT FV PV NPER IPMT PPMT RATE EFFECT NOMINAL SLN SYD DDB ADDRESS ERROR.TYPE`;
for (const n of LIFT_ALL.split(/\s+/)) lift(n, 'all');
for (const n of ['VLOOKUP', 'HLOOKUP', 'MATCH', 'XMATCH', 'XLOOKUP', 'LOOKUP', 'RANK', 'RANK.EQ', 'RANK.AVG', 'FORECAST', 'FORECAST.LINEAR', 'TEXTBEFORE', 'TEXTAFTER', 'HYPERLINK']) lift(n, [0]);
for (const n of ['COUNTIF', 'SUMIF', 'AVERAGEIF', 'LARGE', 'SMALL', 'PERCENTILE', 'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE', 'QUARTILE.INC', 'QUARTILE.EXC', 'PERCENTRANK', 'PERCENTRANK.INC', 'PERCENTRANK.EXC']) lift(n, [1]);
lift('COUNTIFS', Array.from({ length: 60 }, (_, i) => i * 2 + 1));
for (const n of ['SUMIFS', 'AVERAGEIFS', 'MINIFS', 'MAXIFS']) lift(n, Array.from({ length: 60 }, (_, i) => i * 2 + 2));
for (const n of ['NETWORKDAYS', 'NETWORKDAYS.INTL', 'WORKDAY', 'WORKDAY.INTL']) lift(n, [0, 1]);
function lift(name: string, which: FuncDef['lift']) {
  const d = FUNCS.get(name);
  if (!d) throw new Error('No such function: ' + name);
  d.lift = which;
}
for (const n of ['INDIRECT', 'OFFSET']) FUNCS.get(n)!.dynamic = true;
