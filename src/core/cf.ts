// Conditional formatting evaluation.
import { cellKey } from './addr';
import { Ctx, compareValues, evaluate, numToStr, parseNumberText } from './eval';
import { wildcardRe } from './functions';
import { CFPoint, CFRule, Sheet, Workbook } from './model';
import { Node, parseFormula, shiftFormula } from './parser';
import { FErr, Value } from './values';

export interface CFResult {
  color?: string;
  fill?: string;
  bold?: boolean;
  italic?: boolean;
  bar?: { pct: number; color: string };
  icon?: { set: string; i: number; hideValue: boolean };
}

/** Number of icons in an icon set ("3Arrows" -> 3). */
export function iconCount(set: string): number {
  const n = parseInt(set, 10);
  return n >= 3 && n <= 5 ? n : 3;
}

/** Default thresholds Excel uses for a new icon set: equal percent steps. */
export function defaultThresholds(n: number): CFRule['thresholds'] {
  return Array.from({ length: n }, (_, k) => ({ type: 'percent' as const, val: String(Math.round((k * 100) / n)) }));
}

interface RuleStats {
  version: number;
  min: number;
  max: number;
  mid: number;
  avg: number;
  sd: number;
  errors: boolean;
  counts?: Map<string, number>;
  sorted?: number[];
}

const astCache = new Map<string, Node | null>();
function parseCached(f: string): Node | null {
  let a = astCache.get(f);
  if (a === undefined) {
    try {
      a = parseFormula(f);
    } catch {
      a = null;
    }
    if (astCache.size > 2000) astCache.clear();
    astCache.set(f, a);
  }
  return a;
}

function evalText(wb: Workbook, sheet: Sheet, r: number, c: number, text: string): Value {
  const t = text.trim();
  if (t === '') return null;
  const f = t.startsWith('=') ? t.slice(1) : t;
  if (!t.startsWith('=')) {
    const n = parseNumberText(t);
    if (n !== null) return n;
    if (/^".*"$/.test(t)) return t.slice(1, -1);
    if (/^(true|false)$/i.test(t)) return t.toLowerCase() === 'true';
    return t;
  }
  const ast = parseCached(f);
  if (!ast) return null;
  const ctx: Ctx = { wb, sheet, row: r, col: c };
  try {
    return evaluate(ast, ctx);
  } catch {
    return null;
  }
}

const plainText = (v: Value): string => (v === null ? '' : typeof v === 'number' ? numToStr(v) : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
/** Duplicates are counted like COUNTIF does: the number 10 and the text "10" are the same. */
const countKey = (v: Value): string => (v instanceof FErr ? 'e:' + v.code : typeof v === 'boolean' ? 'b:' + v : plainText(v).toLowerCase());

const hexToRgb = (h: string): [number, number, number] => {
  const m = /^#?([0-9a-f]{6})$/i.exec(h);
  if (!m) return [255, 255, 255];
  const n = parseInt(m[1], 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
};
const lerp = (a: string, b: string, t: number): string => {
  const x = hexToRgb(a);
  const y = hexToRgb(b);
  const o = x.map((v, i) => Math.round(v + (y[i] - v) * t));
  return '#' + o.map((v) => v.toString(16).padStart(2, '0')).join('');
};

export class CFEngine {
  private stats = new Map<number, RuleStats>();
  constructor(private wb: Workbook) {}

  private statsFor(sheet: Sheet, rule: CFRule): RuleStats {
    let st = this.stats.get(rule.id);
    if (st && st.version === this.wb.dataVersion) return st;
    const nums: number[] = [];
    const counts = new Map<string, number>();
    const { r1, c1, r2, c2 } = rule.rect;
    const area = (r2 - r1 + 1) * (c2 - c1 + 1);
    let filled = 0;
    let errors = false;
    const visit = (cell: { v: Value } | undefined) => {
      if (!cell || cell.v === null) return;
      filled++;
      if (cell.v instanceof FErr) errors = true;
      if (typeof cell.v === 'number') nums.push(cell.v);
      if (rule.type === 'dup' || rule.type === 'unique') {
        const k = countKey(cell.v);
        counts.set(k, (counts.get(k) ?? 0) + 1);
      }
    };
    if (area <= sheet.cells.size * 2 || area < 5000) {
      const rr2 = Math.min(r2, Math.max(r1, sheet.maxRow));
      const cc2 = Math.min(c2, Math.max(c1, sheet.maxCol));
      for (let r = r1; r <= rr2; r++) for (let c = c1; c <= cc2; c++) visit(sheet.cells.get(cellKey(r, c)));
    } else {
      for (const [k, cell] of sheet.cells) {
        const r = Math.floor(k / 16384);
        const c = k % 16384;
        if (r >= r1 && r <= r2 && c >= c1 && c <= c2) visit(cell);
      }
    }
    if (area > filled) counts.set('', (counts.get('') ?? 0) + area - filled); // empty cells count as empty texts
    nums.sort((a, b) => a - b);
    const min = nums.length ? nums[0] : 0;
    const max = nums.length ? nums[nums.length - 1] : 0;
    const mid = nums.length ? (nums.length % 2 ? nums[nums.length >> 1] : (nums[(nums.length >> 1) - 1] + nums[nums.length >> 1]) / 2) : 0;
    const avg = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
    const sd = nums.length ? Math.sqrt(nums.reduce((a, b) => a + (b - avg) * (b - avg), 0) / nums.length) : 0;
    st = { version: this.wb.dataVersion, min, max, mid, avg, sd, errors, counts, sorted: nums };
    this.stats.set(rule.id, st);
    this.pruneStats();
    return st;
  }

  /** Drop stats of rules that no longer exist on any sheet. */
  private pruneStats(): void {
    const live = new Set<number>();
    for (const sh of this.wb.sheets) for (const r of sh.cf) live.add(r.id);
    if (this.stats.size <= live.size) return;
    for (const id of Array.from(this.stats.keys())) if (!live.has(id)) this.stats.delete(id);
  }

  /** Combine all rules affecting a cell. */
  evaluate(sheet: Sheet, r: number, c: number): CFResult | null {
    if (!sheet.cf.length) return null;
    let out: CFResult | null = null;
    const cell = sheet.cells.get(cellKey(r, c));
    const v: Value = cell ? cell.v : null;
    for (const rule of sheet.cf) {
      const { r1, c1, r2, c2 } = rule.rect;
      if (r < r1 || r > r2 || c < c1 || c > c2) continue;
      const res = this.applyRule(sheet, rule, r, c, v);
      if (!res) continue;
      if (!out) out = {};
      if (res.color && !out.color) out.color = res.color;
      if (res.fill && !out.fill) out.fill = res.fill;
      if (res.bold && out.bold === undefined) out.bold = res.bold;
      if (res.italic && out.italic === undefined) out.italic = res.italic;
      if (res.bar && !out.bar) out.bar = res.bar;
      if (res.icon && !out.icon) out.icon = res.icon;
      if (rule.stop) break;
    }
    return out;
  }

  private thresholdValue(sheet: Sheet, t: { type: string; val: string }, st: RuleStats, r: number, c: number): number | null {
    if (t.type === 'percent') {
      const p = parseFloat(t.val);
      return Number.isFinite(p) ? st.min + ((st.max - st.min) * p) / 100 : null;
    }
    if (t.type === 'percentile') {
      const p = parseFloat(t.val);
      const a = st.sorted ?? [];
      if (!Number.isFinite(p) || !a.length) return null;
      const pos = ((a.length - 1) * Math.min(100, Math.max(0, p))) / 100;
      const lo = Math.floor(pos);
      return a[lo] + (a[Math.min(a.length - 1, lo + 1)] - a[lo]) * (pos - lo);
    }
    const n = Number(t.val);
    if (t.type === 'num' && Number.isFinite(n)) return n;
    // a formula (or a non-numeric "num"): evaluate it like a formula rule
    const ast = parseCached(t.val.replace(/^=/, ''));
    if (!ast) return null;
    try {
      const res = evaluate(ast, { wb: this.wb, sheet, row: r, col: c });
      return typeof res === 'number' ? res : null;
    } catch {
      return null;
    }
  }

  private applyRule(sheet: Sheet, rule: CFRule, r: number, c: number, v: Value): CFResult | null {
    const style = rule.style ?? {};
    const hit = (): CFResult => ({ color: style.color, fill: style.fill, bold: style.bold, italic: style.italic });
    switch (rule.type) {
      case 'cell': {
        // compares like a formula does: an empty cell is 0 or "", and numbers come before texts before TRUE and FALSE
        if (v instanceof FErr) return null;
        // A formula operand is written for the rule's first cell and follows each cell, like Excel.
        const operand = (t: string) => evalText(this.wb, sheet, r, c, t.trim().startsWith('=') ? '=' + shiftFormula(t.trim().slice(1), r - rule.rect.r1, c - rule.rect.c1) : t);
        const a = operand(rule.v1 ?? '');
        if (a instanceof FErr) return null;
        const op = rule.op ?? '>';
        if (op === 'between' || op === 'notbetween') {
          const b = operand(rule.v2 ?? '');
          if (b instanceof FErr) return null;
          const [lo, hi] = compareValues(a, b) <= 0 ? [a, b] : [b, a];
          const inside = compareValues(v, lo) >= 0 && compareValues(v, hi) <= 0;
          return (op === 'between') === inside ? hit() : null;
        }
        const cmp = compareValues(v, a);
        const ok = op === '>' ? cmp > 0 : op === '<' ? cmp < 0 : op === '>=' ? cmp >= 0 : op === '<=' ? cmp <= 0 : op === '=' ? cmp === 0 : cmp !== 0;
        return ok ? hit() : null;
      }
      case 'text': {
        // Excel looks at the value, not at how it is shown, and "contains" knows the * and ? wildcards
        const op = rule.op ?? 'contains';
        if (v instanceof FErr) return op === 'notcontains' ? hit() : null;
        const text = plainText(v).toLowerCase();
        const q = (rule.v1 ?? '').toLowerCase();
        const has = /[*?~]/.test(q) ? wildcardRe('*' + (q === '~' ? '' : q) + '*').test(text) : text.includes(q);
        const ok = op === 'contains' ? has && v !== null : op === 'notcontains' ? !has || v === null : op === 'begins' ? text.startsWith(q) : text.endsWith(q);
        return ok && (v !== null || op === 'notcontains') ? hit() : null;
      }
      case 'dup':
      case 'unique': {
        if (v === null) return null;
        const st = this.statsFor(sheet, rule);
        const n = st.counts!.get(countKey(v)) ?? 0;
        return (rule.type === 'dup' ? n > 1 : n === 1) ? hit() : null;
      }
      case 'top':
      case 'bottom': {
        if (typeof v !== 'number') return null;
        const st = this.statsFor(sheet, rule);
        const arr = st.sorted!;
        const n = Math.max(1, rule.percent ? Math.floor((arr.length * (rule.n ?? 10)) / 100) : rule.n ?? 10);
        if (rule.type === 'top') return v >= arr[Math.max(0, arr.length - n)] ? hit() : null;
        return v <= arr[Math.min(arr.length - 1, n - 1)] ? hit() : null;
      }
      case 'above':
      case 'below': {
        if (typeof v !== 'number') return null;
        const st = this.statsFor(sheet, rule);
        if (rule.stdDev && st.errors) return null;
        const off = (rule.stdDev ?? 0) * st.sd;
        const ok = rule.type === 'above' ? (rule.equal ? v >= st.avg + off : v > st.avg + off) : rule.equal ? v <= st.avg - off : v < st.avg - off;
        return ok ? hit() : null;
      }
      case 'formula': {
        const base = (rule.v1 ?? '').replace(/^=/, '');
        const f = shiftFormula(base, r - rule.rect.r1, c - rule.rect.c1);
        const ast = parseCached(f);
        if (!ast) return null;
        const ctx: Ctx = { wb: this.wb, sheet, row: r, col: c };
        let res: Value;
        try {
          res = evaluate(ast, ctx);
        } catch {
          return null;
        }
        const truthy = typeof res === 'boolean' ? res : typeof res === 'number' ? res !== 0 : typeof res === 'string' && /^true$/i.test(res);
        return truthy ? hit() : null;
      }
      case 'scale': {
        if (typeof v !== 'number') return null;
        const st = this.statsFor(sheet, rule);
        const cols = rule.colors ?? ['#f8696b', '#63be7b'];
        const points = rule.points?.length === cols.length ? rule.points : cols.map((_, k): CFPoint => (k === 0 ? { type: 'min' } : k === cols.length - 1 ? { type: 'max' } : { type: 'percentile', val: '50' }));
        const at = points.map((p) => (p.type === 'min' ? st.min : p.type === 'max' ? st.max : this.thresholdValue(sheet, { type: p.type, val: p.val ?? '0' }, st, r, c)));
        if (at.some((x) => x === null)) return null;
        const ends = [at[0]!, at[at.length - 1]!].sort((x, y) => x - y);
        const stops = at.length === 3 ? [ends[0], Math.min(ends[1], Math.max(ends[0], at[1]!)), ends[1]] : ends;
        const k = stops.length === 3 && (v > stops[1] || (v === stops[1] && at[1] === ends[1])) ? 1 : 0;
        const [lo, hi] = [stops[k], stops[k + 1]];
        // lowest and highest the same: the last color of this part, except when every value is equal
        const t = hi === lo ? (st.max === st.min && stops.length === 2 ? 0 : 1) : (v - lo) / (hi - lo);
        return { fill: lerp(cols[k], cols[k + 1], Math.min(1, Math.max(0, t))) };
      }
      case 'bar': {
        if (typeof v !== 'number') return null;
        const st = this.statsFor(sheet, rule);
        const lo = Math.min(0, st.min);
        const pct = st.max === lo ? 1 : Math.max(0.03, (v - lo) / (st.max - lo));
        return { bar: { pct: Math.min(1, pct), color: rule.barColor ?? '#638ec6' } };
      }
      case 'icons': {
        if (typeof v !== 'number') return null;
        const set = rule.iconSet ?? '3TrafficLights1';
        const n = iconCount(set);
        const st = this.statsFor(sheet, rule);
        const th = rule.thresholds && rule.thresholds.length === n ? rule.thresholds : defaultThresholds(n)!;
        let i = 0;
        for (let k = n - 1; k >= 1; k--) {
          const t = this.thresholdValue(sheet, th[k], st, r, c);
          if (t === null) continue;
          if (th[k].gt ? v > t : v >= t) {
            i = k;
            break;
          }
        }
        return { icon: { set, i: rule.reverse ? n - 1 - i : i, hideValue: !!rule.iconOnly } };
      }
    }
    return null;
  }
}
