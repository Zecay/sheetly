// Data tools: validation rules, links, Remove Duplicates, Text to Columns, Goal Seek.
import { Rect, parseRect } from './addr';
import { Ctx, compareValues, evalArg, evaluate, evaluateArray, isArr, isRange, numToStr, toBool, toMatrix, toStr } from './eval';
import { parseInput } from './input';
import { Cell, DataValidation, Hyperlink, Sheet, Workbook } from './model';
import { applyInput, displayText, sortExtras, subtractRect } from './ops';
import { parseFormula, shiftFormula } from './parser';
import { FErr, Value } from './values';

const has = (x: Rect, r: number, c: number) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2;

// ---------------------------------------------------------------- validation

export function validationAt(sheet: Sheet, r: number, c: number): DataValidation | undefined {
  return sheet.validations.find((v) => v.rects.some((x) => has(x, r, c)));
}

/** A rule's formula as seen from (r, c); it is stored relative to the rule's first cell. */
export function ruleFormula(v: DataValidation, f: string | undefined, r: number, c: number): string | undefined {
  return f === undefined ? undefined : shiftFormula(f.replace(/^=/, ''), r - v.rects[0].r1, c - v.rects[0].c1);
}

function evalRule(wb: Workbook, sheet: Sheet, v: DataValidation, f: string | undefined, r: number, c: number): Value {
  try {
    return evaluate(parseFormula(ruleFormula(v, f, r, c) ?? ''), { wb, sheet, row: r, col: c });
  } catch {
    return null;
  }
}

/** Choices of a list rule, or null when the rule is not a list. */
export function listChoices(wb: Workbook, sheet: Sheet, r: number, c: number): string[] | null {
  const v = validationAt(sheet, r, c);
  if (!v || v.attrs.type !== 'list' || !v.f1) return null;
  const inline = /^"((?:[^"]|"")*)"$/.exec(v.f1.trim());
  if (inline) return inline[1].replace(/""/g, '"').split(',').map((s) => s.trim()).filter(Boolean);
  try {
    const f = ruleFormula(v, v.f1, r, c)!;
    const ctx: Ctx = { wb, sheet, row: r, col: c };
    const ref = evalArg(parseFormula(f), ctx);
    const out: string[] = [];
    if (isRange(ref)) {
      const s = ref.sheet as Sheet;
      for (let rr = ref.r1; rr <= Math.min(ref.r2, s.maxRow); rr++)
        for (let cc = ref.c1; cc <= Math.min(ref.c2, s.maxCol); cc++) {
          const t = displayText(wb, s.get(rr, cc));
          if (t !== '') out.push(t);
        }
    } else {
      const res = evaluateArray(parseFormula(f), ctx);
      for (const row of isArr(res) ? toMatrix(res) : [[res as Value]])
        for (const x of row) {
          const t = toStr(x);
          if (typeof t === 'string' && t) out.push(t);
        }
    }
    return out;
  } catch {
    return [];
  }
}

/** Does typing this text into (r, c) break the cell's validation rule? Returns the rule if so. */
export function brokenRule(wb: Workbook, sheet: Sheet, r: number, c: number, text: string): DataValidation | null {
  const v = validationAt(sheet, r, c);
  const type = v?.attrs.type;
  if (!v || !type || type === 'none') return null;
  if (text === '') return null; // clearing a cell is always fine
  const p = parseInput(text, wb.styleOf(sheet.get(r, c)?.s).fmt);
  let val: Value = p.v;
  if (p.f !== undefined) {
    try {
      val = evaluate(parseFormula(p.f), { wb, sheet, row: r, col: c });
    } catch {
      return null; // the formula error is reported on its own
    }
  }
  const op = v.attrs.operator ?? 'between';
  const inRange = (x: Value): boolean => {
    const a = evalRule(wb, sheet, v, v.f1, r, c);
    const b = v.f2 === undefined ? null : evalRule(wb, sheet, v, v.f2, r, c);
    if (typeof x !== 'number' || typeof a !== 'number') return typeof x === 'number'; // an unusable limit lets every number in, like Excel
    const d = compareValues(x, a);
    switch (op) {
      case 'equal': return d === 0;
      case 'notEqual': return d !== 0;
      case 'greaterThan': return d > 0;
      case 'lessThan': return d < 0;
      case 'greaterThanOrEqual': return d >= 0;
      case 'lessThanOrEqual': return d <= 0;
    }
    const inside = typeof b === 'number' && d >= 0 && compareValues(x, b) <= 0;
    return op === 'notBetween' ? !inside : inside;
  };
  let ok = true;
  switch (type) {
    case 'list': {
      const typed = (typeof val === 'number' ? numToStr(val) : String(toStr(val))).toLowerCase();
      ok = (listChoices(wb, sheet, r, c) ?? []).some((x) => {
        if (x.toLowerCase() === typed || x.toLowerCase() === text.trim().toLowerCase()) return true;
        const y = parseInput(x).v;
        return typeof y === 'number' && typeof val === 'number' && compareValues(y, val) === 0;
      });
      break;
    }
    case 'whole': ok = typeof val === 'number' && Number.isInteger(val) && inRange(val); break;
    case 'decimal':
    case 'date':
    case 'time': ok = inRange(val); break;
    case 'textLength': ok = inRange(typeof val === 'number' ? numToStr(val).length : String(toStr(val)).length); break;
    case 'custom': {
      // the rule usually looks at the cell itself, so test it with the new value in place
      const k = sheet.cells.get(r * 16384 + c);
      const probe: Cell = { v: val, s: k?.s };
      sheet.cells.set(r * 16384 + c, probe);
      try {
        ok = toBool(evalRule(wb, sheet, v, v.f1, r, c)) === true;
      } finally {
        if (k) sheet.cells.set(r * 16384 + c, k);
        else sheet.cells.delete(r * 16384 + c);
      }
      break;
    }
  }
  return ok ? null : v;
}

/** Replace the validation of some ranges (null removes it). Formulas are relative to the first cell of the first range. */
export function setValidation(sheet: Sheet, rects: Rect[], rule: Omit<DataValidation, 'rects'> | null): void {
  sheet.validations = sheet.validations.flatMap((v) => {
    const left = rects.reduce((parts, cut) => parts.flatMap((p) => subtractRect(p, cut)), v.rects);
    if (!left.length) return [];
    const dr = left[0].r1 - v.rects[0].r1;
    const dc = left[0].c1 - v.rects[0].c1;
    const move = (f: string | undefined) => (f === undefined ? undefined : shiftFormula(f, dr, dc));
    return [{ ...v, rects: left, f1: move(v.f1), f2: move(v.f2) }];
  });
  if (rule) sheet.validations.push({ ...rule, rects: rects.map((x) => ({ ...x })) });
}

// ---------------------------------------------------------------- links

export interface Link {
  url?: string;
  place?: string; // reference or name inside the workbook
  tip?: string;
}

/** What people type as an address: web and mail links get their scheme, references and names stay inside the workbook. */
export function parseLink(wb: Workbook, sheet: Sheet, text: string): Link | null {
  const t = text.trim();
  if (!t) return null;
  if (t.startsWith('#')) return t.length > 1 ? { place: t.slice(1) } : null;
  if (/^[a-z][a-z\d+.-]*:/i.test(t) && !/^[a-z]:[\\/]/i.test(t)) return { url: t };
  if (parseRect(t) || wb.getName(t, sheet)) return { place: t };
  const bang = t.lastIndexOf('!');
  if (bang > 0 && wb.sheetByName(t.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'"))) return { place: t };
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(t)) return { url: 'mailto:' + t };
  return { url: /^[^\s/]+\.[^\s]+$/.test(t) ? 'https://' + t : t };
}

export const linkRecordAt = (sheet: Sheet, r: number, c: number): Hyperlink | undefined => sheet.hyperlinks.find((x) => has(x.rect, r, c));

/** The link of a cell: one attached to it, or its HYPERLINK formula. */
export function linkAt(wb: Workbook, sheet: Sheet, r: number, c: number): Link | null {
  const rec = linkRecordAt(sheet, r, c);
  if (rec) {
    if (rec.target) return { url: rec.target + (rec.location ? '#' + rec.location : ''), tip: rec.tooltip };
    return rec.location ? { place: rec.location, tip: rec.tooltip } : null;
  }
  const f = sheet.get(r, c)?.f;
  if (!f || !/^\s*HYPERLINK\s*\(/i.test(f)) return null;
  try {
    const n = parseFormula(f);
    if (n.k !== 'call' || n.name !== 'HYPERLINK') return null;
    const v = evaluate(n.args[0], { wb, sheet, row: r, col: c });
    return typeof v === 'string' ? parseLink(wb, sheet, v) : null;
  } catch {
    return null;
  }
}

/** Only web and mail addresses may leave the app: a file from someone else must not start programs. */
export const isSafeUrl = (url: string) => /^(https?:\/\/|mailto:)[^\s"<>]+$/i.test(url);

// ---------------------------------------------------------------- Remove Duplicates

/** Remove later rows whose chosen columns repeat an earlier row. Rows below move up inside the range. Returns how many went and stayed. */
export function removeDuplicates(wb: Workbook, sheet: Sheet, rect: Rect, cols: number[], hasHeader: boolean): { removed: number; kept: number } {
  const r1 = rect.r1 + (hasHeader ? 1 : 0);
  const r2 = Math.min(rect.r2, sheet.maxRow);
  const seen = new Set<string>();
  const keep: number[] = [];
  const drop = new Set<number>();
  for (let r = r1; r <= r2; r++) {
    const key = JSON.stringify(cols.map((c) => {
      const v = sheet.get(r, c)?.v ?? null;
      return v instanceof FErr ? ['e', v.code] : typeof v === 'string' ? v.toLowerCase() : v;
    }));
    if (seen.has(key)) drop.add(r);
    else {
      seen.add(key);
      keep.push(r);
    }
  }
  if (drop.size)
    wb.transact('Remove duplicates', () => {
      const inside = (r: number, c: number) => drop.has(r) && c >= rect.c1 && c <= rect.c2;
      sheet.comments = sheet.comments.filter((n) => !inside(n.r, n.c));
      const rowTo = new Map<number, number>();
      [...keep, ...drop].forEach((r, i) => rowTo.set(r, r1 + i));
      sortExtras(sheet, { r1, c1: rect.c1, r2, c2: rect.c2 }, rowTo);
      const rows = keep.map((r) => Array.from({ length: rect.c2 - rect.c1 + 1 }, (_, j) => sheet.get(r, rect.c1 + j)));
      for (let r = r1; r <= r2; r++) {
        const from = keep[r - r1];
        if (from === r) continue;
        for (let c = rect.c1; c <= rect.c2; c++) {
          const cell = from === undefined ? undefined : rows[r - r1][c - rect.c1];
          wb.setCell(sheet, r, c, cell && { v: cell.v, f: cell.f === undefined ? undefined : shiftFormula(cell.f, r - from, 0), s: cell.s, ...(cell.rich ? { rich: cell.rich } : {}) });
        }
      }
    }, true);
  return { removed: drop.size, kept: keep.length };
}

// ---------------------------------------------------------------- Text to Columns

/** Split on any of the delimiters; text in double quotes stays together. */
export function splitText(text: string, delims: string[], merge: boolean): string[] {
  const out: string[] = [];
  let cur = '';
  let quoted = false;
  let wasQuoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"' && (quoted || cur === '')) {
      if (quoted && text[i + 1] === '"') {
        cur += '"';
        i++;
      } else {
        quoted = !quoted;
        wasQuoted = true;
      }
    } else if (!quoted && delims.includes(ch)) {
      if (!merge || cur !== '' || wasQuoted) out.push(cur);
      cur = '';
      wasQuoted = false;
    } else cur += ch;
  }
  if (!merge || cur !== '' || wasQuoted || !out.length) out.push(cur);
  return out;
}

/** Split one column of text over the columns to its right. */
export function textToColumns(wb: Workbook, sheet: Sheet, col: Rect, delims: string[], merge: boolean): Rect {
  let width = 1;
  wb.transact('Text to Columns', () => {
    for (let r = col.r1; r <= Math.min(col.r2, sheet.maxRow); r++) {
      const cell = sheet.get(r, col.c1);
      if (!cell || cell.v === null) continue;
      const parts = splitText(displayText(wb, cell), delims, merge);
      if (parts.length < 2) continue;
      width = Math.max(width, parts.length);
      parts.forEach((p, i) => {
        if (col.c1 + i < 16384) applyInput(wb, sheet, r, col.c1 + i, p.trim().startsWith('=') ? "'" + p : p.trim());
      });
    }
  });
  return { ...col, c2: Math.min(16383, col.c1 + width - 1) };
}

/** Would splitting this wide overwrite something? */
export function splitOverwrites(wb: Workbook, sheet: Sheet, col: Rect, delims: string[], merge: boolean): boolean {
  for (let r = col.r1; r <= Math.min(col.r2, sheet.maxRow); r++) {
    const cell = sheet.get(r, col.c1);
    if (!cell || cell.v === null) continue;
    const n = splitText(displayText(wb, cell), delims, merge).length;
    for (let i = 1; i < n; i++) if ((sheet.get(r, col.c1 + i)?.v ?? null) !== null) return true;
  }
  return false;
}

// ---------------------------------------------------------------- Goal Seek

export interface GoalResult {
  found: boolean;
  input: number;
  result: number | null;
}

/** Change one number until a formula gives the wanted result. Leaves the sheet as it was; the caller applies the answer. */
export function goalSeek(wb: Workbook, sheet: Sheet, goal: { r: number; c: number }, want: number, change: { r: number; c: number }): GoalResult {
  const old = sheet.get(change.r, change.c);
  const start = typeof old?.v === 'number' ? old.v : 0;
  const auto = wb.autoCalc;
  let best: GoalResult = { found: false, input: start, result: null };
  let bestErr = Infinity;
  const f = (x: number): number => {
    wb.setCell(sheet, change.r, change.c, { v: x, s: old?.s });
    const v = sheet.get(goal.r, goal.c)?.v;
    if (typeof v !== 'number') return NaN;
    const d = v - want;
    if (Math.abs(d) < bestErr) {
      bestErr = Math.abs(d);
      best = { found: false, input: x, result: v };
    }
    return d;
  };
  wb.autoCalc = true;
  try {
    const good = 1e-9 * Math.max(1, Math.abs(want));
    let x0 = start;
    let y0 = f(x0);
    let x1 = start !== 0 ? start * 1.01 : 0.01;
    let y1 = f(x1);
    for (let i = 0; i < 100 && bestErr > good; i++) {
      const x2 = x1 - (y1 * (x1 - x0)) / (y1 - y0);
      if (!Number.isFinite(x2)) break;
      const y2 = f(x2);
      if (Number.isNaN(y2)) break;
      [x0, y0, x1, y1] = [x1, y1, x2, y2];
    }
    if (bestErr > good) {
      // look for a sign change around the start, then halve the interval
      let step = Math.max(Math.abs(start), 1) / 100;
      let lo = start;
      let ylo = f(lo);
      let hi = start;
      let yhi = ylo;
      for (let i = 0; i < 60 && ylo * yhi > 0; i++, step *= 1.6) {
        const a = f(lo - step);
        const b = f(hi + step);
        if (!Number.isNaN(a)) [lo, ylo] = [lo - step, a];
        if (!Number.isNaN(b)) [hi, yhi] = [hi + step, b];
      }
      if (ylo * yhi <= 0)
        for (let i = 0; i < 200 && bestErr > good; i++) {
          const m = (lo + hi) / 2;
          const y = f(m);
          if (ylo * y <= 0) hi = m;
          else [lo, ylo] = [m, y];
        }
    }
    best.found = bestErr <= Math.max(1e-6, 1e-6 * Math.abs(want));
    if (best.found) {
      // prefer a round answer (5, not 4.99999999991) when it is just as good
      const near = best.input;
      for (let d = 4; d <= 12; d++) {
        const x = parseFloat(near.toPrecision(d));
        if (!(Math.abs(f(x)) <= good)) continue;
        best = { found: true, input: x, result: sheet.get(goal.r, goal.c)!.v as number };
        break;
      }
      best.found = true;
    }
  } finally {
    wb.setCell(sheet, change.r, change.c, old);
    wb.autoCalc = auto;
  }
  return best;
}

