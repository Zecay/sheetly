// Editing operations on a workbook: input, clear, insert/delete, fill, sort, copy/move, find.
import { MAX_COLS, MAX_ROWS, Rect, cellKey, keyCol, keyRow, normRect } from './addr';
import { Cell, CFRule, DataValidation, Sheet, StylePatch, Workbook, cleanSheetName, cloneChart } from './model';
import { shiftChartRefs } from './chart';
import { editText, parseInput } from './input';
import { ParseError, RefEditor, RefPart, parseFormula, rewriteRefs, shiftFormula, transposeFormula } from './parser';
import { FErr, Value, DAYS, MONTHS, isErr, serialToYmd, ymdToSerial } from './values';
import { compareValues } from './eval';
import { esc } from './xml';
import { chartRaw, chartState, editChartXml, editKeptFormulas, editingCharts, moveSparklines, renameTable, shiftKept } from './keep';
import { formatValue, FILL_MARK } from './numfmt';

export class FormulaError extends Error {}

/** Validate formula text (without "="). */
export function checkFormula(f: string): void {
  try {
    parseFormula(f);
  } catch (e) {
    if (e instanceof ParseError || e instanceof RangeError) throw new FormulaError(e.message);
    throw e;
  }
}

/** Enter text into a cell like a user typing into it. Throws FormulaError for bad formulas. */
export function applyInput(wb: Workbook, sheet: Sheet, r: number, c: number, text: string): void {
  const old = sheet.get(r, c);
  const style = wb.styleOf(old?.s);
  const p = parseInput(text, style.fmt);
  if (p.f !== undefined) {
    checkFormula(p.f);
    if (sheet.tables.some((t) => t.header && t.rect.r1 === r && c >= t.rect.c1 && c <= t.rect.c2)) throw new FormulaError('The header of a table must be text, not a formula');
  }
  let s = old ? old.s : sheet.baseStyle(r, c);
  if (p.fmt && (!style.fmt || style.fmt === 'General')) s = wb.patchStyle(s, { fmt: p.fmt });
  if (p.v === null && p.f === undefined) {
    if (!old) return;
    wb.setCell(sheet, r, c, s ? { v: null, s } : undefined);
    return;
  }
  const cell: Cell = { v: p.v, s: s || undefined };
  if (p.f !== undefined) cell.f = p.f;
  wb.setCell(sheet, r, c, cell);
}

/** What a cell keeps from its file besides value, formula and style, when the cell is rebuilt somewhere else. */
function carry(cell: Cell): Pick<Cell, 'rich' | 'last'> {
  return { ...(cell.rich !== undefined ? { rich: cell.rich } : {}), ...(cell.last !== undefined ? { last: cell.last } : {}) };
}

export function rectCells(rect: Rect): number {
  return (rect.r2 - rect.r1 + 1) * (rect.c2 - rect.c1 + 1);
}

/** Iterate existing cells inside rect (sparse-aware). */
export function eachCell(sheet: Sheet, rect: Rect, cb: (r: number, c: number, cell: Cell) => void): void {
  if (rectCells(rect) <= sheet.cells.size) {
    for (let r = rect.r1; r <= rect.r2; r++)
      for (let c = rect.c1; c <= rect.c2; c++) {
        const cell = sheet.cells.get(cellKey(r, c));
        if (cell) cb(r, c, cell);
      }
  } else {
    const hits: [number, number, Cell][] = [];
    for (const [k, cell] of sheet.cells) {
      const r = keyRow(k);
      const c = keyCol(k);
      if (r >= rect.r1 && r <= rect.r2 && c >= rect.c1 && c <= rect.c2) hits.push([r, c, cell]);
    }
    hits.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    for (const h of hits) cb(h[0], h[1], h[2]);
  }
}

export function clearRange(wb: Workbook, sheet: Sheet, rect: Rect, what: 'all' | 'contents' | 'formats' = 'contents'): void {
  const targets: [number, number, Cell][] = [];
  eachCell(sheet, rect, (r, c, cell) => targets.push([r, c, cell]));
  for (const [r, c, cell] of targets) {
    if (what === 'all') wb.setCell(sheet, r, c, undefined);
    else if (what === 'contents') wb.setCell(sheet, r, c, cell.s ? { v: null, s: cell.s } : undefined);
    else if (cell.v !== null || cell.f !== undefined) wb.setCell(sheet, r, c, { v: cell.v, f: cell.f, ast: cell.ast });
    else wb.setCell(sheet, r, c, undefined);
  }
}

export function applyStyle(wb: Workbook, sheet: Sheet, rect: Rect, patch: StylePatch): void {
  // For huge ranges (whole rows/columns) only touch existing cells plus visible-ish area is not possible
  // in a sparse model, so whole-row/column styling creates cells up to the used extent plus a margin.
  const area = rectCells(rect);
  if (area > 200000) {
    const used = sheet.usedRect();
    const r2 = Math.min(rect.r2, Math.max(used ? used.r2 : 0, rect.r1 + 200) + 0);
    const c2 = Math.min(rect.c2, Math.max(used ? used.c2 : 0, rect.c1 + 30));
    rect = { r1: rect.r1, c1: rect.c1, r2: rect.r2 === MAX_ROWS - 1 ? r2 : rect.r2, c2: rect.c2 === MAX_COLS - 1 ? c2 : rect.c2 };
    if (rectCells(rect) > 400000) rect = { ...rect, r2: Math.min(rect.r2, rect.r1 + Math.floor(400000 / (rect.c2 - rect.c1 + 1))) };
  }
  const cache = new Map<number, number>();
  for (let r = rect.r1; r <= rect.r2; r++)
    for (let c = rect.c1; c <= rect.c2; c++) {
      const old = sheet.get(r, c);
      const os = old?.s ?? 0;
      let ns = cache.get(os);
      if (ns === undefined) {
        ns = wb.patchStyle(os, patch);
        cache.set(os, ns);
      }
      if (ns === os) continue;
      const next: Cell = { ...(old ?? { v: null }), s: ns || undefined, ast: old?.ast };
      if (next.rich) next.rich = restyleRuns(next.rich, patch);
      wb.setCell(sheet, r, c, next);
    }
}

/** Font changes to a whole cell also reach its parts with their own formatting. */
function restyleRuns(rich: string, patch: StylePatch): string {
  const set: [string, string | null][] = [];
  if ('bold' in patch) set.push(['b', patch.bold ? '<b/>' : null]);
  if ('italic' in patch) set.push(['i', patch.italic ? '<i/>' : null]);
  if ('underline' in patch) set.push(['u', patch.underline ? '<u/>' : null]);
  if ('strike' in patch) set.push(['strike', patch.strike ? '<strike/>' : null]);
  if ('size' in patch) set.push(['sz', `<sz val="${patch.size ?? 11}"/>`]);
  if ('color' in patch) set.push(['color', patch.color ? `<color rgb="FF${patch.color.replace('#', '').toUpperCase()}"/>` : null]);
  if ('font' in patch) set.push(['scheme', null], ['rFont', `<rFont val="${esc(patch.font ?? 'Calibri')}"/>`]);
  if (!set.length) return rich;
  return rich.replace(/<rPr>([\s\S]*?)<\/rPr>/g, (_m, inner: string) => {
    for (const [tag, xml] of set) inner = inner.replace(new RegExp(`<${tag}(?:\\s[^>]*)?/>`), '') + (xml ?? '');
    return `<rPr>${inner}</rPr>`;
  });
}

// ---------------- structure: insert / delete ----------------

type Axis = 'row' | 'col';

function mapCoord(i: number, at: number, delta: number): number | null {
  // delta > 0 insert, delta < 0 delete
  if (delta > 0) return i >= at ? i + delta : i;
  const n = -delta;
  if (i < at) return i;
  if (i < at + n) return null;
  return i - n;
}

function mapSpan(s: number, e: number, at: number, delta: number): [number, number] | null {
  if (delta > 0) return [s >= at ? s + delta : s, e >= at ? e + delta : e];
  const n = -delta;
  const ns = s < at ? s : s < at + n ? at : s - n;
  const ne = e < at ? e : e < at + n ? at - 1 : e - n;
  return ns > ne ? null : [ns, ne];
}

function structEditor(target: Sheet, home: string, axis: Axis, at: number, delta: number): RefEditor {
  const tl = target.name.toLowerCase();
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  return (sheetName, a, b, whole) => {
    const sh = (sheetName === undefined ? home : sheetName).toLowerCase();
    if (sh !== tl) return { a, b };
    if (whole === 'col' && axis === 'row') return { a, b };
    if (whole === 'row' && axis === 'col') return { a, b };
    if (b && Math.abs(axis === 'row' ? a.r - b.r : a.c - b.c) === (axis === 'row' ? MAX_ROWS : MAX_COLS) - 1) return { a, b }; // A1:A1048576 stays whole, like A:A
    const get = (p: RefPart) => (axis === 'row' ? p.r : p.c);
    const put = (p: RefPart, v: number): RefPart => (axis === 'row' ? { ...p, r: Math.min(v, max - 1) } : { ...p, c: Math.min(v, max - 1) });
    if (!b) {
      const v = mapCoord(get(a), at, delta);
      return v === null ? null : { a: put(a, v) };
    }
    const ga = get(a);
    const gb = get(b);
    const lo = Math.min(ga, gb);
    const hi = Math.max(ga, gb);
    const sp = mapSpan(lo, hi, at, delta);
    if (!sp) return null;
    const [nl, nh] = sp;
    return ga <= gb ? { a: put(a, nl), b: put(b, nh) } : { a: put(a, nh), b: put(b, nl) };
  };
}

function adjustRect(rect: Rect, axis: Axis, at: number, delta: number): Rect | null {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const sp = axis === 'row' ? mapSpan(rect.r1, rect.r2, at, delta) : mapSpan(rect.c1, rect.c2, at, delta);
  if (!sp || sp[0] >= max) return null; // pushed off the sheet
  const end = Math.min(sp[1], max - 1);
  return axis === 'row' ? { ...rect, r1: sp[0], r2: end } : { ...rect, c1: sp[0], c2: end };
}

/** Apply a formula edit to a sheet's data validations and internal hyperlinks. */
function editSheetExtras(s: Sheet, edit: (f: string) => string): void {
  const operand = (t: string | undefined) => (t?.trim().startsWith('=') ? '=' + edit(t.trim().slice(1)) : t);
  s.cf = s.cf.map((r) => {
    if (r.type === 'cell') return { ...r, v1: operand(r.v1), v2: operand(r.v2) };
    const point = <T extends { type: string; val?: string }>(t: T): T => (t.type === 'formula' && t.val ? { ...t, val: edit(t.val.replace(/^=/, '')) } : t);
    if (r.type === 'scale' && r.points) return { ...r, points: r.points.map(point) };
    if (r.type === 'icons' && r.thresholds) return { ...r, thresholds: r.thresholds.map(point) };
    if (r.type === 'formula' && r.v1 !== undefined) return { ...r, v1: r.v1.trim().startsWith('=') ? operand(r.v1) : edit(r.v1) };
    return r;
  });
  s.validations = s.validations.map((v) => ({
    ...v,
    f1: v.f1 === undefined ? undefined : edit(v.f1),
    f2: v.f2 === undefined ? undefined : edit(v.f2),
  }));
  editKeptFormulas(s, edit);
  s.hyperlinks = s.hyperlinks
    .map((h) => (h.location ? { ...h, location: edit(h.location) } : h))
    .filter((h) => !h.location?.includes('#REF!'));
}

function restructure(wb: Workbook, sheet: Sheet, axis: Axis, at: number, delta: number): void {
  editingCharts(wb, (home) => (f) => rewriteRefs(f, structEditor(sheet, home.name, axis, at, delta)), () => restructureCells(wb, sheet, axis, at, delta));
}
function restructureCells(wb: Workbook, sheet: Sheet, axis: Axis, at: number, delta: number): void {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  // move cells
  const moved = new Map<number, Cell>();
  for (const [k, cell] of sheet.cells) {
    const r = keyRow(k);
    const c = keyCol(k);
    const v = mapCoord(axis === 'row' ? r : c, at, delta);
    if (v === null || v >= max) continue;
    const nk = axis === 'row' ? cellKey(v, c) : cellKey(r, v);
    moved.set(nk, cell);
  }
  sheet.cells = moved;
  sheet.recomputeBounds();
  // sizes
  const ax = axis === 'row' ? sheet.rows : sheet.cols;
  const ns = new Map<number, number>();
  for (const [i, size] of ax.sizes) {
    const v = mapCoord(i, at, delta);
    if (v !== null && v < max) ns.set(v, size);
  }
  ax.sizes = ns;
  ax.touch();
  // merges, cf, filter
  sheet.merges = sheet.merges.map((m) => adjustRect(m, axis, at, delta)).filter((m): m is Rect => !!m && (m.r1 !== m.r2 || m.c1 !== m.c2));
  sheet.cf = sheet.cf.map((r) => ({ ...r, rect: adjustRect(r.rect, axis, at, delta)! })).filter((r) => r.rect);
  sheet.hyperlinks = sheet.hyperlinks.map((h) => ({ ...h, rect: adjustRect(h.rect, axis, at, delta)! })).filter((h) => h.rect);
  sheet.validations = sheet.validations
    .map((v) => ({ ...v, rects: v.rects.map((x) => adjustRect(x, axis, at, delta)).filter((x): x is Rect => !!x) }))
    .filter((v) => v.rects.length);
  sheet.comments = sheet.comments.flatMap((n) => {
    const v = mapCoord(axis === 'row' ? n.r : n.c, at, delta);
    if (v === null || v >= max) return [];
    return [axis === 'row' ? { ...n, r: v } : { ...n, c: v }];
  });
  if (sheet.filter) {
    const nr = adjustRect(sheet.filter.rect, axis, at, delta);
    if (nr) {
      sheet.filter.rect = nr;
      if (axis === 'col')
        sheet.filter.cols = new Map(
          Array.from(sheet.filter.cols).flatMap(([c, set]) => {
            const v = mapCoord(c, at, delta);
            return v === null ? [] : [[v, set] as [number, Set<string>]];
          }),
        );
      else if (sheet.filter.sizes)
        sheet.filter.sizes = new Map(
          Array.from(sheet.filter.sizes).flatMap(([r, h]) => {
            const v = mapCoord(r, at, delta);
            return v === null ? [] : [[v, h] as [number, number]];
          }),
        );
    }
    else sheet.filter = undefined;
  }
  if (sheet.filter?.kept && axis === 'col')
    sheet.filter.kept = new Map(
      Array.from(sheet.filter.kept).flatMap(([c, x]) => {
        const v = mapCoord(c, at, delta);
        return v === null ? [] : [[v, x] as [number, string]];
      }),
    );
  shiftKept(sheet, axis, at, delta, (i) => mapCoord(i, at, delta), (r) => adjustRect(r, axis, at, delta));
  // charts: their data on this sheet, and charts sitting on this sheet's rows/columns
  for (const s of wb.sheets) for (const ch of s.charts) shiftChartRefs(ch, sheet.id, axis, at, delta);
  for (const ch of sheet.charts) {
    const k = axis === 'row' ? 'r' : 'c';
    if (delta > 0 && ch.at[k] >= at) ch.at[k] += delta;
    else if (delta < 0 && ch.at[k] >= at) ch.at[k] = Math.max(at, ch.at[k] + delta);
  }
  if (axis === 'row' && delta > 0 && at < sheet.freezeRows) sheet.freezeRows += delta;
  if (axis === 'col' && delta > 0 && at < sheet.freezeCols) sheet.freezeCols += delta;
  if (axis === 'row' && delta < 0) sheet.freezeRows -= Math.max(0, Math.min(sheet.freezeRows, at - delta) - at);
  if (axis === 'col' && delta < 0) sheet.freezeCols -= Math.max(0, Math.min(sheet.freezeCols, at - delta) - at);
  // rewrite formulas everywhere
  for (const s of wb.sheets) {
    const edit = structEditor(sheet, s.name, axis, at, delta);
    for (const [k, cell] of s.cells) {
      if (cell.f === undefined) continue;
      const nf = rewriteRefs(cell.f, edit);
      if (nf !== cell.f) s.cells.set(k, { v: cell.v, f: nf, s: cell.s, ...carry(cell) });
    }
    editSheetExtras(s, (f) => rewriteRefs(f, edit));
  }
  sheet.recomputeBounds();
  for (const [k, def] of Array.from(wb.names.entries())) {
    const home = def.scope !== undefined ? wb.sheetById(def.scope)?.name ?? '' : '';
    const nf = rewriteRefs(def.refers, structEditor(sheet, home, axis, at, delta));
    if (nf !== def.refers) wb.names.set(k, { ...def, refers: nf });
  }
  wb.rebuildDeps();
  wb.requestFullRecalc();
}

export function insertRows(wb: Workbook, sheet: Sheet, at: number, count: number): void {
  wb.transact('Insert rows', () => restructure(wb, sheet, 'row', at, count), true);
}
export function deleteRows(wb: Workbook, sheet: Sheet, at: number, count: number): void {
  wb.transact('Delete rows', () => restructure(wb, sheet, 'row', at, -count), true);
}
export function insertCols(wb: Workbook, sheet: Sheet, at: number, count: number): void {
  wb.transact('Insert columns', () => restructure(wb, sheet, 'col', at, count), true);
}
export function deleteCols(wb: Workbook, sheet: Sheet, at: number, count: number): void {
  wb.transact('Delete columns', () => restructure(wb, sheet, 'col', at, -count), true);
}

/** Rename a sheet and fix every formula and name that mentions it. */
export function renameSheet(wb: Workbook, sheet: Sheet, newName: string): void {
  wb.transact('Rename sheet', () => {
    const old = sheet.name;
    sheet.name = newName;
    const ol = old.toLowerCase();
    editingCharts(wb, () => (f) => renameSheetRefs(f, ol, newName), () => undefined);
    for (const s of wb.sheets)
      for (const [k, cell] of s.cells) {
        if (cell.f === undefined) continue;
        const nf = renameSheetRefs(cell.f, ol, newName);
        if (nf !== cell.f) s.cells.set(k, { v: cell.v, f: nf, s: cell.s, ...carry(cell) });
      }
    for (const s of wb.sheets) editSheetExtras(s, (f) => renameSheetRefs(f, ol, newName));
    for (const [k, def] of Array.from(wb.names.entries())) {
      const nf = renameSheetRefs(def.refers, ol, newName);
      if (nf !== def.refers) wb.names.set(k, { ...def, refers: nf });
    }
    wb.rebuildDeps();
    wb.requestFullRecalc();
  }, true);
}

/** Make every sheet name legal for Excel, updating the formulas that mention it. */
export function normalizeSheetNames(wb: Workbook): void {
  for (const s of wb.sheets) {
    const clean = wb.uniqueSheetName(cleanSheetName(s.name), s);
    if (clean !== s.name) renameSheet(wb, s, clean);
  }
}

import { renameSheetInFormula } from './parser';
function renameSheetRefs(f: string, oldLower: string, newName: string): string {
  return renameSheetInFormula(f, oldLower, newName);
}

export function deleteSheet(wb: Workbook, sheet: Sheet): void {
  if (wb.sheets.length <= 1) return;
  wb.transact('Delete sheet', () => {
    const idx = wb.sheets.indexOf(sheet);
    const nameL = sheet.name.toLowerCase();
    wb.sheets.splice(idx, 1);
    // formulas pointing at the deleted sheet become #REF!
    const edit: RefEditor = (sn, a, b) => (sn !== undefined && sn.toLowerCase() === nameL ? null : { a, b });
    editingCharts(wb, () => (f) => rewriteRefs(f, edit), () => undefined);
    for (const s of wb.sheets) {
      for (const [k, cell] of s.cells) {
        if (cell.f === undefined) continue;
        const nf = rewriteRefs(cell.f, edit);
        if (nf !== cell.f) s.cells.set(k, { v: cell.v, f: nf, s: cell.s, ...carry(cell) });
      }
      editSheetExtras(s, (f) => rewriteRefs(f, edit));
    }
    for (const [k, def] of Array.from(wb.names.entries())) {
      if (def.scope === sheet.id) {
        wb.names.delete(k);
        continue;
      }
      const nf = rewriteRefs(def.refers, edit);
      if (nf !== def.refers) wb.names.set(k, { ...def, refers: nf });
    }
    wb.rebuildDeps();
    wb.requestFullRecalc();
  }, true);
}

export function moveSheet(wb: Workbook, from: number, to: number): void {
  if (from === to) return;
  wb.transact('Move sheet', () => {
    const [s] = wb.sheets.splice(from, 1);
    wb.sheets.splice(to, 0, s);
  }, true);
}

export function duplicateSheet(wb: Workbook, sheet: Sheet): Sheet {
  return wb.transact('Duplicate sheet', () => {
    const idx = wb.sheets.indexOf(sheet);
    const copy = wb.addSheet(wb.uniqueSheetName(sheet.name), idx + 1);
    // the copy gets its own tables, and its formulas use them
    const tables = new Map<string, string>();
    copy.tables = sheet.tables.map((t) => {
      let name = t.name;
      const taken = (n: string) => wb.names.has(n.toLowerCase()) || Array.from(tables.values()).includes(n) || wb.sheets.some((s) => s.tables.some((x) => x.name.toLowerCase() === n.toLowerCase()));
      for (let i = 2; taken(name); i++) name = `${t.name}_${i}`;
      tables.set(t.name.toLowerCase(), name);
      return { ...t, name };
    });
    const own = (f: string) => (tables.size ? renameTable(f, tables) : f);
    for (const [k, cell] of sheet.cells) copy.cells.set(k, { v: cell.sp === undefined ? cell.v : null, f: cell.f === undefined ? undefined : own(cell.f), s: cell.s, ...carry(cell) });
    copy.keep = sheet.keep;
    editKeptFormulas(copy, (f) => renameSheetRefs(own(f), sheet.name, copy.name));
    copy.cols.def = sheet.cols.def;
    copy.rows.def = sheet.rows.def;
    copy.cols.sizes = new Map(sheet.cols.sizes);
    copy.rows.sizes = new Map(sheet.rows.sizes);
    copy.cols.touch();
    copy.rows.touch();
    copy.merges = sheet.merges.map((m) => ({ ...m }));
    copy.cf = sheet.cf.map((c) => ({ ...c, rect: { ...c.rect }, id: wb.nextRuleId++ }));
    copy.hyperlinks = sheet.hyperlinks.map((h) => ({ ...h, rect: { ...h.rect } }));
    copy.comments = sheet.comments.map((n) => ({ ...n }));
    copy.validations = sheet.validations.map((v) => ({ ...v, rects: v.rects.map((x) => ({ ...x })) }));
    copy.charts = sheet.charts.map((ch) => {
      const c2 = cloneChart(ch);
      c2.id = wb.nextChartId++;
      const clean = chartRaw(ch);
      const mine = (r: { sheet: number }) => r.sheet === sheet.id && (r.sheet = copy.id);
      for (const s of c2.series) {
        mine(s.val);
        if (s.cat) mine(s.cat);
        if (s.name && typeof s.name === 'object') mine(s.name);
      }
      if (clean) {
        c2.raw = editChartXml(clean, (f) => renameSheetRefs(f, sheet.name, copy.name));
        c2.rawState = chartState(c2);
      }
      return c2;
    });
    for (const def of Array.from(wb.names.values())) if (def.scope === sheet.id) wb.setName(def.name, def.name.startsWith('_xlnm.') ? renameSheetRefs(def.refers, sheet.name, copy.name) : def.refers, copy.id, def.hidden);
    copy.freezeRows = sheet.freezeRows;
    copy.freezeCols = sheet.freezeCols;
    copy.tabColor = sheet.tabColor;
    copy.recomputeBounds();
    wb.rebuildDeps();
    wb.requestFullRecalc();
    return copy;
  }, true);
}

// ---------------- copy / move ----------------

export interface ClipCell {
  v: Value;
  f?: string;
  style: number; // style index in the *source workbook*
  shown?: Value; // value on screen, also for cells filled by an array formula
}
export interface ClipData {
  rows: number;
  cols: number;
  cells: (ClipCell | null)[][];
  sheetName: string;
  origin: { r: number; c: number };
  tsv: string;
  cut: boolean;
  rect: Rect;
  at: number[]; // the sheet row of each copied row: a filtered list is copied without what it hides
}

export function displayText(wb: Workbook, cell: Cell | undefined): string {
  if (!cell || cell.v === null) return '';
  const fmt = wb.styleOf(cell.s).fmt;
  return formatValue(cell.v, fmt ?? 'General').text.split(FILL_MARK).join('');
}

export function tsvEscape(s: string): string {
  return /[\t\n\r"]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

/** Remove the saved results of an array formula at the top left of rect; calculating fills them in again. */
export function dropArrayValues(sheet: Sheet, rect: Rect): void {
  const doomed: [number, number, Cell][] = [];
  eachCell(sheet, rect, (r, c, cell) => {
    if ((r !== rect.r1 || c !== rect.c1) && cell.f === undefined) doomed.push([r, c, cell]);
  });
  for (const [r, c, cell] of doomed) {
    if (cell.s) sheet.cells.set(cellKey(r, c), { v: null, s: cell.s });
    else sheet.cells.delete(cellKey(r, c));
  }
}

/** Is this cell filled by an array formula inside rect? Copying that formula brings the value along. */
function spillsInside(cell: Cell, rect: Rect): boolean {
  if (cell.sp === undefined) return false;
  const r = keyRow(cell.sp);
  const c = keyCol(cell.sp);
  return r >= rect.r1 && r <= rect.r2 && c >= rect.c1 && c <= rect.c2;
}

export function copyRange(wb: Workbook, sheet: Sheet, rect: Rect, cut = false): ClipData {
  const filtered = !cut && !!sheet.filter && (sheet.filter.cols.size > 0 || !!sheet.filter.sizes?.size);
  const at: number[] = [];
  for (let r = rect.r1; r <= rect.r2; r++) if (!filtered || rect.r1 === rect.r2 || !sheet.hiddenRow(r)) at.push(r);
  const rows = at.length;
  const cols = rect.c2 - rect.c1 + 1;
  const cells: (ClipCell | null)[][] = [];
  const lines: string[] = [];
  for (let r = 0; r < rows; r++) {
    const row: (ClipCell | null)[] = [];
    const parts: string[] = [];
    for (let c = 0; c < cols; c++) {
      const cell = sheet.get(at[r], rect.c1 + c);
      row.push(cell ? { v: spillsInside(cell, rect) ? null : cell.v, f: cell.f, style: cell.s ?? 0, shown: cell.v } : null);
      parts.push(tsvEscape(displayText(wb, cell)));
    }
    cells.push(row);
    lines.push(parts.join('\t'));
  }
  return { rows, cols, cells, sheetName: sheet.name, origin: { r: rect.r1, c: rect.c1 }, tsv: lines.join('\r\n') + '\r\n', cut, rect, at };
}

export function parseTSV(text: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let cur = '';
  let inQ = false;
  let i = 0;
  const n = text.length;
  let atFieldStart = true;
  while (i < n) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          cur += '"';
          i += 2;
          continue;
        }
        inQ = false;
        i++;
        continue;
      }
      cur += ch;
      i++;
      continue;
    }
    if (ch === '"' && atFieldStart) {
      inQ = true;
      atFieldStart = false;
      i++;
      continue;
    }
    if (ch === '\t') {
      row.push(cur);
      cur = '';
      atFieldStart = true;
      i++;
      continue;
    }
    if (ch === '\r' || ch === '\n') {
      row.push(cur);
      rows.push(row);
      row = [];
      cur = '';
      atFieldStart = true;
      if (ch === '\r' && text[i + 1] === '\n') i++;
      i++;
      continue;
    }
    cur += ch;
    atFieldStart = false;
    i++;
  }
  if (cur !== '' || row.length) {
    row.push(cur);
    rows.push(row);
  }
  return rows;
}

export type PasteMode = 'all' | 'values' | 'formulas' | 'formats' | 'transpose';

/** Paste internal clipboard data at (r, c). Returns the pasted rect. */
export function pasteClip(wb: Workbook, dst: Sheet, r: number, c: number, clip: ClipData, srcWb: Workbook, mode: PasteMode = 'all', src?: Sheet): Rect {
  const transpose = mode === 'transpose';
  const rows = transpose ? clip.cols : clip.rows;
  const cols = transpose ? clip.rows : clip.cols;
  const rect: Rect = { r1: r, c1: c, r2: Math.min(r + rows - 1, MAX_ROWS - 1), c2: Math.min(c + cols - 1, MAX_COLS - 1) };
  const dc = c - clip.origin.c;
  for (let i = 0; i < rows; i++)
    for (let j = 0; j < cols; j++) {
      const tr = r + i;
      const tc = c + j;
      if (tr >= MAX_ROWS || tc >= MAX_COLS) continue;
      const cc = transpose ? clip.cells[j][i] : clip.cells[i][j];
      const old = dst.get(tr, tc);
      if (!cc) {
        if (!old) continue; // blank onto blank
        if (mode === 'formats') {
          wb.setCell(dst, tr, tc, old && (old.v !== null || old.f !== undefined) ? { ...old, s: undefined } : undefined);
        } else if (mode === 'all' || mode === 'transpose') wb.setCell(dst, tr, tc, undefined);
        else if (mode === 'values' || mode === 'formulas') {
          /* source empty: clear contents, keep format */
          if (old) wb.setCell(dst, tr, tc, old.s ? { v: null, s: old.s } : undefined);
        }
        continue;
      }
      let style = cc.style;
      if (srcWb !== wb) {
        // what was standard there may not be here
        const [from, to] = [srcWb.baseFont, wb.baseFont];
        const st = { ...srcWb.styleOf(style) };
        if (!st.font && from.name !== to.name) st.font = from.name;
        if (!st.size && from.size !== to.size) st.size = from.size;
        if (st.font === to.name) delete st.font;
        if (st.size === to.size) delete st.size;
        style = wb.styleIndex(st);
      }
      let cell: Cell;
      if (mode === 'formats') {
        cell = { v: null, ...old, s: style || undefined };
        if (cell.v === null && cell.f === undefined && !cell.s) {
          wb.setCell(dst, tr, tc, undefined);
          continue;
        }
      } else if (mode === 'values') {
        cell = { v: cc.shown === undefined ? cc.v : cc.shown, s: old?.s };
      } else {
        const f = cc.f !== undefined ? (transpose ? transposeFormula(cc.f, { r: clip.at[j], c: clip.origin.c + i }, { r: tr, c: tc }) : shiftFormula(cc.f, tr - clip.at[i], dc)) : undefined;
        cell = { v: cc.v, s: mode === 'formulas' ? old?.s : style || undefined };
        if (f !== undefined) cell.f = f;
      }
      wb.setCell(dst, tr, tc, cell);
    }
  void src;
  return rect;
}

/** Paste plain text (TSV) at (r,c). */
export function pasteText(wb: Workbook, dst: Sheet, r: number, c: number, text: string): Rect {
  const grid = parseTSV(text);
  let maxCols = 1;
  for (const row of grid) maxCols = Math.max(maxCols, row.length);
  for (let i = 0; i < grid.length; i++)
    for (let j = 0; j < grid[i].length; j++) {
      const tr = r + i;
      const tc = c + j;
      if (tr >= MAX_ROWS || tc >= MAX_COLS) continue;
      if (!grid[i][j] && !dst.get(tr, tc)) continue; // blank onto blank
      try {
        applyInput(wb, dst, tr, tc, grid[i][j]);
      } catch {
        // a malformed formula pasted from outside becomes plain text
        const old = dst.get(tr, tc);
        wb.setCell(dst, tr, tc, { v: grid[i][j], s: old?.s });
      }
    }
  return { r1: r, c1: c, r2: Math.min(r + grid.length - 1, MAX_ROWS - 1), c2: Math.min(c + maxCols - 1, MAX_COLS - 1) };
}

/** Paste a table that came from another program, with its formats and merged cells. */
export function pasteTable(wb: Workbook, dst: Sheet, r: number, c: number, srcWb: Workbook, rect: Rect, mode: PasteMode = 'all'): Rect {
  const src = srcWb.sheets[0];
  const out = pasteClip(wb, dst, r, c, copyRange(srcWb, src, rect), srcWb, mode);
  if (mode === 'all')
    for (const m of src.merges) {
      const at: Rect = { r1: m.r1 + r, c1: m.c1 + c, r2: m.r2 + r, c2: m.c2 + c };
      const taken = dst.merges.some((x) => x.r1 <= at.r2 && x.r2 >= at.r1 && x.c1 <= at.c2 && x.c2 >= at.c1);
      if (!taken && at.r2 < MAX_ROWS && at.c2 < MAX_COLS) dst.merges.push(at);
    }
  return out;
}

/** Cut & paste: move cells and update every reference that pointed into the moved block. */
export function moveRange(wb: Workbook, srcSheet: Sheet, src: Rect, dstSheet: Sheet, r: number, c: number): Rect {
  const dr = r - src.r1;
  const dc = c - src.c1;
  const dst: Rect = { r1: r, c1: c, r2: src.r2 + dr, c2: src.c2 + dc };
  if (dst.r2 >= MAX_ROWS || dst.c2 >= MAX_COLS) return src;
  // Comments, links, validation and rules live outside the cell journal, so undo needs a full snapshot for them.
  return wb.transact('Move cells', () => {
    const cross = srcSheet !== dstSheet;
    const grabbed: [number, number, Cell][] = [];
    eachCell(srcSheet, src, (rr, cc, cell) => {
      grabbed.push([rr, cc, spillsInside(cell, src) ? { v: null, s: cell.s } : cell]);
    });
    // clear source and destination
    const clearDst: [number, number][] = [];
    eachCell(dstSheet, dst, (rr, cc) => clearDst.push([rr, cc]));
    for (const [rr, cc] of clearDst) wb.setCell(dstSheet, rr, cc, undefined);
    for (const [rr, cc] of grabbed) wb.setCell(srcSheet, rr, cc, undefined);
    // On another sheet, a moved formula must keep pointing at the sheet it came from.
    for (const [rr, cc, cell] of grabbed) wb.setCell(dstSheet, rr + dr, cc + dc, { v: cell.v, f: cell.f !== undefined && cross ? qualifyRefs(cell.f, srcSheet.name) : cell.f, s: cell.s, ...carry(cell) });
    const moved = srcSheet.tables.filter((t) => containsRect(src, t.rect));
    if (moved.length) {
      srcSheet.tables = srcSheet.tables.filter((t) => !moved.includes(t));
      dstSheet.tables = [...dstSheet.tables, ...moved.map((t) => ({ ...t, rect: offsetRect(t.rect, dr, dc) }))];
      wb.rebuildDeps();
      wb.requestFullRecalc();
    }
    if (!cross && srcSheet.keep.sparklines) {
      const lines = moveSparklines(srcSheet.keep.sparklines, (x) => (containsRect(src, x) ? offsetRect(x, dr, dc) : containsRect(dst, x) ? null : x));
      srcSheet.keep = { ...srcSheet.keep, sparklines: lines };
    }
    moveExtras(wb, srcSheet, src, dstSheet, dr, dc);
    // fix references into the moved block, everywhere
    const sl = srcSheet.name.toLowerCase();
    const target = cross ? { sheet: dstSheet.name } : {};
    const dl = dstSheet.name.toLowerCase();
    const moveEditor = (home: string): RefEditor => (sheetName, a, b, whole) => {
      const sh = (sheetName === undefined ? home : sheetName).toLowerCase();
      if ((sh !== sl && sh !== dl) || whole) return { a, b };
      const e = b ?? a;
      const R = normRect(a.r, a.c, e.r, e.c);
      if (sh === sl && containsRect(src, R)) {
        const mv = (p: RefPart): RefPart => ({ ...p, r: p.r + dr, c: p.c + dc });
        return { a: mv(a), b: b && mv(b), ...target };
      }
      const N = movedRange(R, sh === sl ? src : null, sh === dl ? dst : null, dr, dc);
      if (!N) return null;
      if (!b) return { a };
      const [up, left] = [a.r <= b.r, a.c <= b.c];
      return {
        a: { ...a, r: up ? N.r1 : N.r2, c: left ? N.c1 : N.c2 },
        b: { ...b, r: up ? N.r2 : N.r1, c: left ? N.c2 : N.c1 },
      };
    };
    for (const s of wb.sheets) {
      const edit = moveEditor(s.name);
      const updates: [number, Cell][] = [];
      for (const [k, cell] of s.cells) {
        if (cell.f === undefined) continue;
        const nf = rewriteRefs(cell.f, edit);
        if (nf !== cell.f) updates.push([k, { v: cell.v, f: nf, s: cell.s, ...carry(cell) }]);
      }
      for (const [k, nc] of updates) wb.setCell(s, keyRow(k), keyCol(k), nc);
      editSheetExtras(s, (f) => rewriteRefs(f, edit));
    }
    for (const [k, def] of Array.from(wb.names.entries())) {
      const home = def.scope !== undefined ? wb.sheetById(def.scope)?.name ?? '' : '';
      const refers = rewriteRefs(def.refers, moveEditor(home));
      if (refers !== def.refers) wb.names.set(k, { ...def, refers });
    }
    if (wb.names.size) {
      wb.rebuildDeps();
      wb.requestFullRecalc();
    }
    return dst;
  }, hasSheetExtras(wb) || wb.names.size > 0);
}

/**
 * What becomes of a range when only some of its cells moved from `src` or were written over at `dst`, by Excel's rules:
 * an end that moves in line takes the range with it, and an end that is written over from outside drops out.
 * Null when nothing is left.
 */
function movedRange(R: Rect, src: Rect | null, dst: Rect | null, dr: number, dc: number): Rect | null {
  if (dst && containsRect(dst, R)) return null;
  const end = (x: Rect | null) => {
    const r = x && { r1: Math.max(R.r1, x.r1), c1: Math.max(R.c1, x.c1), r2: Math.min(R.r2, x.r2), c2: Math.min(R.c2, x.c2) };
    if (!x || !r || r.r1 > r.r2 || r.c1 > r.c2) return null;
    const down = r.c1 === R.c1 && r.c2 === R.c2;
    if (!down && (r.r1 !== R.r1 || r.r2 !== R.r2)) return null;
    const low = down ? r.r1 === R.r1 : r.c1 === R.c1;
    if (!low && (down ? r.r2 !== R.r2 : r.c2 !== R.c2)) return null;
    return { r, down, low, beyond: down ? x.r1 < R.r1 || x.r2 > R.r2 : x.c1 < R.c1 || x.c2 > R.c2 };
  };
  const from = end(src);
  if (from) {
    const to = offsetRect(from.r, dr, dc);
    const [rest] = subtractRect(R, from.r);
    if (from.down ? dc !== 0 : dr !== 0) return dst && containsRect(dst, rest) ? to : R;
    const past = from.low ? (from.down ? to.r1 > R.r2 : to.c1 > R.c2) : from.down ? to.r2 < R.r1 : to.c2 < R.c1;
    return past ? R : { r1: Math.min(rest.r1, to.r1), c1: Math.min(rest.c1, to.c1), r2: Math.max(rest.r2, to.r2), c2: Math.max(rest.c2, to.c2) };
  }
  const gone = end(dst);
  return gone?.beyond ? subtractRect(R, gone.r)[0] : R;
}

// ---------------- comments, links, validation and rules that travel with cells ----------------

export function hasSheetExtras(wb: Workbook): boolean {
  return wb.sheets.some((s) => s.cf.length || s.hyperlinks.length || s.comments.length || s.validations.length || s.tables.length || s.keep.sparklines);
}

function intersectRect(a: Rect, b: Rect): Rect | null {
  const r1 = Math.max(a.r1, b.r1);
  const c1 = Math.max(a.c1, b.c1);
  const r2 = Math.min(a.r2, b.r2);
  const c2 = Math.min(a.c2, b.c2);
  return r1 > r2 || c1 > c2 ? null : { r1, c1, r2, c2 };
}

/** The parts of a that lie outside b, as up to four rectangles. */
export function subtractRect(a: Rect, b: Rect): Rect[] {
  const i = intersectRect(a, b);
  if (!i) return [a];
  const out: Rect[] = [];
  if (a.r1 < i.r1) out.push({ ...a, r2: i.r1 - 1 });
  if (i.c1 > a.c1) out.push({ r1: i.r1, r2: i.r2, c1: a.c1, c2: i.c1 - 1 });
  if (i.c2 < a.c2) out.push({ r1: i.r1, r2: i.r2, c1: i.c2 + 1, c2: a.c2 });
  if (a.r2 > i.r2) out.push({ ...a, r1: i.r2 + 1 });
  return out;
}

const containsRect = (outer: Rect, x: Rect) => x.r1 >= outer.r1 && x.r2 <= outer.r2 && x.c1 >= outer.c1 && x.c2 <= outer.c2;
const offsetRect = (x: Rect, dr: number, dc: number): Rect => ({ r1: x.r1 + dr, c1: x.c1 + dc, r2: x.r2 + dr, c2: x.c2 + dc });

/** Shift relative references in formula text that may start with "=". */
function shiftText(f: string | undefined, dr: number, dc: number): string | undefined {
  if (f === undefined) return f;
  const t = f.trim();
  return t.startsWith('=') ? '=' + shiftFormula(t.slice(1), dr, dc) : shiftFormula(t, dr, dc);
}

/** Give every reference without a sheet an explicit one. */
function qualifyRefs(f: string, sheetName: string): string {
  return rewriteRefs(f, (sn, a, b) => (sn === undefined ? { a, b, sheet: sheetName } : { a, b }));
}
function qualifyText(f: string | undefined, sheetName: string): string | undefined {
  if (f === undefined) return f;
  const t = f.trim();
  return t.startsWith('=') ? '=' + qualifyRefs(t.slice(1), sheetName) : qualifyRefs(t, sheetName);
}

// These rules compare a cell with the rest of their range, so splitting one would change its result.
const RANGE_RULES = new Set<CFRule['type']>(['dup', 'unique', 'top', 'bottom', 'above', 'below', 'scale', 'bar', 'icons']);

/**
 * Move notes, links, validation and conditional formats from src by (dr, dc).
 * Whatever already covered the destination is replaced, as the cells there are.
 */
export function moveExtras(wb: Workbook, srcSheet: Sheet, src: Rect, dstSheet: Sheet, dr: number, dc: number): void {
  if (!dr && !dc && srcSheet === dstSheet) return;
  const dst = offsetRect(src, dr, dc);
  const cross = srcSheet !== dstSheet;
  const cutsFor = (s: Sheet) => (cross ? (s === srcSheet ? [src] : [dst]) : [src, dst]);
  const remain = (x: Rect, s: Sheet) => cutsFor(s).reduce((parts, cut) => parts.flatMap((p) => subtractRect(p, cut)), [x]);
  const sheets = cross ? [srcSheet, dstSheet] : [srcSheet];
  const carry = (f: string | undefined) => (cross ? qualifyText(f, srcSheet.name) : f);

  // notes
  const notes = srcSheet.comments.filter((n) => containsRect(src, { r1: n.r, c1: n.c, r2: n.r, c2: n.c })).map((n) => ({ ...n, r: n.r + dr, c: n.c + dc }));
  for (const s of sheets) s.comments = s.comments.filter((n) => !cutsFor(s).some((x) => containsRect(x, { r1: n.r, c1: n.c, r2: n.r, c2: n.c })));
  dstSheet.comments.push(...notes);

  // links
  const links = srcSheet.hyperlinks.flatMap((h) => {
    const i = intersectRect(h.rect, src);
    return i ? [{ ...h, rect: offsetRect(i, dr, dc) }] : [];
  });
  for (const s of sheets) s.hyperlinks = s.hyperlinks.flatMap((h) => remain(h.rect, s).map((rect) => ({ ...h, rect })));
  dstSheet.hyperlinks.push(...links);

  // validation: formulas are relative to the first cell of the first range
  const moveRefs = (v: DataValidation, from: Rect) => {
    const a = v.rects[0];
    return { f1: carry(v.f1 === undefined ? undefined : shiftText(v.f1, from.r1 - a.r1, from.c1 - a.c1)), f2: carry(v.f2 === undefined ? undefined : shiftText(v.f2, from.r1 - a.r1, from.c1 - a.c1)) };
  };
  const movedRules = srcSheet.validations.flatMap((v) => {
    const parts = v.rects.map((x) => intersectRect(x, src)).filter((x): x is Rect => !!x);
    return parts.length ? [{ ...v, ...moveRefs(v, parts[0]), rects: parts.map((x) => offsetRect(x, dr, dc)) }] : [];
  });
  for (const s of sheets) {
    s.validations = s.validations.flatMap((v) => {
      const rects = v.rects.flatMap((x) => remain(x, s));
      if (!rects.length) return [];
      const a = v.rects[0];
      const moved = rects.length !== v.rects.length || rects.some((x, i) => x !== v.rects[i]);
      return [moved ? { ...v, rects, f1: shiftText(v.f1, rects[0].r1 - a.r1, rects[0].c1 - a.c1), f2: shiftText(v.f2, rects[0].r1 - a.r1, rects[0].c1 - a.c1) } : v];
    });
  }
  dstSheet.validations.push(...movedRules);

  // conditional formats, keeping their priority order on the same sheet
  const relative = (rule: CFRule, f: string | undefined) => rule.type === 'formula' || (rule.type === 'cell' && !!f?.trim().startsWith('='));
  const piece = (rule: CFRule, part: Rect, rect: Rect, qualify: boolean): CFRule => {
    const fix = (f: string | undefined) => {
      if (!relative(rule, f)) return f;
      const shifted = shiftText(f, part.r1 - rule.rect.r1, part.c1 - rule.rect.c1);
      return qualify ? qualifyText(shifted, srcSheet.name) : shifted;
    };
    return { ...rule, id: wb.nextRuleId++, rect, v1: fix(rule.v1), v2: fix(rule.v2) };
  };
  const keep = (rule: CFRule, s: Sheet): CFRule[] => {
    if (!cutsFor(s).some((x) => intersectRect(rule.rect, x))) return [rule];
    if (RANGE_RULES.has(rule.type)) return cutsFor(s).some((x) => containsRect(x, rule.rect)) ? [] : [rule];
    return remain(rule.rect, s).map((p) => piece(rule, p, p, false));
  };
  const carried = (rule: CFRule): CFRule[] => {
    const i = intersectRect(rule.rect, src);
    if (!i || (RANGE_RULES.has(rule.type) && !containsRect(src, rule.rect))) return [];
    return [piece(rule, i, offsetRect(i, dr, dc), cross)];
  };
  if (cross) {
    const moved = srcSheet.cf.flatMap(carried);
    srcSheet.cf = srcSheet.cf.flatMap((x) => keep(x, srcSheet));
    dstSheet.cf = [...dstSheet.cf.flatMap((x) => keep(x, dstSheet)), ...moved];
  } else {
    srcSheet.cf = srcSheet.cf.flatMap((x) => [...keep(x, srcSheet), ...carried(x)]);
  }
}

/** Sort moved whole rows of cells: take the notes, links and validation of those cells along. */
export function sortExtras(sheet: Sheet, body: Rect, rowTo: Map<number, number>): void {
  const inside = (r: number, c: number) => r >= body.r1 && r <= body.r2 && c >= body.c1 && c <= body.c2;
  sheet.comments = sheet.comments.map((n) => (inside(n.r, n.c) ? { ...n, r: rowTo.get(n.r) ?? n.r } : n));
  /** Rectangles after the sort; null when the sort cannot change them. */
  const remap = (x: Rect): Rect[] | null => {
    const i = intersectRect(x, body);
    if (!i || (i.r1 === body.r1 && i.r2 === body.r2)) return null;
    const rows: number[] = [];
    for (let r = i.r1; r <= i.r2; r++) rows.push(rowTo.get(r) ?? r);
    rows.sort((a, b) => a - b);
    const out = subtractRect(x, i);
    let start = rows[0];
    for (let k = 1; k <= rows.length; k++) {
      if (k < rows.length && rows[k] === rows[k - 1] + 1) continue;
      out.push({ r1: start, r2: rows[k - 1], c1: i.c1, c2: i.c2 });
      start = rows[k];
    }
    return out;
  };
  sheet.hyperlinks = sheet.hyperlinks.flatMap((h) => {
    const next = remap(h.rect);
    return next ? next.map((rect) => ({ ...h, rect })) : [h];
  });
  sheet.validations = sheet.validations.map((v) => {
    let changed = false;
    const rects = v.rects.flatMap((x) => {
      const next = remap(x);
      if (next) changed = true;
      return next ?? [x];
    });
    if (!changed) return v;
    const dr = rects[0].r1 - v.rects[0].r1;
    const dc = rects[0].c1 - v.rects[0].c1;
    return { ...v, rects, f1: shiftText(v.f1, dr, dc), f2: shiftText(v.f2, dr, dc) };
  });
}

// ---------------- fill ----------------

const DAY_ABBR = DAYS.map((d) => d.slice(0, 3));
const MONTH_ABBR = MONTHS.map((m) => m.slice(0, 3));

const LISTS: [RegExp, string[], number][] = [
  [/^()(.+)()$/, DAYS, 1],
  [/^()(.+)()$/, DAY_ABBR, 1],
  [/^()(.+)()$/, MONTHS, 1],
  [/^()(.+)()$/, MONTH_ABBR, 1],
  [/^((?:q|qtr\.?|quarter) ?)([1-4])()$/i, ['1', '2', '3', '4'], 2],
  [/^()(1st|2nd|3rd|4th)( (?:qtr\.?|quarter))$/i, ['1st', '2nd', '3rd', '4th'], 2],
];
const ordinal = (n: number) => n + (n % 100 > 10 && n % 100 < 14 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th');
const applyCaps = (s: string, like: string) => (like.length > 1 && like === like.toUpperCase() ? s.toUpperCase() : like === like.toLowerCase() ? s.toLowerCase() : s);

/** What a cell can continue: which kind of series it belongs to, where it stands in it, and how to write another place in it. */
interface Step {
  kind: string;
  at: number;
  size?: number; // lists start over after this many
  make: (n: number, first: string) => Value;
}

function stepOf(cell: Cell | undefined, fmt: string, likeShort: boolean, zeros: boolean): Step | null {
  const v = cell?.v;
  if (!cell || cell.f !== undefined || v === null || v === undefined) return null;
  if (typeof v === 'number') return { kind: isDateFormat(fmt) ? 'date' : 'number', at: v, make: (n) => n };
  if (typeof v !== 'string') return null;
  for (const [re, list] of likeShort ? [LISTS[3], ...LISTS] : LISTS) {
    const m = re.exec(v);
    const i = m ? list.findIndex((x) => x.toLowerCase() === m[2].toLowerCase()) : -1;
    if (m && i >= 0) return { kind: `list ${list[0]} ${m[1]} ${m[3]}`.toLowerCase(), at: i, size: list.length, make: (n, first) => m[1] + applyCaps(list[n], first) + m[3] };
  }
  // "Item 9" counts at its end; "9 items" and "9th place" count at their start
  const end = /^(.*?)(\d+)$/s.exec(v);
  const nth = /^(\d+)(st|nd|rd|th)(?![a-z])(.*)$/is.exec(v);
  const start = nth && ordinal(+nth[1]) === (nth[1] + nth[2]).toLowerCase() ? nth : /^(\d+)()( .*)$/s.exec(v);
  const digits = end ? end[2] : start?.[1];
  if (digits === undefined || +digits > 4294967295) return null;
  const width = zeros ? digits.length : 0;
  const write = (n: number) => String(Math.abs(n)).padStart(width, '0');
  if (end) return { kind: `text ${end[1]}`, at: +digits, make: (n) => end[1] + write(n) };
  return { kind: `text ${start![2] ? 'th' : ''}|${start![3]}`, at: +digits, make: (n) => (start![2] ? ordinal(Math.abs(n)) : write(n)) + start![3] };
}

function isDateFormat(fmt: string): boolean {
  return /[dyhs]|mmm/i.test(fmt.replace(/\[(?![hms]+\])[^\]]*\]|"[^"]*"|\\./gi, '')) && !/^general$/i.test(fmt);
}
const isTimeFormat = (fmt: string) => /[hs]/i.test(fmt) && !/[dy]/i.test(fmt.replace(/\[(?![hms]+\])[^\]]*\]|"[^"]*"/gi, ''));
const daysIn = (y: number, m: number) => new Date(Date.UTC(y, m, 0)).getUTCDate();

/** Dates a whole number of months apart keep their day, or stay at the end of the month. */
function monthSteps(dates: number[]): ((n: number) => number) | null {
  const parts = dates.map((d) => serialToYmd(Math.floor(d)));
  const time = dates[0] - Math.floor(dates[0]);
  if (dates.some((d) => d < 61 || Math.abs(d - Math.floor(d) - time) > 1e-9)) return null;
  const last = parts.every((p) => p.d === daysIn(p.y, p.m));
  if (!last && parts.some((p) => p.d !== parts[0].d)) return null;
  const at = parts.map((p) => p.y * 12 + p.m - 1);
  const step = dates.length > 1 ? at[1] - at[0] : 1;
  if (!step || at.some((x, i) => x !== at[0] + step * i)) return null;
  return (n) => {
    const t = at[0] + step * n;
    const y = Math.floor(t / 12);
    const m = (t % 12) + 1;
    return ymdToSerial(y, m, last ? daysIn(y, m) : Math.min(parts[0].d, daysIn(y, m))) + time;
  };
}

/**
 * Values that continue the source cells, as Excel's fill handle makes them. `src` is in sheet order.
 * Neighbours of the same kind form one series, which empty cells do not interrupt. i = 1 is the first cell after the source.
 * Gives undefined where the source cell is simply repeated.
 */
export function seriesGenerator(src: (Cell | undefined)[], fmts: string[], dir = 1): (i: number) => Value | undefined {
  const k = src.length;
  const short = src.some((c) => typeof c?.v === 'string' && c.v.length === 3 && !/^may$/i.test(c.v) && MONTH_ABBR.some((m) => m.toLowerCase() === (c.v as string).toLowerCase()));
  const zeros = src.some((c) => typeof c?.v === 'string' && (/^0\d/.test(c.v) || /(^|\D)0\d+$/.test(c.v)));
  const steps = src.map((c, i) => stepOf(c, fmts[i], short, zeros));
  const runs: number[][] = [];
  let open = false;
  src.forEach((c, i) => {
    if (!c || (c.v === null && c.f === undefined)) return;
    const run = runs[runs.length - 1];
    if (steps[i] && open && steps[run[run.length - 1]]!.kind === steps[i]!.kind) run.push(i);
    else if (steps[i]) runs.push([i]);
    open = !!steps[i];
  });
  const at: ((cycle: number) => Value | undefined)[] = new Array(k);
  for (const run of runs) {
    const S = run.map((i) => steps[i]!);
    const x = S.map((q) => q.at);
    const n = x.length;
    const { kind, size } = S[0];
    const mod = (v: number) => (size ? ((v % size) + size) % size : v);
    const even = (pos: number[]) => {
      const d = (size ? mod(x[1] - x[0]) : x[1] - x[0]) / (pos[1] - pos[0]);
      return x.every((v, j) => { const e = mod(x[0] + d * (pos[j] - pos[0]) - v); return Math.min(Math.abs(e), size ? size - e : Infinity) < 1e-9 * Math.max(1, Math.abs(v)); }) ? d : null;
    };
    // places in the series: by count when that is regular, otherwise by where the cells stand
    const count = run.map((_, j) => j);
    const where = run.map((i) => i - run[0]);
    const span = where[n - 1] + 1;
    let place = (j: number, cycle: number) => j + cycle * n;
    let value: ((p: number) => number) | null = null;
    if (n === 1) {
      const f = fmts[run[0]];
      const one = kind === 'number' ? (k > 1 ? 1 : 0) : kind === 'date' && isTimeFormat(f) ? 1 / 24 : 1;
      value = (kind === 'date' && /^mmm-yy$/i.test(f) && monthSteps(x)) || ((p) => x[0] + one * p);
    } else {
      const months = kind === 'date' ? monthSteps(x) : null;
      const regular = where.every((w, j) => w === j * where[1]);
      const d = months || !regular ? null : even(count);
      if (months) value = months;
      else if (d !== null) value = (p) => (p < 0 ? x[0] + d * p : x[n - 1] + d * (p - n + 1));
      else {
        place = (j, cycle) => where[j] + cycle * span;
        const e = even(where);
        if (e !== null) value = (p) => x[0] + e * p;
        else if (kind === 'number') {
          const mx = where.reduce((a, b) => a + b, 0) / n;
          const my = x.reduce((a, b) => a + b, 0) / n;
          const slope = where.reduce((a, w, j) => a + (w - mx) * (x[j] - my), 0) / where.reduce((a, w) => a + (w - mx) ** 2, 0);
          value = (p) => my + slope * (p - mx);
          for (let w = 0; w < span; w++) if (!steps[run[0] + w]) at[run[0] + w] = (cycle) => my + slope * (w + cycle * span - mx); // as Excel does: the trend fills the gaps too
        }
      }
    }
    if (!value) continue;
    const first = String(src[run[0]]!.v);
    run.forEach((i, j) => {
      at[i] = (cycle) => {
        let v = mod(value!(place(j, cycle)));
        if (size) v = Math.round(v) % size;
        if (kind === 'date' && isTimeFormat(fmts[i])) while (v < 1e-12) v += 1;
        return kind === 'date' && v < 0 ? undefined : S[j].make(v, first);
      };
    });
  }
  return (i) => {
    const t = dir > 0 ? k - 1 + i : -i;
    const pos = ((t % k) + k) % k;
    return at[pos]?.(Math.floor(t / k));
  };
}

/**
 * Fill from a source rect into a target extension.
 * dir: direction of fill. `count` = number of rows/cols to add beyond the source.
 */
export function fillRange(wb: Workbook, sheet: Sheet, src: Rect, dir: 'down' | 'up' | 'right' | 'left', count: number, mode: 'series' | 'copy' = 'series'): Rect | null {
  if (count <= 0) return null;
  const vertical = dir === 'down' || dir === 'up';
  const forward = dir === 'down' || dir === 'right';
  const lanes = vertical ? src.c2 - src.c1 + 1 : src.r2 - src.r1 + 1;
  const k = vertical ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
  let dst: Rect;
  if (dir === 'down') dst = { r1: src.r2 + 1, c1: src.c1, r2: Math.min(src.r2 + count, MAX_ROWS - 1), c2: src.c2 };
  else if (dir === 'up') dst = { r1: Math.max(src.r1 - count, 0), c1: src.c1, r2: src.r1 - 1, c2: src.c2 };
  else if (dir === 'right') dst = { r1: src.r1, c1: src.c2 + 1, r2: src.r2, c2: Math.min(src.c2 + count, MAX_COLS - 1) };
  else dst = { r1: src.r1, c1: Math.max(src.c1 - count, 0), r2: src.r2, c2: src.c1 - 1 };
  if (dst.r2 < dst.r1 || dst.c2 < dst.c1) return null;
  const total = vertical ? dst.r2 - dst.r1 + 1 : dst.c2 - dst.c1 + 1;
  for (let lane = 0; lane < lanes; lane++) {
    // source cells in direction of travel
    const pos = (i: number) => (vertical ? { r: src.r1 + i, c: src.c1 + lane } : { r: src.r1 + lane, c: src.c1 + i });
    const cells = Array.from({ length: k }, (_, i) => sheet.get(pos(i).r, pos(i).c));
    const gen = mode === 'series' ? seriesGenerator(cells, cells.map((x) => wb.styleOf(x?.s).fmt ?? ''), forward ? 1 : -1) : null;
    for (let t = 0; t < total; t++) {
      const srcIdx = forward ? t % k : k - 1 - (t % k);
      const sp = pos(srcIdx);
      const dpos = vertical
        ? { r: forward ? dst.r1 + t : dst.r2 - t, c: src.c1 + lane }
        : { r: src.r1 + lane, c: forward ? dst.c1 + t : dst.c2 - t };
      const sc = cells[srcIdx];
      let cell: Cell | undefined;
      const g = gen?.(t + 1);
      if (!sc) cell = g === undefined ? undefined : { v: g };
      else if (sc.f !== undefined) cell = { v: sc.v, f: shiftFormula(sc.f, dpos.r - sp.r, dpos.c - sp.c), s: sc.s };
      else cell = { v: g === undefined ? sc.v : g, s: sc.s };
      wb.setCell(sheet, dpos.r, dpos.c, cell);
    }
  }
  return dst;
}

// ---------------- sort ----------------

export interface SortKey {
  col: number; // absolute column
  asc: boolean;
}

function sortRank(v: Value): number {
  if (v === null) return 5;
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  if (typeof v === 'boolean') return 2;
  return 3;
}

export function sortRange(wb: Workbook, sheet: Sheet, rect: Rect, keys: SortKey[], hasHeader: boolean): void {
  const r1 = hasHeader ? rect.r1 + 1 : rect.r1;
  // empty rows end up last anyway, so a whole column or sheet only needs its used part sorted
  const used = sheet.usedRect();
  if (!used) return;
  rect = { ...rect, r2: Math.min(rect.r2, used.r2), c2: Math.max(rect.c1, Math.min(rect.c2, used.c2)) };
  if (r1 >= rect.r2) return;
  const rows: { orig: number; cells: (Cell | undefined)[] }[] = [];
  for (let r = r1; r <= rect.r2; r++) {
    const cells: (Cell | undefined)[] = [];
    for (let c = rect.c1; c <= rect.c2; c++) cells.push(sheet.get(r, c));
    rows.push({ orig: r, cells });
  }
  const valAt = (row: { cells: (Cell | undefined)[] }, col: number): Value => row.cells[col - rect.c1]?.v ?? null;
  const sorted = rows.slice().sort((a, b) => {
    for (const k of keys) {
      const va = valAt(a, k.col);
      const vb = valAt(b, k.col);
      const ra = sortRank(va);
      const rb = sortRank(vb);
      if (ra === 5 || rb === 5) {
        if (ra !== rb) return ra === 5 ? 1 : -1; // blanks always last
        continue;
      }
      let cmp: number;
      if (ra !== rb) cmp = ra - rb;
      else if (ra === 3) continue; // errors keep their order
      else cmp = compareValues(va, vb);
      if (cmp !== 0) return k.asc ? cmp : -cmp;
    }
    return a.orig - b.orig;
  });
  const hasExtras = sheet.comments.length > 0 || sheet.hyperlinks.length > 0 || sheet.validations.length > 0;
  wb.transact('Sort', () => {
    if (hasExtras) {
      const rowTo = new Map<number, number>();
      sorted.forEach((row, i) => rowTo.set(row.orig, r1 + i));
      sortExtras(sheet, { r1, c1: rect.c1, r2: rect.r2, c2: rect.c2 }, rowTo);
    }
    sorted.forEach((row, i) => {
      const tr = r1 + i;
      if (row.orig === tr) return;
      for (let j = 0; j < row.cells.length; j++) {
        const cell = row.cells[j];
        const tc = rect.c1 + j;
        if (!cell && !sheet.get(tr, tc)) continue;
        let nc: Cell | undefined = cell;
        if (cell && cell.f !== undefined && row.orig !== tr) nc = { v: cell.v, f: shiftFormula(cell.f, tr - row.orig, 0), s: cell.s, ...carry(cell) };
        else if (cell) nc = { v: cell.v, f: cell.f, s: cell.s, ...carry(cell) };
        wb.setCell(sheet, tr, tc, nc);
      }
    });
  }, hasExtras);
}

// ---------------- filter ----------------

export function filterValueText(wb: Workbook, cell: Cell | undefined): string {
  return displayText(wb, cell);
}

export function applyFilter(wb: Workbook, sheet: Sheet): void {
  const f = sheet.filter;
  if (!f) return;
  wb.transact('Filter', () => {
    f.kept = undefined;
    for (let r = f.rect.r1 + 1; r <= f.rect.r2; r++) {
      let ok = true;
      for (const [col, allowed] of f.cols) {
        if (!allowed.has(filterValueText(wb, sheet.get(r, col)))) {
          ok = false;
          break;
        }
      }
      const hidden = sheet.rows.sizes.get(r) === 0;
      if (!ok && !hidden) {
        const h = sheet.rows.sizes.get(r);
        if (h !== undefined) (f.sizes ??= new Map()).set(r, h);
        sheet.rows.set(r, 0);
      } else if (ok && hidden) sheet.rows.set(r, f.sizes?.get(r) ?? sheet.rows.def);
    }
  }, true);
}

export function clearFilter(wb: Workbook, sheet: Sheet): void {
  if (!sheet.filter) return;
  wb.transact('Clear filter', () => {
    sheet.filter!.cols.clear();
    applyFilter(wb, sheet);
  }, true);
}

export function removeFilter(wb: Workbook, sheet: Sheet): void {
  if (!sheet.filter) return;
  wb.transact('Remove filter', () => {
    const f = sheet.filter!;
    for (let r = f.rect.r1 + 1; r <= f.rect.r2; r++) if (sheet.rows.sizes.get(r) === 0) sheet.rows.set(r, f.sizes?.get(r) ?? sheet.rows.def);
    sheet.filter = undefined;
  }, true);
}

/** Detect the contiguous data region around a cell (like Ctrl+A / Ctrl+T / sort). */
export function currentRegion(sheet: Sheet, r: number, c: number): Rect {
  const has = (rr: number, cc: number) => {
    if (rr < 0 || cc < 0 || rr >= MAX_ROWS || cc >= MAX_COLS) return false;
    const cell = sheet.get(rr, cc);
    return !!cell && (cell.v !== null || cell.f !== undefined);
  };
  let r1 = r, r2 = r, c1 = c, c2 = c;
  let grew = true;
  const rowHas = (rr: number) => {
    for (let cc = c1 - 1; cc <= c2 + 1; cc++) if (has(rr, cc)) return true;
    return false;
  };
  const colHas = (cc: number) => {
    for (let rr = r1 - 1; rr <= r2 + 1; rr++) if (has(rr, cc)) return true;
    return false;
  };
  while (grew) {
    grew = false;
    // all rows first: looking along the columns again for every single row takes forever on long lists
    while (r1 > 0 && rowHas(r1 - 1)) { r1--; grew = true; }
    while (r2 < MAX_ROWS - 1 && rowHas(r2 + 1)) { r2++; grew = true; }
    while (c1 > 0 && colHas(c1 - 1)) { c1--; grew = true; }
    while (c2 < MAX_COLS - 1 && colHas(c2 + 1)) { c2++; grew = true; }
  }
  return { r1, c1, r2, c2 };
}

// ---------------- find & replace ----------------

export interface FindOpts {
  what: string;
  matchCase: boolean;
  wholeCell: boolean;
  inFormulas: boolean; // look in formulas, else in displayed values
  allSheets: boolean;
  byRows: boolean;
}

export interface FoundCell {
  sheet: Sheet;
  r: number;
  c: number;
}

export function cellMatches(wb: Workbook, cell: Cell, o: FindOpts): boolean {
  const text = o.inFormulas ? (cell.f !== undefined ? '=' + cell.f : displayText(wb, cell)) : displayText(wb, cell);
  return findRe(o, '').test(text);
}

/** The search text as a pattern: * and ? are wildcards, ~ makes the next one literal. */
function findRe(o: FindOpts, flags: string): RegExp {
  let p = '';
  for (let i = 0; i < o.what.length; i++) {
    let ch = o.what[i];
    if (ch === '~' && /[*?~]/.test(o.what[i + 1] ?? '')) ch = o.what[++i];
    else if (ch === '*' || ch === '?') {
      p += ch === '*' ? '[^]*' : '[^]';
      continue;
    }
    p += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(o.wholeCell ? `^(?:${p})$` : p, flags + (o.matchCase ? '' : 'i'));
}

export function findAll(wb: Workbook, active: Sheet, o: FindOpts): FoundCell[] {
  const out: FoundCell[] = [];
  const sheets = o.allSheets ? wb.sheets : [active];
  for (const sh of sheets) {
    const hits: [number, number][] = [];
    for (const [k, cell] of sh.cells) {
      if (cell.v === null && cell.f === undefined) continue;
      if (cellMatches(wb, cell, o)) hits.push([keyRow(k), keyCol(k)]);
    }
    hits.sort(o.byRows ? (a, b) => a[0] - b[0] || a[1] - b[1] : (a, b) => a[1] - b[1] || a[0] - b[0]);
    for (const [r, c] of hits) out.push({ sheet: sh, r, c });
  }
  return out;
}

export function replaceInCell(wb: Workbook, sheet: Sheet, r: number, c: number, o: FindOpts, repl: string): boolean {
  const cell = sheet.get(r, c);
  if (!cell) return false;
  if (!o.what || cell.sp !== undefined) return false;
  // work on what the formula bar shows, so hidden decimals and times survive
  const before = editText(cell, wb.styleOf(cell.s));
  let hit = false;
  const text = before.replace(findRe(o, 'g'), (m) => {
    if (m) hit = true;
    return m ? repl : m;
  });
  if (!hit) return false;
  try {
    applyInput(wb, sheet, r, c, text);
  } catch {
    return false;
  }
  return true;
}

export type { CFRule, FErr };
export { isErr, normRect };
