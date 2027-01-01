// Native Sheetly format (.sheetly, JSON) — also used for autosave recovery.
import { Rect, cellKey, keyCol, keyRow } from './addr';
import { CFRule, Cell, CellComment, CellStyle, Chart, ChartRef, DataValidation, Hyperlink, Workbook, cloneChart } from './model';
import type { SheetKeep, Table, WorkbookKeep } from './keep';
import { normalizeSheetNames } from './ops';
import { E, FErr, Value, errFromCode } from './values';

type JV = number | string | boolean | null | { e: string };

const enc = (v: Value): JV => (v instanceof FErr ? { e: v.code } : typeof v === 'number' && !Number.isFinite(v) ? { e: '#NUM!' } : v);
const dec = (v: JV): Value => (v !== null && typeof v === 'object' ? errFromCode(v.e) ?? E.VALUE : v);

interface SheetJSON {
  name: string;
  cells: [number, number, JV, string | undefined, number | undefined, { rich?: string; last?: JV }?][];
  cols: [number, number][];
  rows: [number, number][];
  defRow: number;
  defCol?: number;
  merges: Rect[];
  cf: CFRule[];
  links?: Hyperlink[];
  notes?: CellComment[];
  checks?: DataValidation[];
  charts?: Chart[]; // ChartRef.sheet holds the sheet's index in the file
  freeze: [number, number];
  tab?: string;
  grid: boolean;
  hidden?: boolean;
  filter?: { rect: Rect; cols: [number, string[]][]; sizes?: [number, number][]; kept?: [number, string][] };
  tables?: Table[];
  keep?: SheetKeep;
  sel?: [number, number, number, number];
}
interface BookJSON {
  v: 1;
  styles: CellStyle[];
  sheets: SheetJSON[];
  names: [string, string, (number | null)?, boolean?][]; // then: index of the owning sheet, hidden
  keep?: Omit<WorkbookKeep, 'media'> & { media: Record<string, string> }; // pictures as base64
  active: number;
}

const encoded = new WeakMap<Uint8Array, string>(); // autosave writes the same pictures again and again
function toBase64(b: Uint8Array): string {
  let s = encoded.get(b);
  if (s === undefined) {
    let bin = '';
    for (let i = 0; i < b.length; i += 8192) bin += String.fromCharCode(...b.subarray(i, i + 8192));
    encoded.set(b, (s = btoa(bin)));
  }
  return s;
}
const fromBase64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

/** Chart refs point at sheets by id in memory and by index in files. */
function mapChartSheets(ch: Chart, fn: (sheet: number) => number): Chart {
  const c = cloneChart(ch);
  const fix = (r: ChartRef) => (r.sheet = fn(r.sheet));
  for (const s of c.series) {
    fix(s.val);
    if (s.cat) fix(s.cat);
    if (s.name && typeof s.name === 'object') fix(s.name);
  }
  return c;
}

export function toJSON(wb: Workbook, active = 0): string {
  const book: BookJSON = {
    v: 1,
    styles: wb.styles,
    names: Array.from(wb.names.values()).map((n): BookJSON['names'][number] => {
      const at = n.scope === undefined ? -1 : wb.sheets.findIndex((s) => s.id === n.scope);
      if (n.hidden) return [n.name, n.refers, at < 0 ? null : at, true];
      return at < 0 ? [n.name, n.refers] : [n.name, n.refers, at];
    }),
    keep: { ...wb.keep, media: Object.fromEntries(Object.entries(wb.keep.media).map(([k, v]) => [k, toBase64(v)])) },
    active,
    sheets: wb.sheets.map((s) => {
      const cells: SheetJSON['cells'] = [];
      for (const [k, c] of s.cells) {
        // spilled values come back by calculating
        if (c.rich !== undefined || c.last !== undefined) cells.push([keyRow(k), keyCol(k), enc(c.v), c.f, c.s, { rich: c.rich, last: c.last === undefined ? undefined : enc(c.last) }]);
        else if (c.sp === undefined) cells.push([keyRow(k), keyCol(k), enc(c.v), c.f, c.s]);
        else if (c.s) cells.push([keyRow(k), keyCol(k), null, undefined, c.s]);
      }
      return {
        name: s.name,
        cells,
        cols: Array.from(s.cols.sizes),
        rows: Array.from(s.rows.sizes),
        defRow: s.rows.def,
        defCol: s.cols.def,
        merges: s.merges,
        cf: s.cf,
        links: s.hyperlinks.length ? s.hyperlinks : undefined,
        notes: s.comments.length ? s.comments : undefined,
        checks: s.validations.length ? s.validations : undefined,
        charts: s.charts.length ? s.charts.map((ch) => mapChartSheets(ch, (id) => wb.sheets.findIndex((x) => x.id === id))) : undefined,
        freeze: [s.freezeRows, s.freezeCols] as [number, number],
        tab: s.tabColor,
        grid: s.showGrid,
        hidden: s.hidden || undefined,
        filter: s.filter
          ? { rect: s.filter.rect, cols: Array.from(s.filter.cols).map(([c, set]) => [c, Array.from(set)] as [number, string[]]), sizes: s.filter.sizes && Array.from(s.filter.sizes), kept: s.filter.kept && Array.from(s.filter.kept) }
          : undefined,
        tables: s.tables.length ? s.tables : undefined,
        keep: Object.keys(s.keep).length ? s.keep : undefined,
        sel: [s.sel.r, s.sel.c, s.sel.r2, s.sel.c2] as [number, number, number, number],
      };
    }),
  };
  return JSON.stringify(book);
}

export function fromJSON(text: string): { wb: Workbook; active: number } {
  const book = JSON.parse(text) as BookJSON;
  if (book.v !== 1) throw new Error('Unsupported Sheetly file version');
  const wb = new Workbook();
  wb.sheets = [];
  const idMap: number[] = [0];
  for (let i = 1; i < book.styles.length; i++) idMap[i] = wb.styleIndex(book.styles[i]);
  if (book.keep) wb.keep = { ...book.keep, losses: book.keep.losses ?? [], media: Object.fromEntries(Object.entries(book.keep.media ?? {}).map(([k, v]) => [k, fromBase64(v)])) };
  for (const sj of book.sheets) {
    const s = wb.addSheet(sj.name);
    for (const [r, c, v, f, st, more] of sj.cells) {
      const cell: Cell = { v: dec(v), s: st ? idMap[st] : undefined };
      if (typeof f === "string") cell.f = f;
      if (more?.rich) cell.rich = more.rich;
      if (more?.last !== undefined) cell.last = dec(more.last);
      s.cells.set(cellKey(r, c), cell);
    }
    s.cols.def = sj.defCol || 64;
    for (const [i, w] of sj.cols) s.cols.set(i, w);
    s.rows.def = sj.defRow || 20;
    for (const [i, h] of sj.rows) s.rows.set(i, h);
    s.merges = sj.merges;
    s.cf = sj.cf.map((r) => ({ ...r, id: wb.nextRuleId++ }));
    s.hyperlinks = sj.links ?? [];
    s.comments = sj.notes ?? [];
    s.validations = sj.checks ?? [];
    s.freezeRows = sj.freeze[0];
    s.freezeCols = sj.freeze[1];
    s.tabColor = sj.tab;
    s.showGrid = sj.grid !== false;
    s.hidden = !!sj.hidden;
    if (sj.filter) s.filter = { rect: sj.filter.rect, cols: new Map(sj.filter.cols.map(([c, v]) => [c, new Set(v)])), sizes: sj.filter.sizes && new Map(sj.filter.sizes), kept: sj.filter.kept && new Map(sj.filter.kept) };
    s.tables = sj.tables ?? [];
    if (sj.keep) {
      const own = <T extends { s?: number }>(x: T): T => (x.s ? { ...x, s: idMap[x.s] } : x);
      s.keep = { ...sj.keep };
      if (s.keep.cols) s.keep.cols = s.keep.cols.map(own);
      if (s.keep.rows) s.keep.rows = Object.fromEntries(Object.entries(s.keep.rows).map(([k, x]) => [k, own(x)]));
    }
    if (sj.sel) s.sel = { r: sj.sel[0], c: sj.sel[1], r2: sj.sel[2], c2: sj.sel[3] };
    s.recomputeBounds();
  }
  if (!wb.sheets.length) wb.addSheet('Sheet1');
  // charts last: their refs name sheets by index
  book.sheets.forEach((sj, i) => {
    const s = wb.sheets[i];
    if (!s || !Array.isArray(sj.charts)) return;
    for (const ch of sj.charts) {
      if (!ch || !Array.isArray(ch.series) || !ch.at) continue;
      const c = mapChartSheets(ch, (idx) => wb.sheets[idx]?.id ?? -1);
      c.id = wb.nextChartId++;
      s.charts.push(c);
    }
  });
  for (const [n, r, at, hidden] of book.names) wb.setName(n, r, at === undefined || at === null ? undefined : wb.sheets[at]?.id, hidden);
  if (wb.sheets.every((s) => s.hidden)) wb.sheets[0].hidden = false;
  normalizeSheetNames(wb);
  wb.rebuildDeps();
  wb.recalcAll();
  wb.clearHistory();
  const active = Math.min(book.active ?? 0, wb.sheets.length - 1);
  return { wb, active: wb.sheets[active].hidden ? wb.sheets.findIndex((s) => !s.hidden) : active };
}
