// Workbook model: sheets, sparse cells, styles, undo history and the recalculation engine.
import { MAX_COLS, MAX_ROWS, Rect, cellKey, colIndex, keyCol, keyRow } from './addr';
import { ArrVal, Ctx, DepRef, NameDef, SheetLike, WbLike, collectRefs, evaluateArray } from './eval';
import { FErr, E, Value } from './values';
import { Node, ParseError, SRef, parseFormula } from './parser';
import { SheetKeep, Table, WorkbookKeep, editKeptFormulas, findTable, renameColumn, tableRect } from './keep';
import './functions';
import './functions2';

// ---------------- styles ----------------

export interface Border {
  style: 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair';
  color: string;
  as?: string; // Excel's own name for a line that is drawn as one of the above, e.g. mediumDashDot
}
export interface CellStyle {
  font?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  fill?: string;
  h?: 'left' | 'center' | 'right' | 'justify';
  v?: 'top' | 'middle' | 'bottom';
  wrap?: boolean;
  indent?: number;
  fmt?: string;
  bl?: Border;
  br?: Border;
  bt?: Border;
  bb?: Border;
  // kept from .xlsx files; Sheetly does not draw or edit these
  unlocked?: boolean;
  hideFormula?: boolean;
  align?: string; // more alignment attributes: rotation, shrink to fit...
  pattern?: string; // a fill that is not one plain color
  diagonal?: string; // diagonal borders
  fontMore?: string; // kind of underline, superscript or subscript
}
export type StylePatch = { [K in keyof CellStyle]?: CellStyle[K] | null };

const STYLE_KEYS: (keyof CellStyle)[] = ['font', 'size', 'bold', 'italic', 'underline', 'strike', 'color', 'fill', 'h', 'v', 'wrap', 'indent', 'fmt', 'bl', 'br', 'bt', 'bb', 'unlocked', 'hideFormula', 'align', 'pattern', 'diagonal', 'fontMore'];

export function styleKey(s: CellStyle): string {
  const parts: unknown[] = [];
  for (const k of STYLE_KEYS) {
    const v = s[k];
    if (v !== undefined) parts.push(k, v);
  }
  return JSON.stringify(parts);
}

// ---------------- cells ----------------

export interface Cell {
  v: Value;
  f?: string; // formula text without leading "="
  s?: number; // style index
  ast?: Node | null; // cached parse (null = parse error)
  sp?: number; // spilled from the array formula at this cell key; rebuilt by every recalculation, never saved
  rich?: string; // mixed formatting of a text cell, as the <r> runs of an .xlsx file
  last?: Value; // result stored in the file, for formulas that read other workbooks
}

export interface CFRule {
  id: number;
  rect: Rect;
  type: 'cell' | 'text' | 'dup' | 'unique' | 'top' | 'bottom' | 'scale' | 'bar' | 'icons' | 'formula' | 'above' | 'below';
  op?: string; // > < >= <= = <> between notbetween ; text: contains, begins, ends, notcontains
  v1?: string;
  v2?: string;
  n?: number; // top/bottom N
  percent?: boolean; // top/bottom: n is a percentage
  equal?: boolean; // above/below: include the average itself
  stdDev?: number; // above/below: this many standard deviations from the average
  stop?: boolean; // no lower-priority rule applies once this one matches
  style?: { color?: string; fill?: string; bold?: boolean; italic?: boolean };
  colors?: string[]; // color scale
  barColor?: string;
  iconSet?: string; // icon set name as Excel writes it, e.g. 3Arrows, 3TrafficLights1, 5Rating
  points?: CFPoint[]; // color scales: where each color sits; missing = lowest, (middle value,) highest
  thresholds?: CFThreshold[]; // icon sets: one per icon, lowest first (the first is ignored: everything below gets icon 0)
  reverse?: boolean; // icon sets: highest values get the first icon
  iconOnly?: boolean; // icon sets: hide the cell value
}

export interface CFPoint {
  type: 'min' | 'max' | 'percent' | 'num' | 'percentile' | 'formula';
  val?: string;
}

export interface CFThreshold {
  type: 'percent' | 'num' | 'percentile' | 'formula';
  val: string;
  gt?: boolean; // ">" instead of ">="
}

// ---------------- charts ----------------

export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';
/** A block of cells a chart reads; sheet is the sheet's id. */
export interface ChartRef {
  sheet: number;
  rect: Rect;
}
export interface ChartSeries {
  name?: ChartRef | string;
  cat?: ChartRef; // category labels (x values for scatter)
  val: ChartRef;
  color?: string;
}
export interface Chart {
  id: number;
  type: ChartType;
  grouping?: 'stacked' | 'percent'; // column, bar, line, area
  title?: string; // shown above the chart; empty = no title
  legend: boolean;
  series: ChartSeries[];
  /** Top-left corner: a cell plus an offset in px (at 100% zoom), then the size in px. */
  at: { r: number; c: number; dx: number; dy: number };
  w: number;
  h: number;
  raw?: string; // the chart as the .xlsx file had it, written back while the chart is unchanged
  rawState?: string;
  anchor?: number; // position in the file's drawing, only while opening it
}

export interface AutoFilter {
  rect: Rect; // header row is rect.r1
  cols: Map<number, Set<string>>; // allowed display strings per column
  sizes?: Map<number, number>; // heights of rows the filter hid, to put back later
  kept?: Map<number, string>; // criteria per column that Sheetly cannot show (top 10, colors, dates); gone once the filter is used
}

/** Kept from opened .xlsx files and written back; Sheetly has no editor for these yet. */
export interface Hyperlink {
  rect: Rect;
  target?: string; // external URL
  location?: string; // place inside the workbook
  display?: string;
  tooltip?: string;
}
export interface CellComment {
  r: number;
  c: number;
  author: string;
  text: string;
}
export interface DataValidation {
  rects: Rect[];
  attrs: Record<string, string>;
  f1?: string;
  f2?: string;
}

// ---------------- Excel name rules ----------------

export function cloneChart(c: Chart): Chart {
  const ref = (r: ChartRef) => ({ sheet: r.sheet, rect: { ...r.rect } });
  return { ...c, at: { ...c.at }, series: c.series.map((s) => ({ ...s, val: ref(s.val), cat: s.cat && ref(s.cat), name: typeof s.name === 'object' ? ref(s.name) : s.name })) };
}

export const MAX_SHEET_NAME = 31;

/** Cut to at most max UTF-16 units without splitting a surrogate pair. */
export function clipText(s: string, max: number): string {
  if (s.length <= max) return s;
  const c = s.charCodeAt(max - 1);
  return s.slice(0, c >= 0xd800 && c <= 0xdbff ? max - 1 : max);
}

/** Make a sheet name legal for Excel: 31 chars, no \ / ? * [ ] :, no apostrophe at either end. */
export function cleanSheetName(raw: string): string {
  // eslint-disable-next-line no-control-regex
  const strip = (s: string) => s.trim().replace(/^'+|'+$/g, '').trim();
  const n = strip(clipText(strip(raw.replace(/[\\/?*[\]:\x00-\x1f]/g, '_')), MAX_SHEET_NAME));
  return n || 'Sheet';
}

/** True when Excel accepts this as a defined name. */
export function isValidDefinedName(name: string): boolean {
  if (!name || name.length > 255) return false;
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) return false;
  const cell = /^([A-Za-z]{1,3})([1-9]\d*)$/.exec(name);
  if (cell && parseInt(cell[2], 10) <= MAX_ROWS && colIndex(cell[1]) < MAX_COLS) return false;
  return !/^(?:r\d*(?:c\d*)?|c\d*)$|^(?:r\d+c?|r?c\d+|r\d+c\d+)[a-z_]/i.test(name); // R, C, R1, C1, R1C1, and R2x, which Excel reads as a row
}

export class Axis {
  private idx: number[] = [];
  private cum: number[] = [];
  private dirty = true;
  sizes = new Map<number, number>();
  constructor(public def: number) {}

  size(i: number): number {
    const s = this.sizes.get(i);
    return s === undefined ? this.def : s;
  }
  set(i: number, size: number): void {
    if (size === this.def) this.sizes.delete(i);
    else this.sizes.set(i, size);
    this.dirty = true;
  }
  clear(): void {
    this.sizes.clear();
    this.dirty = true;
  }
  touch(): void {
    this.dirty = true;
  }
  private build() {
    if (!this.dirty) return;
    this.idx = Array.from(this.sizes.keys()).sort((a, b) => a - b);
    this.cum = new Array(this.idx.length);
    let acc = 0;
    for (let k = 0; k < this.idx.length; k++) {
      acc += this.sizes.get(this.idx[k])! - this.def;
      this.cum[k] = acc;
    }
    this.dirty = false;
  }
  /** Offset of the start of item i. */
  top(i: number): number {
    this.build();
    // count customs with index < i
    let lo = 0;
    let hi = this.idx.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.idx[mid] < i) lo = mid + 1;
      else hi = mid;
    }
    return i * this.def + (lo > 0 ? this.cum[lo - 1] : 0);
  }
  /** Index of the item containing position pos. */
  at(pos: number, max: number): number {
    if (pos <= 0) return 0;
    let lo = 0;
    let hi = max - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.top(mid) <= pos) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }
  total(max: number): number {
    return this.top(max);
  }
}

export class Sheet implements SheetLike {
  cells = new Map<number, Cell>();
  maxRow = -1;
  maxCol = -1;
  cols = new Axis(64);
  rows = new Axis(20);
  merges: Rect[] = [];
  cf: CFRule[] = [];
  hyperlinks: Hyperlink[] = [];
  comments: CellComment[] = [];
  validations: DataValidation[] = [];
  charts: Chart[] = [];
  tables: Table[] = [];
  keep: SheetKeep = {};
  freezeRows = 0;
  freezeCols = 0;
  tabColor?: string;
  filter?: AutoFilter;
  hidden = false;
  showGrid = true;
  // view state kept per sheet
  sel = { r: 0, c: 0, r2: 0, c2: 0 };
  scrollX = 0;
  scrollY = 0;
  constructor(public id: number, public name: string) {}

  get(r: number, c: number): Cell | undefined {
    return this.cells.get(cellKey(r, c));
  }
  /** Style of a cell that does not exist yet: that of its row or column. */
  baseStyle(r: number, c: number): number | undefined {
    const row = this.keep.rows?.[r]?.s;
    if (row) return row;
    let s: number | undefined;
    for (const x of this.keep.cols ?? []) if (x.s && c >= x.c1 && c <= x.c2) s = x.s;
    return s;
  }
  hiddenRow(r: number): boolean {
    return this.rows.sizes.get(r) === 0;
  }
  hiddenCol(c: number): boolean {
    return this.cols.sizes.get(c) === 0;
  }
  usedRect(): Rect | null {
    let r1 = Infinity, c1 = Infinity, r2 = -1, c2 = -1;
    for (const [k, cell] of this.cells) {
      if (cell.v === null && cell.f === undefined && cell.s === undefined) continue;
      const r = keyRow(k);
      const c = keyCol(k);
      if (r < r1) r1 = r;
      if (r > r2) r2 = r;
      if (c < c1) c1 = c;
      if (c > c2) c2 = c;
    }
    return r2 < 0 ? null : { r1, c1, r2, c2 };
  }
  recomputeBounds(): void {
    let mr = -1, mc = -1;
    for (const k of this.cells.keys()) {
      const r = keyRow(k);
      const c = keyCol(k);
      if (r > mr) mr = r;
      if (c > mc) mc = c;
    }
    this.maxRow = mr;
    this.maxCol = mc;
  }
}

// ---------------- history ----------------

interface HistoryEntry {
  label: string;
  swap(): void;
  sheetId?: number;
  rect?: Rect;
  /** approximate number of cells this step keeps in memory */
  size?: number;
}

interface SheetSnap {
  sheet: Sheet;
  name: string;
  cells: Map<number, Cell>;
  cols: Map<number, number>;
  rows: Map<number, number>;
  merges: Rect[];
  cf: CFRule[];
  hyperlinks: Hyperlink[];
  comments: CellComment[];
  validations: DataValidation[];
  charts: Chart[];
  tables: Table[];
  keep: SheetKeep;
  freezeRows: number;
  freezeCols: number;
  tabColor?: string;
  hidden: boolean;
  filter?: { rect: Rect; cols: [number, string[]][]; sizes?: [number, number][]; kept?: Map<number, string> };
}
interface WbSnap {
  sheets: SheetSnap[];
  names: [string, NameDef][];
}

const SHEET_BASE = 2 ** 35;
export function fullKey(sheetId: number, r: number, c: number): number {
  return sheetId * SHEET_BASE + cellKey(r, c);
}

interface RangeDep {
  f: number;
  sheet: number;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}
interface DepRec {
  pts: number[];
  rngs: RangeDep[];
}

const MAX_UNDO = 200;
const MAX_UNDO_CELLS = 2_000_000;

/** Only the format differs, so no formula can give another result. */
const sameContent = (a: Cell | undefined, b: Cell | undefined): boolean =>
  a?.f === undefined && b?.f === undefined && a?.sp === undefined && b?.sp === undefined && (a?.v ?? null) === (b?.v ?? null);

export class Workbook implements WbLike {
  sheets: Sheet[] = [];
  styles: CellStyle[] = [{}];
  private styleMap = new Map<string, number>([[styleKey({}), 0]]);
  names = new Map<string, NameDef>();
  private sheetsById = new Map<number, Sheet>();
  private nextSheetId = 1;
  nextRuleId = 1;
  nextChartId = 1;
  dataVersion = 0;
  keep: WorkbookKeep = { media: {}, losses: [] };
  // dependency graph
  private deps = new Map<number, DepRec>();
  private pointDeps = new Map<number, Set<number>>();
  private rangeBuckets = new Map<number, Set<RangeDep>>();
  private tallRanges = new Map<number, Set<RangeDep>>();
  private volatileSet = new Set<number>();
  private dynSet = new Set<number>(); // INDIRECT / OFFSET formulas
  private spills = new Map<number, { rows: number; cols: number; ok: boolean }>(); // array formulas by full key
  private spillChanged: number[] = [];
  private nameAstCache = new Map<string, Node | null>();
  // history
  private undoStack: HistoryEntry[] = [];
  private redoStack: HistoryEntry[] = [];
  private tx: { label: string; journal: Map<number, Cell | undefined>; meta?: WbSnap; depth: number; sheetId?: number; rect?: Rect } | null = null;
  private pending: number[] = [];
  private fullRecalcPending = false;
  onChange: (() => void) | null = null;
  autoCalc = true;

  /** The font of cells without one of their own. */
  get baseFont(): { name: string; size: number } {
    return this.keep.font ?? { name: 'Calibri', size: 11 };
  }

  constructor() {
    this.addSheet('Sheet1');
  }

  // ---------- sheets ----------
  sheetByName(name: string): Sheet | undefined {
    const l = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === l);
  }
  sheetById(id: number): Sheet | undefined {
    return this.sheetsById.get(id);
  }
  addSheet(name?: string, at?: number): Sheet {
    if (!name) {
      let i = this.sheets.length + 1;
      while (this.sheetByName('Sheet' + i)) i++;
      name = 'Sheet' + i;
    }
    const s = new Sheet(this.nextSheetId++, name);
    this.sheetsById.set(s.id, s);
    if (at === undefined || at >= this.sheets.length) this.sheets.push(s);
    else this.sheets.splice(at, 0, s);
    // a formula may already name this sheet
    if (this.tx) this.fullRecalcPending = true;
    return s;
  }
  uniqueSheetName(base: string, except?: Sheet): string {
    let name = clipText(base, MAX_SHEET_NAME);
    let i = 2;
    while (this.sheets.some((s) => s !== except && s.name.toLowerCase() === name.toLowerCase())) {
      const suffix = ' (' + i++ + ')';
      name = clipText(base, MAX_SHEET_NAME - suffix.length).trimEnd() + suffix;
    }
    return name;
  }

  // ---------- names ----------
  /** Look up a name. With a sheet, that sheet's own name wins over a workbook-level one. */
  getName(name: string, sheet?: { id: number }): NameDef | undefined {
    const l = name.toLowerCase();
    return (sheet && this.names.get(sheet.id + '!' + l)) || this.names.get(l);
  }
  nameAst(def: NameDef): Node | null {
    let a = this.nameAstCache.get(def.refers);
    if (a === undefined) {
      try {
        a = parseFormula(def.refers);
      } catch {
        a = null;
      }
      this.nameAstCache.set(def.refers, a);
    }
    return a;
  }
  /** Names to list: without the ones Excel uses itself and hides. */
  shownNames(): NameDef[] {
    return Array.from(this.names.values()).filter((n) => !n.hidden && !n.name.startsWith('_xlnm.'));
  }
  setName(name: string, refers: string, scope?: number, hidden?: boolean): void {
    const l = name.toLowerCase();
    if (scope === undefined) this.names.set(l, { name, refers, ...(hidden ? { hidden } : {}) });
    else this.names.set(scope + '!' + l, { name, refers, scope, ...(hidden ? { hidden } : {}) });
    this.nameAstCache.clear();
  }
  deleteName(name: string, scope?: number): void {
    const l = name.toLowerCase();
    this.names.delete(scope === undefined ? l : scope + '!' + l);
  }

  // ---------- styles ----------
  styleIndex(s: CellStyle): number {
    const k = styleKey(s);
    let i = this.styleMap.get(k);
    if (i === undefined) {
      i = this.styles.length;
      const clean: CellStyle = {};
      for (const key of STYLE_KEYS) if (s[key] !== undefined) (clean as any)[key] = s[key];
      this.styles.push(clean);
      this.styleMap.set(k, i);
    }
    return i;
  }
  styleOf(idx: number | undefined): CellStyle {
    return this.styles[idx ?? 0] ?? this.styles[0];
  }
  patchStyle(idx: number | undefined, patch: StylePatch): number {
    const base = { ...this.styleOf(idx) } as any;
    if ('fill' in patch) delete base.pattern;
    if ('underline' in patch) delete base.fontMore;
    for (const k of Object.keys(patch)) {
      const v = (patch as any)[k];
      if (v === null || v === undefined) delete base[k];
      else base[k] = v;
    }
    return this.styleIndex(base);
  }

  // ---------- transactions & history ----------
  begin(label: string, meta = false): void {
    if (this.tx) {
      this.tx.depth++;
      if (meta && !this.tx.meta) {
        // the snapshot must show the workbook as it was before this whole step
        const snap = this.snapshot();
        const byId = new Map(snap.sheets.map((s) => [s.sheet.id, s]));
        for (const [k, prev] of this.tx.journal) {
          const cells = byId.get(Math.floor(k / SHEET_BASE))?.cells;
          if (prev) cells?.set(k % SHEET_BASE, prev);
          else cells?.delete(k % SHEET_BASE);
        }
        this.tx.meta = snap;
      }
      return;
    }
    this.tx = { label, journal: new Map(), depth: 1, meta: meta ? this.snapshot() : undefined };
  }
  /** Declare which sheet/rect the transaction touched (used to move the selection on undo). */
  touch(sheetId: number, rect?: Rect): void {
    if (!this.tx) return;
    this.tx.sheetId = sheetId;
    if (rect) this.tx.rect = this.tx.rect ? union(this.tx.rect, rect) : { ...rect };
  }
  commit(): void {
    const tx = this.tx;
    if (!tx) return;
    if (--tx.depth > 0) return;
    this.tx = null;
    this.flush();
    if (tx.meta) {
      const snap = tx.meta;
      const entry: HistoryEntry = {
        label: tx.label,
        sheetId: tx.sheetId,
        rect: tx.rect,
        size: snap.sheets.reduce((n, sh) => n + sh.cells.size, 0),
        swap: () => {
          const cur = this.snapshot();
          this.restore(snap);
          Object.assign(snap, cur);
        },
      };
      this.pushUndo(entry);
    } else if (tx.journal.size) {
      const states = tx.journal; // key -> state to restore (initially the "before" state)
      const entry: HistoryEntry = {
        label: tx.label,
        sheetId: tx.sheetId,
        rect: tx.rect,
        size: states.size,
        swap: () => {
          const changed: number[] = [];
          for (const [k, prev] of Array.from(states.entries())) {
            const sheet = this.sheetsById.get(Math.floor(k / SHEET_BASE));
            if (!sheet) continue;
            const ck = k % SHEET_BASE;
            const cur = sheet.cells.get(ck);
            this.putRaw(sheet, ck, prev);
            states.set(k, cur);
            if (!sameContent(cur, prev)) changed.push(k);
          }
          for (const k of changed) this.pending.push(k); // may be too many for push(...)
          this.flush();
        },
      };
      this.pushUndo(entry);
    }
    this.onChange?.();
  }
  /** Run fn inside a transaction. */
  transact<T>(label: string, fn: () => T, meta = false): T {
    this.begin(label, meta);
    try {
      return fn();
    } finally {
      this.commit();
    }
  }
  private pushUndo(e: HistoryEntry) {
    this.undoStack.push(e);
    if (this.undoStack.length > MAX_UNDO) this.undoStack.shift();
    // cap total journaled cells; always keep the newest step
    let total = 0;
    for (const x of this.undoStack) total += x.size ?? 1;
    while (total > MAX_UNDO_CELLS && this.undoStack.length > 1) total -= this.undoStack.shift()!.size ?? 1;
    this.redoStack = [];
  }
  canUndo(): boolean {
    return this.undoStack.length > 0;
  }
  canRedo(): boolean {
    return this.redoStack.length > 0;
  }
  undoLabel(): string | null {
    return this.undoStack.length ? this.undoStack[this.undoStack.length - 1].label : null;
  }
  redoLabel(): string | null {
    return this.redoStack.length ? this.redoStack[this.redoStack.length - 1].label : null;
  }
  undo(): HistoryEntry | null {
    const e = this.undoStack.pop();
    if (!e) return null;
    e.swap();
    this.redoStack.push(e);
    this.onChange?.();
    return e;
  }
  redo(): HistoryEntry | null {
    const e = this.redoStack.pop();
    if (!e) return null;
    e.swap();
    this.undoStack.push(e);
    this.onChange?.();
    return e;
  }
  clearHistory(): void {
    this.undoStack = [];
    this.redoStack = [];
  }

  snapshot(): WbSnap {
    return {
      sheets: this.sheets.map((s) => ({
        sheet: s,
        name: s.name,
        cells: new Map(s.cells),
        cols: new Map(s.cols.sizes),
        rows: new Map(s.rows.sizes),
        merges: s.merges.map((m) => ({ ...m })),
        cf: s.cf.map((c) => ({ ...c, rect: { ...c.rect } })),
        hyperlinks: s.hyperlinks.map((h) => ({ ...h, rect: { ...h.rect } })),
        comments: s.comments.map((c) => ({ ...c })),
        validations: s.validations.map((v) => ({ ...v, rects: v.rects.map((x) => ({ ...x })) })),
        charts: s.charts.map(cloneChart),
        tables: s.tables,
        keep: s.keep,
        freezeRows: s.freezeRows,
        freezeCols: s.freezeCols,
        tabColor: s.tabColor,
        hidden: s.hidden,
        filter: s.filter ? { rect: { ...s.filter.rect }, cols: Array.from(s.filter.cols).map(([k, v]) => [k, Array.from(v)] as [number, string[]]), sizes: s.filter.sizes && Array.from(s.filter.sizes), kept: s.filter.kept } : undefined,
      })),
      names: Array.from(this.names.entries()).map(([k, v]) => [k, { ...v }]),
    };
  }
  restore(snap: WbSnap): void {
    this.sheets = snap.sheets.map((ss) => {
      const s = ss.sheet;
      s.name = ss.name;
      s.cells = new Map(ss.cells);
      s.cols.sizes = new Map(ss.cols);
      s.cols.touch();
      s.rows.sizes = new Map(ss.rows);
      s.rows.touch();
      s.merges = ss.merges.map((m) => ({ ...m }));
      s.cf = ss.cf.map((c) => ({ ...c, rect: { ...c.rect } }));
      s.hyperlinks = ss.hyperlinks.map((h) => ({ ...h, rect: { ...h.rect } }));
      s.comments = ss.comments.map((c) => ({ ...c }));
      s.validations = ss.validations.map((v) => ({ ...v, rects: v.rects.map((x) => ({ ...x })) }));
      s.charts = ss.charts.map(cloneChart);
      s.tables = ss.tables;
      s.keep = ss.keep;
      s.freezeRows = ss.freezeRows;
      s.freezeCols = ss.freezeCols;
      s.tabColor = ss.tabColor;
      s.hidden = ss.hidden;
      s.filter = ss.filter ? { rect: { ...ss.filter.rect }, cols: new Map(ss.filter.cols.map(([k, v]) => [k, new Set(v)])), sizes: ss.filter.sizes && new Map(ss.filter.sizes), kept: ss.filter.kept } : undefined;
      s.recomputeBounds();
      this.sheetsById.set(s.id, s);
      return s;
    });
    this.names = new Map(snap.names.map(([k, v]) => [k, { ...v }]));
    this.nameAstCache.clear();
    this.rebuildDeps();
    this.recalcAll();
  }

  // ---------- cell access ----------
  getCell(sheet: Sheet, r: number, c: number): Cell | undefined {
    return sheet.cells.get(cellKey(r, c));
  }
  getValue(sheet: Sheet, r: number, c: number): Value {
    const cell = sheet.cells.get(cellKey(r, c));
    return cell ? cell.v : null;
  }

  private putRaw(sheet: Sheet, ck: number, cell: Cell | undefined): void {
    const fk = sheet.id * SHEET_BASE + ck;
    const old = sheet.cells.get(ck);
    if (old && old.f !== undefined) this.unregister(fk);
    if (!cell || (cell.v === null && cell.f === undefined && cell.s === undefined)) {
      if (old && (keyRow(ck) >= sheet.maxRow || keyCol(ck) >= sheet.maxCol)) this.boundsStale.add(sheet);
      sheet.cells.delete(ck);
      return;
    }
    sheet.cells.set(ck, cell);
    const r = keyRow(ck);
    const c = keyCol(ck);
    if (r > sheet.maxRow) sheet.maxRow = r;
    if (c > sheet.maxCol) sheet.maxCol = c;
    if (cell.f !== undefined) this.register(sheet, fk, cell);
  }

  /** Low-level cell write with undo journaling and recalculation bookkeeping. */
  setCell(sheet: Sheet, r: number, c: number, cell: Cell | undefined): void {
    const ck = cellKey(r, c);
    const fk = sheet.id * SHEET_BASE + ck;
    if (cell?.sp !== undefined) {
      // a spilled value copied or moved elsewhere becomes a plain value
      const cur = sheet.cells.get(ck);
      if (cell.f !== undefined || cur?.sp !== cell.sp || cur.v !== cell.v) cell = { v: cell.v, f: cell.f, s: cell.s };
    }
    if (this.tx && !this.tx.journal.has(fk)) this.tx.journal.set(fk, sheet.cells.get(ck));
    if (this.tx) {
      this.tx.sheetId = sheet.id;
      this.tx.rect = this.tx.rect ? union(this.tx.rect, { r1: r, c1: c, r2: r, c2: c }) : { r1: r, c1: c, r2: r, c2: c };
    }
    const plain = sameContent(sheet.cells.get(ck), cell);
    this.putRaw(sheet, ck, cell);
    if (!plain) this.pending.push(fk);
    this.dataVersion++;
    if (!this.tx) this.flush();
  }

  /** Set the value (and optionally formula) keeping the existing style. */
  setValue(sheet: Sheet, r: number, c: number, v: Value, f?: string): void {
    const old = sheet.cells.get(cellKey(r, c));
    const cell: Cell = { v, s: old?.s };
    if (f !== undefined) cell.f = f;
    this.setCell(sheet, r, c, cell);
  }
  setStyle(sheet: Sheet, r: number, c: number, s: number | undefined): void {
    const old = sheet.cells.get(cellKey(r, c));
    if (!old && !s) return;
    this.setCell(sheet, r, c, { ...(old ?? { v: null }), s: s || undefined, ast: old?.ast });
  }
  clearCell(sheet: Sheet, r: number, c: number, keepStyle = true): void {
    const old = sheet.cells.get(cellKey(r, c));
    if (!old) return;
    if (keepStyle && old.s) this.setCell(sheet, r, c, { v: null, s: old.s });
    else this.setCell(sheet, r, c, undefined);
  }

  // ---------- dependency graph ----------
  private register(sheet: Sheet, fk: number, cell: Cell): void {
    if (cell.ast === undefined) {
      try {
        cell.ast = parseFormula(cell.f!);
      } catch (e) {
        if (!(e instanceof ParseError || e instanceof RangeError)) throw e;
        cell.ast = null;
      }
    }
    const rec: DepRec = { pts: [], rngs: [] };
    this.deps.set(fk, rec);
    if (!cell.ast) return;
    cell.ast = this.bindTables(cell.ast, sheet, keyRow(fk % SHEET_BASE), keyCol(fk % SHEET_BASE));
    const refs: DepRef[] = [];
    const names: string[] = [];
    const vol: { v: boolean; dyn?: boolean } = { v: false };
    collectRefs(cell.ast, refs, names, vol);
    const seenNames = new Set<string>();
    const addNames = (list: string[], depth: number) => {
      for (const n of list) {
        const key = n.toLowerCase();
        if (seenNames.has(key) || depth > 8) continue;
        seenNames.add(key);
        const def = this.getName(key, sheet);
        if (!def) continue;
        const raw = this.nameAst(def);
        if (!raw) continue;
        const ast = this.bindTables(raw, sheet, -1, -1);
        const sub: string[] = [];
        collectRefs(ast, refs, sub, vol);
        addNames(sub, depth + 1);
      }
    };
    addNames(names, 0);
    if (vol.v) this.volatileSet.add(fk);
    if (vol.dyn) this.dynSet.add(fk);
    for (const ref of refs) {
      const sh = ref.sheet === undefined ? sheet : this.sheetByName(ref.sheet);
      if (!sh) continue;
      if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
        const pk = sh.id * SHEET_BASE + cellKey(ref.r1, ref.c1);
        rec.pts.push(pk);
        let set = this.pointDeps.get(pk);
        if (!set) this.pointDeps.set(pk, (set = new Set()));
        set.add(fk);
      } else {
        const rd: RangeDep = { f: fk, sheet: sh.id, r1: ref.r1, c1: ref.c1, r2: ref.r2, c2: ref.c2 };
        rec.rngs.push(rd);
        const b1 = ref.r1 >> 6;
        const b2 = ref.r2 >> 6;
        if (b2 - b1 > 64) {
          let set = this.tallRanges.get(sh.id);
          if (!set) this.tallRanges.set(sh.id, (set = new Set()));
          set.add(rd);
        } else
          for (let b = b1; b <= b2; b++) {
            const bk = sh.id * 65536 + b;
            let set = this.rangeBuckets.get(bk);
            if (!set) this.rangeBuckets.set(bk, (set = new Set()));
            set.add(rd);
          }
      }
    }
  }

  private unregister(fk: number): void {
    const rec = this.deps.get(fk);
    if (!rec) return;
    this.deps.delete(fk);
    this.volatileSet.delete(fk);
    this.dynSet.delete(fk);
    for (const pk of rec.pts) {
      const set = this.pointDeps.get(pk);
      if (set) {
        set.delete(fk);
        if (!set.size) this.pointDeps.delete(pk);
      }
    }
    for (const rd of rec.rngs) {
      const b1 = rd.r1 >> 6;
      const b2 = rd.r2 >> 6;
      if (b2 - b1 > 64) this.tallRanges.get(rd.sheet)?.delete(rd);
      else
        for (let b = b1; b <= b2; b++) {
          const bk = rd.sheet * 65536 + b;
          const set = this.rangeBuckets.get(bk);
          if (set) {
            set.delete(rd);
            if (!set.size) this.rangeBuckets.delete(bk);
          }
        }
    }
  }

  // ---------- tables ----------
  private hasTables(): boolean {
    return this.sheets.some((s) => s.tables.length > 0);
  }
  tableNode(ref: SRef, sheet: { id: number }, r: number, c: number): Node | null {
    const hit = findTable(this, ref.table, sheet, r, c);
    if (!hit) return null;
    const x = tableRect(hit.table, ref, hit.sheet.id === sheet.id, r);
    if (x === 'ref') return { k: 'err', v: E.REF };
    if (x === 'value') return { k: 'err', v: E.VALUE };
    const part = (row: number, col: number) => ({ r: row, c: col, absR: true, absC: true });
    const name = hit.sheet.name;
    return x.r1 === x.r2 && x.c1 === x.c2 ? { k: 'ref', sheet: name, a: part(x.r1, x.c1) } : { k: 'range', sheet: name, a: part(x.r1, x.c1), b: part(x.r2, x.c2) };
  }
  /** Replace table references in a parsed formula with the cells they stand for. */
  bindTables(n: Node, sheet: Sheet, r: number, c: number): Node {
    const walk = (x: Node): Node => {
      switch (x.k) {
        case 'sref':
          return this.tableNode(x.ref, sheet, r, c) ?? { k: 'err', v: E.REF };
        case 'name':
          return this.hasTables() && !this.getName(x.name, sheet) ? this.tableNode({ table: x.name, items: [] }, sheet, r, c) ?? x : x;
        case 'un':
        case 'pct':
          return { ...x, x: walk(x.x) };
        case 'bin': {
          // long chains lean left: rebuild them without recursion
          const spine: Extract<Node, { k: 'bin' }>[] = [];
          let cur: Node = x;
          while (cur.k === 'bin') {
            spine.push(cur);
            cur = cur.l;
          }
          let out = walk(cur);
          for (let i = spine.length - 1; i >= 0; i--) out = { ...spine[i], l: out, r: walk(spine[i].r) };
          return out;
        }
        case 'call':
          return { ...x, args: x.args.map(walk) };
        default:
          return x;
      }
    };
    return walk(n);
  }

  /** A table's column is called what its header cell says: when a header changes, so do the formulas that use it. */
  private syncTables(): void {
    let changed = false;
    for (const s of this.sheets)
      for (const t of s.tables) {
        if (!t.header) continue;
        for (let i = 0; i < t.columns.length; i++) {
          // as in Excel, a header is always text, never empty, and different from the others
          const ck = cellKey(t.rect.r1, t.rect.c1 + i);
          const head = s.cells.get(ck);
          const from = (s.tables.find((x) => x.name === t.name) ?? t).columns[i].name;
          const v = head?.f === undefined ? head?.v : undefined;
          let to = v === null || v === undefined || v instanceof FErr ? '' : typeof v === 'boolean' ? String(v).toUpperCase() : String(v);
          const now = (s.tables.find((x) => x.name === t.name) ?? t).columns;
          const taken = (n: string) => now.some((c, j) => j !== i && c.name.toLowerCase() === n.toLowerCase());
          if (!to) to = from;
          else if (to !== from && taken(to)) {
            let n = 2;
            while (taken(to + n)) n++;
            to += n;
          }
          if (head?.v !== to || head.f !== undefined) {
            if (head?.f !== undefined) this.unregister(s.id * SHEET_BASE + ck);
            s.cells.set(ck, { v: to, s: head?.s });
            this.pending.push(s.id * SHEET_BASE + ck);
          }
          if (to === from) continue;
          const live = s.tables.find((x) => x.name === t.name)!;
          s.tables = s.tables.map((x) => (x === live ? { ...x, columns: x.columns.map((c, j) => (j === i ? { ...c, name: to } : c)) } : x));
          const named = (n: string) => n.toLowerCase() === t.name.toLowerCase();
          for (const s2 of this.sheets) {
            for (const [k, cell] of s2.cells) {
              if (!cell.f?.includes('[')) continue;
              const inside = s2 === s && keyRow(k) >= t.rect.r1 && keyRow(k) <= t.rect.r2 && keyCol(k) >= t.rect.c1 && keyCol(k) <= t.rect.c2;
              const f = renameColumn(cell.f, (n) => (n ? named(n) : inside), from, to);
              if (f !== cell.f) s2.cells.set(k, { ...cell, f, ast: undefined });
            }
            editKeptFormulas(s2, (f) => renameColumn(f, named, from, to));
          }
          for (const [k, d] of this.names) {
            const refers = renameColumn(d.refers, named, from, to);
            if (refers !== d.refers) this.names.set(k, { ...d, refers });
          }
          changed = true;
        }
      }
    if (!changed) return;
    this.nameAstCache.clear();
    this.rebuildDeps();
    this.fullRecalcPending = true;
  }

  rebuildDeps(): void {
    this.deps.clear();
    this.pointDeps.clear();
    this.rangeBuckets.clear();
    this.tallRanges.clear();
    this.volatileSet.clear();
    this.dynSet.clear();
    for (const s of this.sheets)
      for (const [ck, cell] of s.cells) {
        if (cell.f === undefined) continue;
        if (this.names.size || this.hasTables() || cell.f.includes('[')) cell.ast = undefined; // names may resolve differently now
        this.register(s, s.id * SHEET_BASE + ck, cell);
      }
  }

  private dependentsOf(fk: number, out: (d: number) => void): void {
    const pts = this.pointDeps.get(fk);
    if (pts) for (const d of pts) out(d);
    const sid = Math.floor(fk / SHEET_BASE);
    const ck = fk % SHEET_BASE;
    const r = keyRow(ck);
    const c = keyCol(ck);
    const b = this.rangeBuckets.get(sid * 65536 + (r >> 6));
    if (b)
      for (const rd of b) if (r >= rd.r1 && r <= rd.r2 && c >= rd.c1 && c <= rd.c2) out(rd.f);
    const t = this.tallRanges.get(sid);
    if (t) for (const rd of t) if (r >= rd.r1 && r <= rd.r2 && c >= rd.c1 && c <= rd.c2) out(rd.f);
  }

  // ---------- recalculation ----------
  private boundsStale = new Set<Sheet>();
  private flush(): void {
    if (this.tx) return;
    if (this.boundsStale.size) {
      for (const sh of this.boundsStale) sh.recomputeBounds();
      this.boundsStale.clear();
    }
    if ((this.pending.length || this.fullRecalcPending) && this.hasTables()) this.syncTables();
    if (this.fullRecalcPending) {
      this.fullRecalcPending = false;
      this.pending = [];
      this.recalcAll();
      return;
    }
    if (!this.pending.length && !this.volatileSet.size) return;
    const changed = this.pending;
    this.pending = [];
    if (this.autoCalc) this.recalc(changed);
    else for (const k of changed) this.evalFormulaCell(k, false); // manual mode still works out what was just typed
  }

  /** Recalculate everything (after open, structural changes, or manual F9). */
  recalcAll(): void {
    const dirty = new Set<number>();
    this.spills.clear();
    for (const s of this.sheets) {
      let dropped = false;
      for (const [ck, cell] of s.cells) {
        if (cell.f !== undefined) dirty.add(s.id * SHEET_BASE + ck);
        else if (cell.sp !== undefined) {
          if (cell.s) s.cells.set(ck, { v: null, s: cell.s });
          else s.cells.delete(ck);
          dropped = true;
        }
      }
      if (dropped) s.recomputeBounds();
    }
    this.evalDirty(dirty);
    this.settle();
    this.dataVersion++;
  }

  recalc(changed: number[]): void {
    const dirty = new Set<number>();
    const queue: number[] = [];
    const add = (k: number) => {
      if (dirty.has(k)) return;
      dirty.add(k);
      queue.push(k);
    };
    for (const k of changed) {
      const sheet = this.sheetsById.get(Math.floor(k / SHEET_BASE));
      const cell = sheet?.cells.get(k % SHEET_BASE);
      if (cell && cell.f !== undefined) add(k);
      else queue.push(k);
    }
    for (const k of this.volatileSet) add(k);
    let among: Set<number> | null = null;
    for (const [fk, sp] of this.spills) {
      const sid = Math.floor(fk / SHEET_BASE);
      const ck = fk % SHEET_BASE;
      if (this.sheetsById.get(sid)?.cells.get(ck)?.f === undefined) {
        this.clearSpill(fk); // the formula is gone, so its results go too
        continue;
      }
      const r = keyRow(ck);
      const c = keyCol(ck);
      if (sp.rows * sp.cols < changed.length) {
        // many changes: look at the cells of this result instead
        among ??= new Set(changed);
        hit: for (let i = 0; i < sp.rows; i++)
          for (let j = 0; j < sp.cols; j++)
            if (among.has(fk + i * (cellKey(1, 0) - cellKey(0, 0)) + j)) {
              add(fk);
              break hit;
            }
        continue;
      }
      for (const k of changed) {
        if (Math.floor(k / SHEET_BASE) !== sid) continue;
        const dr = keyRow(k % SHEET_BASE) - r;
        const dc = keyCol(k % SHEET_BASE) - c;
        if (dr >= 0 && dc >= 0 && dr < sp.rows && dc < sp.cols) {
          add(fk); // something was typed over (or cleared from) the spill area
          break;
        }
      }
    }
    for (let qi = 0; qi < queue.length; qi++) this.dependentsOf(queue[qi], add);
    this.evalDirty(dirty);
    this.settle();
  }

  /** Update formulas that read spilled cells or INDIRECT/OFFSET targets, which only become known while calculating. */
  private settle(): void {
    for (let pass = 0; pass < 50; pass++) {
      const changed = this.spillChanged;
      this.spillChanged = [];
      if (pass < 10)
        for (const fk of this.dynSet) {
          const cell = this.sheetsById.get(Math.floor(fk / SHEET_BASE))?.cells.get(fk % SHEET_BASE);
          const before = cell?.v;
          if (before === E.CIRC) continue;
          this.evalFormulaCell(fk, false);
          if (cell && cell.v !== before) changed.push(fk);
        }
      if (!changed.length && !this.spillChanged.length) return;
      for (const k of this.spillChanged.splice(0)) changed.push(k);
      const dirty = new Set<number>();
      const queue = changed;
      const add = (k: number) => {
        if (dirty.has(k)) return;
        dirty.add(k);
        queue.push(k);
      };
      for (let qi = 0; qi < queue.length; qi++) this.dependentsOf(queue[qi], add);
      this.evalDirty(dirty);
    }
    this.spillChanged = [];
  }

  spillSize(sheet: SheetLike, r: number, c: number): { rows: number; cols: number } | undefined {
    const sp = this.spills.get(sheet.id * SHEET_BASE + cellKey(r, c));
    return sp?.ok ? sp : undefined;
  }

  /** The array formula whose results cover this cell, if the cell is one of them. */
  spillAnchor(sheet: Sheet, r: number, c: number): { r: number; c: number } | undefined {
    const sp = sheet.get(r, c)?.sp;
    return sp === undefined ? undefined : { r: keyRow(sp), c: keyCol(sp) };
  }

  private clearSpill(fk: number, keep?: { rows: number; cols: number }): void {
    const old = this.spills.get(fk);
    this.spills.delete(fk);
    const sheet = this.sheetsById.get(Math.floor(fk / SHEET_BASE));
    if (!old?.ok || !sheet) return;
    const ck = fk % SHEET_BASE;
    let dropped = false;
    for (let i = 0; i < old.rows; i++)
      for (let j = 0; j < old.cols; j++) {
        if (keep && i < keep.rows && j < keep.cols) continue;
        const k = ck + i * MAX_COLS + j;
        const cell = sheet.cells.get(k);
        if (!cell || cell.sp !== ck) continue;
        if (cell.s) sheet.cells.set(k, { v: null, s: cell.s });
        else sheet.cells.delete(k);
        this.spillChanged.push(sheet.id * SHEET_BASE + k);
        dropped = true;
      }
    if (dropped) sheet.recomputeBounds();
  }

  private readsArea(fk: number, sheet: number, a: Rect): boolean {
    const rec = this.deps.get(fk);
    if (!rec) return false;
    const base = sheet * SHEET_BASE;
    return (
      rec.pts.some((p) => Math.floor(p / SHEET_BASE) === sheet && keyRow(p - base) >= a.r1 && keyRow(p - base) <= a.r2 && keyCol(p - base) >= a.c1 && keyCol(p - base) <= a.c2) ||
      rec.rngs.some((d) => d.sheet === sheet && d.r1 <= a.r2 && d.r2 >= a.r1 && d.c1 <= a.c2 && d.c2 >= a.c1)
    );
  }

  /** Store a formula result; arrays fill the cells below and to the right, or give #SPILL! when something is in the way. */
  private storeResult(sheet: Sheet, fk: number, cell: Cell, res: Value | ArrVal): void {
    if (res === null || typeof res !== 'object' || res instanceof FErr) {
      if (this.spills.has(fk)) this.clearSpill(fk);
      cell.v = res;
      return;
    }
    const ck = fk % SHEET_BASE;
    const r = keyRow(ck);
    const c = keyCol(ck);
    const rows = res.rows.length;
    const cols = res.rows[0].length;
    let ok = r + rows <= MAX_ROWS && c + cols <= MAX_COLS && !sheet.merges.some((m) => m.r1 < r + rows && m.r2 >= r && m.c1 < c + cols && m.c2 >= c);
    for (let i = 0; ok && i < rows; i++)
      for (let j = 0; ok && j < cols; j++) {
        if (!i && !j) continue;
        const x = sheet.cells.get(ck + i * MAX_COLS + j);
        if (x && x.sp !== ck && (x.v !== null || x.f !== undefined)) ok = false;
      }
    this.clearSpill(fk, ok ? { rows, cols } : undefined);
    this.spills.set(fk, { rows, cols, ok });
    if (ok && this.readsArea(fk, sheet.id, { r1: r, c1: c, r2: r + rows - 1, c2: c + cols - 1 })) {
      // the result would land on its own input and change it again and again
      this.clearSpill(fk);
      cell.v = E.CIRC;
      return;
    }
    if (!ok) {
      cell.v = E.SPILL;
      return;
    }
    cell.v = res.rows[0][0];
    let any = false;
    for (let i = 0; i < rows; i++)
      for (let j = 0; j < cols; j++) {
        if (!i && !j) continue;
        const k = ck + i * MAX_COLS + j;
        const old = sheet.cells.get(k);
        const v = res.rows[i][j];
        if (old && old.sp === ck && old.v === v) continue;
        sheet.cells.set(k, { v, s: old?.s, sp: ck });
        this.spillChanged.push(sheet.id * SHEET_BASE + k);
        any = true;
      }
    if (any) this.spillChanged.push(fk); // A1# reads the whole area
    if (r + rows - 1 > sheet.maxRow) sheet.maxRow = r + rows - 1;
    if (c + cols - 1 > sheet.maxCol) sheet.maxCol = c + cols - 1;
  }

  private evalDirty(dirty: Set<number>): void {
    if (!dirty.size) return;
    let dirtyList: number[] | null = null;
    const precsOf = (fk: number): number[] => {
      const rec = this.deps.get(fk);
      if (!rec) return [];
      const out: number[] = [];
      for (const p of rec.pts) if (dirty.has(p)) out.push(p);
      for (const rd of rec.rngs) {
        const area = (rd.r2 - rd.r1 + 1) * (rd.c2 - rd.c1 + 1);
        if (area <= 2048) {
          const base = rd.sheet * SHEET_BASE;
          for (let r = rd.r1; r <= rd.r2; r++) for (let c = rd.c1; c <= rd.c2; c++) {
            const k = base + cellKey(r, c);
            if (dirty.has(k)) out.push(k);
          }
        } else {
          if (!dirtyList) dirtyList = Array.from(dirty);
          for (const k of dirtyList) {
            if (Math.floor(k / SHEET_BASE) !== rd.sheet) continue;
            const ck = k % SHEET_BASE;
            const r = keyRow(ck);
            const c = keyCol(ck);
            if (r >= rd.r1 && r <= rd.r2 && c >= rd.c1 && c <= rd.c2) out.push(k);
          }
        }
      }
      return out;
    };
    // Tarjan's algorithm: groups of cells that depend on each other come out after everything they need
    const order = new Map<number, number>();
    const low = new Map<number, number>();
    const open = new Set<number>(); // not in a finished group yet
    interface Frame { k: number; ps: number[]; i: number }
    const enter = (k: number): Frame => {
      order.set(k, order.size);
      low.set(k, order.size - 1);
      open.add(k);
      waiting.push(k);
      return { k, ps: precsOf(k), i: 0 };
    };
    const waiting: number[] = [];
    for (const root of dirty) {
      if (order.has(root)) continue;
      const stack: Frame[] = [enter(root)];
      while (stack.length) {
        const f = stack[stack.length - 1];
        if (f.i < f.ps.length) {
          const p = f.ps[f.i++];
          if (!order.has(p)) stack.push(enter(p));
          else if (open.has(p)) low.set(f.k, Math.min(low.get(f.k)!, order.get(p)!));
          continue;
        }
        stack.pop();
        const up = stack[stack.length - 1];
        if (up) low.set(up.k, Math.min(low.get(up.k)!, low.get(f.k)!));
        if (low.get(f.k) !== order.get(f.k)) continue;
        const group = waiting.splice(waiting.lastIndexOf(f.k));
        for (const k of group) open.delete(k);
        const circ = group.length > 1 || f.ps.includes(f.k);
        for (const k of group) this.evalFormulaCell(k, circ);
      }
    }
  }

  private evalFormulaCell(fk: number, isCirc: boolean): void {
    const sheet = this.sheetsById.get(Math.floor(fk / SHEET_BASE));
    if (!sheet) return;
    const ck = fk % SHEET_BASE;
    const cell = sheet.cells.get(ck);
    if (!cell || cell.f === undefined) return;
    if (isCirc) {
      this.storeResult(sheet, fk, cell, E.CIRC);
      return;
    }
    if (cell.ast === undefined) {
      try {
        cell.ast = this.bindTables(parseFormula(cell.f), sheet, keyRow(ck), keyCol(ck));
      } catch {
        cell.ast = null;
      }
    }
    if (!cell.ast) {
      this.storeResult(sheet, fk, cell, cell.last ?? E.NAME);
      return;
    }
    const ctx: Ctx = { wb: this, sheet, row: keyRow(ck), col: keyCol(ck) };
    try {
      const res = evaluateArray(cell.ast, ctx);
      // another workbook cannot be read: keep showing what the file said, as Excel does
      this.storeResult(sheet, fk, cell, cell.last !== undefined && (res === E.REF || res === E.NAME) ? cell.last : res);
    } catch {
      this.storeResult(sheet, fk, cell, E.VALUE);
    }
  }

  /** Mark that the whole workbook must be recalculated at the end of the current transaction. */
  requestFullRecalc(): void {
    this.fullRecalcPending = true;
    if (!this.tx) this.flush();
  }

  // ---------- helpers ----------
  allFormulaCells(): number {
    let n = 0;
    for (const s of this.sheets) for (const c of s.cells.values()) if (c.f !== undefined) n++;
    return n;
  }
}

function union(a: Rect, b: Rect): Rect {
  return { r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) };
}

export { MAX_COLS, MAX_ROWS, FErr };
