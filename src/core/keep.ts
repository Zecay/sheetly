// Things in .xlsx files that Sheetly has no editor for: kept with the sheet, moved along with rows and columns,
// and written back. Everything in here is plain data that is replaced, never changed in place, so undo can share it.
import { MAX_COLS, MAX_ROWS, Rect, parseRect, rectText } from './addr';
import type { Chart, Sheet, Workbook } from './model';
import { SRef, rewriteSRefs, srefText } from './parser';
import { XNode, esc, escText } from './xml';

// ---------------- what is kept ----------------

export interface TableColumn {
  name: string;
  attrs: Record<string, string>; // totalsRowFunction, totalsRowLabel
  calc?: string; // formula of a calculated column
  total?: string; // formula of a custom total
}
export interface Table {
  name: string;
  rect: Rect; // with the header and total rows
  header: boolean;
  totals: boolean;
  columns: TableColumn[];
  filter?: string; // criteria inside <autoFilter>; undefined = no filter buttons
  style?: Record<string, string>;
}

export interface KeptPart {
  id: string;
  type: string; // last part of the relationship type: image, hyperlink, chart
  target?: string; // external address
  media?: string; // name in WorkbookKeep.media
  chart?: string; // chart xml
}
export interface Anchor {
  c: number;
  dc: number; // EMU
  r: number;
  dr: number;
}
export interface Drawing {
  what: 'picture' | 'shape' | 'chart';
  from?: Anchor;
  to?: Anchor;
  raw: string;
  parts: KeptPart[];
}

export interface RowKeep {
  l?: number; // outline level
  c?: 1; // the group next to it is collapsed
  s?: number; // style of the empty cells
}
export interface ColKeep extends RowKeep {
  c1: number;
  c2: number;
  w?: number; // width and hidden: only for spans too wide to store column by column
  hidden?: 1;
}

export interface SheetKeep {
  rows?: Record<number, RowKeep>;
  cols?: ColKeep[];
  props?: string; // children of <sheetPr>
  format?: string; // attributes of <sheetFormatPr>
  view?: string; // attributes of <sheetView>
  protection?: string;
  protectedRanges?: { rects: Rect[]; attrs: string }[];
  options?: string; // <printOptions>
  margins?: string;
  setup?: string;
  headerFooter?: string;
  rowBreaks?: [number, string][]; // first row of the new page, other attributes
  colBreaks?: [number, string][];
  drawings?: Drawing[];
  sparklines?: string; // <ext> block
}

export interface WorkbookKeep {
  theme?: string;
  font?: { name: string; size: number }; // the file's standard font, when it is not Calibri 11
  links?: { xml: string; rels: string }[]; // other workbooks that formulas point at
  docs?: { path: string; type: string; content: string; xml: string }[]; // author, title, custom properties
  protection?: string;
  calc?: string; // attributes of <calcPr>
  media: Record<string, Uint8Array>;
  losses: string[]; // what the opened file had that cannot be kept
}

// ---------------- xml text ----------------

/** Write a parsed node back. Only for parts in one namespace: prefixed attributes are dropped, except r:id when asked. */
export function toXml(n: XNode, drop: string[] = []): string {
  let out = '<' + n.tag;
  for (const [k, v] of Object.entries(n.attrs)) if ((!k.includes(':') || k === 'xml:space') && k !== 'xmlns' && !drop.includes(k)) out += ` ${k}="${esc(v)}"`;
  if (!n.children.length && n.text === '') return out + '/>';
  return out + '>' + (n.children.length ? n.children.map((c) => toXml(c, drop)).join('') : escText(n.text)) + `</${n.tag}>`;
}
export function attrText(attrs: Record<string, string>, drop: string[] = []): string {
  return Object.entries(attrs).map(([k, v]) => (k.includes(':') || k === 'xmlns' || drop.includes(k) ? '' : ` ${k}="${esc(v)}"`)).join('');
}

/** The direct children of the first element, as they are written in the source, and that element's opening tag. */
export function rawChildren(src: string): { open: string; list: { tag: string; raw: string }[] } {
  const list: { tag: string; raw: string }[] = [];
  let open = '';
  let depth = 0;
  let from = 0;
  let tag = '';
  for (let i = src.indexOf('<'); i >= 0; i = src.indexOf('<', i)) {
    const skip = src.startsWith('<!--', i) ? '-->' : src.startsWith('<![CDATA[', i) ? ']]>' : src[i + 1] === '?' || src[i + 1] === '!' ? '>' : '';
    if (skip) {
      const e = src.indexOf(skip, i);
      if (e < 0) break;
      i = e + skip.length;
      continue;
    }
    let j = i + 1;
    let q = '';
    for (; j < src.length; j++) {
      const ch = src[j];
      if (q) q = ch === q ? '' : q;
      else if (ch === '"' || ch === "'") q = ch;
      else if (ch === '>') break;
    }
    const close = src[i + 1] === '/';
    const self = src[j - 1] === '/';
    if (!close && depth === 0) open = src.slice(i, j + 1);
    if (!close && depth === 1) {
      from = i;
      tag = /^<(?:[^\s/>:]+:)?([^\s/>]+)/.exec(src.slice(i, i + 200))?.[1] ?? '';
    }
    if (close) depth--;
    else if (!self) depth++;
    if (depth === 1 && (close || self)) list.push({ tag, raw: src.slice(from, j + 1) });
    if (depth <= 0) break;
    i = j + 1;
  }
  return { open, list };
}

/** Declare the namespace prefixes a fragment borrows from the element it was taken out of. */
export function withNamespaces(raw: string, ...opens: string[]): string {
  const used = new Set<string>();
  for (const m of raw.matchAll(/<\/?([\w.-]+):|\s([\w.-]+):[\w.-]+\s*=/g)) used.add(m[1] ?? m[2]);
  for (const m of raw.matchAll(/\bRequires\s*=\s*["']([^"']*)/g)) for (const p of m[1].split(/\s+/)) if (p) used.add(p);
  let add = '';
  for (const p of used) {
    if (p === 'xmlns' || p === 'xml' || new RegExp(`\\sxmlns:${p}\\s*=`).test(raw)) continue;
    for (const o of opens) {
      const m = new RegExp(`\\sxmlns:${p}\\s*=\\s*("[^"]*"|'[^']*')`).exec(o);
      if (!m) continue;
      add += ` xmlns:${p}=${m[1]}`;
      break;
    }
  }
  return add ? raw.replace(/^<[^\s/>]+/, (t) => t + add) : raw;
}

const unescapeXml = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
/** Change the text of every <x:f> formula in a fragment. */
export { editFormulas as editChartXml };
function editFormulas(raw: string, edit: (f: string) => string): string {
  return raw.replace(/(<(?:[\w.-]+:)?f>)([^<]*)(<\/(?:[\w.-]+:)?f>)/g, (_m, a: string, f: string, b: string) => a + escText(edit(unescapeXml(f))) + b);
}

// ---------------- charts ----------------

/** Everything Sheetly can change in a chart, except its place and size. */
export function chartState(c: Chart): string {
  return JSON.stringify([c.type, c.grouping ?? null, c.title ?? null, c.legend, c.series]);
}
/** The chart's own xml from the file, as long as the chart is still what that xml says. */
export function chartRaw(c: Chart): string | undefined {
  return c.raw !== undefined && c.rawState === chartState(c) ? c.raw : undefined;
}
/** Chart xml that can stand on its own, or undefined when it needs other parts of the file. */
export function standaloneChart(xml: string): string | undefined {
  const out = xml
    .replace(/^\uFEFF/, '')
    .replace(/<(c:)?externalData\b[^>]*?(?:\/>|>[\s\S]*?<\/\1externalData>)/g, '')
    .replace(/<(c:)?userShapes\b[^>]*?(?:\/>|>[\s\S]*?<\/\1userShapes>)/g, '')
    .replace(/<(c:)?printSettings\b[^>]*?(?:\/>|>[\s\S]*?<\/\1printSettings>)/g, '');
  return /\sr:(?:embed|link|id|pict)\s*=/.test(out) ? undefined : out;
}

/** Run a change that moves chart references, and make the same change in the charts' own xml. */
export function editingCharts(wb: Workbook, edit: (home: Sheet) => (f: string) => string, change: () => void): void {
  const clean: [Sheet, Chart][] = [];
  for (const s of wb.sheets) for (const c of s.charts) if (chartRaw(c) !== undefined) clean.push([s, c]);
  change();
  for (const [s, c] of clean) {
    c.raw = editFormulas(c.raw!, edit(s));
    c.rawState = chartState(c);
  }
}

// ---------------- edits ----------------

/** Apply a formula edit to everything kept on a sheet. */
export function editKeptFormulas(s: Sheet, edit: (f: string) => string): void {
  if (s.tables.length)
    s.tables = s.tables.map((t) => ({ ...t, columns: t.columns.map((c) => ({ ...c, calc: c.calc === undefined ? undefined : edit(c.calc), total: c.total === undefined ? undefined : edit(c.total) })) }));
  const k = s.keep;
  const next: SheetKeep = { ...k };
  if (k.sparklines) next.sparklines = editFormulas(k.sparklines, edit);
  if (k.drawings)
    next.drawings = k.drawings.map((d) => ({
      ...d,
      raw: d.raw.replace(/(\stextlink=")([^"]*)"/g, (_m, a: string, f: string) => `${a}${esc(edit(unescapeXml(f)))}"`),
      parts: d.parts.map((p) => (p.chart ? { ...p, chart: editFormulas(p.chart, edit) } : p)),
    }));
  s.keep = next;
}

/** Change where sparklines sit; null removes them. */
export function moveSparklines(raw: string, move: (r: Rect) => Rect | null): string | undefined {
  const out = raw
    .replace(/<(x14:)?sparkline>[\s\S]*?<\/\1sparkline>/g, (one) => {
      let gone = false;
      const next = one.replace(/(<(?:[\w.-]+:)?sqref>)([^<]*)(<)/, (m, a: string, ref: string, b: string) => {
        const r = parseRect(ref.trim());
        const to = r && move(r);
        if (r && !to) gone = true;
        return to ? a + rectText(to) + b : m;
      });
      return gone ? '' : next;
    })
    .replace(/<(x14:)?sparklineGroup\b[^>]*>(?:(?!<\/\1sparklineGroup>)[\s\S])*<\/\1sparklineGroup>/g, (g) => (/<(?:x14:)?sparkline>/.test(g) ? g : ''));
  return /<(?:x14:)?sparkline>/.test(out) ? out : undefined;
}

/** Move what is kept on a sheet when rows or columns are inserted (delta > 0) or deleted. */
export function shiftKept(
  s: Sheet,
  axis: 'row' | 'col',
  at: number,
  delta: number,
  mapPoint: (i: number) => number | null,
  mapRect: (r: Rect) => Rect | null,
): void {
  const max = axis === 'row' ? MAX_ROWS : MAX_COLS;
  const k: SheetKeep = { ...s.keep };
  if (axis === 'row' && k.rows) {
    const rows: Record<number, RowKeep> = {};
    for (const [i, v] of Object.entries(k.rows)) {
      const n = mapPoint(+i);
      if (n !== null && n < max) rows[n] = v;
    }
    k.rows = rows;
  }
  if (axis === 'col' && k.cols)
    k.cols = k.cols.flatMap((c) => {
      const r = mapRect({ r1: 0, r2: 0, c1: c.c1, c2: c.c2 });
      return r ? [{ ...c, c1: r.c1, c2: r.c2 }] : [];
    });
  const br = axis === 'row' ? 'rowBreaks' : 'colBreaks';
  k[br] = k[br]?.flatMap(([i, a]) => {
    const n = mapPoint(i);
    return n === null || n >= max || n < 1 ? [] : [[n, a] as [number, string]];
  });
  k.protectedRanges = k.protectedRanges?.map((p) => ({ ...p, rects: p.rects.map(mapRect).filter((r): r is Rect => !!r) })).filter((p) => p.rects.length);
  if (k.sparklines) k.sparklines = moveSparklines(k.sparklines, mapRect);
  k.drawings = k.drawings?.map((d) => {
    const mv = (a: Anchor | undefined): Anchor | undefined => {
      if (!a) return a;
      const n = mapPoint(axis === 'row' ? a.r : a.c);
      const i = Math.min(n ?? at, max - 1);
      return axis === 'row' ? { ...a, r: i, dr: n === null ? 0 : a.dr } : { ...a, c: i, dc: n === null ? 0 : a.dc };
    };
    return { ...d, from: mv(d.from), to: mv(d.to) };
  });
  s.keep = k;
  s.tables = s.tables.flatMap((t) => shiftTable(s, t, axis, at, delta, mapPoint, mapRect));
}

function shiftTable(s: Sheet, t: Table, axis: 'row' | 'col', at: number, delta: number, mapPoint: (i: number) => number | null, mapRect: (r: Rect) => Rect | null): Table[] {
  const rect = mapRect(t.rect);
  if (!rect) return [];
  if (axis === 'row') {
    const header = t.header && mapPoint(t.rect.r1) !== null;
    const totals = t.totals && mapPoint(t.rect.r2) !== null;
    // a table needs at least one row of data
    const need = 1 + (header ? 1 : 0) + (totals ? 1 : 0);
    if (rect.r2 - rect.r1 + 1 < need) {
      if (totals || rect.r1 + need > MAX_ROWS) return [];
      rect.r2 = rect.r1 + need - 1;
    }
    return [{ ...t, rect, header, totals, filter: header ? t.filter : undefined }];
  }
  let columns = t.columns;
  if (delta < 0) columns = columns.filter((_c, i) => mapPoint(t.rect.c1 + i) !== null);
  else if (at > t.rect.c1 && at <= t.rect.c2) {
    const names = new Set(columns.map((c) => c.name.toLowerCase()));
    const added: TableColumn[] = [];
    for (let i = 1; added.length < delta; i++) {
      const name = 'Column' + i;
      if (!names.has(name.toLowerCase())) added.push({ name, attrs: {} });
    }
    const pos = at - t.rect.c1;
    columns = [...columns.slice(0, pos), ...added, ...columns.slice(pos)].slice(0, rect.c2 - rect.c1 + 1);
    if (t.header) added.forEach((c, i) => at + i <= rect.c2 && s.cells.set(rect.r1 * MAX_COLS + at + i, { v: c.name }));
  }
  if (columns === t.columns) return [{ ...t, rect }];
  return [{ ...t, rect, columns, filter: t.filter === undefined ? undefined : '' }];
}

// ---------------- tables ----------------

/** The table a reference names, or the one around the cell when it names none. */
export function findTable(wb: Workbook, name: string, sheet: { id: number }, r: number, c: number): { sheet: Sheet; table: Table } | null {
  const l = name.toLowerCase();
  for (const s of wb.sheets) {
    if (!name && s.id !== sheet.id) continue;
    for (const t of s.tables) if (name ? t.name.toLowerCase() === l : r >= t.rect.r1 && r <= t.rect.r2 && c >= t.rect.c1 && c <= t.rect.c2) return { sheet: s, table: t };
  }
  return null;
}

/** The cells of a table reference. "ref" when it points at something that is not there. */
export function tableRect(t: Table, ref: SRef, sameSheet: boolean, row: number): Rect | 'ref' | 'value' {
  const { rect } = t;
  const first = rect.r1 + (t.header ? 1 : 0);
  const last = rect.r2 - (t.totals ? 1 : 0);
  let r1 = Infinity;
  let r2 = -1;
  const add = (a: number, b: number) => {
    r1 = Math.min(r1, a);
    r2 = Math.max(r2, b);
  };
  for (const it of ref.items.length ? ref.items : ['#data']) {
    if (it === '#all') add(rect.r1, rect.r2);
    else if (it === '#data') add(first, last);
    else if (it === '#headers') t.header && add(rect.r1, rect.r1);
    else if (it === '#totals') t.totals && add(rect.r2, rect.r2);
    else if (sameSheet && row >= first && row <= last) add(row, row);
    else return 'value'; // "this row" from outside the table
  }
  if (r2 < 0) return 'ref';
  const col = (name: string) => t.columns.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  let a = 0;
  let b = t.columns.length - 1;
  if (ref.c1 !== undefined) {
    a = col(ref.c1);
    b = ref.c2 === undefined ? a : col(ref.c2);
    if (a < 0 || b < 0) return 'ref';
  }
  return { r1, r2, c1: rect.c1 + Math.min(a, b), c2: rect.c1 + Math.max(a, b) };
}

/** Formula text with table references spelled out for a file: full table names, and #REF! for what no longer exists. */
export function fileSRefs(wb: Workbook, f: string, sheet: { id: number }, r: number, c: number): string {
  if (!f.includes('[')) return f;
  return rewriteSRefs(f, (s, bare) => {
    if (bare) return null;
    const hit = findTable(wb, s.table, sheet, r, c);
    if (!hit || tableRect(hit.table, s, true, hit.table.rect.r1 + (hit.table.header ? 1 : 0)) === 'ref') return '#REF!';
    return srefText({ ...s, table: hit.table.name });
  });
}

/** Table references written as plain cells, for formats that have no tables. */
export function plainRefs(wb: Workbook, f: string, sheet: { id: number; name: string }, r: number, c: number): string {
  if (!wb.sheets.some((s) => s.tables.length)) return f;
  return rewriteSRefs(f, (s) => {
    if (!s.table && !f.includes('[')) return null;
    const hit = findTable(wb, s.table, sheet, r, c);
    if (!hit) return null;
    const x = tableRect(hit.table, s, hit.sheet.id === sheet.id, r);
    if (typeof x === 'string') return '#REF!';
    const name = hit.sheet.id === sheet.id ? '' : `'${hit.sheet.name.replace(/'/g, "''")}'!`;
    return name + rectText(x).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  });
}

/** Does this filter sit on a table, so that the table should hold it? */
export const filterOn = (rect: Rect, t: Table): boolean => t.header && rect.r1 === t.rect.r1 && rect.c1 === t.rect.c1 && rect.c2 === t.rect.c2;
const overlaps = (a: Rect, b: Rect) => a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1;

/** Rename a table's column inside a formula. */
export function renameColumn(f: string, isTable: (name: string) => boolean, from: string, to: string): string {
  if (!f.includes('[')) return f;
  const l = from.toLowerCase();
  return rewriteSRefs(f, (s, bare) => {
    if (bare || !isTable(s.table) || (s.c1?.toLowerCase() !== l && s.c2?.toLowerCase() !== l)) return null;
    return srefText({ ...s, c1: s.c1?.toLowerCase() === l ? to : s.c1, c2: s.c2?.toLowerCase() === l ? to : s.c2 });
  });
}

/** Point a formula at another table. */
export function renameTable(f: string, names: Map<string, string>): string {
  return rewriteSRefs(f, (s, bare) => {
    const to = names.get(s.table.toLowerCase());
    return to === undefined ? null : bare ? to : srefText({ ...s, table: to });
  });
}

// ---------------- warnings ----------------

export type SaveKind = 'xlsx' | 'sheetly' | 'csv' | 'tsv' | 'html' | 'ods' | 'xls';

/** What saving in this format would leave out, in words for the user. */
export function saveLosses(wb: Workbook, kind: SaveKind, active: Sheet): string[] {
  const out: string[] = [];
  const full = kind === 'xlsx' || kind === 'sheetly';
  if (!full) {
    const text = kind === 'csv' || kind === 'tsv';
    const sheets = text ? [active] : wb.sheets;
    const cells = (test: (c: { f?: string; s?: number }) => boolean) => sheets.some((s) => Array.from(s.cells.values()).some(test));
    if (text && wb.sheets.length > 1) out.push('Other sheets: only the active sheet is saved');
    if (kind !== 'ods' && cells((c) => c.f !== undefined)) out.push('Formulas: only their results are saved');
    if (kind === 'ods' && wb.keep.links && cells((c) => /\[\d+\]/.test(c.f ?? ''))) out.push('Formulas that read other workbooks: only their results are saved');
    if (text && (sheets.some((s) => s.merges.length > 0) || cells((c) => !!c.s && Object.keys(wb.styleOf(c.s)).some((k) => k !== 'fmt')))) out.push('Formatting, such as colors, fonts and borders');
    if (sheets.some((s) => s.charts.length || s.keep.drawings?.some((d) => d.what === 'chart'))) out.push('Charts');
    if (sheets.some((s) => s.keep.drawings?.some((d) => d.what !== 'chart'))) out.push('Pictures and shapes');
    if (sheets.some((s) => s.cf.length)) out.push('Conditional formatting');
    if (sheets.some((s) => s.comments.length)) out.push('Notes');
    if (sheets.some((s) => s.hyperlinks.length)) out.push('Links');
    if (sheets.some((s) => s.validations.length)) out.push('Data validation and dropdown lists');
    if (sheets.some((s) => s.tables.length)) out.push('Tables: the cells stay, but not as a table');
    if (sheets.some((s) => s.keep.sparklines)) out.push('Sparklines');
    if (sheets.some((s) => s.keep.protection) || wb.keep.protection) out.push('Sheet or workbook protection');
    if (!text && wb.sheets.some((s) => s.hidden)) out.push('Hidden sheets will be visible');
  } else if (kind === 'xlsx') {
    if (wb.sheets.some((s) => s.tables.some((t) => s.merges.some((m) => overlaps(m, t.rect))))) out.push('Merged cells inside a table: they will be separate cells');
    if (wb.sheets.some((s) => s.filter && s.tables.some((t) => overlaps(s.filter!.rect, t.rect) && !filterOn(s.filter!.rect, t)))) out.push('The filter that covers part of a table');
    if (wb.sheets.some((s) => s.charts.some((c) => c.raw !== undefined && chartRaw(c) === undefined))) out.push('Extra formatting of the charts you edited');
  }
  return [...out, ...wb.keep.losses];
}

/** What the workbook has that Sheetly keeps but does not show. */
export function unseen(wb: Workbook): string[] {
  const has = (f: (s: Sheet) => unknown) => wb.sheets.some(f);
  const out: string[] = [];
  if (has((s) => s.keep.drawings?.some((d) => d.what === 'picture'))) out.push('pictures');
  if (has((s) => s.keep.drawings?.some((d) => d.what === 'shape'))) out.push('shapes');
  if (has((s) => s.keep.drawings?.some((d) => d.what === 'chart'))) out.push('some charts');
  if (has((s) => s.keep.sparklines)) out.push('sparklines');
  return out;
}
