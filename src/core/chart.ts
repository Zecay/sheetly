// Charts: building series from a selected range, and reading the numbers a chart shows. No DOM here.
import { Rect, cellKey } from './addr';
import { Chart, ChartRef, ChartSeries, ChartType, Sheet, Workbook } from './model';
import { displayText } from './ops';

export const CHART_TYPES: { type: ChartType; name: string }[] = [
  { type: 'column', name: 'Column' },
  { type: 'bar', name: 'Bar' },
  { type: 'line', name: 'Line' },
  { type: 'area', name: 'Area' },
  { type: 'pie', name: 'Pie' },
  { type: 'doughnut', name: 'Doughnut' },
  { type: 'scatter', name: 'Scatter' },
];

/** Office-like series colors. */
export const CHART_COLORS = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e', '#636363', '#997300', '#255e91', '#43682b'];

const MAX_POINTS = 4000;
const MAX_SERIES = 64;

const isNum = (wb: Workbook, sheet: Sheet, r: number, c: number) => typeof sheet.cells.get(cellKey(r, c))?.v === 'number';
const isFilled = (sheet: Sheet, r: number, c: number) => {
  const v = sheet.cells.get(cellKey(r, c))?.v;
  return v !== null && v !== undefined && v !== '';
};

/**
 * Series for a block of cells, the way Excel guesses them: a top row of labels becomes series names,
 * a left column of labels becomes categories, and series run down the columns unless there are more
 * columns than rows.
 */
export function seriesFromRange(wb: Workbook, sheet: Sheet, rect: Rect, byRows?: boolean): ChartSeries[] {
  const { r1, c1, r2, c2 } = rect;
  // header row: a filled row whose cells (after the first column) are not numbers
  let headerRow = false;
  if (r2 > r1) {
    let text = 0;
    let nums = 0;
    for (let c = c1; c <= c2; c++) {
      if (!isFilled(sheet, r1, c)) continue;
      if (isNum(wb, sheet, r1, c)) nums++;
      else text++;
    }
    headerRow = text > 0 && nums === 0;
    if (!headerRow && !isFilled(sheet, r1, c1) && nums > 0 && c2 > c1) headerRow = false;
  }
  // label column: the first column has text below the header
  let labelCol = false;
  if (c2 > c1) {
    let text = 0;
    let nums = 0;
    for (let r = r1 + (headerRow ? 1 : 0); r <= r2; r++) {
      if (!isFilled(sheet, r, c1)) continue;
      if (isNum(wb, sheet, r, c1)) nums++;
      else text++;
    }
    labelCol = text > 0 && text >= nums;
    // a blank top-left corner over a header row also marks a label column (Excel's rule)
    if (!labelCol && headerRow && !isFilled(sheet, r1, c1)) labelCol = true;
  }
  const dr1 = r1 + (headerRow ? 1 : 0);
  const dc1 = c1 + (labelCol ? 1 : 0);
  if (dr1 > r2 || dc1 > c2) return [];
  const rows = byRows ?? c2 - dc1 > r2 - dr1;
  const ref = (rr: Rect): ChartRef => ({ sheet: sheet.id, rect: rr });
  const out: ChartSeries[] = [];
  if (!rows) {
    for (let c = dc1; c <= c2 && out.length < MAX_SERIES; c++) {
      const s: ChartSeries = { val: ref({ r1: dr1, c1: c, r2: r2, c2: c }) };
      if (headerRow) s.name = ref({ r1, c1: c, r2: r1, c2: c });
      if (labelCol) s.cat = ref({ r1: dr1, c1, r2, c2: c1 });
      out.push(s);
    }
  } else {
    for (let r = dr1; r <= r2 && out.length < MAX_SERIES; r++) {
      const s: ChartSeries = { val: ref({ r1: r, c1: dc1, r2: r, c2 }) };
      if (labelCol) s.name = ref({ r1: r, c1, r2: r, c2: c1 });
      if (headerRow) s.cat = ref({ r1, c1: dc1, r2: r1, c2 });
      out.push(s);
    }
  }
  return out;
}

/** The cells of a ref in reading order (down a column or along a row). */
function refCells(wb: Workbook, ref: ChartRef): { sheet: Sheet; cells: [number, number][] } | null {
  const sheet = wb.sheetById(ref.sheet);
  if (!sheet) return null;
  const { r1, c1, r2, c2 } = ref.rect;
  const cells: [number, number][] = [];
  for (let r = r1; r <= r2 && cells.length < MAX_POINTS; r++) for (let c = c1; c <= c2 && cells.length < MAX_POINTS; c++) cells.push([r, c]);
  return { sheet, cells };
}

export interface ChartData {
  title: string;
  cats: string[];
  /** Numeric x values (scatter, when the categories are numbers). */
  xs: (number | null)[] | null;
  series: { name: string; values: (number | null)[]; color: string }[];
  /** Number format of the first value cell, for axis labels. */
  fmt?: string;
}

export function refText(wb: Workbook, ref: ChartRef): string[] {
  const rc = refCells(wb, ref);
  if (!rc) return [];
  return rc.cells.map(([r, c]) => displayText(wb, rc.sheet.cells.get(cellKey(r, c))));
}

export function chartData(wb: Workbook, chart: Chart): ChartData {
  const series = chart.series.map((s, k) => {
    const rc = refCells(wb, s.val);
    const values = rc ? rc.cells.map(([r, c]) => {
      const v = rc.sheet.cells.get(cellKey(r, c))?.v;
      return typeof v === 'number' && Number.isFinite(v) ? v : null;
    }) : [];
    const name = typeof s.name === 'string' ? s.name : s.name ? refText(wb, s.name).join(' ') : `Series${k + 1}`;
    return { name, values, color: s.color ?? CHART_COLORS[k % CHART_COLORS.length] };
  });
  const n = Math.max(0, ...series.map((s) => s.values.length));
  const catRef = chart.series[0]?.cat;
  let cats = catRef ? refText(wb, catRef) : [];
  let xs: (number | null)[] | null = null;
  if (catRef && chart.type === 'scatter') {
    const rc = refCells(wb, catRef);
    if (rc) {
      const nums = rc.cells.map(([r, c]) => rc.sheet.cells.get(cellKey(r, c))?.v);
      if (nums.every((v) => typeof v === 'number' || v === null || v === undefined)) xs = nums.map((v) => (typeof v === 'number' ? v : null));
    }
  }
  if (cats.length < n) cats = cats.concat(Array.from({ length: n - cats.length }, (_, i) => String(cats.length + i + 1)));
  let fmt: string | undefined;
  const first = chart.series[0]?.val;
  const fs = first && wb.sheetById(first.sheet);
  if (fs && first) fmt = wb.styleOf(fs.cells.get(cellKey(first.rect.r1, first.rect.c1))?.s).fmt;
  let title = chart.title ?? '';
  if (title === '' && chart.title === undefined && series.length === 1 && chart.series[0].name) title = series[0].name;
  return { title, cats: cats.slice(0, Math.max(n, 1)), xs, series, fmt };
}

/** A new chart for the given range, placed at a cell. */
export function newChart(wb: Workbook, sheet: Sheet, rect: Rect, type: ChartType, at: { r: number; c: number }): Chart | null {
  const series = seriesFromRange(wb, sheet, rect, type === 'scatter' ? false : undefined);
  if (!series.length) return null;
  // scatter: the first numeric column holds the x values when there is no label column
  if (type === 'scatter' && series.length > 1 && !series[0].cat) {
    const xs = series.shift()!;
    for (const s of series) s.cat = xs.val;
  }
  return { id: wb.nextChartId++, type, legend: series.length > 1 || type === 'pie' || type === 'doughnut', series, at: { r: at.r, c: at.c, dx: 0, dy: 0 }, w: 480, h: 288 };
}

/** Shift a chart's data references after rows/columns were inserted or deleted on a sheet. */
export function shiftChartRefs(chart: Chart, sheetId: number, axis: 'row' | 'col', at: number, count: number): void {
  const move = (ref: ChartRef) => {
    if (ref.sheet !== sheetId) return;
    const rc = ref.rect;
    const [a, b] = axis === 'row' ? ['r1', 'r2'] as const : ['c1', 'c2'] as const;
    if (count > 0) {
      if (rc[a] >= at) rc[a] += count;
      if (rc[b] >= at) rc[b] += count;
    } else {
      const end = at - count - 1; // deleted block at..end
      const fix = (v: number) => (v > end ? v + count : v >= at ? at : v);
      const na = fix(rc[a]);
      const nb = rc[b] > end ? rc[b] + count : rc[b] >= at ? at - 1 : rc[b];
      rc[a] = na;
      rc[b] = Math.max(na, nb);
    }
  };
  for (const s of chart.series) {
    move(s.val);
    if (s.cat) move(s.cat);
    if (s.name && typeof s.name === 'object') move(s.name);
  }
}
