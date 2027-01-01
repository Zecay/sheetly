// Random tester for the engine: plays short sessions of random edits and checks that nothing crashes,
// undo and redo are exact, results do not depend on the order of calculation, and files keep everything.
// Run it with `npm run fuzz`. Every session is a number, so a failure can be played again.
import { Rect, keyCol, keyRow } from '../../src/core/addr';
import { newChart } from '../../src/core/chart';
import { CFEngine, defaultThresholds } from '../../src/core/cf';
import { readCSV, writeCSV } from '../../src/core/csv';
import { FUNCS } from '../../src/core/eval';
import { writeHTML, writeOds, writeTSV, writeXls } from '../../src/core/export';
import { readHTML, readOds, readTSV, readXls } from '../../src/core/import';
import { CFRule, Sheet, Workbook, cloneChart } from '../../src/core/model';
import * as ops from '../../src/core/ops';
import { fromJSON, toJSON } from '../../src/core/serialize';
import * as tools from '../../src/core/tools';
import { FErr } from '../../src/core/values';
import { readXlsx, writeXlsx } from '../../src/core/xlsx';
import { excelFile } from '../excelfile';
import { rng } from '../stress/helpers';

class Rand {
  private next: () => number;
  constructor(seed: number) {
    this.next = rng(seed);
  }
  int(a: number, b: number): number {
    return a + Math.floor(this.next() * (b - a + 1));
  }
  chance(p: number): boolean {
    return this.next() < p;
  }
  pick<T>(list: readonly T[]): T {
    return list[Math.floor(this.next() * list.length)];
  }
}

const ROWS = 14;
const COLS = 8;
const RANDOM = /\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY)\b/i;
const NAMES = Array.from(FUNCS.keys()).filter((n) => !RANDOM.test(n) && n !== 'SINGLE' && n !== 'ANCHORARRAY'); // those two are written @ and #
const TEXTS = ['', 'abc', 'Total', "'quoted", '1/2/2024', '12:30', '50%', '$5.25', 'TRUE', 'a,b;c', 'line\nbreak', '<b>&"x"', '😀 é', '  pad ', '007', '1e5', '#N/A', '-', '=', '[x]', "it's", '1 1/2', '\ttab'];
const FMTS = ['0.00', '#,##0', '0%', 'm/d/yyyy', 'h:mm AM/PM', '@', '"x"0;[Red]-0', '0.00E+00', '# ?/?', '[h]:mm:ss', 'mmmm d'];
const col = (c: number) => String.fromCharCode(65 + c);

const cellRef = (r: Rand) => (r.chance(0.2) ? '$' : '') + col(r.int(0, COLS - 1)) + (r.chance(0.2) ? '$' : '') + r.int(1, ROWS);
function sheetRef(r: Rand, wb: Workbook): string {
  return r.chance(0.2) ? `'${r.pick(wb.sheets).name.replace(/'/g, "''")}'!` : '';
}
function expr(r: Rand, wb: Workbook, depth: number): string {
  const k = r.int(0, depth <= 0 ? 5 : 11);
  if (k === 0) return String(r.pick([0, 1, -1, 2, 3.5, 100, 45000, 1e-7, 1e15]));
  if (k === 1) return r.pick(['"a"', '""', '"2"', '"1/1/2024"', 'TRUE', 'FALSE', '#N/A', '{1,2;3,4}']);
  if (k <= 3) return sheetRef(r, wb) + cellRef(r);
  if (k === 4) return sheetRef(r, wb) + cellRef(r) + ':' + cellRef(r);
  if (k === 5) {
    const tables = wb.sheets.flatMap((s) => s.tables);
    const names = wb.shownNames();
    if (tables.length && r.chance(0.6)) {
      const t = r.pick(tables);
      return `${t.name}[${r.pick(['#All', '#Headers', '#Totals', '#Data', r.pick(t.columns).name.replace(/[[\]#'@]/g, "'$&")])}]`;
    }
    if (names.length) return r.pick(names).name;
    return r.chance(0.1) ? r.pick(['A:A', '2:3']) : cellRef(r);
  }
  if (k <= 7) return `(${expr(r, wb, depth - 1)}${r.pick(['+', '-', '*', '/', '^', '&', '=', '<', '>=', '<>'])}${expr(r, wb, depth - 1)})`;
  if (k === 8) return r.pick(['-', '+', '@']) + expr(r, wb, depth - 1) + (r.chance(0.2) ? '%' : '');
  const name = r.pick(NAMES);
  const f = FUNCS.get(name)!;
  const n = r.int(f.min, Math.min(f.max, f.min + 3));
  return `${name}(${Array.from({ length: n }, () => (r.chance(0.04) ? '' : expr(r, wb, depth - 1))).join(',')})`;
}
let show: ((line: string) => void) | undefined;
function input(r: Rand, wb: Workbook): string {
  if (r.chance(0.5)) {
    const f = '=' + expr(r, wb, 3);
    show?.('   ' + f);
    return f;
  }
  return r.chance(0.6) ? String(r.chance(0.5) ? r.int(-50, 500) : r.int(0, 9999) / 100) : r.pick(TEXTS);
}
function rect(r: Rand, big = 5): Rect {
  const r1 = r.int(0, ROWS - 1);
  const c1 = r.int(0, COLS - 1);
  return { r1, c1, r2: Math.min(ROWS + 3, r1 + r.int(0, big)), c2: Math.min(COLS + 2, c1 + r.int(0, 3)) };
}
const hits = (a: Rect, b: Rect) => a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1;

type Op = (r: Rand, wb: Workbook, s: Sheet) => void;
const OPS: Record<string, [number, Op]> = {
  type: [30, (r, wb, s) => ops.applyInput(wb, s, r.int(0, ROWS - 1), r.int(0, COLS - 1), input(r, wb))],
  block: [6, (r, wb, s) => {
    const q = rect(r);
    wb.transact('Fill', () => {
      for (let i = q.r1; i <= q.r2; i++) for (let c = q.c1; c <= q.c2; c++) ops.applyInput(wb, s, i, c, input(r, wb));
    });
  }],
  clear: [5, (r, wb, s) => ops.clearRange(wb, s, rect(r), r.pick(['all', 'contents', 'formats'] as const))],
  style: [6, (r, wb, s) => ops.applyStyle(wb, s, rect(r), r.pick([{ bold: true }, { bold: null }, { fill: '#ff0000' }, { fill: null }, { color: '#00ff00', size: 14 }, { fmt: r.pick(FMTS) }, { h: 'center' as const, wrap: true }, { bb: { style: 'thin' as const, color: '#000000' } }]))],
  insertRows: [4, (r, wb, s) => ops.insertRows(wb, s, r.int(0, ROWS), r.int(1, 3))],
  deleteRows: [4, (r, wb, s) => ops.deleteRows(wb, s, r.int(0, ROWS), r.int(1, 3))],
  insertCols: [4, (r, wb, s) => ops.insertCols(wb, s, r.int(0, COLS), r.int(1, 2))],
  deleteCols: [4, (r, wb, s) => ops.deleteCols(wb, s, r.int(0, COLS), r.int(1, 2))],
  move: [6, (r, wb, s) => void ops.moveRange(wb, s, rect(r), r.chance(0.8) ? s : r.pick(wb.sheets), r.int(0, ROWS), r.int(0, COLS))],
  paste: [6, (r, wb, s) => {
    const clip = ops.copyRange(wb, s, rect(r));
    ops.pasteClip(wb, r.pick(wb.sheets), r.int(0, ROWS), r.int(0, COLS), clip, wb, r.pick(['all', 'values', 'formulas', 'formats', 'transpose'] as const), s);
  }],
  pasteText: [2, (r, wb, s) => void ops.pasteText(wb, s, r.int(0, ROWS), r.int(0, COLS), r.pick(['1\t2\n3\t4', 'a\n"b\nc"\td', '', '=A1\t=B2']))],
  fill: [6, (r, wb, s) => void ops.fillRange(wb, s, rect(r, 2), r.pick(['down', 'up', 'right', 'left'] as const), r.int(1, 5), r.pick(['series', 'copy'] as const))],
  sort: [5, (r, wb, s) => {
    const q = rect(r, 8);
    ops.sortRange(wb, s, q, [{ col: r.int(q.c1, q.c2), asc: r.chance(0.5) }], r.chance(0.5));
  }],
  filter: [4, (r, wb, s) => {
    if (s.filter && r.chance(0.3)) return ops.removeFilter(wb, s);
    if (s.filter && r.chance(0.3)) return ops.clearFilter(wb, s);
    wb.transact('Filter', () => {
      s.filter ??= { rect: rect(r, 8), cols: new Map() };
      const f = s.filter;
      const c = r.int(f.rect.c1, f.rect.c2);
      f.cols.set(c, new Set([ops.filterValueText(wb, s.get(f.rect.r1 + 1, c))]));
      ops.applyFilter(wb, s);
    }, true);
  }],
  merge: [4, (r, wb, s) => {
    const q = rect(r, 2);
    wb.transact('Merge', () => {
      s.merges = s.merges.filter((m) => !hits(m, q));
      if (q.r1 === q.r2 && q.c1 === q.c2) return;
      for (let i = q.r1; i <= q.r2; i++) for (let c = q.c1; c <= q.c2; c++) if (i !== q.r1 || c !== q.c1) wb.clearCell(s, i, c);
      s.merges.push(q);
    }, true);
  }],
  size: [3, (r, wb, s) => wb.transact('Size', () => (r.chance(0.5) ? s.rows.set(r.int(0, ROWS), r.pick([0, 20, 35])) : s.cols.set(r.int(0, COLS), r.pick([0, 64, 120]))), true)],
  freeze: [1, (r, wb, s) => wb.transact('Freeze', () => ((s.freezeRows = r.int(0, 3)), (s.freezeCols = r.int(0, 2))), true)],
  rule: [4, (r, wb, s) => wb.transact('Rule', () => {
    const base = { id: wb.nextRuleId++, rect: rect(r), style: { fill: '#ffc7ce' } };
    s.cf.push(r.pick<CFRule>([
      { ...base, type: 'cell', op: '>', v1: r.pick(['5', '=A1', '=1/0']) },
      { ...base, type: 'formula', v1: '=' + expr(r, wb, 1) },
      { ...base, type: 'dup' }, { ...base, type: 'top', n: 3 }, { ...base, type: 'above' },
      { ...base, type: 'text', op: 'contains', v1: 'a' },
      { ...base, style: undefined, type: 'scale', colors: ['#ff0000', '#00ff00'] },
      { ...base, style: undefined, type: 'bar', barColor: '#638ec6' },
      { ...base, style: undefined, type: 'icons', iconSet: '3Arrows', thresholds: defaultThresholds(3) },
    ]));
  }, true)],
  note: [2, (r, wb, s) => wb.transact('Note', () => {
    const at = { r: r.int(0, ROWS), c: r.int(0, COLS) };
    s.comments = [...s.comments.filter((x) => x.r !== at.r || x.c !== at.c), { ...at, author: 'A', text: r.pick(['hi', 'a\nb', '<&>']) }];
  }, true)],
  link: [2, (r, wb, s) => wb.transact('Link', () => {
    const q = rect(r, 1);
    s.hyperlinks = [...s.hyperlinks.filter((x) => !hits(x.rect, q)), { rect: q, ...(r.chance(0.5) ? { target: 'https://example.com/?a=1&b=2' } : { location: `'${wb.sheets[0].name.replace(/'/g, "''")}'!B2` }) }];
  }, true)],
  validate: [3, (r, wb, s) => wb.transact('Validation', () => tools.setValidation(s, [rect(r)], r.chance(0.2) ? null : r.chance(0.5) ? { attrs: { type: 'list', allowBlank: '1' }, f1: r.pick(['"a,b"', '$A$1:$A$4']) } : { attrs: { type: 'whole', operator: 'between' }, f1: '1', f2: 'B2' }), true)],
  chart: [3, (r, wb, s) => wb.transact('Chart', () => {
    if (s.charts.length > 2) return void s.charts.pop();
    const ch = newChart(wb, s, rect(r, 6), r.pick(['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'] as const), { r: r.int(0, ROWS), c: r.int(0, COLS) });
    if (ch) s.charts.push(ch);
  }, true)],
  addSheet: [2, (_r, wb) => void (wb.sheets.length < 5 && wb.transact('Add', () => wb.addSheet(), true))],
  dupSheet: [2, (_r, wb, s) => void (wb.sheets.length < 5 && ops.duplicateSheet(wb, s))],
  deleteSheet: [2, (_r, wb, s) => void (wb.sheets.length > 1 && ops.deleteSheet(wb, s))],
  renameSheet: [2, (r, wb, s) => {
    const name = r.pick(['Data', "Bob's", 'A1', 'My sheet', 'R1C1', '2024', 'a-b', 'TRUE', 'Ünï']);
    if (!wb.sheets.some((x) => x !== s && x.name.toLowerCase() === name.toLowerCase())) ops.renameSheet(wb, s, name);
  }],
  moveSheet: [1, (r, wb) => ops.moveSheet(wb, r.int(0, wb.sheets.length - 1), r.int(0, wb.sheets.length - 1))],
  name: [2, (r, wb, s) => {
    wb.transact('Name', () => {
      const n = r.pick(['Rate', 'Block', 'Calc']);
      if (wb.getName(n) && r.chance(0.3)) wb.deleteName(n);
      else wb.setName(n, r.pick([`'${s.name.replace(/'/g, "''")}'!$B$2`, `'${s.name.replace(/'/g, "''")}'!$A$1:$C$3`, '5*2']));
    }, true);
    wb.rebuildDeps();
    wb.requestFullRecalc();
  }],
  dedupe: [2, (r, wb, s) => {
    const q = rect(r, 8);
    tools.removeDuplicates(wb, s, q, [q.c1], r.chance(0.5));
  }],
  split: [1, (r, wb, s) => {
    const q = rect(r);
    tools.textToColumns(wb, s, { ...q, c2: q.c1 }, [',', ';'], r.chance(0.5));
  }],
  replace: [2, (r, wb, s) => {
    const o = { what: r.pick(['a', '1', 'A', '(', '$']), matchCase: false, wholeCell: false, inFormulas: r.chance(0.7), allSheets: false, byRows: true };
    wb.transact('Replace', () => {
      for (const f of ops.findAll(wb, s, o)) ops.replaceInCell(wb, f.sheet, f.r, f.c, o, r.pick(['', '2', 'zz']));
    });
  }],
  goal: [1, (r, wb, s) => void tools.goalSeek(wb, s, { r: r.int(0, 5), c: r.int(0, 3) }, r.int(0, 50), { r: r.int(0, 5), c: r.int(0, 3) })],
  undo: [5, (r, wb) => {
    for (let i = r.int(1, 3); i > 0; i--) wb.undo();
  }],
  redo: [3, (_r, wb) => void wb.redo()],
};
const BAG = Object.entries(OPS).flatMap(([k, [w]]) => Array<string>(w).fill(k));

// ---------------------------------------------------------------- checks

const val = (v: unknown) => (v instanceof FErr ? v.code : typeof v === 'number' ? (Number.isFinite(v) ? Number(v.toPrecision(11)) || 0 : '#NUM!') : v);

/** Everything a user could notice about the workbook, in a stable order. */
function picture(wb: Workbook, values = true): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  wb.sheets.forEach((s, i) => {
    const p = `${i}`;
    for (const [k, c] of Array.from(s.cells).sort((a, b) => a[0] - b[0])) {
      const style = wb.styleOf(c.s);
      const st = JSON.stringify(Object.keys(style).sort().map((x) => [x, (style as Record<string, unknown>)[x]]).filter(([, v]) => v !== undefined));
      if (c.sp === undefined && (c.v !== null || c.f !== undefined || st !== '[]')) out[`${p}!${col(keyCol(k) % 26)}${keyCol(k) >= 26 ? keyCol(k) : ''}${keyRow(k) + 1}`] = [c.f ?? null, values || c.f === undefined ? val(c.v) : 0, st, c.rich ?? null];
      else if (c.sp !== undefined && values) out[`${p}!spill ${k}`] = [val(c.v), st];
    }
    const rects = (l: Rect[]) => l.map((x) => [x.r1, x.c1, x.r2, x.c2].join()).sort();
    out[p + ' name'] = s.name;
    out[p + ' sizes'] = [Array.from(s.rows.sizes).sort((a, b) => a[0] - b[0]), Array.from(s.cols.sizes).sort((a, b) => a[0] - b[0])];
    out[p + ' merges'] = rects(s.merges);
    out[p + ' cf'] = s.cf.map(({ id: _id, ...x }) => x);
    out[p + ' links'] = s.hyperlinks;
    out[p + ' notes'] = [...s.comments].sort((a, b) => a.r - b.r || a.c - b.c);
    out[p + ' validations'] = s.validations;
    out[p + ' charts'] = s.charts.map((c) => {
      const { id: _i, raw: _r, rawState: _s, ...x } = cloneChart(c);
      for (const q of x.series) for (const ref of [q.val, q.cat, q.name]) if (ref && typeof ref === 'object') ref.sheet = wb.sheets.findIndex((y) => y.id === ref.sheet);
      return x;
    });
    out[p + ' filter'] = s.filter && [s.filter.rect, Array.from(s.filter.cols).map(([c, v]) => [c, Array.from(v).sort()])];
    out[p + ' tables'] = s.tables;
    out[p + ' keep'] = { ...s.keep, cols: s.keep.cols?.map((c) => ({ ...c, s: wb.styleOf(c.s) })), rows: Object.entries(s.keep.rows ?? {}).map(([k, c]) => [k, { ...c, s: wb.styleOf(c.s) }]) };
    out[p + ' view'] = [s.freezeRows, s.freezeCols, s.hidden, s.tabColor ?? null, s.showGrid];
  });
  out.names = Array.from(wb.names.values()).map((n) => [n.name, n.refers, n.scope === undefined ? -1 : wb.sheets.findIndex((s) => s.id === n.scope)]).sort();
  return JSON.parse(JSON.stringify(out));
}
const stable = (v: unknown) => JSON.stringify(v, (_k, x) => (x && typeof x === 'object' && !Array.isArray(x) ? Object.fromEntries(Object.entries(x).sort(([p], [q]) => (p < q ? -1 : 1))) : x));
class Broken extends Error {}
function same(what: string, a: Record<string, unknown>, b: Record<string, unknown>, skip: RegExp | null = null): void {
  const whole = Object.values(a).some((v) => Array.isArray(v) && /A:A|2:3/.test(String(v[0]))); // how much of a whole column has data depends on the order too
  const spill = [a, b].some((p) => Object.values(p).some((v) => Array.isArray(v) && v[1] === '#SPILL!'));
  for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) {
    if (skip?.test(k)) continue;
    const x = stable(a[k]);
    const y = stable(b[k]);
    // which of two overlapping results gets #SPILL! depends on which came first, as in Excel
    if ((spill || whole) && /^\d+!/.test(k)) continue;
    // a file spells out a table column that is gone as #REF!
    if (what.startsWith('.xlsx') && /#REF!/.test(String(y)) && /\w\[/.test(String(x))) continue;
    // Excel has no #CIRC!, files get #REF! for a copied one
    if (what.startsWith('.xlsx') && String(x).replace(/#CIRC!/g, '#REF!') === y) continue;
    // "@(...)" around a formula is only a mark, files say it another way
    const bare = (q: string | undefined) => String(q).replace(/[@()]/g, '');
    if (what.startsWith('.xlsx') && String(x).includes('@') && bare(x) === bare(y)) continue;
    // Excel needs a second argument in CEILING and FLOOR, and brackets in +(2:3)
    const spelled = (q: string | undefined) => bare(q).replace(/,1(?!\d)/g, '');
    if (what.startsWith('.xlsx') && /\b(CEILING|FLOOR)\(|\+\d+:/i.test(String(x)) && spelled(x) === spelled(y)) continue;
    // so does a link to a workbook the file does not have
    if (what.startsWith('.xlsx') && /\[\d+\]/.test(String(x)) && String(x).replace(/'?\[\d+\][^!]*!\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?/g, '#REF!') === y) continue;
    // a typed =100 or =TRUE in a table's total row comes back as the value
    if (what.startsWith('.xlsx') && String(x).replace(/^\["(-?[\d.]+|TRUE|FALSE|#[^"]+)",/, '[null,') === y) continue;
    if (x !== y) throw new Broken(`${what}: ${k}\n    before ${x?.slice(0, 400)}\n    after  ${y?.slice(0, 400)}`);
  }
}

function healthy(wb: Workbook): void {
  const names = new Set<string>();
  const tableNames = new Set<string>();
  for (const s of wb.sheets) {
    if (names.has(s.name.toLowerCase())) throw new Broken('two sheets with the same name');
    names.add(s.name.toLowerCase());
    for (let i = 0; i < s.merges.length; i++) {
      const m = s.merges[i];
      if (m.r1 < 0 || m.c1 < 0 || m.r2 < m.r1 || m.c2 < m.c1) throw new Broken('impossible merge ' + JSON.stringify(m));
      for (let j = 0; j < i; j++) if (hits(m, s.merges[j])) throw new Broken('merges overlap ' + JSON.stringify([m, s.merges[j]]));
    }
    for (const t of s.tables) {
      if (tableNames.has(t.name.toLowerCase())) throw new Broken('two tables with the same name');
      tableNames.add(t.name.toLowerCase());
      if (t.columns.length !== t.rect.c2 - t.rect.c1 + 1) throw new Broken('table columns do not match its width');
      if (new Set(t.columns.map((c) => c.name.toLowerCase())).size !== t.columns.length) throw new Broken('table columns with the same name');
    }
    for (let i = 0; i < s.tables.length; i++) for (let j = 0; j < i; j++) if (hits(s.tables[i].rect, s.tables[j].rect)) throw new Broken('tables overlap');
    for (const [k, c] of s.cells) {
      if (c.sp !== undefined && !s.cells.get(c.sp)?.f) throw new Broken('spilled value without its formula');
      if (typeof c.v === 'number' && !Number.isFinite(c.v)) throw new Broken(`cell holds ${c.v}: ${c.f} at ${k}`);
      if (c.v === undefined) throw new Broken(`cell holds undefined: ${c.f}`);
    }
  }
  const cf = new CFEngine(wb) as unknown as { get?: unknown };
  void cf;
  for (const s of wb.sheets) for (let r = 0; r < ROWS; r++) for (let c = 0; c < COLS; c++) ops.displayText(wb, s.get(r, c));
}

export interface Play {
  error: string | null;
  steps: string[];
}

function start(seed: number): Workbook {
  return seed % 3 === 0 ? readXlsx(excelFile()) : new Workbook();
}

/** Play one session. steps holds the seed of every step, so steps can be left out to find the ones that matter. */
export function play(seed: number, steps: number[], tell?: (line: string) => void, saved?: (file: Uint8Array, wb: Workbook) => void): Play {
  const log: string[] = [];
  let where = 'start';
  show = tell;
  try {
    const wb = start(seed);
    wb.clearHistory();
    const first = picture(wb);
    for (const step of steps) {
      const r = new Rand(step);
      const name = r.pick(BAG);
      const s = r.pick(wb.sheets);
      where = `${name} on ${s.name}`;
      log.push(where);
      tell?.(`${log.length}. ${where}`);
      const t0 = performance.now();
      try {
        const go = () => OPS[name][1](r, wb, s);
        if (name === 'undo' || name === 'redo') go();
        else wb.transact(name, go); // the app does every edit as one undo step
      } catch (e) {
        if (!(e instanceof ops.FormulaError)) throw e; // the app shows "there is a problem with this formula"
      }
      const ms = performance.now() - t0;
      if (tell) {
        const f = wb.sheets.flatMap((x) => Array.from(x.cells).filter(([, c]) => c.f !== undefined).map(([k, c]) => `${x.name}!${col(keyCol(k))}${keyRow(k) + 1}=${c.f} -> ${String(val(c.v)).slice(0, 20)}`));
        tell(`   ${Math.round(ms)} ms\n     ${f.join('\n     ')}`);
      }
      if (ms > 3000) throw new Broken(`took ${Math.round(ms)} ms`);
      healthy(wb);
    }
    where = 'calculate again';
    tell?.(where);
    const end = picture(wb);
    const again = fromJSON(toJSON(wb)).wb;
    same('.sheetly file', end, picture(again));
    where = 'undo';
    tell?.(where);
    let n = 0;
    while (wb.canUndo() && n < 200) {
      wb.undo();
      n++;
    }
    if (n < 200) same('undo everything', first, picture(wb));
    while (n-- > 0) wb.redo();
    same('redo everything', end, picture(wb));

    where = 'save .xlsx';
    tell?.(where);
    const file = writeXlsx(wb);
    saved?.(file, wb); // for checks in real Excel
    where = 'open .xlsx';
    tell?.(where);
    const back = readXlsx(file);
    healthy(back);
    same('.xlsx file', cells(end, wb), cells(picture(back), wb));
    where = 'save .xlsx twice';
    tell?.(where);
    const b2 = readXlsx(writeXlsx(back));
    same('.xlsx file, second save', cells(picture(back), wb), cells(picture(b2), wb));
    for (const [kind, go] of Object.entries({
      ods: () => readOds(writeOds(wb)), xls: () => readXls(writeXls(wb)), html: () => readHTML(writeHTML(wb, 'x')),
      csv: () => readCSV(writeCSV(wb, wb.sheets[0])), tsv: () => readTSV(writeTSV(wb, wb.sheets[0])),
    })) {
      where = 'save and open .' + kind;
    tell?.(where);
      healthy(go());
    }
    return { error: null, steps: log };
  } catch (e) {
    const x = e as Error;
    const text = x instanceof Broken ? x.message : (x.stack ?? String(x)).split('\n').slice(0, 5).join('\n');
    return { error: `${where}: ${text}`, steps: log };
  }
}
/** What an .xlsx file must bring back exactly. */
function cells(p: Record<string, unknown>, wb: Workbook): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(p)) {
    const s = wb.sheets[parseInt(k, 10)];
    if (!s) continue;
    if (s.tables.length && /!spill/.test(k)) continue;
    const head = /^\d+!([A-Z])(\d+)$/.exec(k);
    // files hold a table's column names in its header, and no merged cells in it
    if (head && s.tables.some((t) => t.header && t.rect.r1 === +head[2] - 1)) continue;
    if (/ merges$/.test(k) && s.tables.length) continue;
    if (/^\d+!/.test(k) || / (name|merges|notes|links|view)$/.test(k)) out[k] = v;
  }
  return out;
}

export function session(seed: number, length = 30): number[] {
  const r = new Rand(seed);
  return Array.from({ length }, () => r.int(1, 2 ** 31));
}
/** Same problem? The first line without numbers and cell addresses. */
export const kindOf = (error: string): string => error.replace(/\n    (before|after)[\s\S]*/, '').split('\n').slice(0, 2).join(' ').replace(/ on .*?:/, ':').replace(/![A-Z]+\d+|\d+/g, '#').slice(0, 160);

/** Leave out steps that are not needed for the failure. */
export function shrink(seed: number, steps: number[], kind: string): number[] {
  const until = performance.now() + 4000;
  let cur = steps;
  for (let size = Math.ceil(cur.length / 2); size >= 1; size = size === 1 ? 0 : Math.ceil(size / 2)) {
    for (let i = 0; i < cur.length && performance.now() < until; ) {
      const next = [...cur.slice(0, i), ...cur.slice(i + size)];
      const res = play(seed, next);
      if (res.error && kindOf(res.error) === kind) cur = next;
      else i += size;
    }
  }
  return cur;
}
