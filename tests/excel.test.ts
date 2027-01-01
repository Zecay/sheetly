/**
 * Sheetly against the real Excel. tests/excel/ holds what Excel (version 16, English, United States) answered on January 1, 2027,
 * and known.json the answers that Sheetly is known to give differently. A new difference fails the test; so does a listed one
 * that no longer differs: then take it off the list. `EXCEL_KNOWN=write npx vitest run tests/excel.test.ts` writes the list again.
 */
import { afterAll, beforeAll, describe, expect, it, vi } from 'vitest';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { parseCell } from '../src/core/addr';
import { CFEngine } from '../src/core/cf';
import { parseInput } from '../src/core/input';
import { Workbook } from '../src/core/model';
import { FILL_MARK, formatValue } from '../src/core/numfmt';
import { applyInput, applyStyle, deleteCols, deleteRows, fillRange, insertCols, insertRows, moveRange, sortRange } from '../src/core/ops';
import { shiftFormula } from '../src/core/parser';
import { FErr } from '../src/core/values';
import { readXlsx } from '../src/core/xlsx';

const DIR = 'tests/excel/';
const read = (f: string) => JSON.parse(readFileSync(DIR + f, 'utf8'));
const WRITE = process.env.EXCEL_KNOWN === 'write';
const known: Record<string, string[]> = existsSync(DIR + 'known.json') ? read('known.json') : {};

/** Values as the answers write them: n5, sText, bTRUE, e#N/A, empty. */
const show = (v: unknown): string =>
  v === null || v === undefined ? 'empty' : v instanceof FErr ? 'e' + v.code : typeof v === 'boolean' ? 'b' + String(v).toUpperCase() : typeof v === 'number' ? 'n' + v : 's' + String(v).replace(/\r/g, '\\r').replace(/\n/g, '\\n');
const close = (a: number, b: number) => a === b || Math.abs(a - b) <= 1e-9 * Math.max(Math.abs(a), Math.abs(b)) || (Math.abs(a) < 1e-12 && Math.abs(b) < 1e-12);
/** Equal, with numbers only as exact as 15 digits are. */
const same = (a: string, b: string): boolean => {
  if (a === b) return true;
  if (a[0] === 'n' && b[0] === 'n') {
    const [x, y] = [a, b].map((t) => t.slice(1).split(' '));
    return close(+x[0], +y[0]) && x.slice(1).join(' ') === y.slice(1).join(' ');
  }
  const [p, q] = [a.slice(1).split('|'), b.slice(1).split('|')];
  return a[0] === 's' && b[0] === 's' && p.length > 1 && p.length === q.length && p.every((t, i) => t === q[i] || (t !== '' && close(+t, +q[i])));
};

/** One spelling for what means the same: Sheetly writes #REF! without the sheet, and A1:A1048576 and E8:E3 as they were typed. */
const spell = (f: string) =>
  f
    .replace(/D!#REF!|@#REF!/g, '#REF!')
    .replace(/\b([A-Z]+)1:([A-Z]+)1048576\b/g, '$1:$2')
    .replace(/\bA(\d+):XFD(\d+)\b/g, '$1:$2')
    .replace(/\b([A-Z]+)(\d+):\1(\d+)\b/g, (m, c: string, a: string, b: string) => (+a > +b ? `${c}${b}:${c}${a}` : m));

class Check {
  different: string[] = [];
  details: string[] = [];
  count = 0;
  constructor(private area: string) {}
  ask(question: string, excel: string, sheetly: string, equal = same(excel, sheetly)) {
    this.count++;
    if (equal) return;
    this.different.push(question);
    if (!known[this.area]?.includes(question)) this.details.push(`${question}\n    Excel:   ${excel}\n    Sheetly: ${sheetly}`);
  }
  done() {
    if (WRITE) {
      known[this.area] = this.different;
      return;
    }
    expect(this.details.slice(0, 40).join('\n')).toBe('');
    const now = new Set(this.different);
    expect((known[this.area] ?? []).filter((q) => !now.has(q))).toEqual([]);
  }
}

describe('the same answers as Excel', () => {
  beforeAll(() => {
    vi.useFakeTimers({ toFake: ['Date'] });
    vi.setSystemTime(new Date(2027, 0, 1, 14, 0));
  });
  afterAll(() => {
    vi.useRealTimers();
    if (WRITE) writeFileSync(DIR + 'known.json', JSON.stringify(known, null, 1) + '\n');
  });

  it('functions and formulas', () => {
    const c = new Check('functions');
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('data', () => read('functions-data.json').forEach((row: string[], r: number) => row.forEach((t, i) => t !== '' && applyInput(wb, s, r, i, t))));
    for (const line of readFileSync(DIR + 'functions.txt', 'utf8').split(/\r?\n/)) {
      const [f, excel] = line.split('\t');
      if (!f || excel === 'refused') continue; // Sheetly may take formulas that Excel does not
      if (excel === 'e#SPILL!' || f === 'ROW()') continue; // came from where the question stood, in the middle of others
      let got: string;
      try {
        wb.transact('ask', () => applyInput(wb, s, 0, 25, '=' + f));
        got = show(s.get(0, 25)?.v);
      } catch {
        got = 'refused';
      }
      c.ask(f, excel, got);
    }
    expect(c.count).toBeGreaterThan(21000);
    c.done();
  }, 60000);

  it('number formats', () => {
    const c = new Check('formats');
    const [values, ...rows] = read('formats.json') as [(string | number | boolean)[], ...string[][]];
    // how many spaces or # fill a cell depends on its width
    const plain = (t: string) => t.split(FILL_MARK).join('').replace(/-{9,}/g, '').replace(/ +/g, ' ').trim();
    for (const [fmt, , ...want] of rows)
      values.forEach((v, i) => {
        const [excel, sheetly] = [want[i] ?? '', v === '' ? '' : formatValue(v, fmt).text].map((t) => (/^#+$/.test(t) ? '#' : fmt.includes('*') ? plain(t).replace(/ /g, '') : plain(t)));
        c.ask(`${fmt} of ${JSON.stringify(v)}`, 's' + excel, 's' + sheetly);
      });
    c.done();
  });

  it('typed values', () => {
    const c = new Check('typed');
    for (const [text, v, fmt] of read('typed.json')) {
      const p = parseInput(text);
      c.ask(text, `${v} ${fmt}`, `${show(p.v)} ${p.fmt ?? 'General'}`);
    }
    c.done();
  });

  it('dragging the fill handle', () => {
    const c = new Check('fill');
    for (const [dir, cells, want] of read('fill.json') as ['down' | 'up' | 'left' | 'right', string[], string[]][]) {
      const wb = new Workbook();
      const s = wb.sheets[0];
      const v = dir === 'down' || dir === 'up';
      const n = cells.length;
      wb.transact('data', () =>
        cells.forEach((x, j) => {
          const [text, fmt] = x.split('@@');
          const [r, i] = v ? [9 + j, 9] : [9, 9 + j];
          if (text) applyInput(wb, s, r, i, text);
          if (fmt) applyStyle(wb, s, { r1: r, r2: r, c1: i, c2: i }, { fmt });
        }),
      );
      wb.transact('fill', () => fillRange(wb, s, v ? { r1: 9, r2: 8 + n, c1: 9, c2: 9 } : { r1: 9, r2: 9, c1: 9, c2: 8 + n }, dir, 6));
      const from = dir === 'down' || dir === 'right' ? 9 : 3;
      want.forEach((w, k) => {
        const cell = v ? s.get(from + k, 9) : s.get(9, from + k);
        const fmt = wb.styleOf(cell?.s).fmt;
        c.ask(`${cells.join(' | ')} ${dir} ${k}`, w, show(cell?.v) + (fmt && fmt !== 'General' ? ' ' + fmt : ''));
      });
    }
    c.done();
  });

  it('sorting', () => {
    const c = new Check('sort');
    for (const [cells, up, down] of read('sort.json') as [string[], number[], number[]][])
      for (const asc of [true, false]) {
        const wb = new Workbook();
        const s = wb.sheets[0];
        wb.transact('data', () =>
          cells.forEach((x, j) => {
            if (x === '=x') wb.setValue(s, j, 0, x);
            else if (x) applyInput(wb, s, j, 0, x);
            wb.setValue(s, j, 1, j);
          }),
        );
        sortRange(wb, s, { r1: 0, c1: 0, r2: cells.length - 1, c2: 1 }, [{ col: 0, asc }], false);
        c.ask(`${cells.join(' | ')} ${asc ? 'up' : 'down'}`, 's' + (asc ? up : down), 's' + cells.map((_x, j) => s.get(j, 1)?.v));
      }
    c.done();
  });

  it('formulas after inserting, deleting and moving cells', () => {
    const c = new Check('move');
    const [refs, ...rows] = read('move.json') as [string[], ...[[string, string & number, string & number], ...string[]][]];
    const rect = (t: string) => {
      const [a, b = a] = t.split(':').map((u) => parseCell(u)!);
      return { r1: a.r, c1: a.c, r2: b.r, c2: b.c };
    };
    for (const [[what, a, b], ...want] of rows) {
      const wb = new Workbook();
      const d = wb.sheets[0];
      d.name = 'D';
      const f = wb.addSheet('F');
      wb.setName('nm_1', 'D!$A$3');
      wb.setName('nm_2', 'D!$B$2:$D$4');
      wb.transact('data', () => refs.forEach((x, k) => applyInput(wb, f, k, 0, `=SUM(${x})`)));
      if (what === 'rows+') insertRows(wb, d, a - 1, b);
      if (what === 'rows-') deleteRows(wb, d, a - 1, b);
      if (what === 'cols+') insertCols(wb, d, a - 1, b);
      if (what === 'cols-') deleteCols(wb, d, a - 1, b);
      if (what === 'move') {
        const from = rect(a);
        wb.transact('data', () => {
          for (let r = from.r1; r <= from.r2; r++) for (let k = from.c1; k <= from.c2; k++) wb.setValue(d, r, k, 1);
        });
        moveRange(wb, d, from, d, rect(b).r1, rect(b).c1);
      }
      const got = [...refs.map((_x, k) => '=' + f.get(k, 0)?.f), ...['nm_1', 'nm_2'].map((n) => `${n}=${wb.getName(n)?.refers}`)];
      got.forEach((g, k) => c.ask(`${what} ${a} ${b}: ${refs[k] ?? 'name'} ${k}`, spell(want[k]), spell(g)));
    }
    c.done();
  });

  it('copied formulas', () => {
    const c = new Check('copy');
    const [to, ...rows] = read('copy.json') as string[][];
    for (const [f, ...want] of rows)
      to.forEach((t, k) => {
        const at = parseCell(t)!;
        c.ask(`${f} from C5 to ${t}`, spell(want[k]), spell('=' + shiftFormula(f, at.r - 4, at.c - 2)));
      });
    c.done();
  });

  it('conditional formatting', () => {
    const c = new Check('colors');
    const wb = readXlsx(new Uint8Array(readFileSync(DIR + 'colors.xlsx')));
    wb.recalcAll();
    const s = wb.sheets[0];
    const engine = new CFEngine(wb);
    const bgr = (h: string) => (h.slice(5) + h.slice(3, 5) + h.slice(1, 3)).toUpperCase();
    const near = (a: string, b: string) => [0, 2, 4].every((i) => Math.abs(parseInt(a.slice(i, i + 2), 16) - parseInt(b.slice(i, i + 2), 16)) <= 1);
    (read('colors.json') as string[][]).forEach(([name, ...want], col) =>
      want.forEach((w, r) => {
        const q = engine.evaluate(s, r, col);
        const got = `${bgr(q?.fill ?? '#ffffff')} ${bgr(q?.color ?? '#000000')}${q?.bold ? ' b' : ''}${q?.italic ? ' i' : ''}`;
        c.ask(`${col + 1} ${name}: row ${r + 1}`, w, got, near(w, got) && w.slice(6) === got.slice(6));
      }),
    );
    c.done();
  });
});
