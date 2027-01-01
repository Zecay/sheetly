// Bugs found by the random testers (npm run fuzz, npm run fuzz:ui), kept here so they stay fixed.
import { describe, expect, it } from 'vitest';
import { Workbook } from '../src/core/model';
import { applyInput, applyStyle, currentRegion, deleteRows, sortRange } from '../src/core/ops';
import { writeCSV } from '../src/core/csv';
import { formatValue } from '../src/core/numfmt';
import { readHTML } from '../src/core/import';
import { writeHTML, writeOds } from '../src/core/export';
import { readXlsx, writeXlsx } from '../src/core/xlsx';
import { excelFile } from './excelfile';
import { play, session } from './fuzz/engine';
import { get, put } from './stress/helpers';

const calc = (cells: Record<string, string>, ask: string) => {
  const wb = new Workbook();
  for (const [k, v] of Object.entries(cells)) wb.transact('t', () => put(wb, wb.sheets[0], k, v));
  return get(wb, wb.sheets[0], ask);
};

describe('found by the random testers', () => {
  it('functions work inside @( )', () => {
    expect(calc({ A1: 'abc', B1: '=@(1+LEN(A1))' }, 'B1')).toBe(4);
    expect(calc({ B1: '=@(0>=LEN(1/0))' }, 'B1')).toBe('#DIV/0!');
  });
  it('whole columns count every row', () => {
    expect(calc({ A1: 'x', B1: '=SUMPRODUCT(--(A:A=""))' }, 'B1')).toBe(1048575);
    expect(calc({ A1: '1', B1: '5', C1: '=SUM(IF(A:A=1,B:B,0))' }, 'C1')).toBe(5);
    expect(calc({ A1: 'x', C1: '=A:A&"y"' }, 'C1')).toBe('#SPILL!');
  });
  it('finds circular formulas in any order', () => {
    const cells = { A1: '=B1+C1', B1: '=C1', C1: '=D1', D1: '=A1+B1' };
    for (const order of [['A1', 'B1', 'C1', 'D1'], ['D1', 'C1', 'B1', 'A1'], ['C1', 'A1', 'D1', 'B1']]) {
      const c = Object.fromEntries(order.map((k) => [k, cells[k as keyof typeof cells]]));
      for (const k of order) expect(calc(c, k), order.join() + ' ' + k).toBe('#CIRC!');
    }
  });
  it('a result that would fill its own input is circular', () => {
    expect(calc({ G1: '1', E3: '=SEQUENCE(1,3)&G3' }, 'E3')).toBe('#CIRC!');
  });
  it('huge numbers do not run forever', () => {
    expect(calc({ A1: '=COMBIN(1E15,5E14)' }, 'A1')).toBe('#NUM!');
    expect(calc({ A1: '=POISSON(1E15,3,TRUE)' }, 'A1')).toBeCloseTo(1, 10);
    expect(calc({ A1: '=POISSON.DIST(800,800,FALSE)' }, 'A1')).toBeCloseTo(0.0141033, 6);
    expect(calc({ A1: '=NETWORKDAYS(1E16,1E16+10)' }, 'A1')).toBe('#NUM!');
  });
  it('merges that shrink to one cell go away', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    s.merges = [{ r1: 1, c1: 0, r2: 2, c2: 0 }];
    deleteRows(wb, s, 2, 1);
    expect(s.merges).toEqual([]);
  });
  it('table headers stay text and different', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    wb.transact('t', () => applyInput(wb, s, 0, 1, '2024'));
    expect(s.get(0, 1)?.v).toBe('2024');
    wb.transact('t', () => applyInput(wb, s, 0, 2, '2024'));
    expect(s.get(0, 2)?.v).toBe('20242');
    expect(() => wb.transact('t', () => applyInput(wb, s, 0, 0, '=1+1'))).toThrow();
  });
  it('saves @{...} and dates outside the calendar', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('t', () => {
      put(wb, s, 'A1', '=MAX(@{1,2;3,4},0)');
      put(wb, s, 'A2', '99999999999999');
      applyStyle(wb, s, { r1: 1, c1: 0, r2: 1, c2: 0 }, { fmt: 'm/d/yyyy' });
    });
    expect(readXlsx(writeXlsx(wb)).sheets[0].get(0, 0)?.v).toBe(1);
    expect(writeOds(wb).length).toBeGreaterThan(100);
  });
  it('opens the web page of an empty workbook again', () => {
    expect(readHTML(writeHTML(new Workbook(), 'x')).sheets.length).toBe(1);
  });
  it('finds the end of long lists quickly', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    for (let r = 0; r < 150_000; r++) s.cells.set(r * 16384, { v: r });
    s.recomputeBounds();
    const t = performance.now();
    expect(currentRegion(s, 5, 0)).toEqual({ r1: 0, c1: 0, r2: 149_999, c2: 0 });
    expect(performance.now() - t).toBeLessThan(2000);
  });
  it('stacks ranges at their full size, blank cells included', () => {
    expect(calc({ A1: '1', B5: '=COLUMNS(VSTACK(1,D4:F5))' }, 'B5')).toBe(3);
    expect(calc({ A1: '1', B5: '=ROWS(TRANSPOSE(D4:F5))' }, 'B5')).toBe(3);
    expect(calc({ A1: '1', B5: '=ROWS(VSTACK(A:A,1))' }, 'B5')).toBe(6);
  });
  it('one value near the last row does not fill a web page with blanks', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('t', () => (put(wb, s, 'A1', 'top'), put(wb, s, 'S1048000', 'end')));
    const html = writeHTML(wb, 'x');
    expect(html.length).toBeLessThan(40_000_000);
    expect(html).toContain('>end</td></tr>');
  }, 30_000);
  it('one value in a far corner saves to .csv and sorts quickly', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('t', () => (put(wb, s, 'A1', '2'), put(wb, s, 'A2', '1'), put(wb, s, 'BYB1048000', 'end')));
    expect(writeCSV(wb, s)).toMatch(/^\uFEFF?2\r\n1\r\n[\r\n,]*end\r\n$/);
    sortRange(wb, s, { r1: 0, c1: 0, r2: 1048575, c2: 0 }, [{ col: 0, asc: true }], false);
    expect([s.get(0, 0)?.v, s.get(1, 0)?.v]).toEqual([1, 2]);
  }, 20_000);
  it('renaming a table column to a name with spaces around it can be undone', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    const sum = () => Array.from(s.cells.values()).filter((c) => c.f?.startsWith('SUM(Table1')).map((c) => [c.f, c.v]);
    const before = sum();
    const at = s.tables[0].columns.findIndex((c) => c.name === 'Pay');
    wb.transact('t', () => applyInput(wb, s, s.tables[0].rect.r1, s.tables[0].rect.c1 + at, '  pad '));
    expect(sum()).toEqual([['SUM(Table1[[  pad ]])', 30]]);
    wb.undo();
    expect(sum()).toEqual(before);
  });
  it('formatting many cells is quick, also with many spilled results', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('t', () => {
      for (let c = 1; c < 1500; c++) applyInput(wb, s, 0, c, '=$A$9:$A$10*2');
    });
    const t = performance.now();
    wb.transact('t', () => applyStyle(wb, s, { r1: 20, c1: 0, r2: 1000, c2: 150 }, { bold: true }));
    wb.transact('t', () => {
      for (let r = 20; r < 1000; r++) for (let c = 0; c < 150; c++) wb.setValue(s, r, c, r);
    });
    expect(performance.now() - t).toBeLessThan(5000);
    wb.transact('t', () => put(wb, s, 'C2', 'x'));
    expect(get(wb, s, 'C1')).toBe('#SPILL!');
  }, 30_000);
  it('a formula that waits for a sheet works once the sheet is there', () => {
    const wb = new Workbook();
    wb.transact('t', () => put(wb, wb.sheets[0], 'A1', "='New'!B2+1"));
    expect(get(wb, wb.sheets[0], 'A1')).toBe('#REF!');
    wb.transact('t', () => wb.addSheet('New'));
    expect(get(wb, wb.sheets[0], 'A1')).toBe(1);
  });
  it('numbers too large for a date show as #####', () => {
    expect(formatValue(999999999999, 'd-mmm-yy').text).toMatch(/^#+$/);
    expect(formatValue(2958465, 'm/d/yyyy').text).toBe('12/31/9999');
  });
  it('plays a few random sessions', () => {
    for (let seed = 1; seed <= 15; seed++) expect(play(seed, session(seed)).error, `npm run fuzz -- seed=${seed}`).toBeNull();
  }, 60_000);
});

it('results far too large give an error and do not take all memory', { timeout: 60000 }, () => {
  const wb = new Workbook();
  const s = wb.sheets[0];
  const at = (f: string) => {
    applyInput(wb, s, 20, 20, '=' + f);
    return String(s.get(20, 20)?.v);
  };
  applyInput(wb, s, 0, 0, '1');
  expect(at('VSTACK(A:A/1,2:3)')).toBe('#NUM!');
  expect(at('SUM(2:3*SEQUENCE(1000000))')).toBe('#VALUE!');
  expect(at('SUM(A:A*2:2)')).toBe('#VALUE!');
  expect(at('SUM((A:A=1)*{1,2,3})')).toBe('6');
  expect(at('SUM(VSTACK(A1:A9,A1:A9))')).toBe('2');
  const long = 'REPT("a",32767)';
  expect(['LEN(' + long + '&"b")', `LEN(CONCATENATE(${long},"b"))`, `SUBSTITUTE(${long},"a","bb")`, `REPLACE(${long},1,1,"xy")`, 'CONCAT(SEQUENCE(20000))', `TEXTJOIN(",",TRUE,${long},"b")`].map(at)).toEqual(['32767', '32767', '#VALUE!', '#VALUE!', '#CALC!', '#CALC!']);
});
