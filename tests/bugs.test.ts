// Regression tests for bugs found while reviewing the code, plus the spilling and saving of array formulas.
import { describe, expect, it } from 'vitest';
import { parseCell, parseRect } from '../src/core/addr';
import { readOds } from '../src/core/import';
import { writeOds } from '../src/core/export';
import { editText } from '../src/core/input';
import { Sheet, Workbook } from '../src/core/model';
import {
  FindOpts, applyFilter, applyInput, cellMatches, clearRange, copyRange, deleteRows, displayText, duplicateSheet, fillRange, insertRows, pasteClip, removeFilter, replaceInCell,
} from '../src/core/ops';
import { fromJSON, toJSON } from '../src/core/serialize';
import { FErr, ymdToSerial } from '../src/core/values';
import { readXlsx, writeXlsx } from '../src/core/xlsx';

const put = (wb: Workbook, ref: string, text: string, s: Sheet = wb.sheets[0]) => {
  const p = parseCell(ref)!;
  wb.transact('t', () => applyInput(wb, s, p.r, p.c, text));
};
const get = (wb: Workbook, ref: string, s: Sheet = wb.sheets[0]) => {
  const p = parseCell(ref)!;
  const v = s.get(p.r, p.c)?.v ?? null;
  return v instanceof FErr ? v.code : v;
};
const book = (cells: Record<string, string> = {}) => {
  const wb = new Workbook();
  for (const k in cells) put(wb, k, cells[k]);
  return wb;
};
const DATA = { A1: 'abc', A2: '5', A3: '7', B1: "'5", B2: 'x', B3: 'y' };
const calc = (f: string, cells: Record<string, string> = DATA) => {
  const wb = book(cells);
  put(wb, 'M20', f);
  return get(wb, 'M20');
};
const col = (wb: Workbook, c: string, n: number, s?: Sheet) => Array.from({ length: n }, (_, i) => get(wb, c + (i + 1), s));

describe('formula bugs', () => {
  it.each([
    // a cell given as an argument is a reference, not its value
    ['=SUM(A1,A2)', 5], ['=AVERAGE(A2,C1)', 5], ['=COUNTA(C1)', 0], ['=COUNT(B1)', 0], ['=COUNTIF(A2,5)', 1], ['=MAX(A1,A2)', 5], ['=COUNTBLANK(C1)', 1], ['=OR(A1,A2=5)', true],
    // criteria
    ['=COUNTIF(A1:A10,"")', 7], ['=COUNTIF(A1:A10,"<>x")', 10], ['=COUNTIF(B1:B3,5)', 1], ['=COUNTIF(A:A,"")', 1048573], ['=COUNTIF(A1:A3,C9)', 0],
    ['=SUMIF(C1:C5,"",A1:A5)', 12], ['=COUNTIF(A1:A3,">5")', 1],
    // numbers
    ['=RIGHT("abc",0.5)', ''], ['=TRUNC(4.35,2)', 4.35], ['=TRUNC(-4.7)', -4], ['=1.1*3=3.3', true], ['=EXP(1000)', '#NUM!'], ['=1e308*10', '#NUM!'],
    ['=MODE(1,2,2,1)', 1], ['=CEILING(2.5,-2)', '#NUM!'], ['=CEILING(1.1,0.1)', 1.1], ['=FLOOR(2,0)', '#DIV/0!'], ['=LOOKUP(5,A2:B3)', 'x'],
    // dates
    ['=ISERROR(DATEVALUE("2/30/2024"))', true], ['=WEEKDAY(DATE(2024,1,1),11)', 1], ['=WEEKDAY(DATE(2024,1,7),11)', 7], ['=WEEKDAY(DATE(2024,1,7),17)', 1],
    ['=DATEDIF(DATE(2020,3,10),DATE(2024,3,5),"YD")', 361],
    // array constants
    ['=SUM({1,2;3,4})', 10], ['=SUM({-1,"a",TRUE})', -1], ['=VLOOKUP(2,{1,"a";2,"b"},2,FALSE)', 'b'], ['=MATCH(C1,{1,0},0)', 2],
    ['=NUMBERVALUE("1.234,5",",",".")', 1234.5],
  ] as [string, unknown][])('%s', (f, want) => expect(calc(f)).toBe(want));
  it('keeps impossible dates as text', () => {
    const wb = book({ A1: '2/30/2024', A2: '2/29/2024' });
    expect(get(wb, 'A1')).toBe('2/30/2024');
    expect(get(wb, 'A2')).toBe(45351);
  });
  it('works out what is typed in manual calculation mode', () => {
    const wb = book();
    wb.autoCalc = false;
    put(wb, 'A1', '=1+1');
    expect(get(wb, 'A1')).toBe(2);
  });
});

describe('editing bugs', () => {
  const o: FindOpts = { what: '1', matchCase: false, wholeCell: false, inFormulas: false, allSheets: false, byRows: true };
  it('shows a time without a date in the formula bar', () => {
    const wb = book({ A1: '10:30' });
    expect(editText(wb.sheets[0].get(0, 0), wb.styleOf(wb.sheets[0].get(0, 0)!.s))).toBe('10:30:00');
  });
  it('reads fractions and days without a year', () => {
    const y = new Date().getFullYear();
    const wb = book({ A1: '1 1/2', A2: 'Jan 5', A3: '5-Jan', A4: 'Mar 2024', A5: 'Item 5', A6: '2/30', A7: 'Jan 40' });
    expect(col(wb, 'A', 7)).toEqual([1.5, ymdToSerial(y, 1, 5), ymdToSerial(y, 1, 5), 45352, 'Item 5', ymdToSerial(1930, 2, 1), ymdToSerial(1940, 1, 1)]);
    expect(displayText(wb, wb.sheets[0].get(0, 0))).toBe('1 1/2');
  });
  it('replaces without losing hidden decimals, and knows wildcards', () => {
    const wb = book({ A1: '1234.5678', B1: 'hello' });
    const s = wb.sheets[0];
    wb.setStyle(s, 0, 0, wb.patchStyle(0, { fmt: '0.0' }));
    replaceInCell(wb, s, 0, 0, o, '2');
    expect(get(wb, 'A1')).toBe(2234.5678);
    expect(cellMatches(wb, s.get(0, 1)!, { ...o, what: 'h*', wholeCell: true })).toBe(true);
    expect(cellMatches(wb, s.get(0, 1)!, { ...o, what: 'e*', wholeCell: true })).toBe(false);
    expect(cellMatches(wb, s.get(0, 1)!, { ...o, what: 'h~*' })).toBe(false);
    replaceInCell(wb, s, 0, 1, { ...o, what: 'l?' }, 'X');
    expect(get(wb, 'B1')).toBe('heXo');
  });
  it('fills Apr, May and single dates', () => {
    const wb = book({ A1: 'Apr', A2: 'May', B1: '1/5/2024', C1: '3' });
    const s = wb.sheets[0];
    fillRange(wb, s, { r1: 0, c1: 0, r2: 1, c2: 0 }, 'down', 1);
    fillRange(wb, s, { r1: 0, c1: 1, r2: 0, c2: 2 }, 'down', 2);
    expect(get(wb, 'A3')).toBe('Jun');
    expect(displayText(wb, s.get(2, 1))).toBe('1/7/2024');
    expect(get(wb, 'C3')).toBe(3);
  });
  it('turns references when transposing', () => {
    const wb = book({ A6: '=B6+$C$1' });
    const s = wb.sheets[0];
    pasteClip(wb, s, 8, 0, copyRange(wb, s, { r1: 5, c1: 0, r2: 5, c2: 0 }), wb, 'transpose');
    expect(s.get(8, 0)!.f).toBe('A10+$C$1');
  });
  it('gives rows their height back after a filter', () => {
    const wb = book({ A1: 'h', A2: 'a', A3: 'b' });
    const s = wb.sheets[0];
    s.rows.set(2, 50);
    s.filter = { rect: { r1: 0, c1: 0, r2: 2, c2: 0 }, cols: new Map([[0, new Set(['a'])]]) };
    applyFilter(wb, s);
    expect(s.rows.sizes.get(2)).toBe(0);
    removeFilter(wb, s);
    expect(s.rows.sizes.get(2)).toBe(50);
  });
  it('shrinks frozen panes with deleted rows', () => {
    const wb = book();
    const s = wb.sheets[0];
    s.freezeRows = 3;
    deleteRows(wb, s, 1, 5);
    expect(s.freezeRows).toBe(1);
  });
});

describe('spilled arrays', () => {
  it('spills, updates dependents, shrinks and blocks', () => {
    const wb = book({ A1: '3', C1: '=SEQUENCE(A1)', E1: '=SUM(C1#)', F1: '=C3*10' });
    expect(col(wb, 'C', 4)).toEqual([1, 2, 3, null]);
    expect(get(wb, 'E1')).toBe(6);
    expect(get(wb, 'F1')).toBe(30);
    put(wb, 'A1', '2');
    expect(col(wb, 'C', 3)).toEqual([1, 2, null]);
    expect([get(wb, 'E1'), get(wb, 'F1')]).toEqual([3, 0]);
    put(wb, 'C2', 'x');
    expect(col(wb, 'C', 2)).toEqual(['#SPILL!', 'x']);
    wb.undo();
    expect(col(wb, 'C', 2)).toEqual([1, 2]);
    wb.transact('clear', () => clearRange(wb, wb.sheets[0], parseRect('C2')!, 'contents'));
    expect(col(wb, 'C', 2)).toEqual([1, 2]);
    wb.transact('clear', () => clearRange(wb, wb.sheets[0], parseRect('C1')!, 'contents'));
    expect(col(wb, 'C', 2)).toEqual([null, null]);
    wb.undo();
    expect(col(wb, 'C', 2)).toEqual([1, 2]);
  });
  it('spills plain ranges and lifted functions', () => {
    const wb = book({ A1: '1', A2: 'bb', A3: '=2+1', C1: '=A1:A3', D1: '=LEN(A1:A3)', E1: '=IF(LEN(A1:A3)>1,"long","short")', F1: '=@A1:A3' });
    expect(col(wb, 'C', 3)).toEqual([1, 'bb', 3]);
    expect(col(wb, 'D', 3)).toEqual([1, 2, 1]);
    expect(col(wb, 'E', 3)).toEqual(['short', 'long', 'short']);
    expect(col(wb, 'F', 2)).toEqual([1, null]);
  });
  it('chains arrays and survives inserted rows and copies', () => {
    const wb = book({ A1: 'b', A2: 'a', A3: 'b', C1: '=SORT(UNIQUE(A1:A3))', D1: '=C1#&"!"' });
    const s = wb.sheets[0];
    expect(col(wb, 'D', 3)).toEqual(['a!', 'b!', null]);
    insertRows(wb, s, 0, 1);
    expect(col(wb, 'D', 4)).toEqual([null, 'a!', 'b!', null]);
    const copy = duplicateSheet(wb, s);
    expect(col(wb, 'D', 4, copy)).toEqual([null, 'a!', 'b!', null]);
    pasteClip(wb, s, 0, 6, copyRange(wb, s, parseRect('C1:C3')!), wb, 'values');
    expect(col(wb, 'G', 3)).toEqual([null, 'a', 'b']);
    pasteClip(wb, s, 0, 7, copyRange(wb, s, parseRect('C1:C3')!), wb);
    expect(get(wb, 'H2')).not.toBe('#SPILL!');
  });
  it('follows INDIRECT and OFFSET', () => {
    const wb = book({ A1: '=1+B9', C1: '=INDIRECT("A"&1)*2', D1: '=SUM(OFFSET(A1,0,0,2,1))', A2: '5' });
    put(wb, 'B9', '10');
    expect(get(wb, 'C1')).toBe(22);
    expect(get(wb, 'D1')).toBe(16);
  });
  const src = { A1: 'b', A2: 'a', A3: 'c', C1: '=SORT(A1:A3)', D1: '=SUM(LEN(A1:A3)*2)', E1: '=LET(x,2,x*3)', F1: '=ROWS(C1#)', G2: '=@A1:A3', H1: '={1,2;3,4}' };
  it.each([
    ['xlsx', (wb: Workbook) => readXlsx(writeXlsx(wb))],
    ['sheetly', (wb: Workbook) => fromJSON(toJSON(wb)).wb],
    ['ods', (wb: Workbook) => readOds(writeOds(wb))],
  ] as [string, (wb: Workbook) => Workbook][])('round trips through .%s', (kind, trip) => {
    const wb = trip(book(src));
    expect(col(wb, 'C', 4)).toEqual(['a', 'b', 'c', null]);
    expect([get(wb, 'D1'), get(wb, 'E1'), get(wb, 'F1'), get(wb, 'G2'), get(wb, 'I2')]).toEqual([6, 6, 3, 'a', 4]);
    expect(wb.sheets[0].get(1, 2)?.sp).toBeDefined();
    if (kind !== 'ods') {
      for (const [k, f] of Object.entries(src)) if (f.startsWith('=')) expect('=' + wb.sheets[0].get(parseCell(k)!.r, parseCell(k)!.c)!.f).toBe(f);
    }
  });
  it('writes the names and marks Excel expects', async () => {
    const { unzipSync, strFromU8 } = await import('fflate');
    const z = unzipSync(writeXlsx(book(src)));
    const xml = strFromU8(z['xl/worksheets/sheet1.xml']);
    expect(xml).toContain('<c r="C1" cm="1" t="str"><f t="array" ref="C1:C3">_xlfn._xlws.SORT(A1:A3)</f><v>a</v></c>');
    expect(xml).toContain('_xlfn.LET(_xlpm.x,2,_xlpm.x*3)');
    expect(xml).toContain('ROWS(_xlfn.ANCHORARRAY(C1))');
    expect(xml).toContain('<f>_xlfn.SINGLE(A1:A3)</f>');
    expect(strFromU8(z['xl/metadata.xml'])).toContain('fDynamic="1"');
    expect(strFromU8(z['[Content_Types].xml'])).toContain('/xl/metadata.xml');
  });
  it('keeps one-cell results of formulas from older files', async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import('fflate');
    const z = unzipSync(writeXlsx(book({ A1: '1', A2: '2', C2: '=1' })));
    const p = 'xl/worksheets/sheet1.xml';
    z[p] = strToU8(strFromU8(z[p]).replace('<f>1</f>', '<f>A1:A2*2</f>'));
    const wb = readXlsx(zipSync(z));
    expect([get(wb, 'C2'), get(wb, 'C3')]).toEqual([4, null]);
    expect(strFromU8(unzipSync(writeXlsx(wb))[p])).toContain('<f>A1:A2*2</f>');
  });
});

describe('new functions', () => {
  const near = (f: string, want: number, cells?: Record<string, string>) => expect(calc(f, cells) as number, f).toBeCloseTo(want, 5);
  it('finance', () => {
    near('=PMT(0.08/12,10,10000)', -1037.032089);
    near('=FV(0.06/12,10,-200,-500,1)', 2581.403374);
    near('=PV(0.08/12,240,500,,0)', -59777.145851);
    near('=NPER(0.01,-100,-1000,10000,1)', 59.673865);
    near('=RATE(48,-200,8000)', 0.007701472);
    near('=IPMT(0.1/12,1,36,8000)', -66.666667);
    near('=PPMT(0.1/12,1,24,2000)', -75.623186);
    near('=CUMIPMT(0.09/12,360,125000,13,24,0)', -11135.232131);
    near('=CUMPRINC(0.09/12,360,125000,13,24,0)', -934.107123);
    near('=NPV(0.1,-10000,3000,4200,6800)', 1188.443412);
    near('=IRR({-70000,12000,15000,18000,21000,26000})', 0.086630948);
    near('=XIRR({-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})', 0.373362535);
    near('=XNPV(0.09,{-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})', 2086.647602);
    near('=EFFECT(0.0525,4)', 0.053542667);
    near('=DDB(2400,300,10,2)', 384);
    near('=SYD(30000,7500,10,1)', 4090.909091);
  });
  it('statistics', () => {
    near('=NORM.DIST(42,40,1.5,TRUE)', 0.9087888);
    near('=NORM.S.INV(0.9)', 1.281551566);
    near('=BINOM.DIST(6,10,0.5,FALSE)', 0.205078125);
    near('=POISSON.DIST(2,5,TRUE)', 0.124652019);
    near('=CORREL({3,2,4,5,6},{9,7,12,15,17})', 0.997054486);
    near('=SLOPE({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})', 0.305555556);
    near('=FORECAST(30,{6,7,9,15,21},{20,28,31,38,40})', 10.607253);
    near('=PERCENTILE({1,3,2,4},0.3)', 1.9);
    near('=QUARTILE({1,2,4,7,8,9,10,12},1)', 3.5);
    near('=PERCENTRANK({13,12,11,8,4,3,2,1,1,1},2)', 0.333);
    near('=SKEW({3,4,5,2,3,4,5,6,4,7})', 0.359543071);
    near('=KURT({3,4,5,2,3,4,5,6,4,7})', -0.151799637);
    near('=RANK.AVG(94,{89,88,92,101,94,97,95})', 4);
    near('=MDETERM({1,3,8,5;1,3,6,1;1,1,1,0;7,3,10,2})', 88);
    near('=SUM(MMULT({1,3;7,2},{2,0;0,2}))', 26);
  });
  it.each([
    ['=TEXTBEFORE("a-b-c","-",2)', 'a-b'], ['=TEXTAFTER("a-b-c","-",-1)', 'c'], ['=COLUMNS(TEXTSPLIT("a,b;c",",",";"))', 2], ['=FIXED(1234.567,1)', '1,234.6'], ['=DOLLAR(-1234.5)', '($1,234.50)'],
    ['=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1))', 110], ['=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),DATE(2012,11,22))', 109], ['=TEXT(WORKDAY(DATE(2008,10,1),151),"m/d/yyyy")', '4/30/2009'],
    ['=WEEKNUM(DATE(2012,3,9))', 10], ['=WEEKNUM(DATE(2012,3,9),2)', 11], ['=ISOWEEKNUM(DATE(2012,3,9))', 10], ['=DAYS360(DATE(2011,1,30),DATE(2011,2,1))', 1],
    ['=ROUND(YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1),8)', 0.57650273], ['=ADDRESS(2,3)', '$C$2'], ['=ADDRESS(2,3,4,TRUE,"My Sheet")', "'My Sheet'!C2"],
    ['=MROUND(10,3)', 9], ['=EVEN(-1)', -2], ['=ODD(1.5)', 3], ['=COMBIN(8,2)', 28], ['=GCD(24,36)', 12], ['=LCM(24,36)', 72], ['=FACT(5)', 120], ['=CEILING.MATH(-5.5,2,-1)', -6],
    ['=SUBTOTAL(9,A2:A3)', 12], ['=AGGREGATE(9,6,A2:A3)', 12], ['=SUM(FILTER(A1:A3,ISNUMBER(A1:A3)))', 12], ['=FILTER(A1:A3,A1:A3="q")', '#CALC!'], ['=FILTER(A1:A3,A1:A3="q","none")', 'none'],
    ['=INDEX(SORTBY({"a","b","c"},{3,1,2}),1)', 'b'], ['=SUM(TAKE({1,2,3;4,5,6},1))', 6], ['=SUM(DROP({1;2;3},-1))', 3], ['=ROWS(VSTACK({1,2},{3,4}))', 2], ['=COUNTA(TOCOL({1,2;3,4}))', 4], ['=ISFORMULA(A1)', false],
    ['=TYPE({1,2})', 64], ['=SUM(CHOOSECOLS({1,2,3;4,5,6},1,-1))', 14], ['=UNICHAR(8364)', '€'],
  ] as [string, unknown][])('%s', (f, want) => expect(calc(f)).toBe(want));
  it('SUBTOTAL leaves out filtered rows', () => {
    const wb = book({ A1: 'h', A2: '1', A3: '2', B1: '=SUBTOTAL(9,A2:A3)' });
    wb.transact('hide', () => wb.sheets[0].rows.set(1, 0), true);
    expect(get(wb, 'B1')).toBe(2);
  });
  it('hidden sheets survive files', () => {
    const wb = book();
    wb.addSheet('Two').hidden = true;
    expect(readXlsx(writeXlsx(wb)).sheets.map((s) => s.hidden)).toEqual([false, true]);
    expect(fromJSON(toJSON(wb)).wb.sheets.map((s) => s.hidden)).toEqual([false, true]);
  });
});
