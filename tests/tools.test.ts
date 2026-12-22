// Validation, links, Remove Duplicates, Text to Columns and Goal Seek.
import { describe, expect, it } from 'vitest';
import { FUNCS } from '../src/core/eval';
import { Workbook } from '../src/core/model';
import { applyInput } from '../src/core/ops';
import { brokenRule, goalSeek, isSafeUrl, linkAt, listChoices, parseLink, removeDuplicates, setValidation, splitOverwrites, splitText, textToColumns, validationAt } from '../src/core/tools';
import { readXlsx, writeXlsx } from '../src/core/xlsx';

const grid = (rows: string[][]) => {
  const wb = new Workbook();
  wb.transact('t', () => rows.forEach((row, r) => row.forEach((t, c) => t && applyInput(wb, wb.sheets[0], r, c, t))));
  return { wb, s: wb.sheets[0] };
};
const vals = (wb: Workbook, n: number, m: number) => Array.from({ length: n }, (_, r) => Array.from({ length: m }, (_, c) => wb.sheets[0].get(r, c)?.v ?? null));
const rect = (r1: number, c1: number, r2: number, c2: number) => ({ r1, c1, r2, c2 });

describe('data validation', () => {
  const { wb, s } = grid([['Yes', '5'], ['No', '10'], ['7', '20']]);
  const bad = (attrs: Record<string, string>, f1: string, text: string, f2?: string) => {
    setValidation(s, [rect(0, 5, 9, 5)], { attrs, f1, f2 });
    return !!brokenRule(wb, s, 1, 5, text);
  };
  it('checks lists', () => {
    expect(bad({ type: 'list' }, '"Yes,No, 7"', 'yes')).toBe(false);
    expect(listChoices(wb, s, 0, 5)).toEqual(['Yes', 'No', '7']);
    expect(bad({ type: 'list' }, '"Yes,No"', 'Maybe')).toBe(true);
    expect(bad({ type: 'list' }, '$A$1:$A$3', 'No')).toBe(false);
    expect(bad({ type: 'list' }, '$A$1:$A$3', '7')).toBe(false);
    expect(bad({ type: 'list' }, '$A$1:$A$3', '8')).toBe(true);
    expect(bad({ type: 'list' }, '$A$1:$A$3', '')).toBe(false);
  });
  it('checks numbers, dates, lengths and formulas', () => {
    expect(bad({ type: 'whole' }, '1', '5', '10')).toBe(false);
    expect(bad({ type: 'whole' }, '1', '5.5', '10')).toBe(true);
    expect(bad({ type: 'whole' }, '1', 'five', '10')).toBe(true);
    expect(bad({ type: 'decimal', operator: 'lessThan' }, 'B1', '9')).toBe(false); // B2 (10) for the second row
    expect(bad({ type: 'decimal', operator: 'lessThan' }, 'B1', '11')).toBe(true);
    expect(bad({ type: 'date', operator: 'greaterThan' }, '45292', '1/2/2024')).toBe(false);
    expect(bad({ type: 'textLength', operator: 'lessThanOrEqual' }, '3', 'abcd')).toBe(true);
    expect(bad({ type: 'custom' }, 'LEN(F1)>2', 'abc')).toBe(false);
    expect(bad({ type: 'custom' }, 'LEN(F1)>2', 'ab')).toBe(true);
    expect(s.get(1, 5)).toBeUndefined();
  });
  it('replaces part of an older rule and keeps its references right', () => {
    setValidation(s, [rect(0, 5, 9, 5)], { attrs: { type: 'decimal', operator: 'equal' }, f1: 'B1' });
    setValidation(s, [rect(0, 5, 1, 5)], null);
    expect(validationAt(s, 0, 5)).toBeUndefined();
    expect(validationAt(s, 2, 5)!.f1).toBe('B3');
    const again = readXlsx(writeXlsx(wb)).sheets[0];
    expect(validationAt(again, 5, 5)!.attrs.type).toBe('decimal');
  });
});

describe('links', () => {
  const { wb, s } = grid([['=HYPERLINK("https://example.com/a","go")', '=HYPERLINK("#B2")']]);
  it('understands addresses', () => {
    expect(parseLink(wb, s, 'example.com/x')).toEqual({ url: 'https://example.com/x' });
    expect(parseLink(wb, s, 'me@example.com')).toEqual({ url: 'mailto:me@example.com' });
    expect(parseLink(wb, s, 'Sheet1!A5')).toEqual({ place: 'Sheet1!A5' });
    expect(linkAt(wb, s, 0, 0)).toEqual({ url: 'https://example.com/a' });
    expect(s.get(0, 0)!.v).toBe('go');
    expect(linkAt(wb, s, 0, 1)).toEqual({ place: 'B2' });
  });
  it('only lets web and mail addresses out', () => {
    expect(['https://a.b', 'http://a.b/c?d=e&f', 'mailto:a@b.c'].every(isSafeUrl)).toBe(true);
    expect(['file:///c:/x.exe', 'javascript:alert(1)', 'C:\\x.exe', 'https://a b', 'ms-calculator:'].some(isSafeUrl)).toBe(false);
  });
});

describe('data tools', () => {
  it('removes duplicate rows and moves notes and formulas', () => {
    const { wb, s } = grid([['k', 'v'], ['a', '1'], ['A', '1'], ['b', '=1+1'], ['a', '2']]);
    s.comments.push({ r: 3, c: 0, author: '', text: 'n' }, { r: 2, c: 0, author: '', text: 'gone' });
    expect(removeDuplicates(wb, s, rect(0, 0, 4, 1), [0, 1], true)).toEqual({ removed: 1, kept: 3 });
    expect(vals(wb, 5, 2)).toEqual([['k', 'v'], ['a', 1], ['b', 2], ['a', 2], [null, null]]);
    expect(s.comments).toEqual([{ r: 2, c: 0, author: '', text: 'n' }]);
    wb.undo();
    expect(vals(wb, 5, 1).flat()).toEqual(['k', 'a', 'A', 'b', 'a']);
    expect(s.comments.length).toBe(2);
  });
  it('splits text', () => {
    expect(splitText('a,"b,c",,d', [','], false)).toEqual(['a', 'b,c', '', 'd']);
    expect(splitText('a  b', [' '], true)).toEqual(['a', 'b']);
    const { wb, s } = grid([['x;1;2/3/2024'], ['y;2'], ['z', 'taken']]);
    expect(splitOverwrites(wb, s, rect(0, 0, 2, 0), [';'], false)).toBe(false);
    expect(textToColumns(wb, s, rect(0, 0, 2, 0), [';'], false)).toEqual(rect(0, 0, 2, 2));
    expect(vals(wb, 3, 3)).toEqual([['x', 1, 45325], ['y', 2, null], ['z', 'taken', null]]);
  });
  it('seeks a goal and leaves the sheet alone', () => {
    const { wb, s } = grid([['3', '=A1^2+A1', '=PMT(A2/12,360,-100000)'], ['0.05']]);
    const res = goalSeek(wb, s, { r: 0, c: 1 }, 30, { r: 0, c: 0 });
    expect(res.found).toBe(true);
    expect(res.input).toBe(5);
    expect(s.get(0, 0)!.v).toBe(3);
    expect(s.get(0, 1)!.v).toBe(12);
    expect(goalSeek(wb, s, { r: 0, c: 2 }, 900, { r: 1, c: 0 }).input).toBeCloseTo(0.1026, 3);
    expect(goalSeek(wb, s, { r: 0, c: 1 }, -5, { r: 0, c: 0 }).found).toBe(false);
  });
});

it('every function in the ribbon menus exists', async () => {
  const src = ((await import('../src/ui/ribbon.ts?raw' as string)) as { default: string }).default;
  const block = src.slice(src.indexOf('const CATEGORIES'), src.indexOf('};', src.indexOf('const CATEGORIES')));
  const names = Array.from(block.matchAll(/'([A-Z][A-Z\d.]*)'/g), (m) => m[1]);
  expect(names.filter((n) => !FUNCS.has(n))).toEqual([]);
  expect(names.length).toBeGreaterThan(200);
});
