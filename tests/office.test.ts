// What was wrong between Sheetly, Excel and Word: files and tables that go from one to the other.
import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { rangeHTML, writeOds, writeXls } from '../src/core/export';
import { clipTable, readHTML, readOds, readXls } from '../src/core/import';
import { CellStyle, Workbook } from '../src/core/model';
import { applyInput, copyRange, displayText, pasteClip, pasteTable } from '../src/core/ops';
import { fromJSON, toJSON } from '../src/core/serialize';
import { readXlsx, writeXlsx } from '../src/core/xlsx';

function book(cells: Record<string, [string | number, CellStyle?]>): Workbook {
  const wb = new Workbook();
  wb.transact('x', () => {
    for (const [at, [v, st]] of Object.entries(cells)) {
      const [r, c] = [parseInt(at.slice(1), 10) - 1, at.charCodeAt(0) - 65];
      if (typeof v === 'number') wb.setValue(wb.sheets[0], r, c, v);
      else applyInput(wb, wb.sheets[0], r, c, v);
      if (st) wb.setStyle(wb.sheets[0], r, c, wb.styleIndex(st));
    }
  });
  return wb;
}
const text = (wb: Workbook, r: number, c: number, sheet = 0) => displayText(wb, wb.sheets[sheet].get(r, c));
const style = (wb: Workbook, r: number, c: number) => wb.styleOf(wb.sheets[0].get(r, c)?.s);
/** The same .xlsx with one of its parts changed. */
const edit = (x: Uint8Array, part: string, f: (s: string) => string) => {
  const z = unzipSync(x);
  z[part] = strToU8(f(strFromU8(z[part])));
  return zipSync(z);
};

describe('.xlsx', () => {
  it("keeps the file's own standard font", () => {
    const made = edit(writeXlsx(book({ A1: ['x'], A2: ['y', { bold: true }], A3: ['z', { font: 'Calibri' }] })), 'xl/styles.xml', (s) => s.replace(/<name val="Calibri"\/>/g, '<name val="Aptos Narrow"/>').replace(/<scheme val="minor"\/>/g, ''));
    const wb = readXlsx(made);
    expect(wb.baseFont).toEqual({ name: 'Aptos Narrow', size: 11 });
    expect(style(wb, 1, 0)).toEqual({ bold: true });
    for (const again of [readXlsx(writeXlsx(wb)), fromJSON(toJSON(wb)).wb]) expect(again.baseFont.name).toBe('Aptos Narrow');
    expect(strFromU8(unzipSync(writeXlsx(wb))['xl/styles.xml'])).not.toContain('Calibri');
  });

  it('keeps lines and alignments that Sheetly draws more simply', () => {
    const side = (as?: string) => ({ style: 'dashed' as const, color: '#000000', ...(as ? { as } : {}) });
    const wb = readXlsx(writeXlsx(book({ A1: ['x', { bt: side('mediumDashDot'), bb: side() }], A2: ['y', { align: ' horizontal="fill" vertical="distributed"' }], A3: ['z', { h: 'center', align: ' horizontal="centerContinuous"' }] })));
    expect(style(wb, 0, 0).bt).toEqual(side('mediumDashDot'));
    expect(style(wb, 0, 0).bb).toEqual(side());
    expect(style(wb, 1, 0).align).toBe(' horizontal="fill" vertical="distributed"');
    expect(style(wb, 2, 0)).toEqual({ h: 'center', align: ' horizontal="centerContinuous"' });
    wb.setStyle(wb.sheets[0], 1, 0, wb.patchStyle(wb.sheets[0].get(1, 0)?.s, { h: 'right' }));
    expect(style(readXlsx(writeXlsx(wb)), 1, 0)).toEqual({ h: 'right', align: ' vertical="distributed"' });
  });

  it('makes theme colors lighter and darker like Excel', () => {
    const shade = (theme: number, tint: number) => style(readXlsx(edit(writeXlsx(book({ A1: ['x', { color: '#123456' }] })), 'xl/styles.xml', (s) => s.replace('<color rgb="FF123456"/>', `<color theme="${theme}" tint="${tint}"/>`))), 0, 0).color;
    // accent 1 is 4472C4 in the theme that Sheetly writes: Excel's "lighter 80%, 60%, 40%" and "darker 25%, 50%"
    expect([0.7999816888943144, 0.5999938962981048, 0.3999755851924192, -0.249977111117893, -0.499984740745262].map((t) => shade(4, t))).toEqual(['#dae3f3', '#b4c6e7', '#8ea9db', '#305496', '#203764'].map((x) => expect.stringMatching(near(x))));
  });
});
/** Each part may be off by a few of 255: Excel and its own web pages do not agree to the last digit either. */
function near(hex: string): RegExp {
  const part = (i: number) => {
    const v = parseInt(hex.slice(i, i + 2), 16);
    return `(?:${Array.from({ length: 7 }, (_x, k) => Math.max(0, Math.min(255, v + k - 3)).toString(16).padStart(2, '0')).join('|')})`;
  };
  return new RegExp(`^#${part(1)}${part(3)}${part(5)}$`);
}

describe('.ods', () => {
  const formats: [number, string, string][] = [
    [-3.25, '#,##0.00_);[Red](#,##0.00)', '(3.25)'],
    [0, '0.0;-0.0;"none"', 'none'],
    [150, '[>100]"big";[<0]"neg";0.0', 'big'],
    [1.25, '# ?/?', '1 1/4'],
    [1.5, '# ?/8', '1 4/8'],
    [0.125, '0.0%', '12.5%'],
    [45123.678, 'h:mm:ss AM/PM', '4:16:19 PM'],
    [1.5, '[h]:mm', '36:00'],
    [0.5, 'h:mm', '12:00'],
    [12.345, 'General', '12.345'],
    [7, '0"%"', '7%'],
    [1234567, '#,##0,"k"', '1,235k'],
    [1234567, '0.0,,', '1.2'],
    [-5, '0;;', ''],
    [0, '0;;', ''],
    [5, '0;;', '5'],
  ];
  it('keeps number formats with all their parts, and the exact value', () => {
    const wb = readOds(writeOds(book(Object.fromEntries(formats.map(([v, fmt], i) => ['A' + (i + 1), [v, { fmt }] as [number, CellStyle]])))));
    formats.forEach(([v, fmt, shown], i) => {
      expect([fmt, text(wb, i, 0).trim()]).toEqual([fmt, shown]);
      expect(wb.sheets[0].get(i, 0)?.v).toBeCloseTo(v, 8);
    });
  });
  it('keeps names, hidden sheets, tab colors, fonts and hidden rows', () => {
    const wb = book({ A1: [0.21], B1: ['x', { font: 'Courier New' }] });
    wb.keep.font = { name: 'Arial', size: 10 };
    wb.setName('rate', 'Sheet1!$A$1');
    wb.setName('double', 'Sheet1!$A$1*2');
    wb.addSheet('secret').hidden = true;
    wb.sheets[0].tabColor = '#ff0000';
    wb.sheets[0].rows.set(3, 0);
    const back = readOds(writeOds(wb));
    expect(back.sheets.map((s) => !!s.hidden)).toEqual([false, true]);
    expect(back.sheets[0].tabColor).toBe('#ff0000');
    expect(back.baseFont).toEqual({ name: 'Arial', size: 10 });
    expect(style(back, 0, 1)).toEqual({ font: 'Courier New' });
    expect(back.sheets[0].hiddenRow(3)).toBe(true);
    applyInput(back, back.sheets[0], 5, 0, '=rate+double');
    expect(back.sheets[0].get(5, 0)?.v).toBeCloseTo(0.63);
  });
  it('keeps every space, for Excel too', () => {
    const wb = new Workbook();
    for (const [r, t] of ['  a  b ', ' ', 'a b'].entries()) wb.setValue(wb.sheets[0], r, 0, t);
    const ods = writeOds(wb);
    expect([0, 1, 2].map((r) => readOds(ods).sheets[0].get(r, 0)?.v)).toEqual(['  a  b ', ' ', 'a b']);
    expect(strFromU8(unzipSync(ods)['content.xml'])).toContain('<text:p><text:s text:c="2"/>a');
  });
  it('keeps crossing and joined ranges in formulas', () => {
    const wb = book({ A1: [1], A2: [2], B2: [5], C1: ['=SUM((A1,B2))'], C2: ['=SUM(A1:A2 A2:B2)'] });
    const xml = strFromU8(unzipSync(writeOds(wb))['content.xml']);
    expect(xml).toContain('([.A1]~[.B2])');
    expect(xml.replace(/\s/g, '')).toContain('[.A1:.A2]![.A2:.B2]');
    const back = readOds(writeOds(wb));
    back.recalcAll();
    expect([back.sheets[0].get(0, 2)?.v, back.sheets[0].get(1, 2)?.v]).toEqual([6, 2]);
  });
});

it('.xls keeps hidden sheets, frozen panes and the standard font', () => {
  const wb = book({ A1: ['x'] });
  wb.keep.font = { name: 'Arial', size: 10 };
  wb.sheets[0].hidden = true;
  const s = wb.addSheet('second');
  s.freezeRows = 2;
  s.freezeCols = 1;
  const back = readXls(writeXls(wb));
  expect(back.sheets.map((x) => !!x.hidden)).toEqual([true, false]);
  expect([back.sheets[1].freezeRows, back.sheets[1].freezeCols]).toEqual([2, 1]);
  expect(back.baseFont).toEqual({ name: 'Arial', size: 10 });
});

describe('tables on the clipboard', () => {
  it('come over from Word with their formats and merged cells', () => {
    const line = 'border:solid windowtext 1.0pt';
    const html = `<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><!--StartFragment--><table class=MsoTableGrid border=1>
 <tr><td width=100 valign=top style='${line};background:#4472C4'><p class=MsoNormal><b><span style='color:white'>Name<o:p></o:p></span></b></p></td>
  <td style='${line}'><p class=MsoNormal align=right style='text-align:right'>1,234.50</p></td></tr>
 <tr><td colspan=2 style='${line}'><p class=MsoNormal>two long
  words</p><p class=MsoNormal>next</p></td></tr></table><!--EndFragment--></body></html>`;
    const got = clipTable(html, '')!;
    const wb = new Workbook();
    wb.transact('Paste', () => pasteTable(wb, wb.sheets[0], 1, 1, got.wb, got.rect), true);
    expect(style(wb, 1, 1)).toMatchObject({ bold: true, color: '#ffffff', fill: '#4472c4', v: 'top', bt: { style: 'thin' } });
    expect(wb.sheets[0].get(1, 2)?.v).toBe(1234.5);
    expect(style(wb, 1, 2).h).toBe('right');
    expect(text(wb, 2, 1)).toBe('two long words\nnext');
    expect(wb.sheets[0].merges).toEqual([{ r1: 2, c1: 1, r2: 2, c2: 2 }]);
    wb.undo();
    expect([wb.sheets[0].merges.length, wb.sheets[0].cells.size]).toEqual([0, 0]);
    expect(clipTable('<p>Hello</p><table><tr><td>1</td></tr></table>', '')).toBeNull();
  });

  it('come over from Excel: formats, skipped empty rows, text over empty cells', () => {
    const html = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta name=Generator content="Microsoft Excel 15"><style>td{font-size:11.0pt;font-family:"Aptos Narrow", sans-serif;}
.a{mso-number-format:"_\\(* \\#\\,\\#\\#0\\.00_\\)\\;_\\(* \\\\\\(\\#\\,\\#\\#0\\.00\\\\\\)";} .b{mso-number-format:"\\@";border-top:1.0pt solid red;}</style></head><body><table>
<tr><td class=a align=right>(5.00)</td><td class=b>007</td></tr><tr style='mso-xlrowspan:2'><td colspan=2 style='mso-ignore:colspan'></td></tr><tr><td colspan=2 style='mso-ignore:colspan'>long text</td></tr></table></body></html>`;
    const { wb } = clipTable(html, '')!;
    expect(wb.baseFont.name).toBe('Aptos Narrow');
    expect(wb.sheets[0].get(0, 0)?.v).toBe(-5);
    expect(style(wb, 0, 0)).toEqual({ fmt: '_(* #,##0.00_);_(* \\(#,##0.00\\)' });
    expect(wb.sheets[0].get(0, 1)?.v).toBe('007');
    expect(style(wb, 0, 1).bt).toEqual({ style: 'medium', color: '#ff0000' });
    expect(wb.sheets[0].get(3, 0)?.v).toBe('long text');
    expect(wb.sheets[0].merges).toEqual([]);
  });

  it('go out with formats, exact numbers and one cell per text', () => {
    const wb = book({ A1: [1 / 3, { fmt: '0.00', bold: true }], B1: ['x', { bl: { style: 'medium', color: '#00ff00' } }], A2: ['-not a formula', {}] });
    wb.transact('x', () => wb.setValue(wb.sheets[0], 1, 1, 'one\ntwo'));
    const html = rangeHTML(wb, wb.sheets[0], { r1: 0, c1: 0, r2: 1, c2: 1 });
    expect(html).toContain(`x:num="${1 / 3}"`);
    expect(html).toContain('border-left:1pt solid #00ff00');
    expect(html).toContain('mso-data-placement:same-cell');
    const back = clipTable(html, '')!.wb;
    expect(back.sheets[0].get(0, 0)?.v).toBe(1 / 3);
    expect(style(back, 0, 0)).toMatchObject({ fmt: '0.00', bold: true });
    expect(style(back, 0, 1).bl).toEqual({ style: 'medium', color: '#00ff00' });
    wb.transact('x', () => wb.setValue(wb.sheets[0], 0, 0, '=1+1')); // text, in a cell that has a number format
    const again = rangeHTML(wb, wb.sheets[0], { r1: 0, c1: 0, r2: 0, c2: 0 });
    expect(again).toContain('<td x:str ');
    expect(clipTable(again, '')!.wb.sheets[0].get(0, 0)).toMatchObject({ v: '=1+1' });
    expect([text(back, 1, 0), text(back, 1, 1)]).toEqual(['-not a formula', 'one\ntwo']);
  });

  it('copies a filtered list without what the filter hides', () => {
    const wb = book({ A1: ['n'], A2: [1], A3: [2], A4: [3], B2: ['=A2*10'], B3: ['=A3*10'], B4: ['=A4*10'] });
    const s = wb.sheets[0];
    s.filter = { rect: { r1: 0, c1: 0, r2: 3, c2: 0 }, cols: new Map([[0, new Set(['1', '3'])]]), sizes: new Map([[2, 20]]) };
    s.rows.set(2, 0);
    const clip = copyRange(wb, s, { r1: 0, c1: 0, r2: 3, c2: 1 });
    expect(clip.tsv).toBe('n\t\r\n1\t10\r\n3\t30\r\n');
    const to = wb.addSheet('to');
    wb.transact('Paste', () => pasteClip(wb, to, 0, 0, clip, wb));
    expect([to.get(2, 0)?.v, to.get(2, 1)?.f, to.get(3, 0)]).toEqual([3, 'A3*10', undefined]);
  });
});

it('a web page that Excel split into files says where the sheets are', () => {
  expect(() => readHTML('<html><head><meta name="Excel Workbook Frameset"></head><frameset></frameset></html>')).toThrow(/sheet001\.html/);
});
