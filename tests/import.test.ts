import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import { cellKey } from '../src/core/addr';
import { Workbook } from '../src/core/model';
import { applyInput, applyStyle } from '../src/core/ops';
import { writeHTML, writeOds, writeTSV, writeXls } from '../src/core/export';
import { fromOpenFormula, readHTML, readOds, readTSV, readXls } from '../src/core/import';
import { FErr } from '../src/core/values';

function sample(): Workbook {
  const wb = new Workbook();
  const s = wb.sheets[0];
  wb.transact('x', () => {
    applyInput(wb, s, 0, 0, 'Name');
    applyInput(wb, s, 0, 1, 'Amount');
    applyInput(wb, s, 1, 0, 'Ann & "Bob" <x>');
    applyInput(wb, s, 1, 1, '1234.5');
    applyInput(wb, s, 2, 0, 'Total');
    applyInput(wb, s, 2, 1, '=SUM(B2:B2)*2');
    applyInput(wb, s, 3, 0, '3/15/2023');
    applyInput(wb, s, 4, 0, '=1/0');
    applyInput(wb, s, 4, 1, 'TRUE');
    applyStyle(wb, s, { r1: 0, c1: 0, r2: 0, c2: 1 }, { bold: true, fill: '#ffee00', color: '#ff0000' });
    applyStyle(wb, s, { r1: 1, c1: 1, r2: 1, c2: 1 }, { fmt: '"$"#,##0.00', h: 'right', bb: { style: 'thin', color: '#000000' } });
    applyStyle(wb, s, { r1: 3, c1: 1, r2: 3, c2: 1 }, { fmt: '0.0%' });
    applyInput(wb, s, 3, 1, '0.25');
    s.cols.set(0, 120);
    s.merges.push({ r1: 6, c1: 0, r2: 6, c2: 2 });
  });
  const s2 = wb.addSheet('My Sheet');
  wb.transact('y', () => applyInput(wb, s2, 0, 0, 'second'));
  return wb;
}
const v = (wb: Workbook, si: number, r: number, c: number) => wb.sheets[si].cells.get(cellKey(r, c))?.v;
const st = (wb: Workbook, si: number, r: number, c: number) => wb.styleOf(wb.sheets[si].cells.get(cellKey(r, c))?.s);

describe('import formats', () => {
  it('reads TSV', () => {
    const wb = readTSV(writeTSV(sample(), sample().sheets[0]));
    expect(v(wb, 0, 0, 0)).toBe('Name');
    expect(v(wb, 0, 1, 0)).toBe('Ann & "Bob" <x>');
    expect(v(wb, 0, 1, 1)).toBe(1234.5);
    expect(readTSV('a,b\tc\n').sheets[0].cells.get(cellKey(0, 0))?.v).toBe('a,b');
  });

  it('reads Sheetly HTML back', () => {
    const wb = readHTML(writeHTML(sample(), 'Book'));
    expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'My Sheet']);
    expect(v(wb, 0, 1, 0)).toBe('Ann & "Bob" <x>');
    expect(v(wb, 0, 1, 1)).toBe(1234.5);
    expect(st(wb, 0, 0, 0).bold).toBe(true);
    expect(st(wb, 0, 0, 0).fill).toBe('#ffee00');
    expect(wb.sheets[0].merges).toContainEqual({ r1: 6, c1: 0, r2: 6, c2: 2 });
    expect(wb.sheets[0].cols.size(0)).toBe(120);
    expect(v(wb, 1, 0, 0)).toBe('second');
  });

  it('reads plain HTML tables with spans', () => {
    const wb = readHTML('<html><body><h1>Prices</h1><table><tr><th>Item</th><th>Cost</th></tr><tr><td rowspan=2>A&amp;B</td><td style="color:red">1,000</td></tr><tr><td>2</td></tr></table></body></html>');
    expect(wb.sheets[0].name).toBe('Prices');
    expect(v(wb, 0, 1, 0)).toBe('A&B');
    expect(v(wb, 0, 1, 1)).toBe(1000);
    expect(v(wb, 0, 2, 1)).toBe(2);
    expect(st(wb, 0, 0, 0).bold).toBe(true);
    expect(st(wb, 0, 1, 1).color).toBe('#ff0000');
    expect(() => readHTML('<p>no table</p>')).toThrow();
  });

  it('converts OpenFormula back', () => {
    expect(fromOpenFormula('of:=SUM([.A1:.B2];[.$C$3])')).toBe('SUM(A1:B2,$C$3)');
    expect(fromOpenFormula("of:=['My Sheet'.A1]+[$Sheet1.B2]")).toBe("'My Sheet'!A1+Sheet1!B2");
    expect(fromOpenFormula('of:=IF(TRUE();"a;b";1)')).toBe('IF(TRUE,"a;b",1)');
  });

  it('reads Sheetly ODS back', () => {
    const wb = readOds(writeOds(sample()));
    expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'My Sheet']);
    expect(v(wb, 0, 1, 1)).toBe(1234.5);
    expect(wb.sheets[0].cells.get(cellKey(2, 1))?.f).toBe('SUM(B2:B2)*2');
    expect(v(wb, 0, 2, 1)).toBe(2469);
    expect(v(wb, 0, 3, 1)).toBe(0.25);
    expect(st(wb, 0, 3, 1).fmt).toBe('0.0%');
    expect(st(wb, 0, 1, 1).fmt).toBe('$#,##0.00');
    expect(typeof v(wb, 0, 3, 0)).toBe('number');
    expect(v(wb, 0, 4, 0)).toBeInstanceOf(FErr);
    expect(v(wb, 0, 4, 1)).toBe(true);
    expect(st(wb, 0, 0, 0).bold).toBe(true);
    expect(st(wb, 0, 0, 0).fill).toBe('#ffee00');
    expect(st(wb, 0, 1, 1).bb?.style).toBe('thin');
    expect(wb.sheets[0].merges).toContainEqual({ r1: 6, c1: 0, r2: 6, c2: 2 });
    expect(wb.sheets[0].cols.size(0)).toBe(120);
  });

  it('reads LibreOffice-style ODS (repeats, spans, mapped number styles)', () => {
    const content = `<?xml version="1.0"?><office:document-content xmlns:office="o" xmlns:table="t" xmlns:text="x" xmlns:style="s" xmlns:number="n" xmlns:fo="f">
<office:automatic-styles>
<number:number-style style:name="N2P0" style:volatile="true"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>
<number:number-style style:name="N2"><number:text>-</number:text><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N2P0"/></number:number-style>
<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N2"><style:text-properties fo:font-style="italic"/></style:style>
</office:automatic-styles>
<office:body><office:spreadsheet><table:table table:name="Data"><table:table-column table:number-columns-repeated="1024"/>
<table:table-row><table:table-cell office:value-type="string"><text:p>a<text:s text:c="2"/>b</text:p></table:table-cell><table:table-cell table:style-name="ce1" office:value-type="float" office:value="1234.5"><text:p>1,234.50</text:p></table:table-cell><table:table-cell table:number-columns-repeated="1022"/></table:table-row>
<table:table-row table:number-rows-repeated="1048575"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>
</table:table></office:spreadsheet></office:body></office:document-content>`;
    const z = zipSync({ mimetype: strToU8('application/vnd.oasis.opendocument.spreadsheet'), 'content.xml': strToU8(content) });
    const wb = readOds(z);
    expect(wb.sheets[0].name).toBe('Data');
    expect(v(wb, 0, 0, 0)).toBe('a  b');
    expect(v(wb, 0, 0, 1)).toBe(1234.5);
    expect(st(wb, 0, 0, 1).fmt).toBe('#,##0.00');
    expect(st(wb, 0, 0, 1).italic).toBe(true);
    expect(wb.sheets[0].cells.size).toBe(2);
  });

  it('reads Sheetly XLS back', () => {
    const src = sample();
    const long = 'x'.repeat(9000) + 'é';
    src.transact('z', () => applyInput(src, src.sheets[1], 1, 0, long));
    const wb = readXls(writeXls(src));
    expect(wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'My Sheet']);
    expect(v(wb, 0, 0, 0)).toBe('Name');
    expect(v(wb, 0, 1, 0)).toBe('Ann & "Bob" <x>');
    expect(v(wb, 0, 1, 1)).toBe(1234.5);
    expect(v(wb, 0, 2, 1)).toBe(2469);
    expect(v(wb, 0, 4, 0)).toBeInstanceOf(FErr);
    expect(v(wb, 0, 4, 1)).toBe(true);
    expect(st(wb, 0, 0, 0).bold).toBe(true);
    expect(st(wb, 0, 0, 0).fill).toBe('#ffee00');
    expect(st(wb, 0, 0, 0).color).toBe('#ff0000');
    expect(st(wb, 0, 1, 1).fmt).toBe('"$"#,##0.00');
    expect(st(wb, 0, 1, 1).h).toBe('right');
    expect(st(wb, 0, 1, 1).bb?.style).toBe('thin');
    expect(st(wb, 0, 3, 1).fmt).toBe('0.0%');
    expect(wb.sheets[0].merges).toContainEqual({ r1: 6, c1: 0, r2: 6, c2: 2 });
    expect(wb.sheets[0].cols.size(0)).toBe(120);
    expect(v(wb, 1, 1, 0)).toBe(long);
  });

  it('rejects files that are not xls', () => {
    expect(() => readXls(new Uint8Array(600))).toThrow();
  });
});
