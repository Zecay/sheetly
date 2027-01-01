import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { quoteSheet } from '../src/core/parser';
import { saveLosses, unseen } from '../src/core/keep';
import { Workbook } from '../src/core/model';
import { applyInput, applyStyle, deleteCols, deleteRows, duplicateSheet, insertCols, insertRows, moveRange, renameSheet } from '../src/core/ops';
import { fromJSON, toJSON } from '../src/core/serialize';
import { parseXml, XNode } from '../src/core/xml';
import { readXlsx, writeXlsx } from '../src/core/xlsx';
import { writeOds } from '../src/core/export';
import { readOds } from '../src/core/import';

import { NS, PNG, R, excelFile, rels } from './excelfile';

const parts = (bytes: Uint8Array) => {
  const files = unzipSync(bytes);
  return { files, text: (n: string) => (files[n] ? strFromU8(files[n]) : '') };
};
const resolve = (base: string, target: string) => {
  if (target.startsWith('/')) return target.slice(1);
  const out = base.split('/').slice(0, -1);
  for (const p of target.split('/')) p === '..' ? out.pop() : out.push(p);
  return out.join('/');
};

/** Every relationship points at a part that is there, every r:id has a relationship, every part has a type. */
function checkPackage(bytes: Uint8Array): void {
  const { files, text } = parts(bytes);
  const types = parseXml(text('[Content_Types].xml'));
  for (const name of Object.keys(files)) {
    if (name.endsWith('.rels')) {
      const base = name.replace('_rels/', '').replace(/\.rels$/, '');
      const ids = new Set<string>();
      for (const r of parseXml(text(name)).children) {
        expect(ids.has(r.attrs.Id), `${name} ${r.attrs.Id} twice`).toBe(false);
        ids.add(r.attrs.Id);
        if (r.attrs.TargetMode !== 'External' && !r.attrs.Target.startsWith('#')) expect(files[resolve(base, r.attrs.Target)], `${name} -> ${r.attrs.Target}`).toBeTruthy();
      }
      if (base) for (const m of text(base).matchAll(/\sr:\w+="([^"]+)"/g)) expect(ids.has(m[1]), `${base} ${m[1]}`).toBe(true);
    } else if (name !== '[Content_Types].xml') {
      const ok = types.children.some((t) => t.attrs.PartName === '/' + name || (t.attrs.Extension && name.endsWith('.' + t.attrs.Extension)));
      expect(ok, `type of ${name}`).toBe(true);
    }
    if (/\.(xml|rels|vml)$/.test(name))
      for (const tag of text(name).matchAll(/<[^!?/][^>]*>/g)) {
        const attrs = Array.from(tag[0].matchAll(/\s([\w:.-]+)="/g), (m) => m[1]);
        expect(new Set(attrs).size, `${name}: ${tag[0]}`).toBe(attrs.length);
      }
  }
}

const ORDER = ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetProtection', 'protectedRanges', 'autoFilter', 'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'drawing', 'legacyDrawing', 'tableParts', 'extLst'];
function checkOrder(root: XNode): void {
  const at = root.children.map((c) => ORDER.indexOf(c.tag));
  expect(at.every((x) => x >= 0)).toBe(true);
  expect(at).toEqual([...at].sort((a, b) => a - b));
}

describe('what Sheetly cannot edit stays in the file', () => {
  const wb = readXlsx(excelFile());
  const out = writeXlsx(wb);
  const { files, text } = parts(out);
  const sheet = text('xl/worksheets/sheet1.xml');

  it('writes a consistent package', () => {
    checkPackage(out);
    checkOrder(parseXml(sheet));
  });
  it('keeps protection', () => {
    expect(sheet).toContain('hashValue="AAAA');
    expect(sheet).toContain('<protectedRange name="Edit" sqref="B2:B3"/>');
    expect(text('xl/workbook.xml')).toContain('lockStructure="1"');
    expect(text('xl/styles.xml')).toContain('<protection locked="0" hidden="1"/>');
  });
  it('keeps groups, page setup and print names', () => {
    expect(sheet).toMatch(/<row r="2"[^>]*outlineLevel="1"/);
    expect(sheet).toMatch(/<col min="3" max="4"[^>]*outlineLevel="1"/);
    expect(sheet).toContain('outlineLevelRow="1" outlineLevelCol="1"');
    expect(sheet).toContain('summaryBelow="0"');
    expect(sheet).toContain('orientation="landscape"');
    expect(sheet).toContain('<oddHeader>&amp;CPayroll</oddHeader>');
    expect(sheet).toContain('<brk id="3"');
    expect(sheet).toContain('zoomScale="80"');
    const book = text('xl/workbook.xml');
    expect(book).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Pay!$A$1:$C$5</definedName>');
    expect(book).toMatch(/name="Secret"[^>]*hidden="1"/);
    expect(book).toContain('iterate="1"');
    expect(wb.shownNames()).toEqual([]);
  });
  it('keeps mixed formatting, rotation and gradients', () => {
    expect(text('xl/sharedStrings.xml')).toMatch(/<r><rPr><b\/>.*<t>Bold<\/t><\/r>/);
    expect(text('xl/styles.xml')).toContain('textRotation="45"');
    expect(text('xl/styles.xml')).toContain('<gradientFill');
  });
  it('keeps pictures and sparklines', () => {
    expect(files['xl/media/image1.png']).toEqual(PNG);
    expect(text('xl/drawings/drawing1.xml')).toContain('name="Logo"');
    expect(sheet).toContain('<xm:f>Pay!B2:B3</xm:f>');
    expect(unseen(wb)).toEqual(['pictures', 'sparklines']);
    expect(saveLosses(wb, 'xlsx', wb.sheets[0])).toEqual([]);
  });
  it('keeps the stored result of links to other workbooks', () => {
    expect(wb.sheets[0].get(2, 4)?.v).toBe(7);
    expect(sheet).toContain('[1]Rates!$A$1*2');
    expect(text('xl/externalLinks/externalLink1.xml')).toContain('Rates');
  });
  it('comes out the same the second time', () => {
    const again = parts(writeXlsx(readXlsx(out)));
    expect(Object.keys(again.files).sort()).toEqual(Object.keys(files).sort());
    for (const n of Object.keys(files)) expect(again.text(n), n).toBe(text(n));
  });
  it('survives the .sheetly format and undo', () => {
    const back = fromJSON(toJSON(wb)).wb;
    const p = parts(writeXlsx(back));
    for (const n of Object.keys(files)) expect(p.text(n), n).toBe(text(n));
    const u = readXlsx(excelFile());
    insertRows(u, u.sheets[0], 0, 2);
    u.undo();
    const q = parts(writeXlsx(u));
    for (const n of Object.keys(files)) expect(q.text(n), n).toBe(text(n));
  });
});

describe('tables', () => {
  const open = () => readXlsx(excelFile());
  it('calculates formulas with column names', () => {
    const wb = open();
    const [s, o] = wb.sheets;
    expect(s.get(1, 4)?.v).toBe(30);
    expect(s.get(1, 2)?.v).toBe(20);
    expect(s.get(3, 1)?.v).toBe(30);
    expect(o.get(0, 0)?.v).toBe(30 + 60 + 30);
    wb.transact('edit', () => applyInput(wb, s, 1, 1, '100'));
    expect(s.get(1, 4)?.v).toBe(120);
    expect(s.get(1, 2)?.v).toBe(200);
  });
  it('understands every way to write a reference', () => {
    const wb = open();
    const [s, o] = wb.sheets;
    const val = (f: string, r = 20, c = 0, sh = o) => {
      wb.transact('t', () => applyInput(wb, sh, r, c, f));
      const v = sh.get(r, c)?.v;
      return v instanceof Object ? String((v as { code: string }).code) : v;
    };
    expect(val('=SUM(table1[pay])')).toBe(30);
    expect(val('=COUNTA(Table1[#Headers])')).toBe(3);
    expect(val('=Table1[[#Totals],[Pay]]')).toBe(30);
    expect(val('=ROWS(Table1[#All])')).toBe(4);
    expect(val('=ROWS(Table1)')).toBe(2);
    expect(val('=SUM(Table1[[#Data],[#Totals],[Pay]])')).toBe(60);
    expect(val('=SUM(Table1[Missing])')).toBe('#REF!');
    expect(val('=[@Pay]+1', 2, 2, s)).toBe(21);
    expect(parts(writeXlsx(wb)).text('xl/worksheets/sheet1.xml')).toContain('Table1[[#This Row],[Pay]]+1');
  });
  it('follows rows and columns', () => {
    const wb = open();
    const s = wb.sheets[0];
    insertRows(wb, s, 0, 2);
    expect(s.tables[0].rect).toEqual({ r1: 2, c1: 0, r2: 5, c2: 2 });
    expect(s.get(3, 4)?.v).toBe(30);
    insertRows(wb, s, 4, 1);
    wb.transact('t', () => applyInput(wb, s, 4, 1, '5'));
    expect(s.get(3, 4)?.v).toBe(35);
    insertCols(wb, s, 1, 1);
    expect(s.tables[0].columns.map((c) => c.name)).toEqual(['Name', 'Column1', 'Pay', 'Twice']);
    expect(s.get(2, 1)?.v).toBe('Column1');
    expect(s.get(3, 5)?.v).toBe(35);
    const out = writeXlsx(wb);
    checkPackage(out);
    const p = parts(out);
    expect(p.text('xl/tables/table1.xml')).toContain('ref="A3:D7"');
    const x = p.text('xl/worksheets/sheet1.xml');
    expect(x).toMatch(/<row r="4"[^>]*outlineLevel="1"/);
    expect(x).toContain('<xm:sqref>G4</xm:sqref>');
    expect(x).toContain('<xm:f>Pay!C4:C6</xm:f>');
    expect(x).toContain('<brk id="6"');
    expect(p.text('xl/workbook.xml')).toContain('Pay!$A$3:$D$8');
    expect(p.text('xl/drawings/drawing1.xml')).toContain('<xdr:col>7</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>7</xdr:row>');
    deleteCols(wb, s, 2, 1);
    expect(s.get(3, 4)?.v?.toString()).toBe('#REF!');
    checkPackage(writeXlsx(wb));
  });
  it('goes away with its rows', () => {
    const wb = open();
    deleteRows(wb, wb.sheets[0], 0, 4);
    expect(wb.sheets[0].tables).toEqual([]);
    expect(wb.sheets[1].get(0, 0)?.v?.toString()).toBe('#REF!');
    checkPackage(writeXlsx(wb));
    wb.undo();
    expect(wb.sheets[1].get(0, 0)?.v).toBe(120);
  });
  it('renames a column with its header', () => {
    const wb = open();
    const s = wb.sheets[0];
    wb.transact('t', () => applyInput(wb, s, 0, 1, 'Wage'));
    expect(s.get(1, 4)?.f).toBe('SUM(Table1[Wage])');
    expect(s.get(1, 4)?.v).toBe(30);
    expect(s.tables[0].columns[2].calc).toBe('Table1[[#This Row],[Wage]]*2');
    wb.undo();
    expect(s.get(1, 4)?.f).toBe('SUM(Table1[Pay])');
    expect(s.tables[0].columns[1].name).toBe('Pay');
    expect(s.get(1, 4)?.v).toBe(30);
    wb.redo();
    expect(s.tables[0].columns[1].name).toBe('Wage');
    expect(s.get(1, 4)?.v).toBe(30);
  });
  it('gets a new name on a copied sheet', () => {
    const wb = open();
    duplicateSheet(wb, wb.sheets[0]);
    const copy = wb.sheets.find((s) => s !== wb.sheets[0] && s.tables.length)!;
    expect(copy.tables[0].name).toBe('Table1_2');
    expect(copy.get(1, 4)?.f).toBe('SUM(Table1_2[Pay])');
    wb.transact('t', () => applyInput(wb, copy, 1, 1, '1'));
    expect(copy.get(1, 4)?.v).toBe(21);
    expect(wb.sheets[0].get(1, 4)?.v).toBe(30);
    const out = writeXlsx(wb);
    checkPackage(out);
    expect(Object.keys(parts(out).files).filter((n) => n.startsWith('xl/tables/')).length).toBe(2);
  });
  it('becomes plain references in .ods', () => {
    const back = readOds(writeOds(open()));
    expect(back.sheets[0].get(1, 4)?.v).toBe(30);
    expect(back.sheets[0].get(1, 4)?.f?.replace(/\$/g, '')).toBe('SUM(B2:B3)');
  });
});

describe('edits to kept content', () => {
  it('follows a renamed sheet', () => {
    const wb = readXlsx(excelFile());
    renameSheet(wb, wb.sheets[0], 'New name');
    const p = parts(writeXlsx(wb));
    expect(p.text('xl/worksheets/sheet1.xml')).toContain("<xm:f>'New name'!B2:B3</xm:f>");
    expect(p.text('xl/workbook.xml')).toContain("'New name'!$A$1:$C$5");
  });
  it('drops mixed formatting only when the text changes', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    applyStyle(wb, s, { r1: 1, c1: 0, r2: 1, c2: 0 }, { italic: true });
    expect(s.get(1, 0)?.rich).toContain('<i/>');
    wb.transact('t', () => applyInput(wb, s, 1, 0, 'Other'));
    expect(s.get(1, 0)?.rich).toBeUndefined();
    expect(parts(writeXlsx(wb)).text('xl/sharedStrings.xml')).not.toContain('Bold');
  });
  it('keeps two kinds of drawings apart', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    s.charts.push({ id: 1, type: 'column', legend: 'right', series: [{ val: { sheet: s.id, rect: { r1: 1, c1: 1, r2: 2, c2: 1 } } }], at: { r: 0, c: 0, dx: 0, dy: 0 }, w: 300, h: 200 } as never);
    const out = writeXlsx(wb);
    checkPackage(out);
    const back = readXlsx(out);
    expect(back.sheets[0].charts.length).toBe(1);
    expect(back.sheets[0].keep.drawings?.length).toBe(1);
  });
});

describe('warnings', () => {
  it('lists what an .xlsx cannot keep', () => {
    const wb = readXlsx(excelFile({ 'xl/vbaProject.bin': PNG, 'xl/pivotTables/pivotTable1.xml': '<x/>' }));
    expect(saveLosses(wb, 'xlsx', wb.sheets[0]).join()).toMatch(/Macros.*PivotTables/);
    expect(saveLosses(fromJSON(toJSON(wb)).wb, 'xlsx', wb.sheets[0]).length).toBe(2);
  });
  it('lists what other formats leave out', () => {
    const wb = readXlsx(excelFile());
    const csv = saveLosses(wb, 'csv', wb.sheets[0]).join('\n');
    for (const w of ['Other sheets', 'Formulas', 'Formatting', 'Pictures', 'Tables', 'Sparklines', 'protection']) expect(csv).toContain(w);
    expect(saveLosses(wb, 'ods', wb.sheets[0]).join()).not.toContain('Formulas:');
  });
  it('says nothing for plain data', () => {
    const wb = new Workbook();
    wb.transact('t', () => applyInput(wb, wb.sheets[0], 0, 0, '5'));
    for (const k of ['xlsx', 'sheetly', 'csv', 'tsv', 'ods', 'xls', 'html'] as const) expect(saveLosses(wb, k, wb.sheets[0])).toEqual([]);
  });
});

describe('charts, moves and odd files', () => {
  const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const chart = (kind: string) =>
    `<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}"><c:chart><c:plotArea><c:layout/>${kind}</c:plotArea><c:plotVisOnly val="1"/></c:chart><c:printSettings/></c:chartSpace>`;
  const ser = '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Pay!$B$2:$B$3</c:f></c:numRef></c:val></c:ser>';
  const drawing = (rid = 'rId1') =>
    `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="C"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
  const withChart = (kind: string) =>
    readXlsx(excelFile({ 'xl/drawings/drawing1.xml': drawing(), 'xl/drawings/_rels/drawing1.xml.rels': rels(['rId1', 'chart', '../charts/chart1.xml']), 'xl/charts/chart1.xml': chart(kind) }));

  it('writes an untouched chart back as it was, with its cells moved', () => {
    const wb = withChart(`<c:radarChart><c:radarStyle val="marker"/>${ser}</c:radarChart>`);
    const s = wb.sheets[0];
    expect(s.charts.length + (s.keep.drawings?.length ?? 0)).toBe(1);
    insertRows(wb, s, 0, 1);
    renameSheet(wb, s, 'Year');
    const out = writeXlsx(wb);
    checkPackage(out);
    const x = parts(out).text('xl/charts/chart1.xml');
    expect(x).toContain('radarChart');
    expect(x).toContain('Year!$B$3:$B$4');
    expect(x).not.toContain('printSettings');
  });
  it('uses the new chart once it is edited, and warns', () => {
    const wb = withChart(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${ser}<c:gapWidth val="37"/></c:barChart>`);
    const s = wb.sheets[0];
    expect(s.charts.length).toBe(1);
    expect(parts(writeXlsx(wb)).text('xl/charts/chart1.xml')).toContain('gapWidth val="37"');
    wb.transact('t', () => void (s.charts[0].title = 'Hello'), true);
    const x = parts(writeXlsx(wb)).text('xl/charts/chart1.xml');
    expect(x).toContain('Hello');
    expect(x).not.toContain('val="37"');
    expect(saveLosses(wb, 'xlsx', s).join()).toContain('charts you edited');
    wb.undo();
    expect(saveLosses(wb, 'xlsx', s)).toEqual([]);
  });
  it('keeps a kind of chart it cannot draw', () => {
    const wb = withChart(`<c:surfaceChart>${ser}</c:surfaceChart>`);
    insertCols(wb, wb.sheets[0], 0, 1);
    const out = writeXlsx(wb);
    checkPackage(out);
    expect(parts(out).text('xl/charts/chart1.xml')).toContain('surfaceChart');
    expect(parts(out).text('xl/charts/chart1.xml')).toContain('$C$2:$C$3');
  });
  it('opens files whose drawing or table parts are missing or broken', () => {
    const wb = readXlsx(excelFile({ 'xl/drawings/drawing1.xml': drawing('nope'), 'xl/tables/table1.xml': `<table xmlns="${NS}" displayName="Table1" ref="A1:C4"><tableColumns/></table>` }));
    expect(wb.sheets[0].tables).toEqual([]);
    expect(wb.keep.losses.length).toBe(2);
    checkPackage(writeXlsx(wb));
    const none = readXlsx(excelFile({ 'xl/worksheets/_rels/sheet1.xml.rels': rels() }));
    checkPackage(writeXlsx(none));
  });
  it('moves a table with its cells', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    moveRange(wb, s, { r1: 0, c1: 0, r2: 3, c2: 2 }, s, 10, 1);
    expect(s.tables[0].rect).toEqual({ r1: 10, c1: 1, r2: 13, c2: 3 });
    expect(s.get(1, 4)?.v).toBe(30);
    expect(s.get(11, 1)?.rich).toBeTruthy();
    checkPackage(writeXlsx(wb));
    wb.undo();
    expect(s.tables[0].rect.r1).toBe(0);
    expect(s.get(1, 4)?.v).toBe(30);
  });
  it('gives a filter on a table to the table', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    s.filter = { rect: { r1: 0, c1: 0, r2: 3, c2: 2 }, cols: new Map([[1, new Set(['10'])]]) };
    const p = parts(writeXlsx(wb));
    expect(p.text('xl/worksheets/sheet1.xml')).not.toContain('<autoFilter');
    expect(p.text('xl/tables/table1.xml')).toContain('<filterColumn colId="1"><filters><filter val="10"/></filters></filterColumn>');
    s.filter.rect.c2 = 1;
    expect(saveLosses(wb, 'xlsx', s).join()).toContain('filter');
  });
  it('keeps filter criteria', () => {
    const src = `<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"><filters blank="1"><filter val="x"/></filters></filterColumn><filterColumn colId="1"><top10 val="5"/></filterColumn></autoFilter></worksheet>`;
    const wb = readXlsx(excelFile({ 'xl/worksheets/sheet2.xml': src }));
    expect(wb.sheets[1].filter?.cols.get(0)).toEqual(new Set(['', 'x']));
    const x = parts(writeXlsx(wb)).text('xl/worksheets/sheet2.xml');
    expect(x).toContain('<filters blank="1"><filter val="x"/></filters>');
    expect(x).toContain('<top10 val="5"/>');
  });
  it('reads dropdown lists that point at another sheet', () => {
    const src = `<worksheet xmlns="${NS}"><sheetData/><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="u"><x14:dataValidations xmlns:xm="v" count="1"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Pay!$A$2:$A$3</xm:f></x14:formula1><xm:sqref>B1:B4</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>`;
    const wb = readXlsx(excelFile({ 'xl/worksheets/sheet2.xml': src }));
    expect(wb.sheets[1].validations[0].f1).toBe('Pay!$A$2:$A$3');
    expect(parts(writeXlsx(wb)).text('xl/worksheets/sheet2.xml')).toContain('sqref="B1:B4"');
  });
  it('shows no reference to a table that was never there as valid', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('t', () => applyInput(wb, s, 0, 0, '=SUM(Nope[Pay])'));
    expect(s.get(0, 0)?.v?.toString()).toBe('#REF!');
    wb.transact('t', () => applyInput(wb, s, 1, 0, '=INDIRECT("A5")&"[x]"'));
    expect(s.get(1, 0)?.v).toBe('[x]');
  });
});

// Every rule here was checked in Excel itself: one formula it cannot read makes it refuse the whole file.
describe('files Excel can open', () => {
  const saved = (formulas: string[]) => {
    const wb = new Workbook();
    wb.transact('t', () => formulas.forEach((f, i) => applyInput(wb, wb.sheets[0], i, 3, '=' + f)));
    const file = writeXlsx(wb);
    const xml = strFromU8(unzipSync(file)['xl/worksheets/sheet1.xml']);
    const back = readXlsx(file).sheets[0];
    return formulas.map((f, i) => ({ f, file: new RegExp(`r="D${i + 1}"[^>]*><f[^>]*>(.*?)</f>`).exec(xml)?.[1], back: back.get(i, 3)?.f }));
  };
  it('marks calls Excel refuses, and reads them back unchanged', () => {
    const bad = ['LEN(A1,2)', 'COUNTIF(0,5)', 'IFS(1,2,3)', 'RANK(1,{1,2})', 'SUMIFS(A1:A3,B1:B3)', 'LET(A1,1,A1)', 'LET(x,1,x,2,x)', 'SUBTOTAL(9,{1,2})', 'ROW(1)', 'ABS()', 'RANK.AVG(C11,@B5%,$H6)'];
    for (const r of saved(bad)) {
      expect(r.file, r.f).toMatch(/^_xludf\./);
      expect(r.back, r.f).toBe(r.f);
    }
  });
  it('leaves calls Excel takes alone', () => {
    const good = ['COUNTIF(IF(TRUE,A1:A3),1)', 'COUNTBLANK(INDEX(A1:A3,0))', 'ROW()', 'SUM(1,2)', 'COUNTIFS(A1:A3,1)', 'RANK(1,A1:A3)'];
    for (const r of saved(good)) expect(r.file, r.f).toBe(r.f);
    expect(saved(['AGGREGATE(9,6,A1:A3)'])[0]).toMatchObject({ file: '_xlfn.AGGREGATE(9,6,A1:A3)', back: 'AGGREGATE(9,6,A1:A3)' });
  });
  it('fills in what Excel needs', () => {
    const out = saved(['CEILING(A1)', 'FLOOR(LEN("a")/2)+1', '1E-400+1']).map((r) => r.file?.replace(/&quot;/g, '"')); expect(JSON.stringify(out)).toBe(JSON.stringify(['CEILING(A1,1)', 'FLOOR(LEN("a")/2,1)+1', '0+1']));
  });
  it('writes names Excel reserves so that they come back', () => {
    for (const r of saved(['C+1', 'SUM(R)', 'R2C2', 'ERROR.TYPE(rc)', 'R2D2(1)', 'C5x'])) {
      expect(r.file, r.f).toContain('_xlpm.');
      expect(r.back, r.f).toBe(r.f);
    }
  });
  it('keeps @ around a whole formula that starts with @', () => {
    for (const r of saved(['@(@C3=(0&D9:F7))', '@(@C3+D9:F7)', '@C3+1', '@A1:A3'])) expect(r.back, r.f).toBe(r.f);
  });
  it('puts brackets around whole rows after a plus sign', () => {
    const got = saved(['+2:3', 'SUM(++2:3)', '1+2:3', '-2:3']).map((r) => r.file);
    expect(got).toEqual(['+(2:3)', 'SUM(++(2:3))', '1+2:3', '-2:3']);
  });
  it('drops links to workbooks the file does not know', () => {
    expect(saved(["'[2]Rates'!A1*2"])[0].file).toBe('#REF!*2');
  });
  it('keeps a line break in a total label', () => {
    const wb = readXlsx(excelFile());
    wb.transact('t', () => applyInput(wb, wb.sheets[0], 3, 0, 'a\nb'));
    expect(strFromU8(unzipSync(writeXlsx(wb))['xl/tables/table1.xml'])).toContain('totalsRowLabel="a_x000a_b"');
  });
  it('says nothing about a result that spills into a total row', () => {
    const wb = readXlsx(excelFile());
    wb.transact('t', () => { applyInput(wb, wb.sheets[0], 3, 2, ''); applyInput(wb, wb.sheets[0], 3, 1, '=SEQUENCE(1,2)'); });
    expect(strFromU8(unzipSync(writeXlsx(wb))['xl/tables/table1.xml']).match(/totalsRowFormula>/g)?.length).toBe(2);
  });
  it('quotes a sheet called TRUE', () => {
    expect(quoteSheet('True')).toBe("'True'");
  });
  it('writes the total row of a table as Excel wants it', () => {
    const wb = readXlsx(excelFile());
    const s = wb.sheets[0];
    wb.transact('t', () => { applyInput(wb, s, 3, 2, '104'); applyInput(wb, s, 3, 1, '=SUM(B2:B3)'); });
    const file = writeXlsx(wb);
    const table = strFromU8(unzipSync(file)['xl/tables/table1.xml']);
    expect(table).toContain('totalsRowFunction="custom"><totalsRowFormula>SUM(B2:B3)</totalsRowFormula>');
    expect(table).toContain('<totalsRowFormula>104</totalsRowFormula>');
    const cell = readXlsx(file).sheets[0].get(3, 2);
    expect([cell?.v, cell?.f]).toEqual([104, undefined]);
  });
  it('keeps a color rule Excel does not allow', () => {
    const wb = new Workbook();
    wb.sheets[0].cf.push({ id: 1, rect: { r1: 0, c1: 0, r2: 2, c2: 0 }, type: 'formula', v1: '=SUM({1,2})="a"', style: { bold: true } });
    const file = writeXlsx(wb);
    expect(strFromU8(unzipSync(file)['xl/worksheets/sheet1.xml'])).toMatch(/<formula>("|&quot;)sheetly:/);
    expect(readXlsx(file).sheets[0].cf[0].v1?.replace(/^=/, '')).toBe('SUM({1,2})="a"');
  });
  it('marks array formulas over whole columns', () => {
    const wb = new Workbook();
    wb.transact('t', () => applyInput(wb, wb.sheets[0], 0, 3, '=SUM(IF(A:A=5,B:B,0))'));
    expect(strFromU8(unzipSync(writeXlsx(wb))['xl/worksheets/sheet1.xml'])).toContain('<f t="array" ref="D1">');
  });
});

describe('same answers as Excel', () => {
  it.each([
    ['1E-7&""', '0.0000001'], ['1.23456789E-7&""', '0.000000123456789'], ['1.23456789012345E-9&""', '1.23456789012345E-09'], ['1E-18&""', '0.000000000000000001'], ['1E-19&""', '1E-19'],
    ['1E20&""', '1E+20'], ['-1/3&""', '-0.333333333333333'], ['123456.789&""', '123456.789'], ['DAY(A1)', 0], ['MONTH(A1)', 1], ['YEAR(A1)', 1900], ['DATE(1900,2,29)', 60], ['EOMONTH(0,0)', 31], ['COUNTA(UNIQUE(A1:A3))', 1],
  ])('%s', (f, v) => {
    const wb = new Workbook();
    wb.transact('t', () => applyInput(wb, wb.sheets[0], 0, 3, '=' + f));
    expect(wb.sheets[0].get(0, 3)?.v).toBe(v);
  });
});
