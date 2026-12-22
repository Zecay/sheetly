import { describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook } from '../src/core/model';
import { applyInput, applyStyle } from '../src/core/ops';
import { toOpenFormula, writeHTML, writeOds, writeTSV, writeXls, compoundFile } from '../src/core/export';
import { parseXml } from '../src/core/xml';

function sample(): Workbook {
  const wb = new Workbook();
  const s = wb.sheets[0];
  wb.transact('x', () => {
    applyInput(wb, s, 0, 0, 'Name');
    applyInput(wb, s, 0, 1, 'Amount');
    applyInput(wb, s, 1, 0, 'Ann & "Bob" <x>\tTab');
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
    s.rows.set(1, 40);
    s.merges.push({ r1: 6, c1: 0, r2: 6, c2: 2 });
    s.merges.push({ r1: 8, c1: 1, r2: 9, c2: 1 }); // empty top-left cell
  });
  wb.addSheet('My Sheet');
  return wb;
}

// ---- minimal BIFF8 / compound file reader for checking the .xls output ----
function readCfbStream(file: Uint8Array): Uint8Array {
  const dv = new DataView(file.buffer, file.byteOffset, file.byteLength);
  expect(Array.from(file.slice(0, 8))).toEqual([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  const nFat = dv.getUint32(0x2c, true);
  const dirAt = dv.getUint32(0x30, true);
  const fatSectors: number[] = [];
  for (let k = 0; k < Math.min(nFat, 109); k++) fatSectors.push(dv.getUint32(0x4c + k * 4, true));
  let dif = dv.getUint32(0x44, true);
  while (fatSectors.length < nFat && dif < 0xfffffffa) {
    const o = 512 * (1 + dif);
    for (let k = 0; k < 127 && fatSectors.length < nFat; k++) fatSectors.push(dv.getUint32(o + k * 4, true));
    dif = dv.getUint32(o + 127 * 4, true);
  }
  const fat: number[] = [];
  for (const s of fatSectors) for (let k = 0; k < 128; k++) fat.push(dv.getUint32(512 * (1 + s) + k * 4, true));
  const d = 512 * (1 + dirAt) + 128; // entry 1
  const name = String.fromCharCode(...Array.from({ length: dv.getUint16(d + 0x40, true) / 2 - 1 }, (_, k) => dv.getUint16(d + k * 2, true)));
  expect(name).toBe('Workbook');
  let sec = dv.getUint32(d + 0x74, true);
  const size = dv.getUint32(d + 0x78, true);
  const out = new Uint8Array(size);
  let at = 0;
  while (sec !== 0xfffffffe && at < size) {
    out.set(file.slice(512 * (1 + sec), 512 * (1 + sec) + Math.min(512, size - at)), at);
    at += 512;
    sec = fat[sec];
  }
  return out;
}

interface Rec {
  type: number;
  pos: number;
  data: Uint8Array;
}
function records(stream: Uint8Array, start: number): Rec[] {
  const dv = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  const out: Rec[] = [];
  let p = start;
  for (;;) {
    const type = dv.getUint16(p, true);
    const len = dv.getUint16(p + 2, true);
    out.push({ type, pos: p, data: stream.slice(p + 4, p + 4 + len) });
    p += 4 + len;
    if (type === 0x000a) return out;
  }
}
function readSst(recs: Rec[]): string[] {
  const i = recs.findIndex((r) => r.type === 0x00fc);
  const parts = [recs[i].data];
  for (let k = i + 1; recs[k].type === 0x003c; k++) parts.push(recs[k].data);
  const strings: string[] = [];
  let pi = 0;
  let buf = parts[0];
  let p = 8;
  const unique = new DataView(buf.buffer).getUint32(4, true);
  const u16 = () => {
    const v = buf[p] | (buf[p + 1] << 8);
    p += 2;
    return v;
  };
  while (strings.length < unique) {
    if (p >= buf.length) {
      buf = parts[++pi];
      p = 0;
    }
    const n = u16();
    expect(buf[p++]).toBe(1);
    let s = '';
    while (s.length < n) {
      if (p >= buf.length) {
        buf = parts[++pi];
        p = 0;
        expect(buf[p++]).toBe(1);
      }
      s += String.fromCharCode(u16());
    }
    strings.push(s);
  }
  return strings;
}

describe('export formats', () => {
  it('writes TSV with tabs and quotes', () => {
    const t = writeTSV(sample(), sample().sheets[0]);
    const lines = t.replace(/^﻿/, '').split('\r\n');
    expect(lines[0]).toBe('Name\tAmount');
    expect(lines[1]).toBe('"Ann & ""Bob"" <x>\tTab"\t$1,234.50');
  });

  it('writes HTML with escaping, styles and merges', () => {
    const h = writeHTML(sample(), 'Book <1>');
    expect(h).toContain('<title>Book &lt;1&gt;</title>');
    expect(h).toContain('Ann &amp; &quot;Bob&quot; &lt;x&gt;');
    expect(h).toContain('colspan="3"');
    expect(h).toContain('rowspan="2"');
    expect(h).toContain('font-weight:bold');
    expect(h).toContain('<h2>My Sheet</h2>');
    expect(h).not.toContain('<script');
  });

  it('converts formulas to OpenFormula', () => {
    expect(toOpenFormula('SUM(A1:B2,$C$3)')).toBe('of:=SUM([.A1:.B2];[.$C$3])');
    expect(toOpenFormula("'My Sheet'!A1+Sheet1!B2")).toBe("of:=['My Sheet'.A1]+['Sheet1'.B2]");
    expect(toOpenFormula('IF(TRUE,"a""b",1)')).toBe('of:=IF(TRUE();"a""b";1)');
    expect(toOpenFormula('{1,2;3,4}')).toBe('of:={1;2|3;4}');
    expect(toOpenFormula('A1#')).toBeNull();
  });

  it('writes a valid ODS package', () => {
    const z = writeOds(sample());
    // mimetype first, stored, right after the 30-byte local header
    expect(strFromU8(z.slice(30, 38))).toBe('mimetype');
    expect(z[8] | (z[9] << 8)).toBe(0); // compression method: stored
    const files = unzipSync(z);
    expect(strFromU8(files.mimetype)).toBe('application/vnd.oasis.opendocument.spreadsheet');
    for (const f of ['content.xml', 'styles.xml', 'meta.xml', 'META-INF/manifest.xml']) parseXml(strFromU8(files[f]));
    const c = strFromU8(files['content.xml']);
    expect(c).toContain('table:name="My Sheet"');
    expect(c).toContain('table:formula="of:=SUM([.B2:.B2])*2"');
    expect(c).toContain('office:value-type="float" office:value="1234.5"');
    expect(c).toContain('office:value-type="date" office:date-value="2023-03-15T00:00:00"');
    expect(c).toContain('office:value-type="percentage" office:value="0.25"');
    expect(c).toContain('office:value-type="boolean" office:boolean-value="true"');
    expect(c).toContain('table:number-columns-spanned="3" table:number-rows-spanned="1"');
    expect(c).toContain('table:number-columns-spanned="1" table:number-rows-spanned="2"');
    expect(c).toContain('<table:covered-table-cell/>');
    expect(c).toContain('<number:percentage-style');
    expect(c).toContain('number:grouping="true"');
  });

  it('writes a readable BIFF8 .xls', () => {
    const wb = sample();
    const long = 'x'.repeat(9000) + 'é'; // forces SST CONTINUE records
    wb.transact('y', () => applyInput(wb, wb.sheets[1], 0, 0, long));
    const stream = readCfbStream(writeXls(wb));
    const globals = records(stream, 0);
    expect(globals[0].type).toBe(0x0809);
    const sheets = globals.filter((r) => r.type === 0x0085);
    expect(sheets.length).toBe(2);
    const strings = readSst(globals);
    expect(strings).toContain('Name');
    expect(strings).toContain(long);
    for (const bs of sheets) {
      const pos = new DataView(bs.data.buffer).getUint32(0, true);
      const recs = records(stream, pos);
      expect(recs[0].type).toBe(0x0809);
      expect(recs[recs.length - 1].type).toBe(0x000a);
    }
    const first = records(stream, new DataView(sheets[0].data.buffer).getUint32(0, true));
    const nums = first.filter((r) => r.type === 0x0203).map((r) => new DataView(r.data.buffer).getFloat64(6, true));
    expect(nums).toContain(1234.5);
    expect(nums).toContain(2469); // formula result
    expect(first.some((r) => r.type === 0x00e5)).toBe(true);
    expect(first.some((r) => r.type === 0x0205 && r.data[7] === 1 && r.data[6] === 0x07)).toBe(true); // #DIV/0!
  });

  it('builds compound files past 109 FAT sectors', () => {
    const data = new Uint8Array(512 * 128 * 112).map((_, i) => i & 0xff);
    const file = compoundFile('Workbook', data);
    const back = readCfbStream(file);
    expect(back.length).toBe(data.length);
    expect(back[123457]).toBe(data[123457]);
    expect(back[data.length - 1]).toBe(data[data.length - 1]);
  });
});
