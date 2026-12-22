import { describe, expect, it } from 'vitest';
import { chartData, newChart, seriesFromRange } from '../src/core/chart';
import { Workbook } from '../src/core/model';
import { applyInput, duplicateSheet, insertRows } from '../src/core/ops';
import { fromJSON, toJSON } from '../src/core/serialize';
import { readXlsx, writeXlsx } from '../src/core/xlsx';
import { niceScale } from '../src/ui/chartdraw';

function sample() {
  const wb = new Workbook();
  const s = wb.sheets[0];
  const rows = [
    ['Month', 'Sales', 'Costs'],
    ['Jan', '10', '4'],
    ['Feb', '20', '8'],
    ['Mar', '15', '9'],
  ];
  wb.transact('x', () => rows.forEach((row, r) => row.forEach((v, c) => applyInput(wb, s, r, c, v))));
  return { wb, s };
}

describe('charts', () => {
  it('finds series, names and categories in a block of data', () => {
    const { wb, s } = sample();
    const series = seriesFromRange(wb, s, { r1: 0, c1: 0, r2: 3, c2: 2 });
    expect(series.length).toBe(2);
    const ch = newChart(wb, s, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'column', { r: 0, c: 4 })!;
    const d = chartData(wb, ch);
    expect(d.cats).toEqual(['Jan', 'Feb', 'Mar']);
    expect(d.series.map((x) => x.name)).toEqual(['Sales', 'Costs']);
    expect(d.series[0].values).toEqual([10, 20, 15]);
    // by rows: one series per month
    expect(seriesFromRange(wb, s, { r1: 0, c1: 0, r2: 3, c2: 2 }, true).length).toBe(3);
  });

  it('follows inserted rows and copied sheets', () => {
    const { wb, s } = sample();
    const ch = newChart(wb, s, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'line', { r: 5, c: 0 })!;
    s.charts.push(ch);
    wb.transact('ins', () => insertRows(wb, s, 2, 1));
    expect(s.charts[0].series[0].val.rect).toEqual({ r1: 1, c1: 1, r2: 4, c2: 1 });
    expect(s.charts[0].at.r).toBe(6);
    const copy = duplicateSheet(wb, s);
    expect(copy.charts.length).toBe(1);
    expect(copy.charts[0].id).not.toBe(ch.id);
    expect(copy.charts[0].series[0].val.sheet).toBe(copy.id);
  });

  it('round-trips through .sheetly and .xlsx', () => {
    const { wb, s } = sample();
    const ch = newChart(wb, s, { r1: 0, c1: 0, r2: 3, c2: 2 }, 'bar', { r: 1, c: 4 })!;
    ch.grouping = 'stacked';
    ch.title = 'Money';
    s.charts.push(ch);
    wb.addSheet('Other');

    const j = fromJSON(toJSON(wb)).wb;
    expect(j.sheets[0].charts.length).toBe(1);
    expect(j.sheets[0].charts[0].series[0].val.sheet).toBe(j.sheets[0].id);
    expect(chartData(j, j.sheets[0].charts[0]).series[1].values).toEqual([4, 8, 9]);

    const x = readXlsx(writeXlsx(wb));
    const back = x.sheets[0].charts[0];
    expect(back.type).toBe('bar');
    expect(back.grouping).toBe('stacked');
    expect(back.title).toBe('Money');
    expect(back.legend).toBe(true);
    expect(back.at).toMatchObject({ r: 1, c: 4 });
    expect(Math.abs(back.w - ch.w)).toBeLessThan(2);
    expect(Math.abs(back.h - ch.h)).toBeLessThan(2);
    const d = chartData(x, back);
    expect(d.cats).toEqual(['Jan', 'Feb', 'Mar']);
    expect(d.series.map((v) => v.name)).toEqual(['Sales', 'Costs']);
    expect(x.sheets[1].charts.length).toBe(0);
  });

  it('reads a pie and a scatter chart', () => {
    const { wb, s } = sample();
    s.charts.push(newChart(wb, s, { r1: 0, c1: 0, r2: 3, c2: 1 }, 'pie', { r: 0, c: 5 })!);
    s.charts.push(newChart(wb, s, { r1: 0, c1: 1, r2: 3, c2: 2 }, 'scatter', { r: 20, c: 5 })!);
    const x = readXlsx(writeXlsx(wb));
    expect(x.sheets[0].charts.map((c) => c.type)).toEqual(['pie', 'scatter']);
    const sc = chartData(x, x.sheets[0].charts[1]);
    expect(sc.xs).toEqual([10, 20, 15]);
    expect(sc.series[0].values).toEqual([4, 8, 9]);
  });

  it('picks round axis steps', () => {
    expect(niceScale(0, 97)).toEqual({ lo: 0, hi: 100, step: 20 });
    expect(niceScale(3, 3).lo).toBeLessThan(3);
  });
});
