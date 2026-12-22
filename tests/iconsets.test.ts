import { describe, expect, it } from 'vitest';
import { CFEngine, defaultThresholds } from '../src/core/cf';
import { Workbook } from '../src/core/model';
import { applyInput } from '../src/core/ops';
import { readXlsx, writeXlsx } from '../src/core/xlsx';

describe('icon sets', () => {
  it('picks icons by percent thresholds and round-trips through xlsx', () => {
    const wb = new Workbook();
    const s = wb.sheets[0];
    wb.transact('x', () => {
      for (let r = 0; r < 10; r++) applyInput(wb, s, r, 0, String((r + 1) * 10));
      s.cf.push({ id: wb.nextRuleId++, rect: { r1: 0, c1: 0, r2: 9, c2: 0 }, type: 'icons', iconSet: '3Arrows', thresholds: defaultThresholds(3) });
    });
    const cf = new CFEngine(wb);
    expect(cf.evaluate(s, 0, 0)?.icon?.i).toBe(0);
    expect(cf.evaluate(s, 4, 0)?.icon?.i).toBe(1);
    expect(cf.evaluate(s, 9, 0)?.icon?.i).toBe(2);

    s.cf[0].reverse = true;
    s.cf[0].iconOnly = true;
    s.cf[0].thresholds = [{ type: 'percent', val: '0' }, { type: 'num', val: '50', gt: true }, { type: 'num', val: '80' }];
    const back = readXlsx(writeXlsx(wb));
    const rule = back.sheets[0].cf[0];
    expect(rule.type).toBe('icons');
    expect(rule.iconSet).toBe('3Arrows');
    expect(rule.reverse).toBe(true);
    expect(rule.iconOnly).toBe(true);
    expect(rule.thresholds).toEqual([{ type: 'percent', val: '0' }, { type: 'num', val: '50', gt: true }, { type: 'num', val: '80' }]);
    const cf2 = new CFEngine(back);
    expect(cf2.evaluate(back.sheets[0], 4, 0)?.icon).toEqual({ set: '3Arrows', i: 2, hideValue: true }); // 50 is not > 50 -> lowest, reversed
    expect(cf2.evaluate(back.sheets[0], 5, 0)?.icon?.i).toBe(1);
    expect(cf2.evaluate(back.sheets[0], 9, 0)?.icon?.i).toBe(0);
  });
});
