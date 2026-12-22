// Turning typed text into cell content, and cell content back into editable text.
import { FErr, E, Value, errFromCode, ymdToSerial } from './values';
import { monthIndex, parseNumberText, parseDateText, numToStr, validDay } from './eval';
import { isDateFormat, formatValue } from './numfmt';
import type { Cell, CellStyle } from './model';

export interface Parsed {
  v: Value;
  f?: string;
  fmt?: string; // number format to apply when the cell is currently General
}

export function parseInput(text: string, existingFmt?: string): Parsed {
  if (text === '') return { v: null };
  if (existingFmt === '@') return { v: text.startsWith("'") ? text : text };
  if (text.startsWith("'")) return { v: text.slice(1) };
  if (text.startsWith('=') && text.length > 1) return { v: null, f: text.slice(1) };
  const t = text.trim();
  if (t === '') return { v: text };
  const up = t.toUpperCase();
  if (up === 'TRUE') return { v: true };
  if (up === 'FALSE') return { v: false };
  if (t.startsWith('#')) {
    const e = errFromCode(t);
    if (e) return { v: e };
  }
  // percent
  let m = /^([-+]?)(\d[\d,]*\.?\d*|\.\d+)\s*%$/.exec(t);
  if (m) {
    const n = parseNumberText(t);
    if (n !== null) {
      const dec = (m[2].split('.')[1] ?? '').length;
      return { v: n, fmt: dec ? '0.' + '0'.repeat(dec) + '%' : '0%' };
    }
  }
  // currency
  m = /^([-+]?)\$\s*([\d,]+\.?\d*|\.\d+)$/.exec(t) || /^\(\$\s*([\d,]+\.?\d*)\)$/.exec(t);
  if (m) {
    const n = parseNumberText(t.replace(/^\(\$\s*/, '(').replace(/^([-+]?)\$\s*/, '$1'));
    if (n !== null) {
      const dec = ((m[2] ?? m[1]).split('.')[1] ?? '').length;
      return { v: n, fmt: dec > 0 ? '"$"#,##0.' + '0'.repeat(dec) : '"$"#,##0' };
    }
  }
  const n = parseNumberText(t);
  if (n !== null) {
    if (t.includes(',')) {
      const dec = (t.split('.')[1] ?? '').length;
      return { v: n, fmt: dec ? '#,##0.' + '0'.repeat(dec) : '#,##0' };
    }
    return { v: n };
  }
  // dates and times
  const d = parseDateText(t);
  if (d !== null) {
    const hasDate = /[\/-]|\b[A-Za-z]{3,}\b/.test(t) && !/^\d{1,2}:\d{2}/.test(t);
    const hasTime = /\d:\d{2}/.test(t);
    let fmt: string;
    if (hasDate && hasTime) fmt = 'm/d/yyyy h:mm';
    else if (hasDate) fmt = /^\d{4}-/.test(t) ? 'yyyy-mm-dd' : /[A-Za-z]/.test(t) ? 'd-mmm-yy' : 'm/d/yyyy';
    else if (/AM|PM|A|P$/i.test(t)) fmt = 'h:mm AM/PM';
    else fmt = /\d:\d{2}:\d{2}/.test(t) ? 'h:mm:ss' : 'h:mm';
    return { v: d, fmt };
  }
  // fraction: 1 1/2 or 0 1/2
  m = /^([-+]?)(\d+)\s+(\d+)\/(\d+)$/.exec(t);
  if (m && +m[4] > 0) return { v: (m[1] === '-' ? -1 : 1) * (+m[2] + +m[3] / +m[4]), fmt: m[4].length > 1 ? '# ??/??' : '# ?/?' };
  // a day without its year: 1/5, Jan 5, 5-Jan
  const thisYear = new Date().getFullYear();
  let mo = 0;
  let dd = 0;
  if ((m = /^(\d{1,2})\/(\d{1,2})$/.exec(t))) [mo, dd] = [+m[1], +m[2]];
  else if ((m = /^([A-Za-z]{3,9})[\s-](\d{1,2})$/.exec(t))) [mo, dd] = [monthIndex(m[1]) + 1, +m[2]];
  else if ((m = /^(\d{1,2})[\s-]([A-Za-z]{3,9})$/.exec(t))) [mo, dd] = [monthIndex(m[2]) + 1, +m[1]];
  if (mo && validDay(thisYear, mo, dd)) return { v: ymdToSerial(thisYear, mo, dd), fmt: 'd-mmm' };
  // a month: Jan 2024
  m = /^([A-Za-z]{3,9})[\s-](\d{4})$/.exec(t);
  if (m && monthIndex(m[1]) >= 0 && +m[2] >= 1900) return { v: ymdToSerial(+m[2], monthIndex(m[1]) + 1, 1), fmt: 'mmm-yy' };
  return { v: text };
}

/** Text shown in the formula bar / cell editor. */
export function editText(cell: Cell | undefined, style?: CellStyle): string {
  if (!cell) return '';
  if (cell.f !== undefined) return '=' + cell.f;
  const v = cell.v;
  if (v === null) return '';
  if (v instanceof FErr) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') {
    const fmt = style?.fmt;
    if (fmt && isDateFormat(fmt)) {
      const code = fmt.replace(/"[^"]*"|\\./g, '').replace(/\[(?![hms]+\])[^\]]*\]/gi, '');
      const hasTime = /[hs]/i.test(code);
      // an m next to hours or seconds means minutes
      const noTime = code.replace(/h+\]?[^a-z]*m+/gi, '').replace(/m+[^a-z]*s/gi, '').replace(/am\/pm|a\/p|\[m+\]/gi, '');
      const hasDate = /[ymd]/i.test(noTime) || v < 0 || v >= 1;
      if (hasDate && hasTime) return formatValue(v, 'm/d/yyyy h:mm:ss').text;
      if (hasDate) return formatValue(v, 'm/d/yyyy').text;
      return formatValue(v, 'h:mm:ss').text;
    }
    if (fmt && /%/.test(fmt) && !isDateFormat(fmt)) {
      return numToStr(parseFloat((v * 100).toPrecision(15))) + '%';
    }
    return numToStr(v);
  }
  // text: protect strings that would be re-parsed as something else
  if (v.startsWith('=') || v.startsWith("'")) return "'" + v;
  const p = parseInput(v);
  if (typeof p.v !== 'string' || p.f !== undefined) return "'" + v;
  return v;
}

export { E };
