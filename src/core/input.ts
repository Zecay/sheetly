// Turning typed text into cell content, and cell content back into editable text.
import { FErr, E, Value, errFromCode } from './values';
import { FUNCS, numToStr } from './eval';
import { Node, parseFormula } from './parser';
import { readTyped } from './typed';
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
  const up = text.toUpperCase();
  if (up === 'TRUE') return { v: true };
  if (up === 'FALSE') return { v: false };
  if (text.startsWith('#')) {
    const e = errFromCode(text.trim());
    if (e) return { v: e };
  }
  const n = readTyped(text);
  if (n) return { v: n.v, ...(n.fmt ? { fmt: n.fmt } : {}) };
  // +A1*2 and -SUM(A1:A3) start a formula too, but +1-555-1234 stays a phone number (Excel would subtract)
  if (/^[-+]/.test(text) && /\d/.test(text) && /^[-+]+\s*[\d.(A-Za-z$']/.test(text)) {
    try {
      if (/[A-Za-z]/.test(text) && calculates(parseFormula(text))) return { v: null, f: text };
    } catch {
      // ordinary text
    }
  }
  return { v: text };
}

/** True when a formula without "=" is clearly one: it uses only numbers, cells and known functions. */
function calculates(n: Node): boolean {
  switch (n.k) {
    case 'num': case 'ref': case 'range': return true;
    case 'un': case 'pct': return calculates(n.x);
    case 'bin': return calculates(n.l) && calculates(n.r);
    case 'call': return FUNCS.has(n.name);
    default: return false;
  }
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
