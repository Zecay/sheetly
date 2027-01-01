// Reading text as a number, date or time, by the rules desktop Excel (US English) was seen to follow.
import { MONTHS, ymdToSerial } from './values';

export interface Typed {
  v: number;
  fmt?: string; // the format Excel gives the cell; none means General
  date?: 'date' | 'time' | 'both';
}

const CURRENCY = '$#,##0_);[Red]($#,##0)';
const CURRENCY2 = '$#,##0.00_);[Red]($#,##0.00)';

/** A real calendar day (so 2/30 stays text), allowing Excel's 2/29/1900. */
export function validDay(y: number, m: number, d: number): boolean {
  if (m < 1 || m > 12 || d < 1) return false;
  return d <= (y === 1900 && m === 2 ? 29 : new Date(Date.UTC(y, m, 0)).getUTCDate());
}

/** 0-11 for Jan, January, Sept and so on, else -1. */
export function monthIndex(s: string): number {
  const l = s.toLowerCase();
  return l.length < 3 ? -1 : MONTHS.findIndex((m) => m.toLowerCase().startsWith(l));
}

/** Digits of other scripts (Arabic, Devanagari...) as 0-9. */
function plainDigits(s: string): string {
  // eslint-disable-next-line no-control-regex
  if (/^[\x00-\x7f]*$/.test(s)) return s;
  return s.replace(/[\u0660-\u0669\u06f0-\u06f9\u0966-\u096f]/g, (c) => String((c.charCodeAt(0) & 0xf) - (c.charCodeAt(0) >= 0x966 ? 6 : 0)));
}

/** Unsigned digits with an optional decimal part and exponent. Excel keeps 15 digits. */
function digits(s: string): number | null {
  if (!/^(?:\d+(?:,\d{3,})*(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?$/.test(s)) return null;
  let t = s.replace(/,/g, '');
  const sig = t.replace(/[eE].*$/, '').replace('.', '').replace(/^0+/, '');
  if (sig.length > 15) {
    let seen = 0;
    const e = t.search(/[eE]/);
    const body = e < 0 ? t : t.slice(0, e);
    t = body.replace(/\d/g, (c) => (seen || c !== '0' ? (++seen > 15 ? '0' : c) : c)) + (e < 0 ? '' : t.slice(e));
  }
  const n = parseFloat(t);
  if (!Number.isFinite(n) || (n === 0 && /[1-9]/.test(sig))) return null; // 1e400 and 1e-400 stay text
  return n;
}

/** Plain numbers, with , $ € % ( ) and mixed fractions such as 1 1/2. */
export function readNumber(text: string): Typed | null {
  let t = text.replace(/^ +| +$/g, '');
  if (!t || !/\d|[\u0660-\u096f]/.test(t)) return null;
  t = plainDigits(t);
  if (/^\d+$/.test(t) && t.length < 16) return { v: Number(t) };
  let neg = false;
  let signed = false;
  let cur = '';
  let pct = false;
  let paren = false;
  const sign = () => {
    if (signed || !/^[-+]/.test(t)) return;
    signed = true;
    neg = t[0] === '-';
    t = t.slice(1).replace(/^ +/, '');
  };
  const symbol = () => {
    if (cur || !/^[$€]/.test(t)) return;
    cur = t[0];
    t = t.slice(1).replace(/^ +/, '');
  };
  const percent = () => {
    if (pct || !t.startsWith('%')) return;
    pct = true;
    t = t.slice(1).replace(/^ +/, '');
  };
  sign();
  symbol();
  percent();
  if (!signed && t.startsWith('(') && t.endsWith(')')) {
    paren = signed = neg = true;
    t = t.slice(1, -1).trim();
    symbol();
  }
  if (!paren) sign();
  if (!cur && t.endsWith('€')) {
    cur = '€';
    t = t.slice(0, -1).replace(/ +$/, '');
  }
  if (!pct && t.endsWith('%')) {
    pct = true;
    t = t.slice(0, -1).replace(/ +$/, '');
  }
  if (cur && pct) return null;
  const out = (n: number, fmt?: string): Typed => {
    if (pct) n = parseFloat((n / 100).toPrecision(15));
    return { v: neg && n ? -n : n, ...(fmt ? { fmt } : {}) };
  };
  const m = /^(\d+) +(\d+)\/(\d+)$/.exec(t);
  if (m && !cur) return +m[3] > 0 && +m[3] <= 32767 && +m[2] <= 32767 ? out(+m[1] + +m[2] / +m[3], pct ? '0.00%' : m[3].length > 1 ? '# ??/??' : '# ?/?') : null;
  const n = digits(t);
  if (n === null) return null;
  const dec = /\.\d/.test(t);
  if (/e/i.test(t)) return out(n, '0.00E+00');
  if (pct) return out(n, dec ? '0.00%' : '0%');
  if (cur === '$') return out(n, dec ? CURRENCY2 : CURRENCY);
  if (cur) return out(n, dec ? '[$€-2] #,##0.00' : '[$€-2] #,##0');
  return out(n, t.includes(',') ? (dec ? '#,##0.00' : '#,##0') : undefined);
}

const year2 = (s: string): number => (s.length <= 2 ? +s + (+s < 30 ? 2000 : 1900) : s.length === 4 ? +s : 0);

function readDay(t: string): Typed | null {
  const day = (y: number, m: number, d: number, fmt: string): Typed | null => (y >= 1900 && y <= 9999 && validDay(y, m, d) ? { v: ymdToSerial(y, m, d), fmt, date: 'date' } : null);
  const now = new Date().getFullYear();
  /** A month with one more number: the day if this year has it, else the year. */
  const dayOrYear = (m: number, s: string): Typed | null => {
    if (m < 1 || m > 12) return null;
    if (s.length === 4) return day(+s, m, 1, 'mmm-yy');
    return s.length > 2 ? null : validDay(now, m, +s) ? day(now, m, +s, 'd-mmm') : day(year2(s), m, 1, 'mmm-yy');
  };
  let m = /^(\d{1,2}) *[-/] *(\d{1,2}) *[-/] *(\d{1,4})$/.exec(t);
  if (m) return day(year2(m[3]), +m[1], +m[2], 'm/d/yyyy');
  if ((m = /^(\d{4}) *[-/] *(\d{1,2}) *[-/] *(\d{1,2})$/.exec(t))) return day(+m[1], +m[2], +m[3], 'm/d/yyyy');
  if ((m = /^(\d{1,2}) *[-/] *(\d{1,4})$/.exec(t))) return dayOrYear(+m[1], m[2]);
  if ((m = /^(\d{1,2})(?: *[-/] *| +)([A-Za-z]{3,9})(?:(?: *[-/,] *| +)(\d{1,4}))?$/.exec(t))) {
    const mo = monthIndex(m[2]) + 1;
    return !mo ? null : m[3] ? day(year2(m[3]), mo, +m[1], 'd-mmm-yy') : day(now, mo, +m[1], 'd-mmm');
  }
  if ((m = /^([A-Za-z]{3,9}) +(\d{1,2}) *, *(\d{1,4})$/.exec(t))) {
    const mo = monthIndex(m[1]) + 1;
    return mo ? day(year2(m[3]), mo, +m[2], 'd-mmm-yy') : null;
  }
  if ((m = /^([A-Za-z]{3,9})(?: *[-/] *| +)(\d{1,4})$/.exec(t))) return dayOrYear(monthIndex(m[1]) + 1, m[2]);
  return null;
}

function readClock(t: string): Typed | null {
  const m = /^(\d{1,4})(?::(\d{1,4})?(?::(\d{1,4}(?:\.\d*)?)?)?)?(?: +(AM|PM|A|P))?$/i.exec(t);
  if (!m || (!t.includes(':') && !m[4])) return null;
  let h = +m[1];
  const mi = +(m[2] ?? 0);
  const s = +(m[3] ?? 0);
  if (m[4]) {
    if (h > 12) return null;
    h = (h % 12) + (/^p/i.test(m[4]) ? 12 : 0);
  }
  const over = (mi > 59 ? 1 : 0) + (s >= 60 ? 1 : 0) + (h > 23 ? 1 : 0);
  if (over > 1) return null;
  const secs = m[3] !== undefined;
  const fmt = mi > 59 || s >= 60 ? undefined : m[3]?.includes('.') ? 'mm:ss.0' : h > 23 ? '[h]:mm:ss' : (secs ? 'h:mm:ss' : 'h:mm') + (m[4] ? ' AM/PM' : '');
  return { v: (h * 3600 + mi * 60 + s) / 86400, ...(fmt ? { fmt } : {}), date: 'time' };
}

/** Dates and times: 1/5/2024, 5-Jan, Jan 2024, 12:30 PM, 1/5/2024 12:30... */
export function readDate(text: string): Typed | null {
  const t = plainDigits(text.replace(/^ +| +$/g, ''));
  if (t.length > 60 || !/^[\dA-Za-z]/.test(t) || !/\d/.test(t)) return null;
  const one = readDay(t) ?? readClock(t);
  if (one) return one;
  // a day and a time, in either order
  const m = /^(.*\S) +(\d{1,4}(?::\S*)?(?: +(?:AM|PM|A|P))?)$/i.exec(t);
  let d = m && readDay(m[1]);
  let c = m && readClock(m[2]);
  if (!d || !c) {
    const k = /^(\d{1,4}(?::\S*)?(?: +(?:AM|PM|A|P))?) +(\S.*)$/i.exec(t);
    c = k && readClock(k[1]);
    d = k && readDay(k[2]);
  }
  return d && c && c.v < 1 ? { v: d.v + c.v, fmt: 'm/d/yyyy h:mm', date: 'both' } : null;
}

export const readTyped = (text: string): Typed | null => readNumber(text) ?? readDate(text);
