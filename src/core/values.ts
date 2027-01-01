// Cell values, error values and date serial helpers.

export class FErr {
  constructor(public code: string) {}
  toString(): string {
    return this.code;
  }
}

export const E = {
  DIV0: new FErr('#DIV/0!'),
  REF: new FErr('#REF!'),
  NAME: new FErr('#NAME?'),
  VALUE: new FErr('#VALUE!'),
  NA: new FErr('#N/A'),
  NUM: new FErr('#NUM!'),
  NULL: new FErr('#NULL!'),
  CIRC: new FErr('#CIRC!'),
  SPILL: new FErr('#SPILL!'),
  CALC: new FErr('#CALC!'),
};

const ERR_BY_CODE = new Map<string, FErr>(Object.values(E).map((e) => [e.code, e]));
export function errFromCode(code: string): FErr | undefined {
  return ERR_BY_CODE.get(code.toUpperCase());
}

export type Value = number | string | boolean | FErr | null;

export function isErr(v: unknown): v is FErr {
  return v instanceof FErr;
}

// ---------- dates (1900 system, including the Lotus leap-year bug) ----------

const MS_DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);

/** Real calendar date -> Excel serial (1 = 1900-01-01; 60 = fake 1900-02-29). */
export function ymdToSerial(y: number, m: number, d: number): number {
  if (y === 1900 && m === 2 && d === 29) return 60; // the day Excel believes in
  const ms = Date.UTC(y, m - 1, d);
  const days = Math.round((ms - Date.UTC(1899, 11, 31)) / MS_DAY); // 1900-01-01 -> 1
  return days >= 60 ? days + 1 : days;
}

export function serialToYmd(serial: number): { y: number; m: number; d: number } {
  let n = Math.floor(serial);
  if (n === 60) return { y: 1900, m: 2, d: 29 };
  if (n === 0) return { y: 1900, m: 1, d: 0 }; // what an empty cell gives in Excel
  if (n > 60) n -= 1;
  const dt = new Date(Date.UTC(1899, 11, 31) + n * MS_DAY);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
}

export function weekdayOf(serial: number): number {
  // Excel: serial 1 (1900-01-01) is a Sunday in the 1900 system -> 0 = Sunday
  const n = Math.floor(serial);
  return ((n - 1) % 7 + 7) % 7;
}

export function serialToTime(serial: number): { h: number; mi: number; s: number; ms: number } {
  let frac = serial - Math.floor(serial);
  // round to milliseconds to avoid 59.9999 artefacts
  let total = Math.round(frac * 86400000);
  if (total >= 86400000) total = 86399999;
  const h = Math.floor(total / 3600000);
  const mi = Math.floor((total % 3600000) / 60000);
  const s = Math.floor((total % 60000) / 1000);
  const ms = total % 1000;
  return { h, mi, s, ms };
}

export function nowSerial(): number {
  const d = new Date();
  const local = d.getTime() - d.getTimezoneOffset() * 60000;
  return (local - EPOCH) / MS_DAY + 0; // fractional part is the local time
}

export function todaySerial(): number {
  return Math.floor(nowSerial());
}

export const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
export const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

const order = new Intl.Collator('en', { sensitivity: 'accent' });
const base = new Intl.Collator('en', { sensitivity: 'base' });
const SIGNS = '!#$%&()*,./:;?@[\\]^_`{|}~+<=>'; // in Windows' order, before digits and letters
const LONG: Record<string, string> = { 'ß': 'ss', 'æ': 'ae', 'Æ': 'AE', 'œ': 'oe', 'Œ': 'OE' };
/** Text order as Excel has it: case does not count, and "-" and "'" only decide between otherwise equal texts. */
export function compareText(a: string, b: string): number {
  if (a === b) return 0;
  const key = (s: string) => s.replace(/[-']/g, '').replace(/[\u00df\u00e6\u00c6\u0153\u0152]/g, (c) => LONG[c]);
  const x = key(a);
  const y = key(b);
  const c = /[!-/:-@[-`{-~]/.test(x + y) ? compareSigns(x, y) : order.compare(x, y);
  if (c) return c;
  const minor = (s: string) => s.replace(/[^-']/g, '').length;
  const n = minor(a) - minor(b);
  return n || !minor(a) ? n : a.toLowerCase() < b.toLowerCase() ? -1 : a.toLowerCase() > b.toLowerCase() ? 1 : 0;
}
function compareSigns(x: string, y: string): number {
  for (let i = 0; i < Math.min(x.length, y.length); i++) {
    if (x[i] === y[i]) continue;
    const p = SIGNS.indexOf(x[i]);
    const q = SIGNS.indexOf(y[i]);
    const space = Number(y[i] === ' ') - Number(x[i] === ' ');
    const d = p < 0 && q < 0 ? base.compare(x[i], y[i]) : space || (p < 0 ? 1 : q < 0 ? -1 : p - q);
    if (d) return d;
  }
  return x.length - y.length || order.compare(x, y);
}

/** Uppercase that keeps the length of the text, so \u00df stays. */
export const upper = (s: string): string => (s.includes('\u00df') ? s.split('\u00df').map((t) => t.toUpperCase()).join('\u00df') : s.toUpperCase());

/** Characters 128-159 of Windows text, which CHAR and CODE use. */
export const WIN = '\u20ac\u0081\u201a\u0192\u201e\u2026\u2020\u2021\u02c6\u2030\u0160\u2039\u0152\u008d\u017d\u008f\u0090\u2018\u2019\u201c\u201d\u2022\u2013\u2014\u02dc\u2122\u0161\u203a\u0153\u009d\u017e\u0178';
