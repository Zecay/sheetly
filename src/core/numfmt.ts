// Excel-style number format engine: General, 0.00, #,##0, percent, dates, times, text, custom codes.
import { DAYS, MONTHS, serialToTime, serialToYmd, weekdayOf, FErr } from './values';

/** Marks the point where "*" fill splits left-aligned and right-aligned text (accounting formats). */
export const FILL_MARK = '';

export interface Formatted {
  text: string;
  color?: string; // css colour from [Red] etc
  isNumber: boolean;
}

const COLORS: Record<string, string> = {
  black: '#000000',
  blue: '#0000ff',
  cyan: '#00aaaa',
  green: '#007a00',
  magenta: '#cc00cc',
  red: '#e00000',
  white: '#ffffff',
  yellow: '#c8a800',
};

type Tok =
  | { t: 'lit'; s: string }
  | { t: 'digit'; c: '0' | '#' | '?' }
  | { t: 'dec' }
  | { t: 'comma' }
  | { t: 'pct' }
  | { t: 'exp'; sign: boolean }
  | { t: 'text' } // @
  | { t: 'fill'; c: string }
  | { t: 'slash' }
  | { t: 'date'; k: string } // y,m,d,h,s tokens with the full run text e.g. "yyyy", "mmm", "[h]"
  | { t: 'ampm'; s: string }
  | { t: 'general' };

interface Section {
  toks: Tok[];
  cond?: { op: string; v: number };
  color?: string;
  isDate: boolean;
  src: string;
}

const sectionCache = new Map<string, Section[]>();

export function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '';
  let inQ = false;
  let inB = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '\\' && i + 1 < fmt.length && !inQ) {
      cur += ch + fmt[++i];
      continue;
    }
    if (ch === '"') inQ = !inQ;
    else if (!inQ && ch === '[') inB = true;
    else if (!inQ && ch === ']') inB = false;
    if (ch === ';' && !inQ && !inB) {
      out.push(cur);
      cur = '';
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

function parseSection(src: string): Section {
  const toks: Tok[] = [];
  let cond: Section['cond'];
  let color: string | undefined;
  let isDate = false;
  let i = 0;
  const n = src.length;
  while (i < n) {
    const ch = src[i];
    if (ch === '"') {
      let j = i + 1;
      let s = '';
      while (j < n && src[j] !== '"') s += src[j++];
      toks.push({ t: 'lit', s });
      i = j + 1;
      continue;
    }
    if (ch === '\\') {
      toks.push({ t: 'lit', s: src[i + 1] ?? '' });
      i += 2;
      continue;
    }
    if (ch === '[') {
      const j = src.indexOf(']', i);
      if (j < 0) break;
      const body = src.slice(i + 1, j);
      i = j + 1;
      const lower = body.toLowerCase();
      if (COLORS[lower]) {
        color = COLORS[lower];
        continue;
      }
      const m = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+)$/.exec(body);
      if (m) {
        cond = { op: m[1], v: parseFloat(m[2]) };
        continue;
      }
      if (/^(h+|m+|s+)$/i.test(body)) {
        toks.push({ t: 'date', k: '[' + lower + ']' });
        isDate = true;
        continue;
      }
      if (body.startsWith('$')) {
        // [$-409] or [$€-407]: currency symbol part
        const cur = body.slice(1).split('-')[0];
        if (cur) toks.push({ t: 'lit', s: cur });
        continue;
      }
      continue; // unknown bracket (locale etc.)
    }
    if (ch === '_') {
      toks.push({ t: 'lit', s: ' ' });
      i += 2;
      continue;
    }
    if (ch === '*') {
      toks.push({ t: 'fill', c: src[i + 1] ?? ' ' });
      i += 2;
      continue;
    }
    if (ch === '0' || ch === '#' || ch === '?') {
      toks.push({ t: 'digit', c: ch });
      i++;
      continue;
    }
    if (ch === '.') {
      toks.push({ t: 'dec' });
      i++;
      continue;
    }
    if (ch === ',') {
      toks.push({ t: 'comma' });
      i++;
      continue;
    }
    if (ch === '%') {
      toks.push({ t: 'pct' });
      i++;
      continue;
    }
    if (ch === '@') {
      toks.push({ t: 'text' });
      i++;
      continue;
    }
    if (ch === '/') {
      toks.push({ t: 'slash' });
      i++;
      continue;
    }
    if ((ch === 'E' || ch === 'e') && (src[i + 1] === '+' || src[i + 1] === '-')) {
      toks.push({ t: 'exp', sign: src[i + 1] === '+' });
      i += 2;
      continue;
    }
    const rest = src.slice(i);
    if (/^general/i.test(rest)) {
      toks.push({ t: 'general' });
      i += 7;
      continue;
    }
    if (/^(AM\/PM|A\/P)/i.test(rest)) {
      const m = /^(AM\/PM|A\/P)/i.exec(rest)!;
      toks.push({ t: 'ampm', s: m[1] });
      isDate = true;
      i += m[1].length;
      continue;
    }
    if (/[ymdhsYMDHS]/.test(ch) || (ch === 'e' && !toks.some((t) => t.t === 'digit'))) {
      let j = i;
      const lc = ch.toLowerCase();
      while (j < n && src[j].toLowerCase() === lc) j++;
      toks.push({ t: 'date', k: lc === 'e' ? 'yyyy' : lc.repeat(j - i) });
      isDate = true;
      i = j;
      continue;
    }
    toks.push({ t: 'lit', s: ch });
    i++;
  }
  return { toks, cond, color, isDate, src };
}

function getSections(fmt: string): Section[] {
  let s = sectionCache.get(fmt);
  if (!s) {
    s = splitSections(/^\[\$-F800\]/i.test(fmt) ? 'dddd, mmmm d, yyyy' : fmt).map(parseSection); // F800 = the system's long date
    if (sectionCache.size > 500) sectionCache.clear();
    sectionCache.set(fmt, s);
  }
  return s;
}

export function isDateFormat(fmt: string): boolean {
  if (!fmt || fmt === 'General') return false;
  const secs = getSections(fmt);
  return secs.length > 0 && secs[0].isDate;
}

export function isTextFormat(fmt: string): boolean {
  return fmt === '@';
}

/** |x| with d decimals, rounded half up on the 15 digits Excel keeps. */
export function fixedDigits(x: number, d: number): string {
  const [m, exp] = Math.abs(x).toExponential(14).split('e');
  const e = Number(exp);
  const all = m.replace('.', ''); // 15 digits; the first stands for 10^e
  const keep = e + 1 + d; // digits up to the last decimal shown
  let n = keep < 0 ? 0n : BigInt(all.slice(0, keep) || '0');
  if (keep > 15) n *= 10n ** BigInt(keep - 15);
  else if (keep >= 0 && all.charCodeAt(keep) >= 53) n += 1n;
  const t = n.toString().padStart(d + 1, '0');
  return d ? t.slice(0, -d) + '.' + t.slice(-d) : t;
}

function roundHalfUp(x: number, d: number): number {
  return d > 15 || !Number.isFinite(x) ? x : Math.sign(x) * Number(fixedDigits(x, d));
}

export function generalFormat(x: number): string {
  if (x === 0) return '0';
  if (!isFinite(x)) return String(x);
  const a = Math.abs(x);
  if (a >= 1e11 || a < 1e-9) {
    let s = x.toExponential(5);
    let [m, e] = s.split('e');
    if (m.includes('.')) m = m.replace(/0+$/, '').replace(/\.$/, '');
    const sign = e[0] === '-' ? '-' : '+';
    const digits = e.replace(/^[+-]/, '').padStart(2, '0');
    return m + 'E' + sign + digits;
  }
  const intDigits = a >= 1 ? Math.floor(Math.log10(a)) + 1 : 1;
  const dec = Math.max(0, 10 - intDigits);
  let s = roundHalfUp(x, dec).toFixed(dec);
  if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  if (s === '-0') s = '0';
  return s;
}

function condOk(sec: Section, x: number): boolean {
  if (!sec.cond) return true;
  const { op, v } = sec.cond;
  switch (op) {
    case '<': return x < v;
    case '>': return x > v;
    case '<=': return x <= v;
    case '>=': return x >= v;
    case '=': return x === v;
    case '<>': return x !== v;
  }
  return true;
}

const hasText = (s: Section) => s.toks.some((t) => t.t === 'text');
/** The section text goes to: the fourth, or a last one with "@". */
const textSection = (secs: Section[]): Section | undefined => secs[3] ?? (hasText(secs[secs.length - 1]) ? secs[secs.length - 1] : undefined);

/** Pick the section for a number and say whether it shows its own minus sign. */
function pickSection(all: Section[], x: number): { sec?: Section; minus: boolean } {
  const secs = all.length < 4 && textSection(all) ? all.slice(0, -1) : all.slice(0, 3);
  const neg = x < 0;
  if (!secs.length) return { minus: neg };
  if (secs.some((s) => s.cond)) {
    for (const s of secs.slice(0, 2)) if (s.cond && condOk(s, x)) return { sec: s, minus: neg && !(/^[<=]/.test(s.cond.op) && s.cond.v <= 0) };
    return { sec: secs.find((s) => !s.cond) ?? secs[secs.length - 1], minus: neg };
  }
  if (secs.length === 1) return { sec: secs[0], minus: neg };
  if (neg) return { sec: secs[1], minus: false };
  return { sec: secs.length > 2 && x === 0 ? secs[2] : secs[0], minus: false };
}

export function formatValue(v: number | string | boolean | FErr | null, fmt: string, opts?: { width?: number }): Formatted {
  if (v === null) return { text: '', isNumber: false };
  if (v instanceof FErr) return { text: v.code, isNumber: false };
  if (typeof v === 'boolean') v = v ? 'TRUE' : 'FALSE';
  if (typeof v === 'string') {
    if (!fmt || fmt === 'General') return { text: v, isNumber: false };
    const sec = textSection(getSections(fmt));
    if (!sec) return { text: v, isNumber: false };
    let out = '';
    for (const t of sec.toks) {
      if (t.t === 'text') out += v;
      else if (t.t === 'lit') out += t.s;
      else if (t.t === 'fill') out += FILL_MARK;
    }
    return { text: out, color: sec.color, isNumber: false };
  }
  // number
  if (!fmt || fmt === 'General') return { text: generalFormat(v), isNumber: true };
  const { sec, minus } = pickSection(getSections(fmt), v);
  if (!sec) return { text: generalFormat(v), isNumber: true }; // only a section for text
  if (sec.toks.length === 0) return { text: minus ? '-' : '', color: sec.color, isNumber: true };
  let text: string;
  if (sec.toks.some((t) => t.t === 'general')) text = (minus ? '-' : '') + sec.toks.map((t) => (t.t === 'general' ? generalFormat(Math.abs(v as number)) : tokLit(t))).join('');
  else if (sec.isDate) text = formatDate(sec, v);
  else text = formatNumberSection(sec, v, minus);
  return { text, color: sec.color, isNumber: true };
}

// ---------------- numbers ----------------

function formatNumberSection(sec: Section, x: number, addMinus: boolean): string {
  const toks = sec.toks;
  let a = Math.abs(x);

  // fractions
  if (toks.some((t) => t.t === 'slash') && toks.some((t) => t.t === 'digit')) return formatFraction(toks, a, addMinus);

  // percent scaling
  let pcts = 0;
  for (const t of toks) if (t.t === 'pct') pcts++;
  if (pcts) a *= Math.pow(100, pcts);

  // trailing commas scale by 1000
  const firstDigit = toks.findIndex((t) => t.t === 'digit');
  let lastDigit = -1;
  for (let i = toks.length - 1; i >= 0; i--) if (toks[i].t === 'digit') { lastDigit = i; break; }
  if (firstDigit < 0) {
    // no placeholders: just literals (e.g. "N/A" or text only section)
    let out = '';
    for (const t of toks) out += tokLit(t);
    return (addMinus ? '-' : '') + out;
  }
  let scale = 0;
  for (let i = lastDigit + 1; i < toks.length && toks[i].t === 'comma'; i++) scale++;
  if (scale) a /= Math.pow(1000, scale);

  const decIdx = toks.findIndex((t, i) => t.t === 'dec' && i > firstDigit - 1 && i < lastDigit + 1 && i >= firstDigit);
  const expIdx = toks.findIndex((t) => t.t === 'exp');
  const endInt = decIdx >= 0 ? decIdx : expIdx >= 0 ? expIdx : lastDigit + 1;

  let decPlaces = 0;
  if (decIdx >= 0) {
    const stop = expIdx >= 0 ? expIdx : toks.length;
    for (let i = decIdx + 1; i < stop; i++) if (toks[i].t === 'digit') decPlaces++;
  }

  let expStr = '';
  if (expIdx >= 0) {
    const et = toks[expIdx] as { t: 'exp'; sign: boolean };
    let expDigits = 0;
    for (let i = expIdx + 1; i < toks.length; i++) if (toks[i].t === 'digit') expDigits++;
    let intDigitsPattern = 0;
    for (let i = firstDigit; i < endInt; i++) if (toks[i].t === 'digit') intDigitsPattern++;
    let e = a === 0 ? 0 : Math.floor(Math.log10(a));
    if (intDigitsPattern > 1) e = Math.floor(e / intDigitsPattern) * intDigitsPattern;
    let mant = a === 0 ? 0 : a / Math.pow(10, e);
    mant = roundHalfUp(mant, decPlaces);
    const step = Math.max(1, intDigitsPattern);
    if (mant >= Math.pow(10, step)) {
      mant /= Math.pow(10, step);
      e += step;
    }
    a = mant;
    const es = String(Math.abs(e)).padStart(expDigits, '0');
    expStr = 'E' + (e < 0 ? '-' : et.sign ? '+' : '') + es;
  }

  const fixed = fixedDigits(a, decPlaces);
  if (!/[1-9]/.test(fixed)) addMinus = false; // -0.004 as 0.00 is just 0.00
  let [ip, fp = ''] = fixed.split('.');
  // integer pattern contains '0'?
  let hasZeroInt = false;
  for (let i = firstDigit; i < endInt; i++) {
    const t = toks[i];
    if (t.t === 'digit' && t.c === '0') hasZeroInt = true;
  }
  if (ip === '0' && expIdx >= 0) ip = ip.repeat(Math.max(1, toks.slice(firstDigit, endInt).filter((t) => t.t === 'digit').length));
  else if (ip === '0' && !hasZeroInt) ip = '';
  const grouping = (() => {
    for (let i = firstDigit; i < lastDigit; i++) if (toks[i].t === 'comma') return true;
    return false;
  })();

  // prefix
  let out = '';
  let negDone = false;
  const putNeg = () => {
    if (addMinus && !negDone) {
      out += '-';
      negDone = true;
    }
  };
  for (let i = 0; i < firstDigit; i++) {
    const t = toks[i];
    if ((t.t === 'pct' || (t.t === 'lit' && !/[\s]/.test(t.s))) && !negDone) {
      // minus goes before currency symbol etc.
      putNeg();
    }
    out += tokLit(t);
  }
  putNeg();

  // integer region, right to left
  const intToks = toks.slice(firstDigit, endInt);
  let di = ip.length - 1;
  let count = 0;
  const rev: string[] = [];
  const pushDigit = (ch: string) => {
    if (grouping && count > 0 && count % 3 === 0 && /\d/.test(ch)) rev.push(',');
    rev.push(ch);
    count++;
  };
  for (let k = intToks.length - 1; k >= 0; k--) {
    const t = intToks[k];
    if (t.t === 'digit') {
      if (di >= 0) pushDigit(ip[di--]);
      else if (t.c === '0') pushDigit('0');
      else if (t.c === '?') {
        rev.push(' ');
        count++;
      }
    } else if (t.t === 'comma') {
      // grouping separator: nothing
    } else rev.push(tokLit(t));
  }
  while (di >= 0) pushDigit(ip[di--]);
  out += rev.reverse().join('');

  // decimal region
  if (decIdx >= 0) {
    const stop = expIdx >= 0 ? expIdx : lastDigit + 1;
    const decToks = toks.slice(decIdx + 1, stop);
    const digitToks = decToks.filter((t) => t.t === 'digit') as { t: 'digit'; c: string }[];
    // zeros at the end: '#' leaves them out, '?' writes a space
    let keep = fp.length;
    for (let k = digitToks.length - 1; k >= 0 && digitToks[k].c !== '0' && keep > 0 && fp[keep - 1] === '0'; k--) keep--;
    let res = '';
    let at = 0;
    for (const t of decToks) {
      if (t.t === 'digit') {
        if (at < keep) res += fp[at];
        else if (t.c === '?') res += ' ';
        at++;
      } else if (t.t !== 'comma') res += tokLit(t);
    }
    out += '.' + res; // Excel keeps the point, as in "5."
  }
  out += expStr;
  // suffix
  for (let i = (expIdx >= 0 ? toks.length : lastDigit + 1); i < toks.length; i++) {
    const t = toks[i];
    if (t.t === 'comma') continue;
    out += tokLit(t);
  }
  if (expIdx < 0) {
    // tokens between lastDigit+1.. already included above; remove duplicates handled by loop
  }
  return out;
}

function tokLit(t: Tok): string {
  switch (t.t) {
    case 'lit': return t.s;
    case 'pct': return '%';
    case 'fill': return FILL_MARK;
    case 'comma': return '';
    case 'slash': return '/';
    case 'dec': return '.';
    case 'text': return '';
    default: return '';
  }
}

/** The closest n/d with d up to max, by continued fractions, as Excel does. */
function nearest(x: number, max: number): [number, number] {
  let [p0, q0, p1, q1] = [1, 0, Math.floor(x), 1];
  let b = x;
  while (b - Math.floor(b) > 1e-9) {
    b = 1 / (b - Math.floor(b));
    const a = Math.floor(b + 1e-9);
    const q = a * q1 + q0;
    if (q > max) break;
    [p0, q0, p1, q1] = [p1, q1, a * p1 + p0, q];
    if (Math.abs(x - p1 / q1) < 1e-9) break;
  }
  // a fraction between the last two can be closer
  const k = Math.floor((max - q0) / q1);
  const p = k * p1 + p0;
  const q = k * q1 + q0;
  return k > 0 && Math.abs(x - p / q) < Math.abs(x - p1 / q1) - 1e-12 ? [p, q] : [p1, q1];
}

function formatFraction(toks: Tok[], a: number, neg: boolean): string {
  const slash = toks.findIndex((t) => t.t === 'slash');
  let numFrom = slash;
  while (numFrom > 0 && toks[numFrom - 1].t === 'digit') numFrom--;
  let denTo = slash + 1;
  while (denTo < toks.length && (toks[denTo].t === 'digit' || (toks[denTo].t === 'lit' && /^\d$/.test((toks[denTo] as { s: string }).s)))) denTo++;
  const den = toks.slice(slash + 1, denTo);
  const fixed = den.some((t) => t.t === 'lit') ? Number(den.map((t) => (t.t === 'lit' ? t.s : '0')).join('')) : 0;
  const digit = (t: Tok) => t.t === 'digit';
  const wholeAt = toks.findIndex((t, i) => i < numFrom && digit(t));
  let wholeTo = wholeAt;
  while (wholeTo >= 0 && wholeTo < numFrom && digit(toks[wholeTo])) wholeTo++;
  let w = wholeAt >= 0 ? Math.floor(a + 1e-12) : 0;
  const x = Math.max(0, a - w);
  let [n, d] = fixed ? [Math.round(x * fixed), fixed] : nearest(x, Math.pow(10, Math.max(1, den.length)) - 1);
  if (wholeAt >= 0 && n === d) {
    w += 1;
    n = 0;
  }
  const pad = (s: string, pat: Tok[], left: boolean) => {
    const fill = Array.from({ length: Math.max(0, pat.length - s.length) }, (_, i) => {
      const c = (pat[left ? i : pat.length - 1 - i] as { c?: string }).c;
      return c === '0' && left ? '0' : c === '?' ? ' ' : '';
    }).join('');
    return left ? fill + s : s + fill;
  };
  const numText = pad(String(n), toks.slice(numFrom, slash), true) + '/' + pad(String(d), den, false);
  let out = neg ? '-' : '';
  toks.forEach((t, i) => {
    if (i >= wholeAt && i < wholeTo) {
      if (i > wholeAt) return;
      const pat = toks.slice(wholeAt, wholeTo);
      out += w || n === 0 || pat.some((p) => (p as { c?: string }).c === '0') ? pad(String(w), pat, true) : pat.map((p) => ((p as { c?: string }).c === '?' ? ' ' : '')).join('');
    } else if (i >= numFrom && i < denTo) {
      if (i === numFrom) out += wholeAt >= 0 && n === 0 ? ' '.repeat(numText.length) : numText;
    } else out += tokLit(t);
  });
  return out;
}

// ---------------- dates ----------------

function formatDate(sec: Section, x: number): string {
  const toks = sec.toks;
  const hasAmPm = toks.some((t) => t.t === 'ampm');
  const parts = toks.filter((t) => t.t === 'date') as { t: 'date'; k: string }[];
  const only = parts.length === 1 && parts[0].k[0] === '['; // [h] alone also shows negative and endless times
  if (only && x < 0) return '-' + formatDate(sec, -x);
  if (!only && (x < 0 || x >= 2958466)) return '#'.repeat(10); // dates end with the year 9999
  // times round to the second, or to the decimals shown
  const secAt = toks.findIndex((t) => t.t === 'date' && /^\[?s/.test(t.k));
  {
    let dec = 0;
    if (secAt >= 0 && toks[secAt + 1]?.t === 'dec') while (toks[secAt + 2 + dec]?.t === 'digit') dec++;
    const unit = Math.pow(10, Math.min(dec, 3));
    const day = Math.floor(x);
    x = day + Math.round(Number(((x - day) * 86400 * unit).toPrecision(12))) / (86400 * unit);
  }
  const ymd = serialToYmd(x);
  const tm = serialToTime(x);
  const total = Math.round(x * 86400);
  // look ahead for fractional seconds, e.g. ss.00
  let out = '';
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.t === 'date') {
      const k = t.k;
      switch (k[0]) {
        case 'y':
          out += k.length <= 2 ? String(ymd.y % 100).padStart(2, '0') : String(ymd.y).padStart(4, '0');
          break;
        case 'd':
          if (k.length === 1) out += ymd.d;
          else if (k.length === 2) out += String(ymd.d).padStart(2, '0');
          else if (k.length === 3) out += DAYS[weekdayOf(x)].slice(0, 3);
          else out += DAYS[weekdayOf(x)];
          break;
        case 'h': {
          let h = tm.h;
          if (hasAmPm) h = h % 12 === 0 ? 12 : h % 12;
          out += k.length === 1 ? h : String(h).padStart(2, '0');
          break;
        }
        case 's':
          out += k.length === 1 ? tm.s : String(tm.s).padStart(2, '0');
          break;
        case 'm': {
          // minute if previous date token is h or next is s
          let isMin = false;
          for (let j = i - 1; j >= 0; j--) {
            const p = toks[j];
            if (p.t === 'date') { isMin = /^\[?h/.test(p.k); break; }
            if (p.t === 'ampm') break;
          }
          if (!isMin) {
            for (let j = i + 1; j < toks.length; j++) {
              const p = toks[j];
              if (p.t === 'date') { isMin = /^\[?s/.test(p.k); break; }
              if (p.t === 'ampm') break;
            }
          }
          if (isMin) out += k.length === 1 ? tm.mi : String(tm.mi).padStart(2, '0');
          else if (k.length === 1) out += ymd.m;
          else if (k.length === 2) out += String(ymd.m).padStart(2, '0');
          else if (k.length === 3) out += MONTHS[ymd.m - 1].slice(0, 3);
          else if (k.length === 5) out += MONTHS[ymd.m - 1][0];
          else out += MONTHS[ymd.m - 1];
          break;
        }
        case '[': {
          const unit = k[1];
          const w = k.length - 2;
          const v = unit === 'h' ? Math.floor(total / 3600) : unit === 'm' ? Math.floor(total / 60) : total;
          out += String(v).padStart(w, '0');
          break;
        }
      }
    } else if (t.t === 'ampm') {
      const pm = tm.h >= 12;
      if (/^A\/P$/i.test(t.s)) out += t.s[pm ? 2 : 0];
      else out += pm ? 'PM' : 'AM';
    } else if (t.t === 'dec') {
      // fractional seconds
      let cnt = 0;
      let j = i + 1;
      while (j < toks.length && toks[j].t === 'digit') { cnt++; j++; }
      if (cnt > 0) {
        out += '.' + String(tm.ms).padStart(3, '0').slice(0, cnt).padEnd(cnt, '0');
        i = j - 1;
      } else out += '.';
    } else if (t.t === 'comma') out += ',';
    else out += tokLit(t);
  }
  return out;
}

// ---------------- helpers for UI ----------------

export const BUILTIN_FORMATS: Record<number, string> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  37: '#,##0_);(#,##0)',
  38: '#,##0_);[Red](#,##0)',
  39: '#,##0.00_);(#,##0.00)',
  40: '#,##0.00_);[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

export const FMT_CURRENCY = '"$"#,##0.00';
export const FMT_ACCOUNTING = '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)';
export const FMT_PERCENT = '0%';
export const FMT_DATE = 'm/d/yyyy';
export const FMT_TIME = 'h:mm:ss AM/PM';

/** Add or remove a decimal place from a format code (Increase / Decrease Decimal buttons). */
export function changeDecimals(fmt: string, delta: number): string {
  if (!fmt || fmt === 'General') {
    return delta > 0 ? '0.0' : '0';
  }
  const secs = splitSections(fmt);
  const out = secs.map((s) => {
    const m = /^(.*?)(0|#|\?)(\.(?:0|#|\?)*)?((?:[^0#?.][\s\S]*)?)$/.exec(s);
    // find the last digit placeholder run manually
    const re = /[0#?](?:\.[0#?]*)?/g;
    let last: RegExpExecArray | null = null;
    let mm: RegExpExecArray | null;
    let sc = s;
    // skip quoted text for matching by masking it
    const masked = s.replace(/"[^"]*"/g, (q) => '\u0001'.repeat(q.length)).replace(/\[[^\]]*\]/g, (q) => '\u0001'.repeat(q.length));
    while ((mm = re.exec(masked))) last = mm;
    if (!last) return s;
    void m; void sc;
    const start = last.index;
    const run = s.slice(start, start + last[0].length);
    let newRun: string;
    const dot = run.indexOf('.');
    if (delta > 0) newRun = dot >= 0 ? run + '0' : run + '.0';
    else {
      if (dot < 0) return s;
      newRun = run.slice(0, run.length - 1);
      if (newRun.endsWith('.')) newRun = newRun.slice(0, -1);
    }
    return s.slice(0, start) + newRun + s.slice(start + run.length);
  });
  return out.join(';');
}
