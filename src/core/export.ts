// Writers for .tsv, .html, .ods (OpenDocument) and .xls (Excel 97-2003, BIFF8). Readers are in import.ts.
// Files are written from the workbook as it is now.
import { plainRefs } from './keep';
import { strToU8, zipSync } from 'fflate';
import { MAX_COLS, Rect, colName, keyCol, keyRow } from './addr';
import { writeCSV } from './csv';
import { Border, Cell, CellStyle, Sheet, Workbook } from './model';
import { BUILTIN_FORMATS, isDateFormat, splitSections } from './numfmt';
import { displayText } from './ops';
import { tokenize } from './parser';
import { needsArray } from './eval';
import { FErr } from './values';
import { esc } from './xml';

export type ExportKind = 'tsv' | 'html' | 'ods' | 'xls';

export const EXPORT_FORMATS: Record<ExportKind, { name: string; desc: string; sheets: 'active' | 'all' }> = {
  tsv: { name: 'Text (Tab delimited)', desc: 'The active sheet as plain text, columns separated by tabs.', sheets: 'active' },
  html: { name: 'Web Page', desc: 'All sheets as tables with their formatting. Opens in any browser.', sheets: 'all' },
  ods: { name: 'OpenDocument Spreadsheet', desc: 'For LibreOffice and OpenOffice. Values, formulas, formatting and merged cells.', sheets: 'all' },
  xls: { name: 'Excel 97-2003 Workbook', desc: 'For old Excel versions. Values and formatting; formulas are saved as their results.', sheets: 'all' },
};

export function writeTSV(wb: Workbook, sheet: Sheet): string {
  return writeCSV(wb, sheet, '\t');
}

// ---------------------------------------------------------------- shared helpers

const MS_DAY = 86400000;
const NULL_DATE = Date.UTC(1899, 11, 30);

/** Excel serial -> real time in ms (undoes the fake 1900-02-29). */
function serialMs(serial: number): number {
  const days = serial < 61 ? serial + 1 : serial;
  return NULL_DATE + Math.round(days * MS_DAY);
}

function mergeInfo(sheet: Sheet): { starts: Map<string, Rect>; covered: Set<string> } {
  const starts = new Map<string, Rect>();
  const covered = new Set<string>();
  for (const m of sheet.merges) {
    if (m.r1 === m.r2 && m.c1 === m.c2) continue;
    starts.set(m.r1 + ',' + m.c1, m);
    for (let r = m.r1; r <= m.r2; r++)
      for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(r + ',' + c);
  }
  return { starts, covered };
}

/** Rows of the sheet that have cells, with their cells sorted by column. */
function rowsOf(sheet: Sheet): Map<number, [number, Cell][]> {
  const rows = new Map<number, [number, Cell][]>();
  const keys = Array.from(sheet.cells.keys()).sort((a, b) => a - b);
  for (const k of keys) {
    const r = keyRow(k);
    let list = rows.get(r);
    if (!list) rows.set(r, (list = []));
    list.push([keyCol(k), sheet.cells.get(k)!]);
  }
  return rows;
}

/** Last row/column worth writing: cells, merges and custom sizes. */
function extent(sheet: Sheet): { r2: number; c2: number } {
  const u = sheet.usedRect();
  let r2 = u ? u.r2 : -1;
  let c2 = u ? u.c2 : -1;
  for (const m of sheet.merges) {
    r2 = Math.max(r2, m.r2);
    c2 = Math.max(c2, m.c2);
  }
  return { r2, c2 };
}

const hex = (c: string | undefined): string | undefined => (c && /^#[0-9a-f]{6}$/i.test(c) ? c.toLowerCase() : undefined);

// ---------------------------------------------------------------- HTML

const escHtml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const CSS_BORDER: Record<Border['style'], string> = { thin: '1px solid', medium: '2px solid', thick: '3px solid', dashed: '1px dashed', dotted: '1px dotted', double: '3px double', hair: '1px dotted' };

// Office tells thin, medium and thick apart by these widths
const OFFICE_BORDER: Record<Border['style'], string> = { thin: '.5pt solid', medium: '1pt solid', thick: '1.5pt solid', dashed: '.5pt dashed', dotted: '.5pt dotted', double: '2pt double', hair: '.5pt dotted' };

function cssOf(st: CellStyle, lines = CSS_BORDER): string {
  const p: string[] = [];
  if (st.font) p.push(`font-family:${JSON.stringify(st.font)}`);
  if (st.size) p.push(`font-size:${st.size}pt`);
  if (st.bold) p.push('font-weight:bold');
  if (st.italic) p.push('font-style:italic');
  const deco = [st.underline && 'underline', st.strike && 'line-through'].filter(Boolean).join(' ');
  if (deco) p.push(`text-decoration:${deco}`);
  if (hex(st.color)) p.push(`color:${hex(st.color)}`);
  if (hex(st.fill)) p.push(`background:${hex(st.fill)}`);
  if (st.h) p.push(`text-align:${st.h}`);
  if (st.v) p.push(`vertical-align:${st.v}`);
  if (st.wrap) p.push('white-space:pre-wrap');
  if (st.indent) p.push(`padding-left:${3 + st.indent * 9}px`);
  const side = (name: string, b?: Border) => b && p.push(`border-${name}:${lines[b.style] ?? '1px solid'} ${hex(b.color) ?? '#000'}`);
  side('left', st.bl);
  side('right', st.br);
  side('top', st.bt);
  side('bottom', st.bb);
  return p.join(';');
}

/** A number format in the way Excel writes it into a web page. */
const msoFormat = (fmt: string) => `"${fmt.replace(/[^A-Za-z0-9 ]/g, (c) => (c === '"' ? '\\0022' : '\\' + c))}"`;

/** Cells as a formatted table for the clipboard, the way Word, Excel and mail programs understand it. */
export function rangeHTML(wb: Workbook, sheet: Sheet, rect: Rect, rows = Array.from({ length: rect.r2 - rect.r1 + 1 }, (_x, i) => rect.r1 + i)): string {
  const { starts, covered } = mergeInfo(sheet);
  const cols = Array.from({ length: rect.c2 - rect.c1 + 1 }, (_x, i) => rect.c1 + i);
  const styles = new Map<string, string>();
  const styleFor = (s: number | undefined, v: unknown) => {
    const auto = typeof v === 'number' ? 'right' : typeof v === 'boolean' || v instanceof FErr ? 'center' : 'left';
    const key = (s ?? 0) + auto;
    let css = styles.get(key); // with the closing quote: what follows are attributes
    if (css === undefined) {
      const st = wb.styleOf(s);
      css = cssOf({ ...st, font: st.font ?? wb.baseFont.name, size: st.size ?? wb.baseFont.size, v: st.v ?? 'bottom' }, OFFICE_BORDER);
      if (!st.wrap) css += ';white-space:nowrap';
      css += `;padding:0 ${st.indent && st.h === 'right' ? 3 + st.indent * 9 : 3}px 0 ${st.indent && st.h !== 'right' ? 3 + st.indent * 9 : 3}px`;
      if (st.indent) css += `;mso-char-indent-count:${st.indent}`;
      if (st.fmt && st.fmt !== 'General') css += `;mso-number-format:${msoFormat(st.fmt)}`;
      css = `style="${escHtml(css)}"${!st.h && auto !== 'left' ? ` align="${auto}"` : ''}`;
      styles.set(key, css);
    }
    return css;
  };
  const pt = (px: number) => `${px * 0.75}pt`;
  // with this on <html>, Excel takes the exact numbers from x:num and not the rounded ones it sees
  let t = '<html xmlns:x="urn:schemas-microsoft-com:office:excel"><body><table border="0" cellpadding="0" cellspacing="0" style="border-collapse:collapse">';
  for (const c of cols) t += `<col width="${sheet.cols.size(c)}" style="${sheet.hiddenCol(c) ? 'display:none;' : ''}width:${pt(sheet.cols.size(c))}">`;
  for (const r of rows) {
    t += `<tr height="${sheet.rows.size(r)}" style="${sheet.hiddenRow(r) ? 'display:none;' : ''}height:${pt(sheet.rows.size(r))}">`;
    for (const c of cols) {
      if (covered.has(r + ',' + c)) continue;
      const cell = sheet.get(r, c);
      const v = cell?.v;
      const m = starts.get(r + ',' + c);
      let a = '';
      if (m) {
        const cs = cols.filter((x) => x >= m.c1 && x <= m.c2).length;
        const rs = rows.filter((x) => x >= m.r1 && x <= m.r2).length;
        if (cs > 1) a += ` colspan="${cs}"`;
        if (rs > 1) a += ` rowspan="${rs}"`;
      }
      if (typeof v === 'number') a += ` x:num="${v}"`;
      let css = styleFor(cell?.s, v);
      // text that looks like a number or a formula stays text in Excel
      if (typeof v === 'string' && !css.includes('mso-number-format') && /^\s*[-+=@(.$€£\d]/.test(v)) css = css.replace('style="', `style="mso-number-format:'\\@';`);
      const shown = displayText(wb, cell);
      // x:str: text for Excel too, and with every space of it
      if (typeof v === 'string' && !/[\r\n]/.test(v)) a += shown !== v || /^ | $| {2}/.test(v) ? ` x:str="${escHtml(v)}"` : /^\s*['\-+=@(.$€£\d]/.test(v) ? ' x:str' : '';
      t += `<td${a} ${css}>${escHtml(shown).replace(/ {2}/g, ' &nbsp;').replace(/\r?\n/g, '<br style="mso-data-placement:same-cell">')}</td>`;
    }
    t += '</tr>';
  }
  return t + '</table></body></html>';
}

export function writeHTML(wb: Workbook, title: string): string {
  const classes = new Map<number, string>();
  const css: string[] = [];
  const cls = (s: number | undefined): string => {
    if (!s) return '';
    let c = classes.get(s);
    if (c === undefined) {
      const rule = cssOf(wb.styleOf(s));
      c = rule ? 's' + s : '';
      if (rule) css.push(`.s${s}{${rule}}`);
      classes.set(s, c);
    }
    return c;
  };
  const bodies: string[] = [];
  for (const sheet of wb.sheets) {
    const { r2, c2 } = extent(sheet);
    let t = `<h2>${escHtml(sheet.name)}</h2>\n`;
    if (r2 < 0) {
      // an empty table, so that the page opens again
      bodies.push(t + '<table><tr><td></td></tr></table>');
      continue;
    }
    const { starts, covered } = mergeInfo(sheet);
    // on a very large sheet, only write each row up to its last used cell: one value far down must not write millions of blanks
    let last: Map<number, number> | null = null;
    if ((r2 + 1) * (c2 + 1) > 2_000_000) {
      last = new Map();
      const upTo = (r: number, c: number) => last!.set(r, Math.max(c, last!.get(r) ?? 0));
      for (const k of sheet.cells.keys()) upTo(keyRow(k), keyCol(k));
      for (const m of sheet.merges) for (let r = m.r1; r <= m.r2; r++) upTo(r, m.c2);
    }
    t += `<table${sheet.showGrid ? ' class="grid"' : ''}><colgroup>`;
    for (let c = 0; c <= c2; c++) if (!sheet.hiddenCol(c)) t += `<col style="width:${sheet.cols.size(c)}px">`;
    t += '</colgroup>\n';
    for (let r = 0; r <= r2; r++) {
      if (sheet.hiddenRow(r)) continue;
      const hgt = sheet.rows.sizes.get(r);
      let row = hgt !== undefined ? `<tr style="height:${hgt}px">` : '<tr>';
      const end = last ? last.get(r) ?? 0 : c2;
      for (let c = 0; c <= end; c++) {
        if (sheet.hiddenCol(c) || covered.has(r + ',' + c)) continue;
        const cell = sheet.get(r, c);
        const m = starts.get(r + ',' + c);
        const v = cell?.v;
        const classNames = [cls(cell?.s)];
        if (!wb.styleOf(cell?.s).h) {
          if (typeof v === 'number') classNames.push('n');
          else if (typeof v === 'boolean' || v instanceof FErr) classNames.push('c');
        }
        const cn = classNames.filter(Boolean).join(' ');
        let attrs = cn ? ` class="${cn}"` : '';
        if (typeof v === 'string' && /^\s*[-+=@(.$€£\d]/.test(v)) attrs += ` style="mso-number-format:'\\@'"`; // Excel would calculate the text
        if (m) {
          let cs = 0;
          let rs = 0;
          for (let cc = m.c1; cc <= m.c2; cc++) if (!sheet.hiddenCol(cc)) cs++;
          for (let rr = m.r1; rr <= m.r2; rr++) if (!sheet.hiddenRow(rr)) rs++;
          if (cs > 1) attrs += ` colspan="${cs}"`;
          if (rs > 1) attrs += ` rowspan="${rs}"`;
        }
        row += `<td${attrs}>${escHtml(displayText(wb, cell))}</td>`;
      }
      t += row + '</tr>\n';
    }
    bodies.push(t + '</table>');
  }
  const base =
    `body{font:${wb.baseFont.size}pt "${wb.baseFont.name.replace(/["\\<>]/g, '')}",` + 'Calibri,Carlito,"Segoe UI",Arial,sans-serif;margin:24px;color:#000;background:#fff}' +
    'h2{font-size:13pt;margin:24px 0 8px}table{border-collapse:collapse;table-layout:fixed}' +
    'td{padding:1px 3px;white-space:pre;overflow:hidden;vertical-align:bottom}' +
    'table.grid td{border:1px solid #d4d4d4}td.n{text-align:right}td.c{text-align:center}.empty{color:#888}';
  return (
    '<!DOCTYPE html>\n<html><head><meta charset="utf-8"><meta name="generator" content="Sheetly">' +
    `<title>${escHtml(title)}</title>\n<style>${base}\n${css.join('\n')}</style></head><body>\n` +
    bodies.join('\n') +
    '\n</body></html>\n'
  );
}

// ---------------------------------------------------------------- ODS

/** First section of a number format, split on ';' outside quotes. */
function firstSection(fmt: string): string {
  let q = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '\\') i++;
    else if (ch === '"') q = !q;
    else if (ch === ';' && !q) return fmt.slice(0, i);
  }
  return fmt;
}

/** Excel date/time format -> ODF date-style or time-style body. */
function odsDateStyle(fmt: string): { body: string; isDate: boolean } {
  const s = firstSection(fmt);
  const parts: string[] = [];
  let text = '';
  const flushText = () => {
    if (text) parts.push(`<number:text>${esc(text)}</number:text>`);
    text = '';
  };
  const add = (x: string) => {
    flushText();
    parts.push(x);
  };
  let isDate = false;
  let lastWasHour = false;
  const lower = s.toLowerCase();
  for (let i = 0; i < s.length; ) {
    const ch = lower[i];
    const run = (c: string) => {
      let j = i;
      while (lower[j] === c) j++;
      return j - i;
    };
    if (s[i] === '"') {
      const j = s.indexOf('"', i + 1);
      text += s.slice(i + 1, j < 0 ? s.length : j);
      i = j < 0 ? s.length : j + 1;
    } else if (s[i] === '\\') {
      text += s[i + 1] ?? '';
      i += 2;
    } else if (s[i] === '[') {
      const j = s.indexOf(']', i);
      const inner = s.slice(i + 1, j < 0 ? s.length : j).toLowerCase();
      if (/^h+$/.test(inner)) {
        add('<number:hours number:style="long"/>');
        lastWasHour = true;
      }
      i = j < 0 ? s.length : j + 1;
    } else if (lower.startsWith('am/pm', i)) {
      add('<number:am-pm/>');
      i += 5;
    } else if (lower.startsWith('a/p', i)) {
      add('<number:am-pm/>');
      i += 3;
    } else if (ch === 'y') {
      const n = run('y');
      add(`<number:year number:style="${n > 2 ? 'long' : 'short'}"/>`);
      isDate = true;
      lastWasHour = false;
      i += n;
    } else if (ch === 'd') {
      const n = run('d');
      add(n >= 3 ? `<number:day-of-week number:style="${n > 3 ? 'long' : 'short'}"/>` : `<number:day number:style="${n === 2 ? 'long' : 'short'}"/>`);
      isDate = true;
      lastWasHour = false;
      i += n;
    } else if (ch === 'm') {
      const n = run('m');
      // minutes when after an hour or before seconds
      const rest = lower.slice(i + n).replace(/^[^a-z]*/, '');
      if (n <= 2 && (lastWasHour || rest.startsWith('s'))) add(`<number:minutes number:style="${n === 2 ? 'long' : 'short'}"/>`);
      else {
        add(n >= 3 ? `<number:month number:textual="true" number:style="${n === 4 ? 'long' : 'short'}"/>` : `<number:month number:style="${n === 2 ? 'long' : 'short'}"/>`);
        isDate = true;
      }
      lastWasHour = false;
      i += n;
    } else if (ch === 'h') {
      const n = run('h');
      add(`<number:hours number:style="${n >= 2 ? 'long' : 'short'}"/>`);
      lastWasHour = true;
      i += n;
    } else if (ch === 's') {
      const n = run('s');
      let dec = 0;
      let j = i + n;
      if (s[j] === '.') {
        j++;
        while (s[j] === '0') {
          dec++;
          j++;
        }
      }
      add(`<number:seconds number:style="${n >= 2 ? 'long' : 'short'}"${dec ? ` number:decimal-places="${dec}"` : ''}/>`);
      i = j;
    } else {
      if (ch !== '_' && ch !== '*') text += s[i];
      i += ch === '_' || ch === '*' ? 2 : 1;
    }
  }
  flushText();
  return { body: parts.join(''), isDate };
}

const ODS_COLORS: Record<string, string> = { black: '#000000', blue: '#0000ff', cyan: '#00ffff', green: '#00ff00', magenta: '#ff00ff', red: '#ff0000', white: '#ffffff', yellow: '#ffff00' };

/** One section of an Excel number format as the inside of an ODF number style, or null when ODF has nothing for it. */
function odsSection(s: string): { body: string; percent: boolean } | null {
  const txt = (t: string) =>
    t
      .split(/(\u0001[^])/)
      .map((x) => (x[0] === '\u0001' ? `<number:fill-character>${esc(x[1])}</number:fill-character>` : x && `<number:text>${esc(x)}</number:text>`))
      .join('');
  // pull out literal text and the digit pattern
  let before = '';
  let after = '';
  let pattern = '';
  let color = '';
  let seenDigits = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    let lit = '';
    if (ch === '"') {
      const j = s.indexOf('"', i + 1);
      lit = s.slice(i + 1, j < 0 ? s.length : j);
      i = j < 0 ? s.length : j;
    } else if (ch === '\\') lit = s[++i] ?? '';
    else if (ch === '_') {
      i++;
      lit = ' ';
    } else if (ch === '*') lit = s[++i] ? '\u0001' + s[i] : '';
    else if (ch === '[') {
      const j = s.indexOf(']', i);
      const inner = s.slice(i + 1, j < 0 ? s.length : j);
      const c = ODS_COLORS[inner.toLowerCase()];
      if (c) color = `<style:text-properties fo:color="${c}"/>`;
      if (inner[0] === '$') lit = inner.slice(1).replace(/-[^-]*$/, '');
      i = j < 0 ? s.length : j;
    } else if ('0#?'.includes(ch) || ((ch === ',' || ch === '.') && (seenDigits || /[0#?]/.test(s[i + 1] ?? '')))) {
      pattern += ch;
      seenDigits = true;
      continue;
    } else if ((ch === 'e' || ch === 'E') && seenDigits && /[+-]/.test(s[i + 1] ?? '')) {
      pattern += ch + s[i + 1];
      i++;
      continue;
    } else if (ch === '@') return null;
    else lit = ch;
    if (seenDigits) after += lit;
    else before += lit;
  }
  const percent = /%/.test(s.replace(/"[^"]*"?|\\[^]/g, '')); // one in quotes is only a sign
  const fraction = /^([^?#0/]*)(?:([#0]) )?([?#0]+)\/(\?+|\d+)$/.exec(s);
  if (fraction) {
    const [, pre, whole, top, bottom] = fraction;
    const under = /^\d+$/.test(bottom) ? `number:denominator-value="${bottom}"` : `number:min-denominator-digits="${bottom.length}"`;
    return { percent, body: `${color}${txt(pre)}<number:fraction${whole ? ` number:min-integer-digits="${whole === '0' ? 1 : 0}"` : ''} number:min-numerator-digits="${top.length}" ${under}/>` };
  }
  if ((before + after).includes('/')) return null;
  // no digits at all, as in "-"?? for zero
  if (!/[0#]/.test(pattern)) return { percent, body: color + txt(before + pattern.replace(/\?/g, ' ').replace(/[^ ]/g, '') + after) };
  const sci = /[eE]/.test(pattern);
  const thousands = /,+$/.exec(pattern)?.[0].length ?? 0; // each comma at the end leaves out three digits
  const [intPart, fracRaw = ''] = pattern.split(/[eE]/)[0].split('.');
  const frac = fracRaw.replace(/[^0#?]/g, '');
  const minInt = (intPart.match(/0/g) ?? []).length;
  const grouping = /[0#?],[0#?]/.test(intPart);
  const minDec = (frac.match(/0/g) ?? []).length;
  let num: string;
  if (sci) {
    const expDigits = (pattern.split(/[eE][+-]?/)[1] ?? '00').length;
    num = `<number:scientific-number number:decimal-places="${frac.length}" number:min-integer-digits="${minInt}" number:min-exponent-digits="${expDigits}"/>`;
  } else num = `<number:number number:decimal-places="${frac.length}" number:min-decimal-places="${minDec}" number:min-integer-digits="${minInt}"${grouping ? ' number:grouping="true"' : ''}${thousands ? ` number:display-factor="1${'000'.repeat(thousands)}"` : ''}/>`;
  return { percent, body: color + txt(before) + num + txt(after) };
}

/** Excel number format -> ODF number/percentage/scientific style, with the other sections as styles of their own. */
function odsNumberStyle(fmt: string, name: string): string | null {
  const secs = splitSections(fmt);
  const conds = secs.map((s) => /\[([<>=]{1,2})\s*(-?[\d.]+)\]/.exec(s));
  const parts = secs.slice(0, 3).map(odsSection);
  const own = parts.every((x) => x) ? parts[parts.length - 1] : parts[0];
  if (!own || (parts.length === 1 && !/[0#?]/.test(secs[0]))) return null;
  const tag = parts.some((x) => x?.percent) ? 'number:percentage-style' : 'number:number-style';
  let out = '';
  let maps = '';
  if (own !== parts[0])
    for (let i = 0; i < parts.length - 1; i++) {
      const c = conds[i];
      const when = c ? (c[1] === '<>' ? '!=' : c[1]) + c[2] : i ? '<0' : parts.length === 2 ? '>=0' : '>0';
      out += `<${tag} style:name="${name}P${i}" style:volatile="true">${parts[i]!.body}</${tag}>`;
      maps += `<style:map style:condition="value()${esc(when)}" style:apply-style-name="${name}P${i}"/>`;
    }
  return `${out}<${tag} style:name="${name}">${own.body}${maps}</${tag}>`;
}

const ODS_BORDER: Record<Border['style'], string> = { thin: '0.74pt solid', medium: '1.76pt solid', thick: '2.49pt solid', dashed: '0.74pt dashed', dotted: '0.74pt dotted', double: '2.01pt double', hair: '0.26pt solid' };

function odsSheetName(name: string): string {
  return "'" + name.replace(/'/g, "''") + "'";
}

/** Sheetly/Excel formula text -> OpenFormula, or null when it cannot be converted safely. */
export function toOpenFormula(f: string): string | null {
  const toks = tokenize(f, true);
  let out = '';
  let braces = false;
  const groups: boolean[] = []; // open brackets: true when they only group, as around a union of ranges
  let last: (typeof toks)[number] | undefined;
  let gap = false;
  for (const t of toks) {
    if (t.kind === 'ws') {
      gap = true;
      out += t.text;
      continue;
    }
    const before = last;
    const crossing = gap && before && /^(ref|rparen|name)$/.test(before.kind) && /^(ref|lparen|name|func)$/.test(t.kind);
    last = t;
    gap = false;
    if (crossing) out += '!'; // a space between two ranges: where they cross
    if (t.kind === 'lparen') groups.push(!before || crossing || !/^(func|name)$/.test(before.kind));
    else if (t.kind === 'rparen') groups.pop();
    if (t.kind === 'sref' || t.sheet?.startsWith('[')) return null; // tables and other workbooks
    if (t.kind === 'op' && (t.text === '@' || t.text === '#')) return null; // no such thing in OpenFormula
    switch (t.kind) {
      case 'bad':
        return null;
      case 'ref': {
        const rg = t.range!;
        const part = (p: { r: number; c: number; absR: boolean; absC: boolean }) => `${p.absC ? '$' : ''}${colName(p.c)}${p.absR ? '$' : ''}${p.r + 1}`;
        const sh = t.sheet !== undefined ? odsSheetName(t.sheet) : '';
        out += rg.b ? `[${sh}.${part(rg.a)}:${sh}.${part(rg.b)}]` : `[${sh}.${part(rg.a)}]`;
        break;
      }
      case 'str':
        out += '"' + t.text.replace(/"/g, '""') + '"';
        break;
      case 'bool':
        out += t.text.toUpperCase() + '()';
        break;
      case 'comma':
        out += braces ? (f[t.start] === ';' ? '|' : ';') : groups[groups.length - 1] ? '~' : ';';
        break;
      case 'lbrace':
      case 'rbrace':
        braces = t.kind === 'lbrace';
        out += t.text;
        break;
      default:
        out += t.text;
    }
  }
  return 'of:=' + out;
}

function isoDate(serial: number): string {
  return new Date(serialMs(serial)).toISOString().replace(/\.000Z$|Z$/, '');
}
function isoDuration(serial: number): string {
  const totalS = Math.round(serial * 86400 * 1000) / 1000;
  const neg = totalS < 0;
  const a = Math.abs(totalS);
  const h = Math.floor(a / 3600);
  const m = Math.floor((a % 3600) / 60);
  const s = (a % 60).toFixed(3).replace(/\.000$/, ''); // three decimals or none: Excel reads .2 as 2 milliseconds
  return `${neg ? '-' : ''}PT${h}H${m}M${s}S`;
}

export function writeOds(wb: Workbook): Uint8Array {
  const dataStyles: string[] = [];
  const dataStyleOf = new Map<string, { name: string; kind: 'date' | 'time' | 'number' | 'percent' | 'text' } | null>();
  const dataStyle = (fmt: string | undefined) => {
    if (!fmt || fmt === 'General') return null;
    if (dataStyleOf.has(fmt)) return dataStyleOf.get(fmt)!;
    const name = 'N' + (dataStyles.length + 1);
    let res: { name: string; kind: 'date' | 'time' | 'number' | 'percent' | 'text' } | null = null;
    if (fmt === '@') {
      dataStyles.push(`<number:text-style style:name="${name}"><number:text-content/></number:text-style>`);
      res = { name, kind: 'text' };
    } else if (isDateFormat(fmt)) {
      const { body, isDate } = odsDateStyle(fmt);
      const tag = isDate ? 'number:date-style' : 'number:time-style';
      dataStyles.push(`<${tag} style:name="${name}"${!isDate && /\[h+\]/i.test(fmt) ? ' number:truncate-on-overflow="false"' : ''}>${body}</${tag}>`);
      res = { name, kind: isDate ? 'date' : 'time' };
    } else {
      const x = odsNumberStyle(fmt, name);
      if (x) {
        dataStyles.push(x);
        res = { name, kind: x.includes('<number:percentage') ? 'percent' : 'number' };
      }
    }
    dataStyleOf.set(fmt, res);
    return res;
  };

  // Excel reads fonts by the names declared here
  const fontNames = new Set<string>([wb.baseFont.name]);
  const font = (name: string) => (fontNames.add(name), name);
  const cellStyles: string[] = [];
  const cellStyleOf = new Map<number, string>();
  const cellStyle = (si: number | undefined): string => {
    if (!si) return '';
    const got = cellStyleOf.get(si);
    if (got !== undefined) return got;
    const st = wb.styleOf(si);
    const ds = dataStyle(st.fmt);
    const cellProps: string[] = [];
    const paraProps: string[] = [];
    const textProps: string[] = [];
    if (hex(st.fill)) cellProps.push(`fo:background-color="${hex(st.fill)}"`);
    const side = (name: string, b?: Border) => b && cellProps.push(`fo:border-${name}="${ODS_BORDER[b.style] ?? '0.74pt solid'} ${hex(b.color) ?? '#000000'}"`);
    side('left', st.bl);
    side('right', st.br);
    side('top', st.bt);
    side('bottom', st.bb);
    if (st.wrap) cellProps.push('fo:wrap-option="wrap"');
    if (st.v) cellProps.push(`style:vertical-align="${st.v}"`);
    if (st.h) {
      cellProps.push('style:text-align-source="fix"');
      paraProps.push(`fo:text-align="${{ left: 'start', center: 'center', right: 'end', justify: 'justify' }[st.h]}"`);
    }
    if (st.indent) paraProps.push(`fo:margin-left="${(st.indent * 0.125).toFixed(3)}in"`);
    if (st.font) textProps.push(`style:font-name="${esc(font(st.font))}" fo:font-family="${esc(st.font)}"`);
    if (st.size) textProps.push(`fo:font-size="${st.size}pt"`);
    if (st.bold) textProps.push('fo:font-weight="bold"');
    if (st.italic) textProps.push('fo:font-style="italic"');
    if (st.underline) textProps.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"');
    if (st.strike) textProps.push('style:text-line-through-style="solid"');
    if (hex(st.color)) textProps.push(`fo:color="${hex(st.color)}"`);
    const name = 'ce' + si;
    let x = `<style:style style:name="${name}" style:family="table-cell"${ds ? ` style:data-style-name="${ds.name}"` : ''}>`;
    if (cellProps.length) x += `<style:table-cell-properties ${cellProps.join(' ')}/>`;
    if (paraProps.length) x += `<style:paragraph-properties ${paraProps.join(' ')}/>`;
    if (textProps.length) x += `<style:text-properties ${textProps.join(' ')}/>`;
    cellStyles.push(x + '</style:style>');
    cellStyleOf.set(si, name);
    return name;
  };

  const sizeStyles: string[] = [];
  const sizeStyleOf = new Map<string, string>();
  const colStyle = (px: number) => {
    const k = 'c' + px;
    let n = sizeStyleOf.get(k);
    if (!n) {
      n = 'co' + (sizeStyleOf.size + 1);
      sizeStyles.push(`<style:style style:name="${n}" style:family="table-column"><style:table-column-properties style:column-width="${(px / 96).toFixed(4)}in"/></style:style>`);
      sizeStyleOf.set(k, n);
    }
    return n;
  };
  const rowStyle = (px: number) => {
    const k = 'r' + px;
    let n = sizeStyleOf.get(k);
    if (!n) {
      n = 'ro' + (sizeStyleOf.size + 1);
      sizeStyles.push(`<style:style style:name="${n}" style:family="table-row"><style:table-row-properties style:row-height="${(px * 0.75).toFixed(2)}pt" style:use-optimal-row-height="false"/></style:style>`);
      sizeStyleOf.set(k, n);
    }
    return n;
  };

  const tables: string[] = [];
  for (const sheet of wb.sheets) {
    let t = `<table:table table:name="${esc(sheet.name)}"${sheet.hidden || sheet.tabColor ? ` table:style-name="ta${wb.sheets.indexOf(sheet)}"` : ''}>`;
    const { r2, c2: usedC2 } = extent(sheet);
    // columns
    let colEnd = usedC2;
    for (const c of sheet.cols.sizes.keys()) colEnd = Math.max(colEnd, c);
    colEnd = Math.min(Math.max(colEnd, 0), MAX_COLS - 1);
    let c = 0;
    while (c <= colEnd) {
      const size = sheet.cols.size(c);
      let j = c;
      while (j + 1 <= colEnd && sheet.cols.size(j + 1) === size) j++;
      const hidden = size === 0;
      const px = hidden ? sheet.cols.def : size;
      t += `<table:table-column table:style-name="${colStyle(px)}"${j > c ? ` table:number-columns-repeated="${j - c + 1}"` : ''}${hidden ? ' table:visibility="collapse"' : ''}/>`;
      c = j + 1;
    }
    // rows
    const rows = rowsOf(sheet);
    const { starts, covered } = mergeInfo(sheet);
    const coveredByRow = new Map<number, number[]>();
    for (const k of covered) {
      const [r, cc] = k.split(',').map(Number);
      let l = coveredByRow.get(r);
      if (!l) coveredByRow.set(r, (l = []));
      l.push(cc);
    }
    const startsByRow = new Map<number, number[]>();
    for (const m of starts.values()) {
      let l = startsByRow.get(m.r1);
      if (!l) startsByRow.set(m.r1, (l = []));
      l.push(m.c1);
    }
    let lastRow = r2;
    for (const r of sheet.rows.sizes.keys()) lastRow = Math.max(lastRow, r);
    const emptyRow = (n: number) => `<table:table-row${n > 1 ? ` table:number-rows-repeated="${n}"` : ''}><table:table-cell/></table:table-row>`;
    let gap = 0;
    for (let r = 0; r <= lastRow; r++) {
      const cells = rows.get(r);
      const cov = coveredByRow.get(r);
      const mst = startsByRow.get(r);
      const size = sheet.rows.sizes.get(r);
      if (!cells && !cov && !mst && size === undefined) {
        gap++;
        continue;
      }
      if (gap) t += emptyRow(gap);
      gap = 0;
      let attrs = '';
      if (size === 0) attrs = ` table:style-name="${rowStyle(sheet.rows.def)}" table:visibility="collapse"`;
      else if (size !== undefined) attrs = ` table:style-name="${rowStyle(size)}"`;
      const items = new Map<number, Cell | null>();
      for (const [cc, cell] of cells ?? []) items.set(cc, cell);
      for (const cc of mst ?? []) if (!items.has(cc)) items.set(cc, { v: null });
      for (const cc of cov ?? []) items.set(cc, null);
      const cols = Array.from(items.keys()).sort((a, b) => a - b);
      let x = `<table:table-row${attrs}>`;
      let next = 0;
      for (const cc of cols) {
        if (cc > next) x += `<table:table-cell${cc - next > 1 ? ` table:number-columns-repeated="${cc - next}"` : ''}/>`;
        next = cc + 1;
        const cell = items.get(cc);
        if (cell === null || covered.has(r + ',' + cc)) {
          x += '<table:covered-table-cell/>';
          continue;
        }
        x += odsCell(wb, sheet, r, cc, cell!, starts.get(r + ',' + cc), cellStyle, dataStyle);
      }
      if (!cols.length) x += '<table:table-cell/>';
      t += x + '</table:table-row>';
    }
    if (lastRow < 0) t += emptyRow(1);
    tables.push(t + '</table:table>');
  }

  const NS =
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" ' +
    'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"';
  const faces = `<office:font-face-decls>${Array.from(fontNames, (n) => `<style:font-face style:name="${esc(n)}" svg:font-family="${esc(n)}"/>`).join('')}</office:font-face-decls>`;
  const content =
    `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${NS} office:version="1.3">${faces}` +
    `<office:automatic-styles>${wb.sheets.map((x, i) => (x.hidden || x.tabColor ? `<style:style style:name="ta${i}" style:family="table"><style:table-properties table:display="${!x.hidden}"${hex(x.tabColor) ? ` table:tab-color="${hex(x.tabColor)}"` : ''}/></style:style>` : '')).join('')}${sizeStyles.join('')}${dataStyles.join('')}${cellStyles.join('')}</office:automatic-styles>` +
    `<office:body><office:spreadsheet><table:calculation-settings table:case-sensitive="false" table:automatic-find-labels="false" table:use-regular-expressions="false" table:use-wildcards="true"/>${tables.join('')}${odsNames(wb)}</office:spreadsheet></office:body></office:document-content>`;
  const styles =
    `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${NS} office:version="1.3">${faces}<office:styles>` +
    '<style:default-style style:family="table-cell"><style:text-properties style:font-name="' + esc(wb.baseFont.name) + '" fo:font-family="' + esc(wb.baseFont.name) + '" fo:font-size="' + wb.baseFont.size + 'pt"/></style:default-style>' +
    '</office:styles></office:document-styles>';
  const meta = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta ${NS} office:version="1.3"><office:meta><meta:generator>Sheetly</meta:generator></office:meta></office:document-meta>`;
  const manifest =
    '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">' +
    '<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>' +
    '<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>' +
    '<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>' +
    '<manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/>' +
    '</manifest:manifest>';
  // "mimetype" must be the first entry and stored uncompressed
  return zipSync(
    {
      mimetype: [strToU8('application/vnd.oasis.opendocument.spreadsheet'), { level: 0 }],
      'content.xml': strToU8(content),
      'styles.xml': strToU8(styles),
      'meta.xml': strToU8(meta),
      'META-INF/manifest.xml': strToU8(manifest),
    },
    { level: 6 },
  );
}

function odsNames(wb: Workbook): string {
  let out = '';
  for (const d of wb.names.values()) {
    if (d.hidden) continue;
    const of = toOpenFormula(d.refers.replace(/^=/, ''));
    if (of) out += `<table:named-expression table:name="${esc(d.name)}" table:expression="${esc(of)}" table:base-cell-address="$${esc(odsSheetName(wb.sheets[0].name))}.$A$1"/>`;
  }
  return out && `<table:named-expressions>${out}</table:named-expressions>`;
}

function odsText(s: string): string {
  return s
    .split(/\r?\n/)
    .map((line) => `<text:p>${esc(line).replace(/^ +| {2,}/g, (m, at: number) => (at ? ' ' : '') + (at && m.length < 2 ? '' : `<text:s text:c="${at ? m.length - 1 : m.length}"/>`))}</text:p>`)
    .join('');
}

function odsCell(
  wb: Workbook,
  sheet: Sheet,
  r: number,
  c: number,
  cell: Cell,
  merge: Rect | undefined,
  cellStyle: (si: number | undefined) => string,
  dataStyle: (fmt: string | undefined) => { kind: string } | null,
): string {
  let a = '';
  const sn = cellStyle(cell.s);
  if (sn) a += ` table:style-name="${sn}"`;
  if (merge) a += ` table:number-columns-spanned="${merge.c2 - merge.c1 + 1}" table:number-rows-spanned="${merge.r2 - merge.r1 + 1}"`;
  if (cell.f !== undefined) {
    const of = toOpenFormula(plainRefs(wb, cell.f, sheet, r, c));
    if (of) a += ` table:formula="${esc(of)}"`;
    const names = (name: string) => {
      const d = wb.getName(name, sheet);
      return d ? wb.nameAst(d) : null;
    };
    const sp = of && (wb.spillSize(sheet, r, c) ?? (cell.ast && needsArray(cell.ast, names) ? { rows: 1, cols: 1 } : undefined));
    if (sp) a += ` table:number-matrix-columns-spanned="${sp.cols}" table:number-matrix-rows-spanned="${sp.rows}"`;
  }
  const v = cell.v;
  const shown = displayText(wb, cell);
  const inCalendar = typeof v === 'number' && v >= 0 && v < 2958466; // up to the year 9999
  if (v === null) return `<table:table-cell${a}/>`;
  if (typeof v === 'number' && Number.isFinite(v)) {
    const ds = dataStyle(wb.styleOf(cell.s).fmt);
    if (ds?.kind === 'date' && inCalendar) a += ` office:value-type="date" office:date-value="${isoDate(v)}"`;
    else if (ds?.kind === 'time' && v >= 0 && v < 1e9) a += ` office:value-type="time" office:time-value="${isoDuration(v)}"`;
    else if (ds?.kind === 'percent') a += ` office:value-type="percentage" office:value="${v}"`;
    else a += ` office:value-type="float" office:value="${v}"`;
  } else if (typeof v === 'boolean') a += ` office:value-type="boolean" office:boolean-value="${v}"`;
  else a += ' office:value-type="string"' + (typeof v === 'string' && shown !== v && !/[\r\n]/.test(v) ? ` office:string-value="${esc(v)}"` : '');
  return `<table:table-cell${a}>${odsText(shown)}</table:table-cell>`;
}

// ---------------------------------------------------------------- XLS (BIFF8 in a compound file)

export const XLS_MAX_ROWS = 65536;
export const XLS_MAX_COLS = 256;

const SCRATCH = new DataView(new ArrayBuffer(8));

class Bytes {
  buf: Uint8Array;
  len = 0;
  constructor(size = 256) {
    this.buf = new Uint8Array(size);
  }
  private grow(n: number) {
    if (this.len + n <= this.buf.length) return;
    let size = this.buf.length * 2;
    while (size < this.len + n) size *= 2;
    const b = new Uint8Array(size);
    b.set(this.buf.subarray(0, this.len));
    this.buf = b;
  }
  u8(v: number) {
    this.grow(1);
    this.buf[this.len++] = v & 0xff;
  }
  u16(v: number) {
    this.grow(2);
    this.buf[this.len++] = v & 0xff;
    this.buf[this.len++] = (v >>> 8) & 0xff;
  }
  u32(v: number) {
    this.u16(v & 0xffff);
    this.u16((v >>> 16) & 0xffff);
  }
  f64(v: number) {
    this.grow(8);
    SCRATCH.setFloat64(0, v, true);
    for (let k = 0; k < 8; k++) this.buf[this.len++] = SCRATCH.getUint8(k);
  }
  bytes(b: Uint8Array) {
    this.grow(b.length);
    this.buf.set(b, this.len);
    this.len += b.length;
  }
  utf16(s: string) {
    for (let i = 0; i < s.length; i++) this.u16(s.charCodeAt(i));
  }
  out(): Uint8Array {
    return this.buf.slice(0, this.len);
  }
}

/** One BIFF record: type, length, then whatever body writes. */
function rec(out: Bytes, type: number, body: (b: Bytes) => void) {
  out.u16(type);
  const at = out.len;
  out.u16(0);
  body(out);
  const n = out.len - at - 2;
  out.buf[at] = n & 0xff;
  out.buf[at + 1] = n >>> 8;
}

const XLS_ERR: Record<string, number> = { '#NULL!': 0x00, '#DIV/0!': 0x07, '#VALUE!': 0x0f, '#REF!': 0x17, '#NAME?': 0x1d, '#NUM!': 0x24, '#N/A': 0x2a };

function rgbOf(c: string): [number, number, number] {
  return [parseInt(c.slice(1, 3), 16), parseInt(c.slice(3, 5), 16), parseInt(c.slice(5, 7), 16)];
}

export function writeXls(wb: Workbook): Uint8Array {
  // ----- palette: custom colors live in indices 8..63 -----
  const palette: string[] = [];
  const colorIdx = (c: string | undefined): number | undefined => {
    const h = hex(c);
    if (!h) return undefined;
    let i = palette.indexOf(h);
    if (i >= 0) return 8 + i;
    if (palette.length < 56) {
      palette.push(h);
      return 8 + palette.length - 1;
    }
    // palette full: nearest existing color
    const [r, g, b] = rgbOf(h);
    let best = 0;
    let bestD = Infinity;
    palette.forEach((p, k) => {
      const [pr, pg, pb] = rgbOf(p);
      const d = (pr - r) ** 2 + (pg - g) ** 2 + (pb - b) ** 2;
      if (d < bestD) {
        bestD = d;
        best = k;
      }
    });
    return 8 + best;
  };

  // ----- fonts, formats, XFs -----
  const fonts: { key: string; size: number; bold: boolean; italic: boolean; underline: boolean; strike: boolean; color: number; name: string }[] = [];
  const fontIdx = new Map<string, number>();
  const fontOf = (st: CellStyle): number => {
    const f = { size: st.size ?? wb.baseFont.size, bold: !!st.bold, italic: !!st.italic, underline: !!st.underline, strike: !!st.strike, color: colorIdx(st.color) ?? 0x7fff, name: (st.font ?? wb.baseFont.name).slice(0, 255) };
    const key = JSON.stringify(f);
    let i = fontIdx.get(key);
    if (i === undefined) {
      i = fonts.length;
      fonts.push({ key, ...f });
      fontIdx.set(key, i);
    }
    return i < 4 ? i : i + 1; // font index 4 does not exist in BIFF
  };
  fontOf({}); // font 0 = default
  for (let k = 1; k < 4; k++) fonts.push({ ...fonts[0], key: 'pad' + k }); // fonts 1-3: copies of the default

  const revBuiltin = new Map<string, number>(Object.entries(BUILTIN_FORMATS).map(([id, code]) => [code, Number(id)]));
  const formats: { id: number; code: string }[] = [];
  const fmtOf = (fmt: string | undefined): number => {
    if (!fmt || fmt === 'General') return 0;
    const b = revBuiltin.get(fmt);
    if (b !== undefined) return b;
    let f = formats.find((x) => x.code === fmt);
    if (!f) formats.push((f = { id: 164 + formats.length, code: fmt.slice(0, 255) }));
    return f.id;
  };

  const xfs: Uint8Array[] = [];
  const xf = (opts: { style: boolean; font: number; fmt: number; st?: CellStyle }) => {
    const b = new Bytes();
    const st = opts.st ?? {};
    b.u16(opts.font);
    b.u16(opts.fmt);
    b.u16(opts.style ? 0xfff5 : 0x0001); // locked; style XFs have parent 0xFFF
    const alc = st.h ? { left: 1, center: 2, right: 3, justify: 5 }[st.h] : 0;
    const alcV = { top: 0, middle: 1, bottom: 2 }[st.v ?? 'bottom'] ?? 2;
    b.u8(alc | (st.wrap ? 0x08 : 0) | (alcV << 4));
    b.u8(0); // rotation
    b.u8(Math.min(15, st.indent ?? 0));
    b.u8(opts.style ? 0 : 0xfc); // which attributes this XF sets
    const dg = (x?: Border) => (x ? ({ thin: 1, medium: 2, dashed: 3, dotted: 4, thick: 5, double: 6, hair: 7 }[x.style] ?? 1) : 0);
    const icv = (x?: Border) => (x ? colorIdx(x.color) ?? 8 : 0);
    b.u32((dg(st.bl) | (dg(st.br) << 4) | (dg(st.bt) << 8) | (dg(st.bb) << 12) | (icv(st.bl) << 16) | (icv(st.br) << 23)) >>> 0);
    const fill = colorIdx(st.fill);
    b.u32((icv(st.bt) | (icv(st.bb) << 7) | ((fill !== undefined ? 1 : 0) << 26)) >>> 0);
    b.u16(fill !== undefined ? fill | (65 << 7) : 64 | (65 << 7));
    xfs.push(b.out());
  };
  for (let k = 0; k < 15; k++) xf({ style: true, font: 0, fmt: 0 }); // style XFs 0-14
  xf({ style: false, font: 0, fmt: 0 }); // 15: default cell XF
  const xfMap = new Map<number, number>([[0, 15]]);
  const xfOf = (si: number | undefined): number => {
    if (!si) return 15;
    let i = xfMap.get(si);
    if (i === undefined) {
      const st = wb.styleOf(si);
      i = xfs.length;
      xf({ style: false, font: fontOf(st), fmt: fmtOf(st.fmt), st });
      xfMap.set(si, i);
    }
    return i;
  };

  // ----- shared strings and sheet substreams (built first, so all fonts/XFs are known) -----
  const sst: string[] = [];
  const sstIdx = new Map<string, number>();
  let sstRefs = 0;
  const sstOf = (s: string) => {
    sstRefs++;
    let i = sstIdx.get(s);
    if (i === undefined) {
      i = sst.length;
      sst.push(s);
      sstIdx.set(s, i);
    }
    return i;
  };

  const sheetStreams: Uint8Array[] = [];
  wb.sheets.forEach((sheet, si) => {
    const out = new Bytes();
    rec(out, 0x0809, (b) => {
      b.u16(0x0600);
      b.u16(0x0010); // worksheet
      b.u16(0x0dbb);
      b.u16(0x07cc);
      b.u32(0);
      b.u32(0x06);
    });
    // column widths
    for (const [c, px] of Array.from(sheet.cols.sizes.entries()).sort((a, b) => a[0] - b[0])) {
      if (c >= XLS_MAX_COLS) continue;
      rec(out, 0x007d, (b) => {
        b.u16(c);
        b.u16(c);
        b.u16(px === 0 ? 2340 : Math.max(0, Math.min(65535, Math.round(((px - 5) / 7) * 256))));
        b.u16(15);
        b.u16(px === 0 ? 1 : 0);
        b.u16(0);
      });
    }
    const { r2, c2 } = extent(sheet);
    const lastR = Math.min(r2, XLS_MAX_ROWS - 1);
    const lastC = Math.min(c2, XLS_MAX_COLS - 1);
    rec(out, 0x0200, (b) => {
      b.u32(0);
      b.u32(lastR + 1);
      b.u16(0);
      b.u16(lastC + 1);
      b.u16(0);
    });
    // rows and cells
    const rows = rowsOf(sheet);
    const rowNums = new Set<number>(rows.keys());
    for (const r of sheet.rows.sizes.keys()) rowNums.add(r);
    for (const r of Array.from(rowNums).sort((a, b) => a - b)) {
      if (r >= XLS_MAX_ROWS) break;
      const size = sheet.rows.sizes.get(r);
      if (size !== undefined)
        rec(out, 0x0208, (b) => {
          b.u16(r);
          b.u16(0);
          b.u16(0);
          b.u16(Math.min(8190, Math.round((size === 0 ? sheet.rows.def : size) * 15)));
          b.u16(0);
          b.u16(0);
          b.u32((0x0100 | 0x40 | (size === 0 ? 0x20 : 0) | (15 << 16)) >>> 0);
        });
      for (const [c, cell] of rows.get(r) ?? []) {
        if (c >= XLS_MAX_COLS) break;
        const x = xfOf(cell.s);
        const v = typeof cell.v === 'number' && !Number.isFinite(cell.v) ? new FErr('#NUM!') : cell.v;
        if (v === null) {
          if (cell.s) rec(out, 0x0201, (b) => (b.u16(r), b.u16(c), b.u16(x)));
        } else if (typeof v === 'number') rec(out, 0x0203, (b) => (b.u16(r), b.u16(c), b.u16(x), b.f64(v)));
        else if (typeof v === 'string') {
          const i = sstOf(v.slice(0, 32767));
          rec(out, 0x00fd, (b) => (b.u16(r), b.u16(c), b.u16(x), b.u32(i)));
        } else if (typeof v === 'boolean') rec(out, 0x0205, (b) => (b.u16(r), b.u16(c), b.u16(x), b.u8(v ? 1 : 0), b.u8(0)));
        else rec(out, 0x0205, (b) => (b.u16(r), b.u16(c), b.u16(x), b.u8(XLS_ERR[v.code] ?? 0x0f), b.u8(1)));
      }
    }
    // view: grid lines, first sheet selected
    const frozen = sheet.freezeRows > 0 || sheet.freezeCols > 0;
    const firstShown = Math.max(0, wb.sheets.findIndex((x) => !x.hidden));
    rec(out, 0x023e, (b) => {
      b.u16(0x04 | 0x10 | 0x20 | 0x80 | (sheet.showGrid ? 0x02 : 0) | (frozen ? 0x0108 : 0) | (si === firstShown ? 0x0600 : 0));
      b.u16(0);
      b.u16(0);
      b.u32(64);
      b.u16(0);
      b.u16(0);
      b.u32(0);
    });
    if (frozen)
      rec(out, 0x0041, (b) => {
        b.u16(sheet.freezeCols);
        b.u16(sheet.freezeRows);
        b.u16(sheet.freezeRows);
        b.u16(sheet.freezeCols);
        b.u16(sheet.freezeRows ? (sheet.freezeCols ? 0 : 2) : 1);
      });
    // merged cells, at most 1026 per record
    const merges = sheet.merges.filter((m) => m.r1 < XLS_MAX_ROWS && m.c1 < XLS_MAX_COLS && (m.r1 !== m.r2 || m.c1 !== m.c2));
    for (let k = 0; k < merges.length; k += 1026) {
      const part = merges.slice(k, k + 1026);
      rec(out, 0x00e5, (b) => {
        b.u16(part.length);
        for (const m of part) {
          b.u16(m.r1);
          b.u16(Math.min(m.r2, XLS_MAX_ROWS - 1));
          b.u16(m.c1);
          b.u16(Math.min(m.c2, XLS_MAX_COLS - 1));
        }
      });
    }
    rec(out, 0x000a, () => {});
    sheetStreams.push(out.out());
  });

  // ----- workbook globals -----
  const g = new Bytes();
  rec(g, 0x0809, (b) => {
    b.u16(0x0600);
    b.u16(0x0005); // workbook globals
    b.u16(0x0dbb);
    b.u16(0x07cc);
    b.u32(0);
    b.u32(0x06);
  });
  rec(g, 0x0042, (b) => b.u16(1200)); // CODEPAGE: UTF-16
  rec(g, 0x003d, (b) => {
    b.u16(0);
    b.u16(0);
    b.u16(0x3a98);
    b.u16(0x2328);
    b.u16(0x0038);
    b.u16(Math.max(0, wb.sheets.findIndex((x) => !x.hidden)));
    b.u16(0);
    b.u16(1);
    b.u16(600);
  });
  rec(g, 0x0022, (b) => b.u16(0)); // DATEMODE: 1900
  for (const f of fonts)
    rec(g, 0x0031, (b) => {
      b.u16(Math.round(f.size * 20));
      b.u16((f.italic ? 0x02 : 0) | (f.strike ? 0x08 : 0));
      b.u16(f.color);
      b.u16(f.bold ? 700 : 400);
      b.u16(0);
      b.u8(f.underline ? 1 : 0);
      b.u8(0);
      b.u8(0);
      b.u8(0);
      b.u8(f.name.length);
      b.u8(1);
      b.utf16(f.name);
    });
  for (const f of formats)
    rec(g, 0x041e, (b) => {
      b.u16(f.id);
      b.u16(f.code.length);
      b.u8(1);
      b.utf16(f.code);
    });
  for (const x of xfs) rec(g, 0x00e0, (b) => b.bytes(x));
  rec(g, 0x0293, (b) => {
    b.u16(0x8000); // built-in style on XF 0
    b.u8(0); // Normal
    b.u8(0xff);
  });
  if (palette.length)
    rec(g, 0x0092, (b) => {
      b.u16(56);
      for (let k = 0; k < 56; k++) {
        const [r, gg, bb] = rgbOf(palette[k] ?? '#000000');
        b.u8(r);
        b.u8(gg);
        b.u8(bb);
        b.u8(0);
      }
    });
  const sheetPosAt: number[] = [];
  for (const sheet of wb.sheets) {
    const name = sheet.name.slice(0, 31);
    g.u16(0x0085);
    g.u16(6 + 2 + name.length * 2);
    sheetPosAt.push(g.len);
    g.u32(0); // patched below
    g.u8(sheet.hidden ? 1 : 0);
    g.u8(0);
    g.u8(name.length);
    g.u8(1);
    g.utf16(name);
  }
  writeSst(g, sst, sstRefs);
  rec(g, 0x000a, () => {});

  // patch sheet stream positions and join
  let pos = g.len;
  const view = new DataView(g.buf.buffer);
  sheetStreams.forEach((s, k) => {
    view.setUint32(sheetPosAt[k], pos, true);
    pos += s.length;
  });
  const stream = new Uint8Array(pos);
  stream.set(g.out(), 0);
  let at = g.len;
  for (const s of sheetStreams) {
    stream.set(s, at);
    at += s.length;
  }
  return compoundFile('Workbook', stream);
}

/** SST + EXTSST, split into CONTINUE records at 8224 bytes. Strings are always written as UTF-16. */
function writeSst(g: Bytes, strings: string[], refs: number) {
  const MAX = 8224;
  const records: Bytes[] = [];
  let cur = new Bytes();
  records.push(cur);
  cur.u32(refs);
  cur.u32(strings.length);
  const dsst = Math.max(8, Math.ceil(strings.length / 128));
  const buckets: { rec: number; off: number }[] = [];
  const newRecord = () => {
    cur = new Bytes();
    records.push(cur);
  };
  strings.forEach((s, i) => {
    if (cur.len + 3 + 2 > MAX) newRecord();
    if (i % dsst === 0) buckets.push({ rec: records.length - 1, off: cur.len });
    cur.u16(s.length);
    cur.u8(1);
    let k = 0;
    while (k < s.length) {
      let room = Math.floor((MAX - cur.len) / 2);
      if (room <= 0) {
        newRecord();
        cur.u8(1); // continued characters keep their UTF-16 flag
        room = Math.floor((MAX - cur.len) / 2);
      }
      const n = Math.min(room, s.length - k);
      cur.utf16(s.slice(k, k + n));
      k += n;
    }
  });
  const recStart: number[] = [];
  records.forEach((r, k) => {
    recStart.push(g.len);
    g.u16(k === 0 ? 0x00fc : 0x003c);
    g.u16(r.len);
    g.bytes(r.out());
  });
  rec(g, 0x00ff, (b) => {
    b.u16(dsst);
    for (const bk of buckets) {
      b.u32(recStart[bk.rec] + 4 + bk.off);
      b.u16(4 + bk.off);
      b.u16(0);
    }
  });
}

/** A version 3 compound file (512-byte sectors) holding one stream. */
export function compoundFile(streamName: string, data: Uint8Array): Uint8Array {
  const SECT = 512;
  const FREE = 0xffffffff;
  const END = 0xfffffffe;
  const FATSECT = 0xfffffffd;
  const DIFSECT = 0xfffffffc;
  // keep the stream out of the mini stream (cutoff 4096)
  const size = Math.max(data.length, 4096);
  const nData = Math.ceil(size / SECT);
  const nDir = 1;
  let nFat = 1;
  let nDif = 0;
  for (;;) {
    const total = nData + nDir + nFat + nDif;
    const needFat = Math.ceil(total / 128);
    const needDif = needFat > 109 ? Math.ceil((needFat - 109) / 127) : 0;
    if (needFat === nFat && needDif === nDif) break;
    nFat = needFat;
    nDif = needDif;
  }
  const dirAt = nData;
  const fatAt = dirAt + nDir;
  const difAt = fatAt + nFat;
  const total = difAt + nDif;
  const out = new Uint8Array(SECT * (1 + total));
  const dv = new DataView(out.buffer);
  // header
  out.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
  dv.setUint16(0x18, 0x003e, true);
  dv.setUint16(0x1a, 0x0003, true);
  dv.setUint16(0x1c, 0xfffe, true);
  dv.setUint16(0x1e, 9, true);
  dv.setUint16(0x20, 6, true);
  dv.setUint32(0x2c, nFat, true);
  dv.setUint32(0x30, dirAt, true);
  dv.setUint32(0x38, 4096, true);
  dv.setUint32(0x3c, END, true);
  dv.setUint32(0x40, 0, true);
  dv.setUint32(0x44, nDif ? difAt : END, true);
  dv.setUint32(0x48, nDif, true);
  for (let k = 0; k < 109; k++) dv.setUint32(0x4c + k * 4, k < nFat ? fatAt + k : FREE, true);
  const sector = (n: number) => SECT * (1 + n);
  // stream data
  out.set(data, sector(0));
  // directory: root + stream + 2 empty entries
  const dirEntry = (i: number, name: string, type: number, child: number, start: number, len: number) => {
    const o = sector(dirAt) + i * 128;
    for (let k = 0; k < name.length; k++) dv.setUint16(o + k * 2, name.charCodeAt(k), true);
    dv.setUint16(o + 0x40, (name.length + 1) * 2, true);
    out[o + 0x42] = type;
    out[o + 0x43] = 1; // black
    dv.setUint32(o + 0x44, FREE, true);
    dv.setUint32(o + 0x48, FREE, true);
    dv.setUint32(o + 0x4c, child, true);
    dv.setUint32(o + 0x74, start, true);
    dv.setUint32(o + 0x78, len, true);
  };
  dirEntry(0, 'Root Entry', 5, 1, END, 0);
  dirEntry(1, streamName, 2, FREE, 0, size);
  for (const i of [2, 3]) {
    const o = sector(dirAt) + i * 128;
    dv.setUint32(o + 0x44, FREE, true);
    dv.setUint32(o + 0x48, FREE, true);
    dv.setUint32(o + 0x4c, FREE, true);
  }
  // FAT
  const fat = new Uint32Array(nFat * 128).fill(FREE);
  for (let k = 0; k < nData; k++) fat[k] = k + 1 < nData ? k + 1 : END;
  fat[dirAt] = END;
  for (let k = 0; k < nFat; k++) fat[fatAt + k] = FATSECT;
  for (let k = 0; k < nDif; k++) fat[difAt + k] = DIFSECT;
  for (let k = 0; k < fat.length; k++) dv.setUint32(sector(fatAt) + k * 4, fat[k], true);
  // DIFAT sectors for FAT sectors past the first 109
  for (let d = 0; d < nDif; d++) {
    const o = sector(difAt + d);
    for (let k = 0; k < 127; k++) {
      const fi = 109 + d * 127 + k;
      dv.setUint32(o + k * 4, fi < nFat ? fatAt + fi : FREE, true);
    }
    dv.setUint32(o + 127 * 4, d + 1 < nDif ? difAt + d + 1 : END, true);
  }
  return out;
}
