// Readers for the formats Sheetly can export: .tsv, .html, .ods (OpenDocument) and .xls (Excel 97-2003, BIFF8).
// They read files from Sheetly and from other programs (Excel, LibreOffice, Google Sheets).
import { strFromU8, unzipSync } from 'fflate';
import { MAX_COLS, MAX_ROWS, Rect, cellKey, keyCol, keyRow } from './addr';
import { readCSV } from './csv';
import { Border, Cell, CellStyle, Sheet, Workbook, cleanSheetName, isValidDefinedName } from './model';
import { BUILTIN_FORMATS, isDateFormat } from './numfmt';
import { applyInput, dropArrayValues, normalizeSheetNames, parseTSV } from './ops';
import { parseFormula } from './parser';
import { E, FErr, Value, errFromCode, ymdToSerial } from './values';
import { INDEXED } from './xlsx';
import { XNode, child, kids, parseXml } from './xml';

const MAX_ENTRY_BYTES = 100 * 1024 * 1024;
const DATE1904_OFFSET = 1462;

// ---------------------------------------------------------------- shared helpers

/** Put a typed-in looking value into a cell the way CSV import does (numbers, dates, percents...). */
function putText(wb: Workbook, sheet: Sheet, r: number, c: number, t: string): void {
  if (t === '') return;
  if (t[0] === '=' || /^[+-]?0\d/.test(t) || /^[+-]?\d{16,}$/.test(t) || t.includes('\n')) {
    wb.setValue(sheet, r, c, t);
    return;
  }
  try {
    applyInput(wb, sheet, r, c, t);
  } catch {
    wb.setValue(sheet, r, c, t);
  }
}

/** Raw cell write while building a workbook (no undo journal, like the xlsx reader). */
function rawCell(sheet: Sheet, r: number, c: number, cell: Cell): void {
  if (r < 0 || c < 0 || r >= MAX_ROWS || c >= MAX_COLS) return;
  if (cell.v === null && cell.f === undefined && !cell.s) return;
  sheet.cells.set(cellKey(r, c), cell);
  if (r > sheet.maxRow) sheet.maxRow = r;
  if (c > sheet.maxCol) sheet.maxCol = c;
}

function addSheetNamed(wb: Workbook, raw: string, fresh: { first: boolean }): Sheet {
  const clean = cleanSheetName(raw || 'Sheet') || 'Sheet';
  if (fresh.first) {
    fresh.first = false;
    wb.sheets[0].name = wb.uniqueSheetName(clean, wb.sheets[0]);
    return wb.sheets[0];
  }
  return wb.addSheet(wb.uniqueSheetName(clean));
}

function finish(wb: Workbook): Workbook {
  normalizeSheetNames(wb);
  wb.rebuildDeps();
  wb.recalcAll();
  wb.clearHistory();
  return wb;
}

function isoToSerial(s: string): number | null {
  const m = /^(-?\d{4,})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?/.exec(s);
  if (!m) return null;
  const day = ymdToSerial(+m[1], +m[2], +m[3]);
  const t = m[4] ? (+m[4] * 3600 + +m[5] * 60 + (m[6] ? parseFloat(m[6]) : 0)) / 86400 : 0;
  return day + t;
}

/** ISO 8601 duration (PT12H30M00S) -> fraction of a day. */
function durationToDays(s: string): number | null {
  const m = /^(-)?P(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?$/.exec(s);
  if (!m) return null;
  const v = (parseFloat(m[2] ?? '0') * 86400 + parseFloat(m[3] ?? '0') * 3600 + parseFloat(m[4] ?? '0') * 60 + parseFloat(m[5] ?? '0')) / 86400;
  return m[1] ? -v : v;
}

/** CSS-ish length -> pixels (96 per inch). */
function lengthPx(s: string | undefined): number | null {
  if (!s) return null;
  const m = /^(-?\d*\.?\d+)\s*(in|cm|mm|pt|pc|px)?$/i.exec(s.trim());
  if (!m) return null;
  const n = parseFloat(m[1]);
  const per: Record<string, number> = { in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pt: 96 / 72, pc: 16, px: 1 };
  return n * (per[(m[2] ?? 'px').toLowerCase()] ?? 1);
}

function cssColor(s: string | undefined): string | undefined {
  if (!s) return undefined;
  const t = s.trim().toLowerCase();
  let m = /^#([0-9a-f]{6})$/.exec(t);
  if (m) return '#' + m[1];
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(t);
  if (m) return '#' + m[1] + m[1] + m[2] + m[2] + m[3] + m[3];
  m = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/.exec(t);
  if (m) {
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return undefined;
    return '#' + [m[1], m[2], m[3]].map((x) => Math.min(255, +x).toString(16).padStart(2, '0')).join('');
  }
  const named: Record<string, string> = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000', blue: '#0000ff', yellow: '#ffff00', gray: '#808080', grey: '#808080', silver: '#c0c0c0', maroon: '#800000', navy: '#000080', orange: '#ffa500', purple: '#800080', teal: '#008080', lime: '#00ff00', aqua: '#00ffff', fuchsia: '#ff00ff', olive: '#808000' };
  return named[t];
}

/** "0.74pt solid #000000" / "1px dashed red" -> Border. */
function cssBorder(s: string | undefined): Border | undefined {
  if (!s) return undefined;
  const t = s.trim().toLowerCase();
  if (!t || t === 'none' || /\bnone\b|\bhidden\b/.test(t)) return undefined;
  const parts = t.replace(/rgba?\([^)]*\)/g, (x) => x.replace(/\s+/g, '')).split(/\s+/);
  let width = 1;
  let style = 'solid';
  let color = '#000000';
  for (const p of parts) {
    const px = lengthPx(p);
    if (px !== null) width = px;
    else if (/^(solid|dashed|dotted|double|groove|ridge|inset|outset)$/.test(p)) style = p;
    else if (p === 'thin') width = 1;
    else if (p === 'medium') width = 2;
    else if (p === 'thick') width = 3;
    else color = cssColor(p) ?? color;
  }
  if (width <= 0) return undefined;
  const st: Border['style'] = style === 'dashed' ? 'dashed' : style === 'dotted' ? (width < 0.75 ? 'hair' : 'dotted') : style === 'double' ? 'double' : width > 2.7 ? 'thick' : width >= 1.6 ? 'medium' : width < 0.5 ? 'hair' : 'thin';
  return { style: st, color };
}

// ---------------------------------------------------------------- TSV

export function readTSV(text: string): Workbook {
  return readCSV(text, '\t');
}

// ---------------------------------------------------------------- HTML

const ENT: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', copy: '©', reg: '®', euro: '€', pound: '£', yen: '¥', cent: '¢', deg: '°', hellip: '…', mdash: '—', ndash: '–', laquo: '«', raquo: '»', times: '×', divide: '÷' };
function decodeEntities(s: string): string {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);?/gi, (m, e: string) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return Number.isInteger(code) && code > 0 && code <= 0x10ffff && !(code >= 0xd800 && code <= 0xdfff) ? String.fromCodePoint(code) : m;
    }
    return ENT[e.toLowerCase()] ?? m;
  });
}

function parseAttrs(s: string): Record<string, string> {
  const out: Record<string, string> = {};
  const re = /([^\s=/]+)(?:\s*=\s*("[^"]*"|'[^']*'|[^\s>]+))?/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(s))) {
    let v = m[2] ?? '';
    if (v[0] === '"' || v[0] === "'") v = v.slice(1, -1);
    out[m[1].toLowerCase()] = decodeEntities(v);
  }
  return out;
}

function parseDecls(s: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const d of s.match(/(?:"(?:\\[^]|[^"\\])*"|'(?:\\[^]|[^'\\])*'|[^;])+/g) ?? []) {
    const i = d.indexOf(':');
    if (i > 0) out[d.slice(0, i).trim().toLowerCase()] = d.slice(i + 1).trim().replace(/\s*!important$/i, '');
  }
  return out;
}

function htmlStyle(d: Record<string, string>, base: CellStyle): CellStyle {
  const st: CellStyle = { ...base };
  const fw = d['font-weight'];
  if (fw) st.bold = fw === 'bold' || fw === 'bolder' || parseInt(fw, 10) >= 600;
  if (d['font-style']) st.italic = /italic|oblique/.test(d['font-style']);
  const deco = d['text-decoration'] ?? d['text-decoration-line'];
  if (deco) {
    st.underline = deco.includes('underline');
    st.strike = deco.includes('line-through');
  }
  const color = cssColor(d.color);
  if (color) st.color = color;
  const bg = cssColor(d['background-color'] ?? (d.background ? /#[0-9a-f]{3,6}\b|rgba?\([^)]*\)|\b[a-z]+\b/i.exec(d.background)?.[0] : undefined));
  if (bg) st.fill = bg;
  const ta = d['text-align'];
  if (ta === 'left' || ta === 'center' || ta === 'right' || ta === 'justify') st.h = ta;
  const va = d['vertical-align'];
  if (va === 'top') st.v = 'top';
  else if (va === 'middle') st.v = 'middle';
  const fs = d['font-size'];
  if (fs) {
    const px = lengthPx(fs);
    if (px) st.size = Math.round((px * 72) / 96 * 2) / 2;
  }
  const ff = d['font-family'];
  if (ff) {
    const first = ff.split(',')[0].trim().replace(/^["']|["']$/g, '');
    if (first && !/^(sans-serif|serif|monospace|system-ui|calibri|carlito|inherit)$/i.test(first)) st.font = first;
  }
  if (d['white-space'] && /pre-wrap|normal/.test(d['white-space']) && d['white-space'] !== 'normal') st.wrap = true;
  if (d.border) {
    const b = cssBorder(d.border);
    if (b) st.bl = st.br = st.bt = st.bb = b;
  }
  const side = (k: 'bl' | 'br' | 'bt' | 'bb', name: string) => {
    if (d['border-' + name] !== undefined) {
      const b = cssBorder(d['border-' + name]);
      if (b) st[k] = b;
      else delete st[k];
    }
  };
  side('bl', 'left');
  side('br', 'right');
  side('bt', 'top');
  side('bb', 'bottom');
  return st;
}

interface HtmlCell {
  text: string;
  attrs: Record<string, string>;
  tag: string;
  bold: boolean;
  inner?: Record<string, string>; // how the first text in the cell looks: Word puts that on the text, not on the cell
}
interface HtmlTable {
  name: string;
  rows: { attrs: Record<string, string>; cells: HtmlCell[] }[];
  cols: number[];
}

/** Tables of an HTML page, with their cells' text. Nested tables become text of the outer cell. */
const EXCEL_PAGE = /content=["']?(Excel\.Sheet|Microsoft Excel)|xmlns:x=["']?urn:schemas-microsoft-com:office:excel/i;

function htmlTables(src: string): { tables: HtmlTable[]; rules: Map<string, Record<string, string>>; preserve: boolean; excel: boolean; rest: string } {
  const rules = new Map<string, Record<string, string>>();
  for (const m of src.matchAll(/<style[^>]*>([\s\S]*?)<\/style>/gi)) {
    for (const r of m[1].replace(/\/\*[\s\S]*?\*\//g, '').matchAll(/([^{}]+)\{([^}]*)\}/g)) {
      const decls = parseDecls(r[2]);
      for (const sel of r[1].split(',')) {
        const cm = /^\s*(?:(?:td|th)?\.([\w-]+)|(td))\s*$/i.exec(sel);
        if (cm?.[2]) rules.set('<td>', { ...(rules.get('<td>') ?? {}), ...decls });
        else if (cm) rules.set(cm[1], { ...(rules.get(cm[1]) ?? {}), ...decls });
      }
    }
  }
  const preserve = /<meta[^>]+content=["']?Sheetly/i.test(src);
  const excel = EXCEL_PAGE.test(src);
  // Office puts what only old browsers need between <![if !support...]> and <![endif]>
  const body = src.replace(/<!--[\s\S]*?-->/g, '').replace(/<!\[if !support(Annotations|EmptyParas|Lists|MisalignedColumns|MisalignedRows)\]>[\s\S]*?<!\[endif\]>/gi, '').replace(/<!\[[^>]*\]>/g, '').replace(/<(script|style|head|template)\b[\s\S]*?<\/\1\s*>/gi, '');
  const tables: HtmlTable[] = [];
  let heading = '';
  let headText: string | null = null;
  let depth = 0;
  let table: HtmlTable | null = null;
  let cell: HtmlCell | null = null;
  let boldDepth = 0;
  let inline: { tag: string; css: Record<string, string> }[] = [];
  const tagRe = /<(\/?)([a-zA-Z][\w:-]*)([^>]*)>|([^<]+)/g;
  let m: RegExpExecArray | null;
  const addText = (t: string) => {
    if (cell) {
      cell.text += t;
      if (!cell.inner && t.trim()) {
        const deco = inline.map((x) => x.css['text-decoration'] ?? '').join(' ');
        cell.inner = Object.assign({}, ...inline.map((x) => x.css), deco.trim() ? { 'text-decoration': deco } : {}) as Record<string, string>;
        for (const k of Object.keys(cell.inner)) if (!/^(color|font-size|font-family|font-weight|font-style|text-align|text-decoration|background|background-color)$/.test(k)) delete cell.inner[k];
      }
    }
    else if (headText !== null) headText += t;
  };
  while ((m = tagRe.exec(body))) {
    if (m[4] !== undefined) {
      // line breaks in the page's own text are just spaces
      addText(decodeEntities(preserve ? m[4] : m[4].replace(/[ \t\r\n\f]+/g, ' ')));
      continue;
    }
    const close = m[1] === '/';
    const tag = m[2].toLowerCase();
    if (tag === 'table') {
      if (!close) {
        depth++;
        if (depth === 1) {
          table = { name: heading, rows: [], cols: [] };
          heading = '';
        } else addText(' ');
      } else if (depth > 0) {
        depth--;
        if (depth === 0 && table) {
          if (cell) cell = null;
          tables.push(table);
          table = null;
        }
      }
      continue;
    }
    if (depth === 0) {
      if (/^h[1-6]$|^caption$/.test(tag)) {
        if (!close) headText = '';
        else if (headText !== null) {
          heading = headText.replace(/\s+/g, ' ').trim();
          headText = null;
        }
      }
      continue;
    }
    if (depth > 1) {
      if (!close && (tag === 'td' || tag === 'th')) addText(' ');
      if (!close && tag === 'br') addText('\n');
      continue;
    }
    if (!table) continue;
    if (tag === 'caption' && !close) {
      headText = '';
      continue;
    }
    if (tag === 'caption' && close && headText !== null) {
      if (!table.name) table.name = headText.replace(/\s+/g, ' ').trim();
      headText = null;
      continue;
    }
    if (tag === 'col' && !close) {
      const a = parseAttrs(m[3]);
      const w = /display:\s*none/i.test(a.style ?? '') ? -1 : lengthPx(parseDecls(a.style ?? '').width) ?? lengthPx(a.width);
      const span = Math.max(1, Math.min(1000, parseInt(a.span ?? '1', 10) || 1));
      for (let k = 0; k < span; k++) table.cols.push(w ?? 0);
    } else if (tag === 'tr') {
      cell = null;
      if (!close) table.rows.push({ attrs: parseAttrs(m[3]), cells: [] });
    } else if (tag === 'td' || tag === 'th') {
      if (!close) {
        if (!table.rows.length) table.rows.push({ attrs: {}, cells: [] });
        inline = [];
        cell = { text: '', attrs: parseAttrs(m[3]), tag, bold: boldDepth > 0 };
        table.rows[table.rows.length - 1].cells.push(cell);
      } else cell = null;
    } else if (tag === 'br') addText('\n');
    if (cell && /^(p|div|span|font|b|strong|i|em|u|s|strike|del)$/.test(tag)) {
      if (close) {
        const at = inline.map((x) => x.tag).lastIndexOf(tag);
        if (at >= 0) inline.length = at;
      } else {
        const a = parseAttrs(m[3]);
        const css: Record<string, string> = parseDecls(a.style ?? '');
        if (a.align) css['text-align'] ??= a.align.toLowerCase();
        if (a.color) css.color ??= a.color;
        if (a.face) css['font-family'] ??= a.face;
        if (tag === 'b' || tag === 'strong') css['font-weight'] ??= 'bold';
        if (tag === 'i' || tag === 'em') css['font-style'] ??= 'italic';
        if (tag === 'u') css['text-decoration'] ??= 'underline';
        if (/^(s|strike|del)$/.test(tag)) css['text-decoration'] ??= 'line-through';
        inline.push({ tag, css });
      }
    }
    if (/^(p|div|li)$/.test(tag) && close) addText('\n');
    else if (tag === 'b' || tag === 'strong') {
      boldDepth = Math.max(0, boldDepth + (close ? -1 : 1));
      if (!close && cell && !cell.text.trim()) cell.bold = true;
    }
  }
  if (table) tables.push(table);
  return { tables, rules, preserve, excel, rest: excel ? '' : body.replace(/<table\b[\s\S]*<\/table\s*>/i, '').replace(/<[^>]*>/g, '').replace(/&nbsp;|\s/g, '') };
}

const MSO_FORMATS: Record<string, string> = { 'short date': 'm/d/yyyy', 'medium date': 'd-mmm-yy', 'long date': 'dddd, mmmm d, yyyy', 'short time': 'h:mm', 'medium time': 'h:mm AM/PM', 'long time': 'h:mm:ss AM/PM', fixed: '0.00', standard: '#,##0.00', percent: '0.00%', scientific: '0.00E+00' };

/** mso-number-format from a page or clipboard made by Office. */
function msoFormatCode(s: string | undefined): string | undefined {
  if (!s) return undefined;
  let code = s.trim().replace(/^(["'])([\s\S]*)\1$/, '$2').replace(/\\([0-9a-f]{4})|\\([^])/gi, (_m, hex?: string, ch?: string) => (hex ? String.fromCharCode(parseInt(hex, 16)) : ch ?? ''));
  code = code.replace(/^\[ENG\]/, '');
  return /^general$/i.test(code) ? undefined : MSO_FORMATS[code.toLowerCase()] ?? code;
}

/** What a copied table holds when the clipboard has one table and nothing else; otherwise null and the plain text counts. */
export function clipTable(html: string, text: string): { wb: Workbook; rect: Rect } | null {
  if (html.length > 30_000_000 || !/<table\b/i.test(html)) return null;
  const { tables, rest } = htmlTables(html);
  if (tables.length !== 1 || rest || !tables[0].rows.length) return null;
  const wb = readHTML(html);
  const sheet = wb.sheets[0];
  const u = sheet.usedRect() ?? { r1: 0, c1: 0, r2: 0, c2: 0 };
  const rect: Rect = { r1: 0, c1: 0, r2: u.r2, c2: u.c2 };
  for (const m of sheet.merges) {
    rect.r2 = Math.max(rect.r2, m.r2);
    rect.c2 = Math.max(rect.c2, m.c2);
  }
  // a number in a column that was too narrow is only in the plain text
  const plain = parseTSV(text);
  if (plain.length === rect.r2 + 1)
    for (const [k, cell] of Array.from(sheet.cells)) {
      const t = plain[keyRow(k)][keyCol(k)];
      if (typeof cell.v === 'string' && /^#{2,}$/.test(cell.v) && t && !/^#+$/.test(t)) putText(wb, sheet, keyRow(k), keyCol(k), t);
    }
  return { wb, rect };
}

export function readHTML(text: string): Workbook {
  if (EXCEL_PAGE.test(text))
    // Excel's line widths, as Excel draws them
    text = text.replace(/(border[a-z-]*\s*:\s*)([\d.]+)pt\s+([a-z-]+)/gi, (_m, a: string, w: string, k: string) => a + (/^hairline$/i.test(k) ? '0.4px solid' : `${parseFloat(w) >= 1.5 ? 3 : parseFloat(w) >= 1 ? 2 : 1}px ${/^dot-/i.test(k) ? 'dashed' : k}`));
  const { tables, rules, preserve, excel } = htmlTables(text);
  if (!tables.length && /Excel Workbook Frameset/i.test(text)) throw new Error('Excel saved each sheet of this web page as a file of its own. Open them from the folder next to it: its name ends in "_files" and the sheets are called sheet001.html, sheet002.html and so on.');
  if (!tables.length) throw new Error('This web page has no table to open.');
  const wb = new Workbook();
  const standard = excel ? htmlStyle(rules.get('<td>') ?? {}, {}) : {};
  if (standard.font || standard.size) wb.keep.font = { name: standard.font ?? 'Calibri', size: standard.size ?? 11 };
  const fresh = { first: true };
  wb.transact('import', () => {
    for (const t of tables) {
      const sheet = addSheetNamed(wb, t.name, fresh);
      t.cols.forEach((w, c) => {
        if (w && c < MAX_COLS) sheet.cols.set(c, Math.max(0, Math.round(w)));
      });
      const taken = new Set<number>();
      let r = 0;
      for (const row of t.rows) {
        if (r >= MAX_ROWS) break;
        const rowCss = parseDecls(row.attrs.style ?? '');
        const lines = excel ? Math.max(1, parseInt(rowCss['mso-xlrowspan'] ?? '1', 10) || 1) : 1; // one line for several empty rows
        const h = lengthPx(rowCss.height) ?? lengthPx(row.attrs.height);
        if (rowCss.display === 'none') sheet.rows.set(r, 0);
        else if (lines === 1 && h && h > 0) sheet.rows.set(r, Math.round(h));
        let c = 0;
        for (const cell of row.cells) {
          while (taken.has(cellKey(r, c))) c++;
          if (c >= MAX_COLS) break;
          const cs = Math.max(1, Math.min(MAX_COLS - c, parseInt(cell.attrs.colspan ?? '1', 10) || 1));
          const rs = Math.max(1, Math.min(MAX_ROWS - r, parseInt(cell.attrs.rowspan ?? '1', 10) || 1, 10000));
          const loose = excel && /mso-ignore:\s*colspan/i.test(cell.attrs.style ?? ''); // text running over empty cells, not merged
          if (!loose && (cs > 1 || rs > 1)) {
            sheet.merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 });
            for (let rr = r; rr < r + rs; rr++) for (let cc = c; cc < c + cs; cc++) taken.add(cellKey(rr, cc));
          }
          let txt = cell.text;
          txt = preserve ? txt.replace(/\r\n?/g, '\n') : txt.replace(/[ \t\r\f]+/g, ' ').replace(/ *\n */g, '\n');
          txt = txt.replace(/^\n+|\n+$/g, '');
          if (!preserve) txt = txt.trim();
          // style: class rules, then inline style
          let fmt: string | undefined;
          let st: CellStyle = cell.tag === 'th' || cell.bold ? { bold: true } : {};
          if (/^(top|middle)$/i.test(cell.attrs.valign ?? '')) st.v = cell.attrs.valign.toLowerCase() as CellStyle['v'];
          for (const cls of (cell.attrs.class ?? '').split(/\s+/)) {
            const rule = cls && rules.get(cls);
            if (rule) st = htmlStyle(rule, st);
            if (rule) fmt = msoFormatCode(rule['mso-number-format']) ?? fmt;
          }
          if (cell.attrs.style) st = htmlStyle(parseDecls(cell.attrs.style), st);
          if (cell.attrs.style) fmt = msoFormatCode(parseDecls(cell.attrs.style)['mso-number-format']) ?? fmt;
          if (cell.attrs.bgcolor) st.fill = cssColor(cell.attrs.bgcolor) ?? st.fill;
          if (cell.attrs.align && /^(left|center|right|justify)$/i.test(cell.attrs.align)) st.h = cell.attrs.align.toLowerCase() as CellStyle['h'];
          const indent = parseInt((rules.get((cell.attrs.class ?? '').split(/\s+/)[0]) ?? {})['mso-char-indent-count'] ?? parseDecls(cell.attrs.style ?? '')['mso-char-indent-count'] ?? '0', 10);
          if (indent > 0) st.indent = Math.min(15, indent);
          if (excel && /(?:^|;)\s*white-space:\s*normal/i.test(`${Object.entries(rules.get((cell.attrs.class ?? '').split(/\s+/)[0]) ?? {}).map((x) => x.join(':')).join(';')};${cell.attrs.style ?? ''}`)) st.wrap = true;
          if (cell.inner) st = htmlStyle(cell.inner, st);
          if (excel || cell.inner) for (const k of ['bold', 'italic', 'underline', 'strike'] as const) if (!st[k]) delete st[k];
          if (st.color === '#000000') delete st.color;
          if (st.font === wb.baseFont.name) delete st.font;
          if (st.size === wb.baseFont.size) delete st.size;
          if (fmt && (fmt !== '@' || !preserve)) st.fmt = fmt;
          const exact = cell.attrs['x:num'] ? Number(cell.attrs['x:num']) : NaN;
          if (Number.isFinite(exact)) wb.setValue(sheet, r, c, exact);
          else if (cell.attrs['x:str'] !== undefined && txt) wb.setValue(sheet, r, c, cell.attrs['x:str'] || txt); // Office: this is text
          else if (fmt === '@' && txt) wb.setValue(sheet, r, c, txt);
          else putText(wb, sheet, r, c, txt);
          const got = sheet.cells.get(cellKey(r, c))?.v;
          // Excel writes out where numbers, TRUE and errors stand anyway
          if (excel && cell.attrs.align && st.h === (typeof got === 'number' ? 'right' : typeof got === 'boolean' || got instanceof FErr ? 'center' : '')) delete st.h;
          if (Object.keys(st).length) {
            const old = sheet.cells.get(cellKey(r, c));
            const keep = old?.s ? wb.styleOf(old.s) : {};
            wb.setStyle(sheet, r, c, wb.styleIndex({ ...keep, ...st }));
          }
          c += cs;
        }
        r += lines;
      }
    }
  });
  return finish(wb);
}

// ---------------------------------------------------------------- ODS

/** OpenFormula ("of:=SUM([.A1:.B2];[.C3])") -> Sheetly formula text without "=", or null. */
export function fromOpenFormula(src: string): string | null {
  let f = src.replace(/^(?:of|oooc|msoxl):/i, '');
  if (!f.startsWith('=')) return null;
  f = f.slice(1);
  let out = '';
  let braces = false;
  const sheetRef = (s: string): string => {
    s = s.replace(/^\$/, '');
    if (s.startsWith("'")) return s;
    return /^[A-Za-z_][\w.]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) ? s : "'" + s.replace(/'/g, "''") + "'";
  };
  const part = (p: string): { sheet: string | null; cell: string } => {
    // split at the last '.' that is not inside quotes
    let q = false;
    let dot = -1;
    for (let i = 0; i < p.length; i++) {
      if (p[i] === "'") q = !q;
      else if (p[i] === '.' && !q) dot = i;
    }
    if (dot < 0) return { sheet: null, cell: p };
    const sh = p.slice(0, dot);
    return { sheet: sh ? sheetRef(sh) : null, cell: p.slice(dot + 1) };
  };
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (ch === '"') {
      const j = f.indexOf('"', i + 1);
      let end = j;
      while (end >= 0 && f[end + 1] === '"') end = f.indexOf('"', end + 2);
      if (end < 0) return null;
      out += f.slice(i, end + 1);
      i = end;
    } else if (ch === '[') {
      let q = false;
      let j = i + 1;
      for (; j < f.length; j++) {
        if (f[j] === "'") q = !q;
        else if (f[j] === ']' && !q) break;
      }
      if (j >= f.length) return null;
      const inner = f.slice(i + 1, j);
      // split on ':' outside quotes
      const pieces: string[] = [];
      let qq = false;
      let st = 0;
      for (let k = 0; k < inner.length; k++) {
        if (inner[k] === "'") qq = !qq;
        else if (inner[k] === ':' && !qq) {
          pieces.push(inner.slice(st, k));
          st = k + 1;
        }
      }
      pieces.push(inner.slice(st));
      const ps = pieces.map(part);
      if (ps.some((p) => !p.cell || /#REF!/i.test(p.cell))) out += '#REF!';
      else {
        const first = ps[0];
        out += (first.sheet ? first.sheet + '!' : '') + first.cell;
        for (const p of ps.slice(1)) out += ':' + (p.sheet && p.sheet !== first.sheet ? p.sheet + '!' : '') + p.cell;
      }
      i = j;
    } else if (ch === '{' || ch === '}') {
      braces = ch === '{';
      out += ch;
    } else if (ch === '|' && braces) out += ';';
    else if (ch === ';') out += ',';
    else if (ch === '~') out += ',';
    else if (ch === '!') out += ' ';
    else out += ch;
  }
  out = out.replace(/\b(TRUE|FALSE)\(\)/gi, (_m, b: string) => b.toUpperCase());
  try {
    parseFormula(out);
  } catch {
    return null;
  }
  return out;
}

interface OdsStyle {
  parent?: string;
  data?: string;
  st: CellStyle;
}

const ODS_FORMAT_COLORS: Record<string, string> = { '#000000': '[Black]', '#0000ff': '[Blue]', '#00ffff': '[Cyan]', '#00ff00': '[Green]', '#ff00ff': '[Magenta]', '#ff0000': '[Red]', '#ffffff': '[White]', '#ffff00': '[Yellow]' };

/** A style with conditions: what applies to the other numbers stands in styles of their own. */
function odsDataFormat(n: XNode, all: Map<string, XNode>): string | undefined {
  const own = odsOneFormat(n);
  const maps = kids(n, 'map').flatMap((m) => {
    const target = all.get(m.attrs['style:apply-style-name'] ?? '');
    const when = /value\(\)\s*(<=|>=|!=|<|>|=)\s*(-?[\d.]+)/.exec(m.attrs['style:condition'] ?? '');
    const f = target && when ? odsOneFormat(target) : undefined;
    return f !== undefined && when ? [{ when: when[1] + when[2], f }] : [];
  });
  if (!maps.length || own === undefined) return own || maps[0]?.f;
  const of = (w: string) => maps.find((m) => m.when === w)?.f;
  const pos = of('>0') ?? of('>=0');
  const neg = of('<0');
  if (pos !== undefined && (maps.length === 1 || neg !== undefined) && maps.every((m) => /^(>|>=|<|=)0$/.test(m.when))) {
    if (maps.length === 1) return own === '-' + pos ? pos : `${pos};${own}`;
    if (n.tag === 'text-style') return `${pos};${neg};${of('=0') ?? pos};${own}`;
    return neg === '-' + pos && own === pos ? pos : `${pos};${neg};${own}`;
  }
  return maps.slice(0, 2).map((m) => `[${m.when.replace('!=', '<>')}]${m.f}`).join(';') + ';' + own;
}

function odsOneFormat(n: XNode): string | undefined {
  const color = ODS_FORMAT_COLORS[(child(n, 'text-properties')?.attrs['fo:color'] ?? '').toLowerCase()] ?? '';
  const f = odsFormatBody(n);
  return f === undefined ? undefined : color + f;
}

function odsFormatBody(n: XNode): string | undefined {
  const lit = (t: string) => (t === '' ? '' : /^[\s$\-+/():!^&'~{}<>=,.€£¥%]+$/.test(t) && !t.includes('%') ? t : '"' + t.replace(/"/g, '') + '"');
  const num = (x: XNode) => {
    // no number of decimals given: as many as it takes
    if (x.tag === 'number' && (x.attrs['number:decimal-places'] ?? x.attrs['decimal-places']) === undefined && x.attrs['number:grouping'] !== 'true' && !(parseInt(x.attrs['number:min-integer-digits'] ?? '1', 10) > 1)) return 'General';
    const dp = parseInt(x.attrs['number:decimal-places'] ?? x.attrs['decimal-places'] ?? '0', 10) || 0;
    const minInt = parseInt(x.attrs['number:min-integer-digits'] ?? x.attrs['min-integer-digits'] ?? '1', 10);
    const grouping = (x.attrs['number:grouping'] ?? x.attrs.grouping) === 'true';
    let int = minInt > 0 ? '0'.repeat(Math.min(minInt, 15)) : '#';
    if (grouping) int = '#,##' + (minInt > 0 ? '0' : '#');
    let s = int + (dp ? '.' + '0'.repeat(Math.min(dp, 30)) : '');
    const factor = Number(x.attrs['number:display-factor'] ?? 1);
    if (factor > 1) s += ','.repeat(Math.min(5, Math.round(Math.log10(factor) / 3)));
    if (x.tag === 'scientific-number') s += 'E+' + '0'.repeat(parseInt(x.attrs['number:min-exponent-digits'] ?? '2', 10) || 2);
    return s;
  };
  const tag = n.tag;
  let out = '';
  if (tag === 'number-style' || tag === 'percentage-style' || tag === 'currency-style') {
    for (const k of n.children) {
      if (k.tag === 'number' || k.tag === 'scientific-number') out += num(k);
      else if (k.tag === 'fraction') {
        const whole = k.attrs['number:min-integer-digits'];
        const size = (x: string) => '?'.repeat(Math.min(Math.max(parseInt(k.attrs[x] ?? '1', 10) || 1, 1), 3));
        out += (whole === undefined ? '' : parseInt(whole, 10) ? '0 ' : '# ') + size('number:min-numerator-digits') + '/' + (k.attrs['number:denominator-value'] ?? size('number:min-denominator-digits'));
      } else if (k.tag === 'fill-character') out += '*' + (k.text || ' ');
      else if (k.tag === 'text') out += tag === 'percentage-style' && k.text.includes('%') ? lit(k.text.replace('%', '')) + '%' : lit(k.text);
      else if (k.tag === 'currency-symbol') out += '"' + k.text.replace(/"/g, '') + '"';
    }
    if (tag === 'percentage-style' && !out.includes('%')) out += '%';
    return out; // empty: shows nothing
  }
  if (tag === 'date-style' || tag === 'time-style') {
    const long = (x: XNode) => (x.attrs['number:style'] ?? x.attrs.style) === 'long';
    let ampm = false;
    for (const k of n.children) if (k.tag === 'am-pm') ampm = true;
    for (const k of n.children) {
      switch (k.tag) {
        case 'year': out += long(k) ? 'yyyy' : 'yy'; break;
        case 'month': out += (k.attrs['number:textual'] ?? k.attrs.textual) === 'true' ? (long(k) ? 'mmmm' : 'mmm') : long(k) ? 'mm' : 'm'; break;
        case 'day': out += long(k) ? 'dd' : 'd'; break;
        case 'day-of-week': out += long(k) ? 'dddd' : 'ddd'; break;
        case 'hours': out += tag === 'time-style' && (n.attrs['number:truncate-on-overflow'] ?? n.attrs['truncate-on-overflow']) === 'false' ? '[h]' : long(k) ? 'hh' : 'h'; break;
        case 'minutes': out += long(k) ? 'mm' : 'm'; break;
        case 'seconds': {
          out += long(k) ? 'ss' : 's';
          const dp = parseInt(k.attrs['number:decimal-places'] ?? '0', 10) || 0;
          if (dp) out += '.' + '0'.repeat(Math.min(dp, 3));
          break;
        }
        case 'am-pm': out += 'AM/PM'; break;
        case 'text': out += lit(k.text); break;
      }
    }
    if (ampm && !out.includes('AM/PM')) out += ' AM/PM';
    return out || undefined;
  }
  if (tag === 'text-style') {
    for (const k of n.children) {
      if (k.tag === 'text-content') out += '@';
      else if (k.tag === 'text') out += lit(k.text);
      else if (k.tag === 'fill-character') out += '*' + (k.text || ' ');
    }
    return out || '@';
  }
  return undefined;
}

function odsCellStyle(n: XNode): CellStyle {
  const st: CellStyle = {};
  const a = (x: XNode | undefined, k: string) => x?.attrs[k];
  const tp = child(n, 'text-properties');
  const cp = child(n, 'table-cell-properties');
  const pp = child(n, 'paragraph-properties');
  if (tp) {
    const fw = a(tp, 'fo:font-weight');
    if (fw) st.bold = fw === 'bold' || parseInt(fw, 10) >= 600;
    const fsty = a(tp, 'fo:font-style');
    if (fsty) st.italic = fsty === 'italic' || fsty === 'oblique';
    const ul = a(tp, 'style:text-underline-style');
    if (ul) st.underline = ul !== 'none';
    const lt = a(tp, 'style:text-line-through-style');
    if (lt) st.strike = lt !== 'none';
    const col = cssColor(a(tp, 'fo:color'));
    if (col) st.color = col;
    const sz = a(tp, 'fo:font-size');
    if (sz && !sz.endsWith('%')) {
      const px = lengthPx(sz);
      if (px) st.size = Math.round(((px * 72) / 96) * 2) / 2;
    }
    const font = a(tp, 'style:font-name') ?? a(tp, 'fo:font-family');
    if (font) st.font = font.replace(/^['"]|['"]$/g, '');
  }
  if (cp) {
    const bg = a(cp, 'fo:background-color');
    if (bg && bg !== 'transparent') st.fill = cssColor(bg);
    if (a(cp, 'fo:wrap-option') === 'wrap') st.wrap = true;
    const va = a(cp, 'style:vertical-align');
    if (va === 'top') st.v = 'top';
    else if (va === 'middle') st.v = 'middle';
    else if (va === 'bottom') st.v = 'bottom';
    const all = cssBorder(a(cp, 'fo:border'));
    if (all) st.bl = st.br = st.bt = st.bb = all;
    for (const [k, name] of [['bl', 'left'], ['br', 'right'], ['bt', 'top'], ['bb', 'bottom']] as const) {
      const v = a(cp, 'fo:border-' + name);
      if (v !== undefined) {
        const b = cssBorder(v);
        if (b) st[k] = b;
        else delete st[k];
      }
    }
  }
  if (pp) {
    const ta = a(pp, 'fo:text-align');
    const map: Record<string, CellStyle['h']> = { start: 'left', left: 'left', center: 'center', end: 'right', right: 'right', justify: 'justify' };
    if (ta && map[ta]) st.h = map[ta];
    const ml = lengthPx(a(pp, 'fo:margin-left'));
    if (ml && ml > 1) st.indent = Math.min(15, Math.round(ml / 12));
  }
  return st;
}

/** content.xml with text:s / tab / line-break expanded and spans removed, so each text:p's text is in order. */
function flattenOdsText(xml: string): string {
  return xml
    .replace(/<text:s(?:\s+text:c="(\d+)")?\s*\/>/g, (_m, n?: string) => ' '.repeat(Math.min(1000, n ? parseInt(n, 10) : 1)))
    .replace(/<text:tab\s*\/>/g, '\t')
    .replace(/<text:line-break\s*\/>/g, '\n')
    .replace(/<\/?text:(?:span|a|sequence|date|time|page-number|sheet-name|title|bookmark[\w-]*)\b[^>]*?\/?>/g, '');
}

export function readOds(data: Uint8Array): Workbook {
  const arrays: { sheet: Sheet; rect: Rect }[] = [];
  let total = 0;
  const files = unzipSync(data, {
    filter: (f) => {
      if (f.originalSize > MAX_ENTRY_BYTES) throw new Error('The .ods file contains an entry that is too large to open safely.');
      total += f.originalSize;
      if (total > 2 * MAX_ENTRY_BYTES) throw new Error('The .ods file expands to too much data to open safely.');
      return f.name === 'content.xml' || f.name === 'styles.xml' || f.name === 'mimetype';
    },
  });
  if (!files['content.xml']) throw new Error('Not a valid .ods file (content.xml is missing).');
  const content = parseXml(flattenOdsText(strFromU8(files['content.xml'])));
  const stylesDoc = files['styles.xml'] ? parseXml(strFromU8(files['styles.xml'])) : null;
  const docRoot = content.children.find((x) => x.tag === 'document-content') ?? content;

  // styles: common styles (styles.xml) and automatic styles (content.xml)
  const dataStyles = new Map<string, XNode>();
  const cellStyles = new Map<string, OdsStyle>();
  const colWidth = new Map<string, number>();
  const rowHeight = new Map<string, number>();
  const hiddenSheets = new Set<string>();
  const tabColors = new Map<string, string>();
  let standard: CellStyle = {}; // what cells look like when nothing is set
  const collect = (container: XNode | undefined) => {
    for (const n of container?.children ?? []) {
      const name = n.attrs['style:name'];
      if (n.tag === 'default-style' && n.attrs['style:family'] === 'table-cell') standard = { ...odsCellStyle(n), ...standard };
      if (!name) continue;
      if (/-style$/.test(n.tag) && n.tag !== 'default-style') dataStyles.set(name, n);
      if (n.tag !== 'style') continue;
      const fam = n.attrs['style:family'];
      const tab = fam === 'table' ? cssColor(child(n, 'table-properties')?.attrs['table:tab-color']) : undefined;
      if (tab) tabColors.set(name, tab);
      if (fam === 'table' && child(n, 'table-properties')?.attrs['table:display'] === 'false') hiddenSheets.add(name);
      if (fam === 'table-cell') cellStyles.set(name, { parent: n.attrs['style:parent-style-name'], data: n.attrs['style:data-style-name'], st: odsCellStyle(n) });
      else if (fam === 'table-column') {
        const w = lengthPx(child(n, 'table-column-properties')?.attrs['style:column-width']);
        if (w) colWidth.set(name, Math.round(w));
      } else if (fam === 'table-row') {
        const p = child(n, 'table-row-properties');
        const h = lengthPx(p?.attrs['style:row-height']);
        if (h && p?.attrs['style:use-optimal-row-height'] === 'false') rowHeight.set(name, Math.round(h));
      }
    }
  };
  const stylesRoot = stylesDoc?.children.find((x) => x.tag === 'document-styles') ?? stylesDoc;
  collect(child(stylesRoot ?? { tag: '', attrs: {}, children: [], text: '' }, 'styles'));
  collect(child(stylesRoot ?? { tag: '', attrs: {}, children: [], text: '' }, 'automatic-styles'));
  collect(child(docRoot, 'automatic-styles'));

  standard = { ...standard, ...cellStyles.get('Default')?.st };
  const wb = new Workbook();
  const base = { name: standard.font ?? 'Calibri', size: standard.size ?? 11 };
  if (base.name !== 'Calibri' || base.size !== 11) wb.keep.font = base;
  const styleCache = new Map<string, number>();
  const styleId = (name: string | undefined): number | undefined => {
    if (!name) return undefined;
    const got = styleCache.get(name);
    if (got !== undefined) return got || undefined;
    // merge parent chain, nearest last
    const chain: OdsStyle[] = [];
    let cur: string | undefined = name;
    for (let k = 0; cur && k < 10; k++) {
      const s = cellStyles.get(cur);
      if (!s) break;
      chain.unshift(s);
      cur = s.parent;
    }
    let st: CellStyle = {};
    let data: string | undefined;
    for (const s of chain) {
      st = { ...st, ...s.st };
      if (s.data) data = s.data;
    }
    const dn = data && dataStyles.get(data);
    if (dn) {
      const fmt = odsDataFormat(dn, dataStyles);
      if (fmt && fmt !== 'General') st.fmt = fmt;
    }
    if (st.font === base.name) delete st.font;
    if (st.size === base.size) delete st.size;
    if (st.color === (standard.color ?? '#000000')) delete st.color;
    for (const k of ['bold', 'italic', 'underline', 'strike'] as const) if (!st[k]) delete st[k];
    const id = Object.keys(st).length ? wb.styleIndex(st) : 0;
    styleCache.set(name, id);
    return id || undefined;
  };

  const spreadsheet = child(child(docRoot, 'body') ?? docRoot, 'spreadsheet');
  const tableNodes: XNode[] = [];
  const findTables = (n: XNode | undefined) => {
    for (const k of n?.children ?? []) {
      if (k.tag === 'table') tableNodes.push(k);
      else if (k.tag === 'table-row-group' || k.tag === 'table-rows' || k.tag === 'table-header-rows') findTables(k);
    }
  };
  findTables(spreadsheet);
  if (!tableNodes.length) throw new Error('This .ods file has no sheets.');
  const fresh = { first: true };
  for (const tn of tableNodes) {
    const sheet = addSheetNamed(wb, tn.attrs['table:name'] ?? '', fresh);
    if (hiddenSheets.has(tn.attrs['table:style-name'] ?? '')) sheet.hidden = true;
    sheet.tabColor = tabColors.get(tn.attrs['table:style-name'] ?? '');
    // columns
    let c = 0;
    const colDefault: (string | undefined)[] = [];
    const walkCols = (n: XNode) => {
      for (const k of n.children) {
        if (k.tag === 'table-column') {
          const rep = Math.max(1, parseInt(k.attrs['table:number-columns-repeated'] ?? '1', 10) || 1);
          const w = colWidth.get(k.attrs['table:style-name'] ?? '');
          const hidden = k.attrs['table:visibility'] === 'collapse';
          for (let j = 0; j < rep && c < MAX_COLS; j++, c++) {
            if (hidden) sheet.cols.set(c, 0);
            else if (w && w !== 64 && rep < 1024) sheet.cols.set(c, w);
            if (rep < 1024) colDefault[c] = k.attrs['table:default-cell-style-name'];
          }
          if (c >= MAX_COLS) return;
        } else if (/^table-(header-)?columns$|^table-column-group$/.test(k.tag)) walkCols(k);
      }
    };
    walkCols(tn);
    // rows
    let r = 0;
    const rowList: XNode[] = [];
    const walkRows = (n: XNode) => {
      for (const k of n.children) {
        if (k.tag === 'table-row') rowList.push(k);
        else if (/^table-(header-)?rows$|^table-row-group$/.test(k.tag)) walkRows(k);
      }
    };
    walkRows(tn);
    for (const row of rowList) {
      if (r >= MAX_ROWS) break;
      const rep = Math.max(1, parseInt(row.attrs['table:number-rows-repeated'] ?? '1', 10) || 1);
      const hasContent = row.children.some((x) => x.tag === 'table-cell' && (x.attrs['office:value-type'] || x.attrs['table:formula'] || x.children.some((p) => p.tag === 'p')));
      const rh = rowHeight.get(row.attrs['table:style-name'] ?? '');
      const hidden = row.attrs['table:visibility'] === 'collapse' || row.attrs['table:visibility'] === 'filter';
      const times = hasContent ? Math.min(rep, 10000) : 1;
      for (let t = 0; t < times && r + t < MAX_ROWS; t++) {
        const rr = r + t;
        if (hidden && rep < 10000) sheet.rows.set(rr, 0);
        else if (rh && rep < 10000) sheet.rows.set(rr, rh);
        if (!hasContent && rep > 1) continue;
        let cc = 0;
        for (const cell of row.children) {
          if (cc >= MAX_COLS) break;
          if (cell.tag !== 'table-cell' && cell.tag !== 'covered-table-cell') continue;
          const crep = Math.max(1, parseInt(cell.attrs['table:number-columns-repeated'] ?? '1', 10) || 1);
          if (cell.tag === 'covered-table-cell') {
            cc += crep;
            continue;
          }
          const type = cell.attrs['office:value-type'];
          const formulaAttr = cell.attrs['table:formula'];
          const paras = cell.children.filter((p) => p.tag === 'p');
          const text = paras.map((p) => p.text).join('\n');
          let v: Value = null;
          switch (type) {
            case 'float':
            case 'percentage':
            case 'currency': {
              const n = parseFloat(cell.attrs['office:value'] ?? '');
              v = Number.isFinite(n) ? n : text || null;
              break;
            }
            case 'date': {
              const n = isoToSerial(cell.attrs['office:date-value'] ?? '');
              v = n ?? (text || null);
              break;
            }
            case 'time': {
              const n = durationToDays(cell.attrs['office:time-value'] ?? '');
              v = n ?? (text || null);
              break;
            }
            case 'boolean': {
              const b = cell.attrs['office:boolean-value'];
              v = b === 'true' || b === '1';
              break;
            }
            case 'string':
              v = cell.attrs['office:string-value'] ?? text;
              break;
            default:
              v = text || null;
          }
          if (typeof v === 'string' && (cell.attrs['calcext:value-type'] === 'error' || (formulaAttr && /^#[A-Z/0!?]+[!?A]?$/.test(v)))) v = errFromCode(v) ?? E.VALUE;
          if (v === '') v = null;
          let s = styleId(cell.attrs['table:style-name'] ?? colDefault[cc]);
          if (type === 'date' && typeof v === 'number' && !wb.styleOf(s).fmt) s = wb.patchStyle(s, { fmt: v % 1 ? 'm/d/yyyy h:mm' : 'm/d/yyyy' }) || undefined;
          if (type === 'time' && typeof v === 'number' && !wb.styleOf(s).fmt) s = wb.patchStyle(s, { fmt: 'h:mm:ss' }) || undefined;
          if (type === 'percentage' && typeof v === 'number' && !wb.styleOf(s).fmt) s = wb.patchStyle(s, { fmt: '0%' }) || undefined;
          const f = formulaAttr ? fromOpenFormula(formulaAttr) : null;
          const spanC = parseInt(cell.attrs['table:number-columns-spanned'] ?? '1', 10) || 1;
          const spanR = parseInt(cell.attrs['table:number-rows-spanned'] ?? '1', 10) || 1;
          const content = v !== null || f !== null;
          const fill = content || (s !== undefined && crep <= 256);
          if (fill) {
            for (let j = 0; j < Math.min(crep, content ? 1024 : 256) && cc + j < MAX_COLS; j++) {
              const cellObj: Cell = { v, s };
              if (f !== null) cellObj.f = f;
              rawCell(sheet, rr, cc + j, cellObj);
            }
          }
          const mr = parseInt(cell.attrs['table:number-matrix-rows-spanned'] ?? '1', 10) || 1;
          const mc = parseInt(cell.attrs['table:number-matrix-columns-spanned'] ?? '1', 10) || 1;
          if (f !== null && mr * mc > 1) arrays.push({ sheet, rect: { r1: rr, c1: cc, r2: Math.min(MAX_ROWS - 1, rr + mr - 1), c2: Math.min(MAX_COLS - 1, cc + mc - 1) } });
          if (spanC > 1 || spanR > 1) sheet.merges.push({ r1: rr, c1: cc, r2: Math.min(MAX_ROWS - 1, rr + spanR - 1), c2: Math.min(MAX_COLS - 1, cc + spanC - 1) });
          cc += crep;
        }
      }
      r += rep;
    }
  }
  for (const a of arrays) dropArrayValues(a.sheet, a.rect);
  if (wb.sheets.every((x) => x.hidden)) wb.sheets[0].hidden = false;
  for (const n of child(spreadsheet, 'named-expressions')?.children ?? []) {
    const name = n.attrs['table:name'] ?? '';
    const address = n.attrs['table:cell-range-address'];
    const refers = address ? fromOpenFormula(`of:=[${address}]`) : fromOpenFormula(n.attrs['table:expression'] ?? '');
    if (refers && isValidDefinedName(name)) wb.setName(name, refers);
  }
  return finish(wb);
}

// ---------------------------------------------------------------- XLS (BIFF8)

/** Read one stream out of an OLE2 compound file. */
export function cfbStream(file: Uint8Array, names: string[]): Uint8Array | null {
  if (file.length < 512 || file[0] !== 0xd0 || file[1] !== 0xcf || file[2] !== 0x11 || file[3] !== 0xe0) throw new Error('Not an Excel 97-2003 (.xls) file.');
  const dv = new DataView(file.buffer, file.byteOffset, file.byteLength);
  const secSize = 1 << dv.getUint16(0x1e, true);
  const miniSize = 1 << dv.getUint16(0x20, true);
  if (secSize !== 512 && secSize !== 4096) throw new Error('The .xls file is damaged (bad sector size).');
  const nFat = dv.getUint32(0x2c, true);
  const dirStart = dv.getUint32(0x30, true);
  const miniCutoff = dv.getUint32(0x38, true);
  const miniFatStart = dv.getUint32(0x3c, true);
  const off = (s: number) => (s + 1) * secSize;
  const u32 = (o: number) => (o + 4 <= file.length ? dv.getUint32(o, true) : 0xfffffffe);
  const fatSectors: number[] = [];
  for (let k = 0; k < Math.min(nFat, 109); k++) fatSectors.push(u32(0x4c + k * 4));
  let dif = dv.getUint32(0x44, true);
  for (let guard = 0; fatSectors.length < nFat && dif < 0xfffffffa && guard < 100000; guard++) {
    const per = secSize / 4 - 1;
    for (let k = 0; k < per && fatSectors.length < nFat; k++) fatSectors.push(u32(off(dif) + k * 4));
    dif = u32(off(dif) + per * 4);
  }
  const fat: number[] = [];
  for (const s of fatSectors) for (let k = 0; k < secSize / 4; k++) fat.push(u32(off(s) + k * 4));
  const chain = (start: number, table: number[]): number[] => {
    const out: number[] = [];
    const seen = new Set<number>();
    for (let s = start; s < 0xfffffffa && !seen.has(s) && s < table.length; s = table[s]) {
      seen.add(s);
      out.push(s);
    }
    return out;
  };
  const readChain = (start: number, size: number): Uint8Array => {
    const out = new Uint8Array(size);
    let at = 0;
    for (const s of chain(start, fat)) {
      if (at >= size) break;
      const n = Math.min(secSize, size - at, Math.max(0, file.length - off(s)));
      out.set(file.subarray(off(s), off(s) + n), at);
      at += secSize;
    }
    return out;
  };
  const dirSecs = chain(dirStart, fat);
  const dir = readChain(dirStart, dirSecs.length * secSize);
  const ddv = new DataView(dir.buffer);
  const entries: { name: string; type: number; start: number; size: number }[] = [];
  for (let o = 0; o + 128 <= dir.length; o += 128) {
    const nl = ddv.getUint16(o + 0x40, true);
    let name = '';
    for (let k = 0; k < Math.max(0, nl / 2 - 1) && k < 32; k++) name += String.fromCharCode(ddv.getUint16(o + k * 2, true));
    entries.push({ name, type: dir[o + 0x42], start: ddv.getUint32(o + 0x74, true), size: ddv.getUint32(o + 0x78, true) });
  }
  const root = entries.find((e) => e.type === 5);
  const want = entries.find((e) => e.type === 2 && names.some((n) => n.toLowerCase() === e.name.toLowerCase()));
  if (!want) return null;
  if (want.size > 512 * 1024 * 1024) throw new Error('The .xls file is too large to open.');
  if (want.size >= miniCutoff || !root) return readChain(want.start, want.size);
  // small stream: lives in the mini stream
  const miniStream = readChain(root.start, root.size);
  const miniFat: number[] = [];
  for (const s of chain(miniFatStart, fat)) for (let k = 0; k < secSize / 4; k++) miniFat.push(u32(off(s) + k * 4));
  const out = new Uint8Array(want.size);
  let at = 0;
  for (const s of chain(want.start, miniFat)) {
    if (at >= want.size) break;
    out.set(miniStream.subarray(s * miniSize, s * miniSize + Math.min(miniSize, want.size - at)), at);
    at += miniSize;
  }
  return out;
}

interface Rec {
  type: number;
  data: Uint8Array;
}

function biffRecords(stream: Uint8Array, start: number): Rec[] {
  const out: Rec[] = [];
  let p = start;
  let depth = 0;
  while (p + 4 <= stream.length) {
    const type = stream[p] | (stream[p + 1] << 8);
    const len = stream[p + 2] | (stream[p + 3] << 8);
    const data = stream.subarray(p + 4, p + 4 + len);
    p += 4 + len;
    out.push({ type, data });
    if (type === 0x0809) depth++;
    else if (type === 0x000a && --depth <= 0) break;
  }
  return out;
}

const u16 = (d: Uint8Array, o: number) => d[o] | (d[o + 1] << 8);
const u32 = (d: Uint8Array, o: number) => (d[o] | (d[o + 1] << 8) | (d[o + 2] << 16) | (d[o + 3] << 24)) >>> 0;
const f64 = (d: Uint8Array, o: number) => new DataView(d.buffer, d.byteOffset + o, 8).getFloat64(0, true);

function chars(d: Uint8Array, o: number, n: number, high: boolean): string {
  let s = '';
  if (high) for (let k = 0; k < n && o + k * 2 + 1 < d.length; k++) s += String.fromCharCode(u16(d, o + k * 2));
  else for (let k = 0; k < n && o + k < d.length; k++) s += String.fromCharCode(d[o + k]);
  return s;
}

/** XLUnicodeString (16-bit length) at o. */
function xlString(d: Uint8Array, o: number): string {
  const n = u16(d, o);
  const flags = d[o + 2];
  let p = o + 3;
  if (flags & 0x08) p += 2;
  if (flags & 0x04) p += 4;
  return chars(d, p, n, !!(flags & 1));
}

function rk(v: number): number {
  let n: number;
  if (v & 2) n = (v | 0) >> 2;
  else {
    const dv = new DataView(new ArrayBuffer(8));
    dv.setUint32(4, v & 0xfffffffc, true);
    dv.setUint32(0, 0, true);
    n = dv.getFloat64(0, true);
  }
  return v & 1 ? n / 100 : n;
}

/** Shared string table, which may run on into CONTINUE records (each restarts the character flags). */
function readSstRecords(parts: Uint8Array[]): string[] {
  const out: string[] = [];
  if (!parts.length || parts[0].length < 8) return out;
  const unique = u32(parts[0], 4);
  let pi = 0;
  let buf = parts[0];
  let p = 8;
  const next = () => {
    pi++;
    buf = parts[pi];
    p = 0;
    return !!buf;
  };
  const ensure = (n: number) => {
    while (p + n > buf.length) {
      if (p < buf.length) return false; // value split across records: rare, give up on this string
      if (!next()) return false;
    }
    return true;
  };
  const skip = (n: number) => {
    while (n > 0 && buf) {
      const take = Math.min(n, buf.length - p);
      p += take;
      n -= take;
      if (n > 0 && !next()) return;
    }
  };
  for (let k = 0; k < unique && k < 5_000_000; k++) {
    if (!ensure(3)) break;
    const n = u16(buf, p);
    let flags = buf[p + 2];
    p += 3;
    let runs = 0;
    let ext = 0;
    if (flags & 0x08) {
      if (!ensure(2)) break;
      runs = u16(buf, p);
      p += 2;
    }
    if (flags & 0x04) {
      if (!ensure(4)) break;
      ext = u32(buf, p);
      p += 4;
    }
    let s = '';
    while (s.length < n) {
      if (p >= buf.length) {
        if (!next()) break;
        flags = buf[p++];
      }
      const high = !!(flags & 1);
      const avail = Math.floor((buf.length - p) / (high ? 2 : 1));
      const take = Math.min(n - s.length, avail);
      s += chars(buf, p, take, high);
      p += take * (high ? 2 : 1);
    }
    out.push(s);
    skip(runs * 4 + ext);
    if (!buf) break;
  }
  return out;
}

const XLS_BORDER: Record<number, Border['style']> = { 1: 'thin', 2: 'medium', 3: 'dashed', 4: 'dotted', 5: 'thick', 6: 'double', 7: 'hair', 8: 'dashed', 9: 'dashed', 10: 'dashed', 11: 'dotted', 12: 'dotted', 13: 'dashed' };

export function readXls(file: Uint8Array): Workbook {
  const stream = cfbStream(file, ['Workbook']);
  if (!stream) {
    if (cfbStream(file, ['Book'])) throw new Error('This is an Excel 5.0/95 file. Sheetly opens Excel 97-2003 and newer files; save it in a newer format first.');
    throw new Error('This file has no Excel workbook inside.');
  }
  const globals = biffRecords(stream, 0);
  if (!globals.length || globals[0].type !== 0x0809) throw new Error('The .xls file is damaged.');
  if (u16(globals[0].data, 0) !== 0x0600) throw new Error('This .xls file was saved by Excel 95 or older. Sheetly opens Excel 97-2003 and newer files.');

  const palette = INDEXED.map((c) => '#' + c.toLowerCase());
  const fonts: { size: number; bold: boolean; italic: boolean; underline: boolean; strike: boolean; color: number; name: string }[] = [];
  const formats = new Map<number, string>();
  const xfs: Uint8Array[] = [];
  const sheets: { pos: number; name: string; type: number; hidden: boolean }[] = [];
  let date1904 = false;
  const sstParts: Uint8Array[] = [];
  let inSst = false;
  for (const r of globals) {
    const d = r.data;
    if (r.type !== 0x003c) inSst = false;
    switch (r.type) {
      case 0x002f:
        throw new Error('This .xls file is password protected. Remove the password in Excel first.');
      case 0x0022:
        date1904 = u16(d, 0) === 1;
        break;
      case 0x0031: {
        const n = d[14];
        fonts.push({ size: u16(d, 0) / 20, italic: !!(u16(d, 2) & 0x02), strike: !!(u16(d, 2) & 0x08), color: u16(d, 4), bold: u16(d, 6) >= 600, underline: d[10] !== 0, name: chars(d, 16, n, !!(d[15] & 1)) });
        break;
      }
      case 0x041e:
        formats.set(u16(d, 0), xlString(d, 2));
        break;
      case 0x00e0:
        xfs.push(d);
        break;
      case 0x0092: {
        const n = u16(d, 0);
        for (let k = 0; k < n && k < 56; k++) palette[8 + k] = '#' + [d[2 + k * 4], d[3 + k * 4], d[4 + k * 4]].map((x) => x.toString(16).padStart(2, '0')).join('');
        break;
      }
      case 0x0085:
        sheets.push({ pos: u32(d, 0), type: d[5], name: chars(d, 8, d[6], !!(d[7] & 1)), hidden: !!(d[4] & 3) });
        break;
      case 0x00fc:
        sstParts.push(d);
        inSst = true;
        break;
      case 0x003c:
        if (inSst) sstParts.push(d);
        break;
    }
  }
  const sst = readSstRecords(sstParts);
  const color = (i: number): string | undefined => (i < 64 ? palette[i] : undefined);

  const wb = new Workbook();
  // cells without a format use XF 15
  const plain = fonts[xfs[15] && xfs[15].length > 1 ? (u16(xfs[15], 0) >= 4 ? u16(xfs[15], 0) - 1 : u16(xfs[15], 0)) : 0] ?? fonts[0];
  if (plain?.name && plain.size && (plain.name !== 'Calibri' || plain.size !== 11)) wb.keep.font = { name: plain.name, size: plain.size };
  const xfCache = new Map<number, number>();
  const xfIsDate: boolean[] = [];
  const styleOfXf = (ix: number): number | undefined => {
    const got = xfCache.get(ix);
    if (got !== undefined) return got || undefined;
    const d = xfs[ix];
    if (!d || d.length < 20) {
      xfCache.set(ix, 0);
      return undefined;
    }
    const st: CellStyle = {};
    const fi = u16(d, 0);
    const font = fonts[fi >= 4 ? fi - 1 : fi];
    if (font) {
      if (font.name && font.name !== wb.baseFont.name) st.font = font.name;
      if (font.size && font.size !== wb.baseFont.size) st.size = font.size;
      if (font.bold) st.bold = true;
      if (font.italic) st.italic = true;
      if (font.underline) st.underline = true;
      if (font.strike) st.strike = true;
      const c = color(font.color);
      if (c && c !== '#000000') st.color = c;
    }
    const ifmt = u16(d, 2);
    const fmt = formats.get(ifmt) ?? BUILTIN_FORMATS[ifmt];
    if (fmt && fmt !== 'General') st.fmt = fmt;
    xfIsDate[ix] = !!fmt && isDateFormat(fmt);
    const al = d[6];
    const h = ({ 1: 'left', 2: 'center', 3: 'right', 4: 'left', 5: 'justify', 6: 'center', 7: 'justify' } as Record<number, CellStyle['h']>)[al & 7];
    if (h) st.h = h;
    if (al & 0x08) st.wrap = true;
    const v = ({ 0: 'top', 1: 'middle', 3: 'top', 4: 'middle' } as Record<number, CellStyle['v']>)[(al >> 4) & 7];
    if (v) st.v = v;
    const ind = d[8] & 0x0f;
    if (ind) st.indent = ind;
    const b1 = u32(d, 10);
    const b2 = u32(d, 14);
    const side = (dg: number, icv: number): Border | undefined => (dg ? { style: XLS_BORDER[dg] ?? 'thin', color: color(icv) ?? '#000000' } : undefined);
    const bl = side(b1 & 15, (b1 >>> 16) & 0x7f);
    const br = side((b1 >>> 4) & 15, (b1 >>> 23) & 0x7f);
    const bt = side((b1 >>> 8) & 15, b2 & 0x7f);
    const bb = side((b1 >>> 12) & 15, (b2 >>> 7) & 0x7f);
    if (bl) st.bl = bl;
    if (br) st.br = br;
    if (bt) st.bt = bt;
    if (bb) st.bb = bb;
    const fls = (b2 >>> 26) & 0x3f;
    if (fls) {
      const fill = color(u16(d, 18) & 0x7f);
      if (fill) st.fill = fill;
    }
    const id = Object.keys(st).length ? wb.styleIndex(st) : 0;
    xfCache.set(ix, id);
    return id || undefined;
  };

  const fresh = { first: true };
  const worksheets = sheets.filter((s) => s.type === 0);
  for (const info of worksheets) {
    const sheet = addSheetNamed(wb, info.name, fresh);
    if (info.hidden && worksheets.some((x) => !x.hidden)) sheet.hidden = true;
    if (info.pos >= stream.length) continue;
    const recs = biffRecords(stream, info.pos);
    let pendingString: { r: number; c: number; s: number | undefined } | null = null;
    let frozen = false;
    let depth = 0;
    const put = (r: number, c: number, ix: number, v: Value) => {
      let s = styleOfXf(ix);
      if (date1904 && typeof v === 'number' && xfIsDate[ix]) v += DATE1904_OFFSET;
      if (v === null && !s) return;
      rawCell(sheet, r, c, { v, s });
    };
    for (const rec of recs) {
      const d = rec.data;
      if (rec.type === 0x0809) {
        depth++;
        continue;
      }
      if (rec.type === 0x000a) {
        depth--;
        continue;
      }
      if (depth > 1) continue; // embedded chart substream
      switch (rec.type) {
        case 0x00fd:
          put(u16(d, 0), u16(d, 2), u16(d, 4), sst[u32(d, 6)] ?? '');
          break;
        case 0x0203:
          put(u16(d, 0), u16(d, 2), u16(d, 4), f64(d, 6));
          break;
        case 0x027e:
          put(u16(d, 0), u16(d, 2), u16(d, 4), rk(u32(d, 6)));
          break;
        case 0x00bd: {
          const r = u16(d, 0);
          const c1 = u16(d, 2);
          const n = (d.length - 6) / 6;
          for (let k = 0; k < n; k++) put(r, c1 + k, u16(d, 4 + k * 6), rk(u32(d, 6 + k * 6)));
          break;
        }
        case 0x0205: {
          const val = d[6];
          put(u16(d, 0), u16(d, 2), u16(d, 4), d[7] ? errFromCode(({ 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0f: '#VALUE!', 0x17: '#REF!', 0x1d: '#NAME?', 0x24: '#NUM!', 0x2a: '#N/A' } as Record<number, string>)[val] ?? '#VALUE!') ?? E.VALUE : !!val);
          break;
        }
        case 0x0204:
        case 0x00d6:
          put(u16(d, 0), u16(d, 2), u16(d, 4), xlString(d, 6));
          break;
        case 0x0201:
          put(u16(d, 0), u16(d, 2), u16(d, 4), null);
          break;
        case 0x00be: {
          const r = u16(d, 0);
          const c1 = u16(d, 2);
          const n = (d.length - 6) / 2;
          for (let k = 0; k < n; k++) put(r, c1 + k, u16(d, 4 + k * 2), null);
          break;
        }
        case 0x0006: {
          const r = u16(d, 0);
          const c = u16(d, 2);
          const ix = u16(d, 4);
          if (d[12] === 0xff && d[13] === 0xff) {
            const kind = d[6];
            if (kind === 0) pendingString = { r, c, s: ix };
            else if (kind === 1) put(r, c, ix, !!d[8]);
            else if (kind === 2) put(r, c, ix, errFromCode(({ 0x00: '#NULL!', 0x07: '#DIV/0!', 0x0f: '#VALUE!', 0x17: '#REF!', 0x1d: '#NAME?', 0x24: '#NUM!', 0x2a: '#N/A' } as Record<number, string>)[d[8]] ?? '#VALUE!') ?? E.VALUE);
            else put(r, c, ix, '');
          } else put(r, c, ix, f64(d, 6));
          break;
        }
        case 0x0207:
          if (pendingString) {
            put(pendingString.r, pendingString.c, pendingString.s ?? 0, xlString(d, 0));
            pendingString = null;
          }
          break;
        case 0x0208: {
          const r = u16(d, 0);
          const tw = u16(d, 6) & 0x7fff;
          const flags = u32(d, 12);
          if (r < MAX_ROWS) {
            if (flags & 0x20) sheet.rows.set(r, 0);
            else if (flags & 0x40) sheet.rows.set(r, Math.round(tw / 15));
          }
          break;
        }
        case 0x007d: {
          const c1 = u16(d, 0);
          const c2 = Math.min(u16(d, 2), 255);
          const w = u16(d, 4);
          const hidden = !!(u16(d, 8) & 1);
          if (c2 - c1 < 255)
            for (let c = c1; c <= c2; c++) {
              const px = Math.round((w / 256) * 7 + 5);
              if (hidden) sheet.cols.set(c, 0);
              else if (px !== 64) sheet.cols.set(c, px);
            }
          break;
        }
        case 0x00e5: {
          const n = u16(d, 0);
          for (let k = 0; k < n; k++) {
            const o = 2 + k * 8;
            if (o + 8 > d.length) break;
            const m: Rect = { r1: u16(d, o), r2: u16(d, o + 2), c1: u16(d, o + 4), c2: u16(d, o + 6) };
            if (m.r2 >= m.r1 && m.c2 >= m.c1 && (m.r1 !== m.r2 || m.c1 !== m.c2)) sheet.merges.push(m);
          }
          break;
        }
        case 0x023e: {
          const g = u16(d, 0);
          sheet.showGrid = !!(g & 0x02);
          frozen = !!(g & 0x08);
          break;
        }
        case 0x0041:
          if (frozen) {
            sheet.freezeCols = Math.min(u16(d, 0), 100);
            sheet.freezeRows = Math.min(u16(d, 2), 1000);
          }
          break;
      }
    }
  }
  if (!worksheets.length) wb.sheets[0].name = 'Sheet1';
  return finish(wb);
}

