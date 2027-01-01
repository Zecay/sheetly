// .xlsx reader and writer (values, formulas, basic formatting, widths, merges, names, simple conditional formats).
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { MAX_COLS, MAX_ROWS, Rect, a1, cellKey, colIndex, colName, keyCol, keyRow, parseCell, parseRect, rectText } from './addr';
import { BUILTIN_FORMATS, isDateFormat } from './numfmt';
import { Border, CFPoint, CFRule, Cell, CellComment, CellStyle, DataValidation, Hyperlink, Sheet, Workbook, cleanSheetName, clipText, isValidDefinedName } from './model';
import { dropArrayValues, normalizeSheetNames } from './ops';
import { FUNCS, arrayish, needsArray } from './eval';
import { XNode, child, esc, escText, kids, parseXml } from './xml';
import { chartXml, drawingParts, readSheetCharts } from './xlsxchart';
import { chartRaw, fileSRefs, toXml } from './keep';
import { colsXml, filterXml, outlineAttrs, pageXml, protectionXml, readSheetKeep, readWorkbookKeep, rowAttrs, tableHeaders, tableXml, totalConstant, usedMedia } from './xlsxkeep';
import { E, FErr, Value, errFromCode, ymdToSerial } from './values';
import { Node, Token, parseFormula, shiftFormula, tokenize } from './parser';

// Excel's limits
const MAX_CELL_TEXT = 32767;
const MAX_ROW_POINTS = 409.5;
const MAX_COL_WIDTH = 255;
const MAX_HYPERLINKS = 65530;
const DATE1904_OFFSET = 1462;
const XLSX_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']);
const DV_ATTRS = ['type', 'errorStyle', 'imeMode', 'operator', 'allowBlank', 'showDropDown', 'showInputMessage', 'showErrorMessage', 'errorTitle', 'error', 'promptTitle', 'prompt'];

/** A formula that reads another workbook: [1]Sheet1!A1. */
export const readsOtherBook = (f: string): boolean => /\[\d+\]/.test(f);

/** Keep the first of any overlapping merges and drop single-cell ones: Excel repairs a file containing either. */
function cleanMerges(list: Rect[]): Rect[] {
  const order = list.map((m, i) => ({ m, i })).sort((a, b) => a.m.r1 - b.m.r1 || a.i - b.i);
  const dropped = new Set<number>();
  let active: Rect[] = [];
  for (const { m, i } of order) {
    if (m.r1 === m.r2 && m.c1 === m.c2) {
      dropped.add(i);
      continue;
    }
    active = active.filter((a) => a.r2 >= m.r1);
    if (active.some((a) => a.c1 <= m.c2 && a.c2 >= m.c1)) dropped.add(i);
    else active.push(m);
  }
  return dropped.size ? list.filter((_, i) => !dropped.has(i)) : list;
}

/** True for formats that show a calendar date (time-only and elapsed formats are not shifted for 1904). */
function hasDatePart(fmt: string): boolean {
  if (!isDateFormat(fmt) || /\[(h+|m+|s+)\]/i.test(fmt)) return false;
  const bare = fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]|AM\/PM|A\/P/gi, '').toLowerCase();
  return /[yd]/.test(bare) || (bare.includes('m') && !/[hs]/.test(bare));
}

/** Parse the ISO 8601 value of a t="d" cell into a 1900-system serial. */
function parseIsoDate(s: string): { serial: number; time: boolean } | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?(?:Z|[+-]\d{2}:?\d{2})?$/.exec(s.trim());
  if (!m) return null;
  const [y, mo, d] = [+m[1], +m[2], +m[3]];
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  const serial = ymdToSerial(y, mo, d);
  if (serial < 1) return null;
  const [h, mi, sec] = [+(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0)];
  if (h > 23 || mi > 59 || sec >= 60) return null;
  return { serial: serial + (h * 3600 + mi * 60 + sec) / 86400, time: m[4] !== undefined };
}

/** Resolve a relationship target against the part that owns it. */
function resolvePart(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.') parts.push(seg);
  }
  return parts.join('/');
}

// ---------------- colours ----------------

const THEME_DEFAULT = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
/** Icon sets that Excel 2007+ files store without extensions (all of them draw in Sheetly). */
export const ICON_SETS = new Set(['3Arrows', '3ArrowsGray', '3Flags', '3TrafficLights1', '3TrafficLights2', '3Signs', '3Symbols', '3Symbols2', '4Arrows', '4ArrowsGray', '4RedToBlack', '4Rating', '4TrafficLights', '5Arrows', '5ArrowsGray', '5Rating', '5Quarters']);

export const INDEXED = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

/** Lighter or darker, the way Excel does it: on the brightness, with Windows' whole-number color math (0 to 240). */
function tint(hex: string, t: number): string {
  const c = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const int = Math.floor;
  const max = Math.max(...c);
  const min = Math.min(...c);
  const sum = max + min;
  const d = max - min;
  let L = int((sum * 240 + 255) / 510);
  let H = 160;
  let S = 0;
  if (d) {
    S = L <= 120 ? int((d * 240 + int(sum / 2)) / sum) : int((d * 240 + int((510 - sum) / 2)) / (510 - sum));
    const [r, g, b] = c.map((v) => int(((max - v) * 40 + int(d / 2)) / d));
    H = c[0] === max ? b - g : c[1] === max ? 80 + r - b : 160 + g - r;
    H = (H + 240) % 240;
  }
  L = int((t < 0 ? L * (1 + t) : L * (1 - t) + 240 * t) + 1e-6);
  const hi = L <= 120 ? int((L * (240 + S) + 120) / 240) : L + S - int((L * S + 120) / 240);
  const lo = 2 * L - hi;
  const part = (h: number) => {
    h = (h + 240) % 240;
    const v = h < 40 ? lo + int(((hi - lo) * h + 20) / 40) : h < 120 ? hi : h < 160 ? lo + int(((hi - lo) * (160 - h) + 20) / 40) : lo;
    return Math.max(0, Math.min(255, int((v * 255 + 120) / 240)));
  };
  return [part(H + 80), part(H), part(H - 80)].map((v) => v.toString(16).padStart(2, '0')).join('');
}

function readColor(n: XNode | undefined, theme: string[]): string | undefined {
  if (!n) return undefined;
  const a = n.attrs;
  let hex: string | undefined;
  if (a.rgb) hex = a.rgb.length === 8 ? a.rgb.slice(2) : a.rgb;
  else if (a.theme !== undefined) hex = theme[parseInt(a.theme, 10)] ?? THEME_DEFAULT[parseInt(a.theme, 10)];
  else if (a.indexed !== undefined) hex = INDEXED[parseInt(a.indexed, 10)];
  else if (a.auto) return undefined;
  if (!hex) return undefined;
  if (a.tint) hex = tint(hex, parseFloat(a.tint));
  return '#' + hex.toLowerCase();
}

// ---------------- reading ----------------

function textOf(si: XNode): string {
  // <si><t>..</t></si> or rich text <r><t>..</t></r>
  let s = '';
  for (const c of si.children) {
    if (c.tag === 't') s += c.text;
    else if (c.tag === 'r') s += kids(c, 't').map((t) => t.text).join('');
  }
  return s;
}

const BORDER_MAP: Record<string, Border['style']> = {
  thin: 'thin', medium: 'medium', thick: 'thick', dashed: 'dashed', dotted: 'dotted', double: 'double', hair: 'hair',
  mediumDashed: 'dashed', dashDot: 'dashed', mediumDashDot: 'dashed', dashDotDot: 'dashed', mediumDashDotDot: 'dashed', slantDashDot: 'dashed',
};

function parseFont(f: XNode, theme: string[], base = { name: 'Calibri', size: 11 }): CellStyle {
  const st: CellStyle = {};
  const name = child(f, 'name')?.attrs.val;
  if (name && name !== base.name) st.font = name;
  const sz = child(f, 'sz')?.attrs.val;
  if (sz && parseFloat(sz) !== base.size) st.size = parseFloat(sz);
  const b = child(f, 'b');
  if (b && b.attrs.val !== '0' && b.attrs.val !== 'false') st.bold = true;
  const i = child(f, 'i');
  if (i && i.attrs.val !== '0' && i.attrs.val !== 'false') st.italic = true;
  const u = child(f, 'u');
  if (u && u.attrs.val !== 'none') st.underline = true;
  const s = child(f, 'strike');
  if (s && s.attrs.val !== '0' && s.attrs.val !== 'false') st.strike = true;
  const col = readColor(child(f, 'color'), theme);
  if (col && col !== '#000000') st.color = col;
  const more = f.children.filter((x) => (x.tag === 'u' && x.attrs.val && x.attrs.val !== 'single' && x.attrs.val !== 'none') || (x.tag === 'vertAlign' && x.attrs.val !== 'baseline'));
  if (more.length) st.fontMore = more.map((x) => toXml(x)).join('');
  return st;
}

function parseBorderSide(n: XNode | undefined, theme: string[]): Border | undefined {
  if (!n || !n.attrs.style) return undefined;
  const style = BORDER_MAP[n.attrs.style];
  if (!style) return undefined;
  return { style, color: readColor(child(n, 'color'), theme) ?? '#000000', ...(style !== n.attrs.style ? { as: n.attrs.style } : {}) };
}

interface Legacy {
  cell: Cell;
  r: number;
  c: number;
}

/** The parts of a text with mixed formatting, or undefined when it has only one look. */
function richOf(si: XNode): string | undefined {
  const runs = kids(si, 'r');
  return runs.some((r) => child(r, 'rPr')) ? runs.map((r) => toXml(r)).join('') : undefined;
}

export interface XlsxResult {
  wb: Workbook;
}

const MAX_ENTRY_BYTES = 100 * 1024 * 1024;
const MAX_TOTAL_BYTES = 200 * 1024 * 1024;

/** <b/> and <b val="1"/> are on, <b val="0"/> is off. */
const isOn = (n: XNode | undefined): boolean => !!n && n.attrs.val !== '0' && n.attrs.val !== 'false';

export function readXlsx(data: Uint8Array): Workbook {
  let totalSize = 0;
  const files = unzipSync(data, {
    filter: (f) => {
      if (f.originalSize > MAX_ENTRY_BYTES) throw new Error('The .xlsx file contains an entry that is too large to open safely.');
      totalSize += f.originalSize;
      if (totalSize > MAX_TOTAL_BYTES) throw new Error('The .xlsx file expands to too much data to open safely.');
      return true;
    },
  });
  const get = (name: string): string | undefined => {
    const f = files[name] ?? files[name.replace(/^\//, '')];
    return f ? strFromU8(f) : undefined;
  };
  const wbXml = get('xl/workbook.xml');
  if (!wbXml) throw new Error('Not a valid .xlsx file (xl/workbook.xml is missing).');
  const wbNode = parseXml(wbXml);
  const relXml = get('xl/_rels/workbook.xml.rels');
  const relNodes = relXml ? kids(parseXml(relXml), 'Relationship') : [];
  const rels = new Map(relNodes.map((r) => [r.attrs.Id, r.attrs.Target]));
  const relTypes = new Map(relNodes.map((r) => [r.attrs.Id, r.attrs.Type ?? '']));

  // theme colours
  let theme = THEME_DEFAULT.slice();
  const themeXml = get('xl/theme/theme1.xml');
  if (themeXml) {
    const scheme = child(child(parseXml(themeXml), 'themeElements'), 'clrScheme');
    if (scheme) {
      const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
      theme = order.map((k, i) => {
        const n = child(scheme, k);
        const c = n?.children[0];
        const v = c?.attrs.lastClr ?? c?.attrs.val;
        return v && /^[0-9A-Fa-f]{6}$/.test(v) ? v : THEME_DEFAULT[i];
      });
    }
  }

  // shared strings
  const sst: string[] = [];
  const sstXml = get('xl/sharedStrings.xml');
  (sst as any).missing = !sstXml;
  const rich: (string | undefined)[] = [];
  if (sstXml)
    for (const si of kids(parseXml(sstXml), 'si')) {
      rich.push(richOf(si));
      sst.push(textOf(si));
    }

  const wb = new Workbook();
  wb.sheets = [];
  readWorkbookKeep(wb, wbNode, relNodes, files, get, resolvePart);

  // styles
  const xfStyle: number[] = [];
  const xfIsDate: boolean[] = [];
  const dxfs: { color?: string; fill?: string; bold?: boolean; italic?: boolean }[] = [];
  const stylesXml = get('xl/styles.xml');
  if (stylesXml) {
    const sn = parseXml(stylesXml);
    const numFmts = new Map<number, string>();
    for (const nf of kids(child(sn, 'numFmts'), 'numFmt')) numFmts.set(parseInt(nf.attrs.numFmtId, 10), nf.attrs.formatCode);
    const fontNodes = kids(child(sn, 'fonts'), 'font');
    const first = fontNodes[parseInt(kids(child(sn, 'cellXfs'), 'xf')[0]?.attrs.fontId ?? '0', 10)];
    const base = { name: (first && child(first, 'name')?.attrs.val) || 'Calibri', size: parseFloat((first && child(first, 'sz')?.attrs.val) ?? '') || 11 };
    if (base.name !== 'Calibri' || base.size !== 11) wb.keep.font = base;
    const fonts = fontNodes.map((f) => parseFont(f, theme, base));
    const patterns = kids(child(sn, 'fills'), 'fill').map((f, i) => {
      const pf = child(f, 'patternFill');
      return i > 1 && (pf ? !['solid', 'none', undefined].includes(pf.attrs.patternType) : f.children.length) ? toXml(f) : undefined;
    });
    const fills = kids(child(sn, 'fills'), 'fill').map((f) => {
      const pf = child(f, 'patternFill');
      if (!pf || pf.attrs.patternType !== 'solid') return undefined;
      return readColor(child(pf, 'fgColor'), theme);
    });
    const borders = kids(child(sn, 'borders'), 'border').map((b) => ({
      bl: parseBorderSide(child(b, 'left'), theme) ?? parseBorderSide(child(b, 'start'), theme),
      br: parseBorderSide(child(b, 'right'), theme) ?? parseBorderSide(child(b, 'end'), theme),
      bt: parseBorderSide(child(b, 'top'), theme),
      bb: parseBorderSide(child(b, 'bottom'), theme),
      diagonal: child(b, 'diagonal')?.attrs.style ? `${b.attrs.diagonalUp ? ` diagonalUp="${esc(b.attrs.diagonalUp)}"` : ''}${b.attrs.diagonalDown ? ` diagonalDown="${esc(b.attrs.diagonalDown)}"` : ''}|${toXml(child(b, 'diagonal')!)}` : undefined,
    }));
    for (const xf of kids(child(sn, 'cellXfs'), 'xf')) {
      const st: CellStyle = {};
      const fid = parseInt(xf.attrs.fontId ?? '0', 10);
      Object.assign(st, fonts[fid] ?? {});
      const fill = fills[parseInt(xf.attrs.fillId ?? '0', 10)];
      if (fill) st.fill = fill;
      const pattern = patterns[parseInt(xf.attrs.fillId ?? '0', 10)];
      if (pattern) st.pattern = pattern;
      const lock = child(xf, 'protection');
      if (lock?.attrs.locked === '0' || lock?.attrs.locked === 'false') st.unlocked = true;
      if (lock?.attrs.hidden === '1' || lock?.attrs.hidden === 'true') st.hideFormula = true;
      const bd = borders[parseInt(xf.attrs.borderId ?? '0', 10)];
      if (bd) {
        if (bd.bl) st.bl = bd.bl;
        if (bd.br) st.br = bd.br;
        if (bd.bt) st.bt = bd.bt;
        if (bd.bb) st.bb = bd.bb;
        if (bd.diagonal) st.diagonal = bd.diagonal;
      }
      const nid = parseInt(xf.attrs.numFmtId ?? '0', 10);
      const code = numFmts.get(nid) ?? BUILTIN_FORMATS[nid];
      if (code && code !== 'General') st.fmt = code;
      xfIsDate.push(!!code && hasDatePart(code));
      const al = child(xf, 'alignment');
      if (al) {
        const h = al.attrs.horizontal;
        if (h === 'left' || h === 'center' || h === 'right' || h === 'justify') st.h = h;
        else if (h === 'centerContinuous') st.h = 'center';
        const v = al.attrs.vertical;
        if (v === 'top') st.v = 'top';
        else if (v === 'center') st.v = 'middle';
        const rare = [['horizontal', h, 'fill', 'distributed', 'centerContinuous'], ['vertical', v, 'justify', 'distributed']].filter(([, x, ...all]) => x && all.includes(x)).map(([k, x]) => ` ${k}="${x}"`).join('');
        if (al.attrs.wrapText === '1' || al.attrs.wrapText === 'true') st.wrap = true;
        if (al.attrs.indent) st.indent = parseInt(al.attrs.indent, 10);
        const more = ['textRotation', 'shrinkToFit', 'readingOrder', 'justifyLastLine'].filter((k) => al.attrs[k] && al.attrs[k] !== '0' && al.attrs[k] !== 'false').map((k) => ` ${k}="${esc(al.attrs[k])}"`).join('');
        if (rare || more) st.align = rare + more;
      }
      xfStyle.push(wb.styleIndex(st));
    }
    for (const d of kids(child(sn, 'dxfs'), 'dxf')) {
      const font = child(d, 'font');
      const fill = child(child(d, 'fill'), 'patternFill');
      dxfs.push({
        color: readColor(child(font, 'color'), theme),
        bold: isOn(child(font, 'b')) || undefined,
        italic: isOn(child(font, 'i')) || undefined,
        fill: readColor(child(fill, 'bgColor'), theme) ?? readColor(child(fill, 'fgColor'), theme),
      });
    }
  }

  // sheets
  const sheetNodes = kids(child(wbNode, 'sheets'), 'sheet');
  const parsedSheets: { sheet: Sheet; xml: XNode; src: string; path: string }[] = [];
  const byIndex: (Sheet | undefined)[] = []; // names count chart sheets too
  for (const sn of sheetNodes) {
    const rid = sn.attrs['r:id'] ?? sn.attrs.id;
    if (/\/(chartsheet|dialogsheet|xlMacrosheet|xlIntlMacrosheet)$/.test(relTypes.get(rid) ?? '')) {
      byIndex.push(undefined);
      continue;
    }
    let target = rels.get(rid) ?? '';
    if (target.startsWith('/')) target = target.slice(1);
    else if (!target.startsWith('xl/')) target = 'xl/' + target;
    const xml = get(target);
    // keep the file's spelling for now so formulas still match; normalizeSheetNames fixes both below
    const raw = sn.attrs.name || 'Sheet';
    const sheet = wb.addSheet(wb.sheetByName(raw) ? wb.uniqueSheetName(cleanSheetName(raw)) : raw);
    byIndex.push(sheet);
    sheet.hidden = sn.attrs.state === 'hidden' || sn.attrs.state === 'veryHidden';
    if (xml) parsedSheets.push({ sheet, xml: parseXml(xml), src: xml, path: target });
  }
  if (!wb.sheets.length) wb.addSheet('Sheet1');
  if (wb.sheets.every((s) => s.hidden)) wb.sheets[0].hidden = false;

  const pr = child(wbNode, 'workbookPr')?.attrs.date1904;
  const date1904 = pr === '1' || pr === 'true';
  const legacyOf = new Map<Sheet, Legacy[]>();
  for (const { sheet, xml, src, path } of parsedSheets) {
    const legacy: Legacy[] = []; // formulas without the array mark
    readSheet(wb, sheet, xml, sst, rich, xfStyle, dxfs, theme, date1904 ? xfIsDate : null, legacy);
    legacyOf.set(sheet, legacy);
    readSheetExtras(sheet, xml, path, get);
    try {
      const slash = path.lastIndexOf('/');
      const relXml = get(`${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`);
      readSheetCharts(wb, sheet, xml, relXml ? kids(parseXml(relXml), 'Relationship') : [], resolvePart, path, get);
    } catch {
      /* a chart that cannot be read is kept as it is, the cells still open */
    }
    readSheetKeep(wb, sheet, xml, src, path, xfStyle, files, get, resolvePart);
    for (const ch of sheet.charts) delete ch.anchor;
  }

  // defined names
  for (const dn of kids(child(wbNode, 'definedNames'), 'definedName')) {
    const name = dn.attrs.name;
    if (!name || (/^_xlnm\./i.test(name) && !/^_xlnm\.Print_(Area|Titles)$/i.test(name)) || dn.attrs.function === '1') continue;
    const local = dn.attrs.localSheetId;
    const scope = local === undefined ? undefined : byIndex[parseInt(local, 10)]?.id;
    if (local !== undefined && scope === undefined) continue; // points at a sheet that does not exist
    const key = (scope === undefined ? '' : scope + '!') + name.toLowerCase();
    if (!wb.names.has(key)) wb.setName(name, stripXlfn(dn.text.replace(/^=/, '')), scope, dn.attrs.hidden === '1' || dn.attrs.hidden === 'true');
  }
  for (const { sheet } of parsedSheets) for (const { cell, r, c } of legacyOf.get(sheet) ?? []) if (cell.f !== undefined && /[:\w]/.test(cell.f)) cell.f = markSingle(cell.f, wb, sheet, { r, c });
  normalizeSheetNames(wb);
  wb.rebuildDeps();
  wb.recalcAll();
  wb.clearHistory();
  return wb;
}

/** SINGLE(x) in files is @x in Sheetly. */
function readSingles(f: string): string {
  const close = (from: number) => {
    let depth = 0;
    let q = '';
    for (let i = from; i < f.length; i++) {
      const ch = f[i];
      if (q) q = ch === q ? '' : q;
      else if (ch === '"' || ch === "'") q = ch;
      else if (ch === '(') depth++;
      else if (ch === ')' && --depth === 0) return i;
    }
    return -1;
  };
  for (let at = f.lastIndexOf('SINGLE('); at >= 0; at = at ? f.lastIndexOf('SINGLE(', at - 1) : -1) {
    if (/[\w."]/.test(f[at - 1] ?? '')) continue;
    const end = close(at + 6);
    if (end < 0) continue;
    const inner = f.slice(at + 7, end);
    // one name, reference or call needs no brackets
    const head = /^[\w.$!:]*/.exec(inner)![0].length;
    const alone = head === inner.length || (inner[head] === '(' && close(at + 7 + head) === end - 1);
    f = f.slice(0, at) + '@' + (alone ? inner : `(${inner})`) + f.slice(end + 1);
  }
  return f;
}

/** Take the file's prefixes off new functions. A formula with one Sheetly does not know stays as it is, so nothing is lost on saving. */
function stripXlfn(f: string): string {
  if (!f.includes('_xl')) return f;
  for (const m of f.matchAll(/_xlfn\.(?:_xlws\.|_xludf\.)?([A-Za-z0-9.]+)\s*\(/g)) if (!XLFN.has(m[1].toUpperCase()) && m[1] !== 'SINGLE' && m[1] !== 'ANCHORARRAY') return f;
  const plain = f
    .replace(/_xlfn\.|_xlws\.|_xlpm\./g, '')
    .replace(/_xludf\.([A-Za-z0-9.]+)(?=\()/g, (all, name: string) => (FUNCS.has(name.toUpperCase()) ? name : all))
    .replace(/\bANCHORARRAY\(([^()]*)\)/g, '$1#');
  return readSingles(plain);
}

/** A formula saved without the array mark follows older rules: a range means the cell in the same row. "@" keeps that. */
function markSingle(f: string, wb: Workbook, sheet: Sheet, at: { r: number; c: number }): string {
  try {
    const plain = parseFormula(f);
    const ast = wb.bindTables(plain, sheet, at.r, at.c);
    if (ast.k === 'call' && FUNCS.get(ast.name)?.array) return f;
    if (!arrayish(ast, rangeNames(wb, sheet))) return f;
    return plain.k === 'range' || plain.k === 'name' || plain.k === 'sref' ? '@' + f : `@(${f})`;
  } catch {
    return f;
  }
}
const rangeNames = (wb: Workbook, sheet: Sheet) => (name: string) => {
  const d = wb.getName(name, sheet);
  return d ? wb.nameAst(d) : null;
};
/** "@(...)" around a whole formula, as markSingle writes it. */
function unwrapSingle(f: string): string | null {
  if (!f.startsWith('@(') || !f.endsWith(')')) return null;
  let depth = 0;
  for (const t of tokenize(f)) {
    if (t.kind === 'lparen' || t.kind === 'func') depth += t.kind === 'lparen' ? 1 : 0;
    else if (t.kind === 'rparen' && --depth === 0) return t.end === f.length ? f.slice(2, -1) : null;
  }
  return null;
}

const isCfLiteral = (t: string) => t === '' || /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(t) || /^".*"$/s.test(t) || /^(true|false)$/i.test(t);

/** In a file a cell-value operand is always a formula; Sheetly marks non-literals with "=". */
function readCfOperand(f: string | undefined): string | undefined {
  if (f === undefined) return undefined;
  const t = f.trim();
  return isCfLiteral(t) ? t : '=' + t;
}

/** Sheetly's dialog accepts plain text like abc, which a file must store as the formula "abc". */
function writeCfOperand(v: string | undefined): string {
  const t = (v ?? '').trim();
  if (t.startsWith('=')) return t.slice(1);
  if (t === '') return '""';
  return isCfLiteral(t) ? t : `"${t.replace(/"/g, '""')}"`;
}

/** A rule Excel could not parse would trigger its repair prompt, so it is left out of the file. */
function validCfFormula(f: string): boolean {
  try {
    parseFormula(f);
    return true;
  } catch {
    return false;
  }
}

/** Hyperlinks, comments and data validation of one worksheet. */
function readSheetExtras(sheet: Sheet, root: XNode, path: string, get: (name: string) => string | undefined): void {
  const slash = path.lastIndexOf('/');
  const relXml = get(`${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`);
  const rels = relXml ? kids(parseXml(relXml), 'Relationship') : [];
  for (const h of kids(child(root, 'hyperlinks'), 'hyperlink')) {
    const rect = parseRect(h.attrs.ref ?? '');
    if (!rect) continue;
    const rid = h.attrs['r:id'] ?? h.attrs.id;
    const target = rid ? rels.find((x) => x.attrs.Id === rid)?.attrs.Target : undefined;
    if (!target && !h.attrs.location) continue;
    const link: Hyperlink = { rect };
    if (target) link.target = target;
    if (h.attrs.location) link.location = h.attrs.location;
    if (h.attrs.display) link.display = h.attrs.display;
    if (h.attrs.tooltip) link.tooltip = h.attrs.tooltip;
    sheet.hyperlinks.push(link);
  }
  const commentRel = rels.find((x) => (x.attrs.Type ?? '').endsWith('/comments'));
  const commentXml = commentRel ? get(resolvePart(path, commentRel.attrs.Target)) : undefined;
  if (commentXml) {
    const doc = parseXml(commentXml);
    const authors = kids(child(doc, 'authors'), 'author').map((a) => a.text);
    for (const n of kids(child(doc, 'commentList'), 'comment')) {
      const at = parseCell(n.attrs.ref ?? '');
      const body = child(n, 'text');
      if (!at || !body) continue;
      sheet.comments.push({ r: at.r, c: at.c, author: authors[parseInt(n.attrs.authorId ?? '0', 10)] ?? '', text: textOf(body) });
    }
  }
  for (const d of kids(child(root, 'dataValidations'), 'dataValidation')) {
    const rects = (d.attrs.sqref ?? '').split(/\s+/).map(parseRect).filter((x): x is Rect => !!x);
    if (!rects.length) continue;
    const attrs: Record<string, string> = {};
    for (const k of DV_ATTRS) if (d.attrs[k] !== undefined) attrs[k] = d.attrs[k];
    const v: DataValidation = { rects, attrs };
    const f1 = child(d, 'formula1')?.text;
    const f2 = child(d, 'formula2')?.text;
    if (f1 !== undefined) v.f1 = readRule(f1);
    if (f2 !== undefined) v.f2 = readRule(f2);
    sheet.validations.push(v);
  }
}

function readSheet(wb: Workbook, sheet: Sheet, root: XNode, sst: string[], rich: (string | undefined)[], xfStyle: number[], dxfs: any[], theme: string[], shiftDates: boolean[] | null, legacy: Legacy[]): void {
  const tab = child(child(root, 'sheetPr'), 'tabColor');
  const tc = readColor(tab, theme);
  if (tc) sheet.tabColor = tc;
  // views
  const view = child(child(root, 'sheetViews'), 'sheetView');
  if (view) {
    if (view.attrs.showGridLines === '0') sheet.showGrid = false;
    const pane = child(view, 'pane');
    if (pane && (pane.attrs.state === 'frozen' || pane.attrs.state === 'frozenSplit')) {
      sheet.freezeCols = Math.floor(parseFloat(pane.attrs.xSplit ?? '0'));
      sheet.freezeRows = Math.floor(parseFloat(pane.attrs.ySplit ?? '0'));
    }
  }
  const fmtPr = child(root, 'sheetFormatPr');
  const defH = fmtPr?.attrs.defaultRowHeight ? parseFloat(fmtPr.attrs.defaultRowHeight) * (4 / 3) : 20;
  if (Math.abs(defH - 20) > 0.5) sheet.rows.def = Math.round(defH);
  const defW = parseFloat(fmtPr?.attrs.defaultColWidth ?? '');
  if (defW > 0) sheet.cols.def = Math.round(Math.min(defW, MAX_COL_WIDTH) * 7 + 5);
  // columns
  for (const col of kids(child(root, 'cols'), 'col')) {
    const min = parseInt(col.attrs.min, 10) - 1;
    const max = Math.min(parseInt(col.attrs.max, 10) - 1, MAX_COLS - 1);
    const hidden = col.attrs.hidden === '1' || col.attrs.hidden === 'true';
    const w = col.attrs.width ? Math.round(parseFloat(col.attrs.width) * 7 + 5) : undefined;
    if (max - min > 2000) continue;
    for (let c = min; c <= max; c++) {
      if (hidden) sheet.cols.set(c, 0);
      else if (w !== undefined) sheet.cols.set(c, w);
    }
  }
  // cells
  const shared = new Map<string, { f: string; r: number; c: number }>();
  const arrays: Rect[] = [];
  const sd = child(root, 'sheetData');
  let maxR = -1;
  for (const row of kids(sd, 'row')) {
    const rIdx = row.attrs.r ? parseInt(row.attrs.r, 10) - 1 : maxR + 1;
    maxR = rIdx;
    if (rIdx >= MAX_ROWS || rIdx < 0) continue;
    if (row.attrs.hidden === '1' || row.attrs.hidden === 'true') sheet.rows.set(rIdx, 0);
    else if (row.attrs.ht && (row.attrs.customHeight === '1' || row.attrs.customHeight === 'true')) sheet.rows.set(rIdx, Math.round(parseFloat(row.attrs.ht) * (4 / 3)));
    let cIdx = -1;
    for (const c of kids(row, 'c')) {
      let r = rIdx;
      let col: number;
      if (c.attrs.r) {
        const p = parseCell(c.attrs.r);
        if (!p) continue;
        r = p.r;
        col = p.c;
      } else col = cIdx + 1;
      cIdx = col;
      if (r >= MAX_ROWS || r < 0 || col >= MAX_COLS || col < 0) continue;
      const xfId = parseInt(c.attrs.s ?? '0', 10);
      let s = c.attrs.s ? xfStyle[xfId] : undefined;
      const t = c.attrs.t;
      const fNode = child(c, 'f');
      const vNode = child(c, 'v');
      let v: Value = null;
      let runs: string | undefined;
      const vt = vNode?.text ?? '';
      if (t === 's') {
        if ((sst as any).missing) throw new Error('Not a valid .xlsx file (shared strings part is missing).');
        v = sst[parseInt(vt, 10)] ?? '';
        runs = rich[parseInt(vt, 10)];
      }
      else if (t === 'str') v = vt;
      else if (t === 'inlineStr') {
        const is = child(c, 'is') ?? { tag: 'is', attrs: {}, children: [], text: '' };
        v = textOf(is);
        runs = richOf(is);
      }
      else if (t === 'b') v = vt === '1';
      else if (t === 'e') v = errFromCode(vt) ?? E.VALUE;
      else if (t === 'd') {
        // ISO dates are absolute, so the 1904 offset does not apply
        const d = parseIsoDate(vt);
        if (d) {
          v = d.serial;
          if (!wb.styleOf(s).fmt) s = wb.patchStyle(s, { fmt: d.time ? 'm/d/yyyy h:mm' : 'm/d/yyyy' });
        } else if (vt !== '') v = vt;
      } else if (vNode && vt !== '') {
        const num = parseFloat(vt);
        v = Number.isNaN(num) ? vt : shiftDates?.[xfId] ? num + DATE1904_OFFSET : num;
      }
      let f: string | undefined;
      if (fNode) {
        const ft = fNode.attrs.t;
        if (ft === 'shared') {
          const si = fNode.attrs.si;
          if (fNode.text) {
            f = stripXlfn(fNode.text);
            shared.set(si, { f, r, c: col });
          } else {
            const m = shared.get(si);
            if (m) f = shiftFormula(m.f, r - m.r, col - m.c);
          }
        } else if (fNode.text) f = stripXlfn(fNode.text);
      }
      if (v === null && f === undefined && s === undefined) continue;
      const cell: Cell = { v, s: s || undefined };
      if (runs && f === undefined) cell.rich = runs;
      if (f !== undefined) {
        cell.f = f;
        if (v !== null && readsOtherBook(f)) cell.last = v;
        const ref = fNode!.attrs.t === 'array' ? parseRect(fNode!.attrs.ref ?? '') : null;
        if (ref) arrays.push(ref);
        else if (fNode!.attrs.t !== 'array') legacy.push({ cell, r, c: col });
      }
      sheet.cells.set(cellKey(r, col), cell);
      if (r > sheet.maxRow) sheet.maxRow = r;
      if (col > sheet.maxCol) sheet.maxCol = col;
    }
  }
  // merges
  for (const m of kids(child(root, 'mergeCells'), 'mergeCell')) {
    const r = parseRect(m.attrs.ref ?? '');
    if (r) sheet.merges.push(r);
  }
  sheet.merges = cleanMerges(sheet.merges);
  for (const a of arrays) dropArrayValues(sheet, a);
  // auto filter
  const af = child(root, 'autoFilter');
  if (af?.attrs.ref) {
    const r = parseRect(af.attrs.ref);
    if (r) sheet.filter = { rect: r, cols: new Map() };
  }
  // conditional formatting
  // Excel's priority decides which rule wins, and it need not match the order in the file.
  const cfEntries = kids(root, 'conditionalFormatting').flatMap((cf) => kids(cf, 'cfRule').map((rule) => ({ cf, rule })));
  const prio = (x: XNode) => {
    const p = parseInt(x.attrs.priority ?? '', 10);
    return Number.isFinite(p) ? p : Number.MAX_SAFE_INTEGER;
  };
  cfEntries.sort((a, b) => prio(a.rule) - prio(b.rule));
  for (const { cf, rule } of cfEntries) {
    const rects = (cf.attrs.sqref ?? '').split(/\s+/).map(parseRect).filter((x): x is Rect => !!x);
    if (!rects.length) continue;
    for (const rect of rects) {
      const base: CFRule = { id: wb.nextRuleId++, rect, type: 'cell' };
      const dx = rule.attrs.dxfId !== undefined ? dxfs[parseInt(rule.attrs.dxfId, 10)] : undefined;
      if (dx) base.style = { color: dx.color, fill: dx.fill, bold: dx.bold, italic: dx.italic };
      if (rule.attrs.stopIfTrue === '1' || rule.attrs.stopIfTrue === 'true') base.stop = true;
      // Formulas are written for the first range's first cell, so each extra range gets its own offset.
      const fs = kids(rule, 'formula').map((x) => shiftFormula(readRule(x.text), rect.r1 - rects[0].r1, rect.c1 - rects[0].c1));
      const on = (v: string | undefined) => v === '1' || v === 'true';
      switch (rule.attrs.type) {
        case 'cellIs': {
          const opMap: Record<string, string> = { greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=', equal: '=', notEqual: '<>', between: 'between', notBetween: 'notbetween' };
          base.type = 'cell';
          base.op = opMap[rule.attrs.operator ?? ''] ?? '>';
          base.v1 = readCfOperand(fs[0]);
          base.v2 = readCfOperand(fs[1]);
          break;
        }
        case 'expression':
          base.type = 'formula';
          base.v1 = fs[0];
          break;
        case 'containsText':
        case 'notContainsText':
        case 'beginsWith':
        case 'endsWith':
          base.type = 'text';
          base.op = { containsText: 'contains', notContainsText: 'notcontains', beginsWith: 'begins', endsWith: 'ends' }[rule.attrs.type];
          base.v1 = rule.attrs.text ?? '';
          break;
        case 'top10':
          base.type = on(rule.attrs.bottom) ? 'bottom' : 'top';
          base.n = Math.max(1, parseInt(rule.attrs.rank ?? '10', 10) || 10);
          if (on(rule.attrs.percent)) base.percent = true;
          break;
        case 'aboveAverage': {
          base.type = rule.attrs.aboveAverage === '0' || rule.attrs.aboveAverage === 'false' ? 'below' : 'above';
          if (on(rule.attrs.equalAverage)) base.equal = true;
          const sd = parseInt(rule.attrs.stdDev ?? '', 10);
          if (sd > 0) base.stdDev = sd;
          break;
        }
        case 'duplicateValues':
          base.type = 'dup';
          break;
        case 'uniqueValues':
          base.type = 'unique';
          break;
        case 'colorScale': {
          const cs = child(rule, 'colorScale');
          const colors = kids(cs, 'color').map((c) => readColor(c, theme) ?? '#ffffff');
          if (colors.length < 2) continue;
          base.type = 'scale';
          base.colors = colors;
          const points = kids(cs, 'cfvo').map((x) => ({ type: (x.attrs.type ?? 'num') as CFPoint['type'], ...(x.attrs.val !== undefined ? { val: x.attrs.type === 'formula' ? shiftFormula(readRule(x.attrs.val), rect.r1 - rects[0].r1, rect.c1 - rects[0].c1) : x.attrs.val } : {}) }));
          const usual = points.every((q, k) => (k === 0 ? q.type === 'min' : k === points.length - 1 ? q.type === 'max' : q.type === 'percentile' && q.val === '50'));
          if (points.length === colors.length && !usual) base.points = points;
          break;
        }
        case 'dataBar': {
          const db = child(rule, 'dataBar');
          base.type = 'bar';
          base.barColor = readColor(child(db, 'color'), theme) ?? '#638ec6';
          break;
        }
        case 'iconSet': {
          const is = child(rule, 'iconSet');
          const set = is?.attrs.iconSet ?? '3TrafficLights1';
          if (!ICON_SETS.has(set)) continue;
          const cfvos = kids(is, 'cfvo');
          const types: Record<string, 'percent' | 'num' | 'percentile' | 'formula'> = { percent: 'percent', num: 'num', percentile: 'percentile', formula: 'formula', min: 'num', max: 'num' };
          base.type = 'icons';
          base.iconSet = set;
          base.thresholds = cfvos.map((x) => ({ type: types[x.attrs.type ?? ''] ?? 'percent', val: x.attrs.val ?? '0', ...(x.attrs.gte === '0' || x.attrs.gte === 'false' ? { gt: true } : {}) }));
          if (on(is?.attrs.reverse)) base.reverse = true;
          if (is?.attrs.showValue === '0' || is?.attrs.showValue === 'false') base.iconOnly = true;
          break;
        }
        default:
          // Blanks, errors and date rules carry an equivalent formula.
          if (!fs[0]) continue;
          base.type = 'formula';
          base.v1 = fs[0];
          // a cell with an error is not blank either
          if (rule.attrs.type === 'notContainsBlanks') base.v1 = `IFERROR(${fs[0]},TRUE)`;
      }
      sheet.cf.push(base);
    }
  }
  sheet.cols.touch();
  sheet.rows.touch();
}

// ---------------- writing ----------------

/** Stands in for a link whose part was missing, so the other links keep their numbers. */
const EMPTY_LINK = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>';

/** Tells Excel that a cell's array formula is a dynamic (spilling) one. */
const METADATA_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>';

const XLFN = new Set(['AGGREGATE', 'IFS', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'SWITCH', 'XLOOKUP', 'XMATCH', 'IFNA', 'DAYS', 'NUMBERVALUE', 'XOR', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P',
  'CEILING.MATH', 'FLOOR.MATH', 'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE.INC', 'QUARTILE.EXC', 'PERCENTRANK.INC', 'PERCENTRANK.EXC', 'RANK.EQ', 'RANK.AVG', 'MODE.SNGL',
  'COVARIANCE.P', 'COVARIANCE.S', 'FORECAST.LINEAR', 'NORM.DIST', 'NORM.S.DIST', 'NORM.INV', 'NORM.S.INV', 'BINOM.DIST', 'POISSON.DIST',
  'UNICHAR', 'UNICODE', 'TEXTBEFORE', 'TEXTAFTER', 'TEXTSPLIT', 'ISOWEEKNUM', 'ISFORMULA', 'FORMULATEXT', 'SHEETS', 'LET',
  'SEQUENCE', 'RANDARRAY', 'FILTER', 'SORT', 'SORTBY', 'UNIQUE', 'TAKE', 'DROP', 'CHOOSEROWS', 'CHOOSECOLS', 'VSTACK', 'HSTACK', 'TOCOL', 'TOROW',
]);

/** Does the result of the formula at this cell reach into a table? */
function spillInTable(wb: Workbook, sheet: Sheet, r: number, c: number): boolean {
  const size = sheet.tables.length ? wb.spillSize(sheet, r, c) : undefined;
  return !!size && sheet.tables.some(({ rect: t }) => r <= t.r2 && r + size.rows > t.r1 && c <= t.c2 && c + size.cols > t.c1);
}

/** R, C, R2C2 and R2x mean rows and columns to Excel. A name like that makes it refuse the file. */
const LIKE_R1C1 = /^(r\d*(c\d*)?|c\d*r?)$|^(r\d+c?|r?c\d+|r\d+c\d+)[a-z_]/i;

/** Functions whose arguments come in pairs after the first few. */
const PAIRED: Record<string, (n: number) => boolean> = {
  SUMIFS: (n) => n % 2 === 1, AVERAGEIFS: (n) => n % 2 === 1, MAXIFS: (n) => n % 2 === 1, MINIFS: (n) => n % 2 === 1,
  COUNTIFS: (n) => n % 2 === 0, IFS: (n) => n % 2 === 0, SORTBY: (n) => n === 2 || n % 2 === 1, SWITCH: (n) => n > 2,
};
/** Arguments that must be cells, not a value. */
const first = (i: number) => i === 0;
const firstOrThird = (i: number) => i === 0 || i === 2;
const firstAndOdd = (i: number) => i === 0 || i % 2 === 1;
const second = (i: number) => i === 1;
const NEEDS_CELLS: Record<string, (i: number) => boolean> = {
  COUNTBLANK: first, COUNTIF: first, ROW: first, COLUMN: first, OFFSET: first, ISFORMULA: first, FORMULATEXT: first, SUMIF: firstOrThird, AVERAGEIF: firstOrThird,
  SUMIFS: firstAndOdd, AVERAGEIFS: firstAndOdd, MAXIFS: firstAndOdd, MINIFS: firstAndOdd, COUNTIFS: (i) => i % 2 === 0,
  AGGREGATE: (i) => i > 1,
  RANK: second, 'RANK.EQ': second, 'RANK.AVG': second, SUBTOTAL: (i) => i > 0,
};
const GIVES_CELLS = new Set(['IF', 'IFS', 'SWITCH', 'INDEX', 'OFFSET', 'INDIRECT', 'CHOOSE', 'XLOOKUP', 'LET', 'TAKE', 'DROP', 'SINGLE', 'ANCHORARRAY', '_RANGE', '_ISECT', '_UNION']);
const canBeCells = (n: Node): boolean =>
  n.k === 'ref' || n.k === 'range' || n.k === 'name' || n.k === 'sref' || (n.k === 'err' && n.v.code === '#REF!') || (n.k === 'call' && (GIVES_CELLS.has(n.name) || !FUNCS.has(n.name)));

/** One function call Excel cannot read makes it refuse the whole file, even when the formula only shows an error. */
function refusedByExcel(n: Node & { k: 'call' }): boolean {
  const def = FUNCS.get(n.name);
  if (!def) return false;
  const count = n.args.length;
  if (count < def.min || count > Math.min(def.max, 255) || PAIRED[n.name]?.(count) === false) return true;
  if (n.name === 'LET') {
    const names = n.args.slice(0, -1).filter((_, i) => i % 2 === 0).map((a) => (a.k === 'name' ? a.name.toLowerCase() : null));
    return count % 2 === 0 || names.includes(null) || new Set(names).size < names.length;
  }
  const cells = n.name === 'AGGREGATE' && count < 5 ? undefined : NEEDS_CELLS[n.name]; // up to four may be the version for arrays
  return !!cells && n.args.some((a, i) => cells(i) && !canBeCells(a));
}
/** The calls of a formula in the order they are written, each with whether Excel refuses it. */
function callsOf(f: string): { name: string; bad: boolean; one: boolean }[] {
  const out: { name: string; bad: boolean; one: boolean }[] = [];
  const walk = (n: Node): void => {
    if (n.k === 'call') {
      if (n.name !== 'SINGLE' && n.name !== 'ANCHORARRAY' && n.name[0] !== '_') out.push({ name: n.name, bad: refusedByExcel(n), one: n.args.length === 1 });
      n.args.forEach(walk);
    } else if (n.k === 'bin') {
      const right: Node[] = [];
      let cur: Node = n;
      while (cur.k === 'bin') {
        right.push(cur.r);
        cur = cur.l;
      }
      walk(cur);
      while (right.length) walk(right.pop()!);
    } else if (n.k === 'un' || n.k === 'pct') walk(n.x);
  };
  try {
    walk(parseFormula(f));
  } catch {
    return [];
  }
  return out;
}
/** Where the bracket of the function at toks[i] closes. */
function closing(toks: Token[], i: number): number {
  let depth = 0;
  for (let j = i + 1; j < toks.length; j++) {
    if (toks[j].kind === 'lparen') depth++;
    else if (toks[j].kind === 'rparen' && --depth === 0) return j;
  }
  return -1;
}

const MAX_FORMULA = 8192;
let linkCount = 0; // other workbooks the file being written links to
const KEPT_RULE = 'sheetly:';
/** Rules and lists may not hold {1,2} or Table1[Column] in Excel. As a text the formula stays in the file and does nothing there. */
function ruleText(f: string, renamed?: Map<string, string>): string {
  const bad = tokenize(f).some((t) => t.kind === 'lbrace' || t.kind === 'sref');
  return bad ? `"${KEPT_RULE}${f.replace(/"/g, '""')}"` : addXlfn(f, renamed);
}
const readRule = (f: string): string => (f.startsWith('"' + KEPT_RULE) && f.endsWith('"') ? f.slice(KEPT_RULE.length + 1, -1).replace(/""/g, '"') : stripXlfn(f));

/** Formula text for the file: adds _xlfn. prefixes and applies renamed defined names. */
function addXlfn(f: string, renamed?: Map<string, string>): string {
  if (f.includes('_xlfn.')) return f; // already as the file wants it
  let out = '';
  let pos = 0;
  const toks = tokenize(f);
  const vars = letNames(f);
  const calls = f.includes('(') ? callsOf(f) : [];
  const ones = new Set<number>(); // closing brackets that need the second argument Excel asks for
  let at = 0;
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.start < pos) {
      if (t.kind === 'func') at++;
      continue; // already written
    }
    const call = t.kind === 'func' && calls[at]?.name === t.text.toUpperCase() ? calls[at] : undefined;
    if (t.kind === 'func') at++;
    if (call?.bad) {
      out += f.slice(pos, t.start) + '_xludf.' + t.text; // opens in Excel, as a function it does not know
      pos = t.end;
      continue;
    }
    if (call?.one && (call.name === 'CEILING' || call.name === 'FLOOR')) ones.add(closing(toks, i));
    if (ones.has(i)) {
      out += f.slice(pos, t.start) + ',1';
      pos = t.start;
      continue;
    }
    if (t.kind === 'ref' && /^\d+:\$?\d+$/.test(f.slice(t.start, t.end)) && toks[i - 1]?.text === '+' && (i < 2 || /^[-+*/^&=<>(,;]|^[<>]=$|^<>$/.test(toks[i - 2].text))) {
      out += f.slice(pos, t.start) + '(' + f.slice(t.start, t.end) + ')'; // Excel refuses +2:3, but reads +(2:3)
      pos = t.end;
      continue;
    }
    const book = t.kind === 'ref' && /^\[(\d+)\]/.exec(t.sheet ?? '');
    if (book && !(Number(book[1]) >= 1 && Number(book[1]) <= linkCount)) {
      out += f.slice(pos, t.start) + '#REF!'; // a link this file does not have
      pos = t.end;
      continue;
    }
    if (t.kind === 'num' && (!Number.isFinite(Number(t.text)) || (Number(t.text) === 0 && /[1-9].*e/i.test(t.text)))) {
      out += f.slice(pos, t.start) + (Number(t.text) ? '#NUM!' : '0');
      pos = t.end;
      continue;
    }
    if (t.kind === 'func' && XLFN.has(t.text.toUpperCase())) {
      const up = t.text.toUpperCase();
      out += f.slice(pos, t.start) + '_xlfn.' + (up === 'FILTER' || up === 'SORT' ? '_xlws.' : '') + t.text;
      pos = t.end;
    } else if (t.kind === 'name' && vars.has(t.text.toLowerCase())) {
      out += f.slice(pos, t.start) + '_xlpm.' + t.text;
      pos = t.end;
    } else if (t.kind === 'ref' && toks[i + 1]?.text === '#' && toks[i + 1].start === t.end) {
      out += f.slice(pos, t.start) + `_xlfn.ANCHORARRAY(${f.slice(t.start, t.end)})`;
      pos = toks[i + 1].end;
    } else if (t.kind === 'op' && t.text === '@') {
      // @x is written SINGLE(x), where x runs to the end of a name, reference, call or bracket
      let j = i + 1;
      while (toks[j]?.kind === 'ws') j++;
      if (toks[j]?.kind === 'func') j++;
      const shut = toks[j]?.kind === 'lbrace' ? 'rbrace' : 'rparen';
      if (toks[j]?.kind === 'lparen' || shut === 'rbrace') {
        const start = toks[j].kind;
        let depth = 0;
        for (; j < toks.length; j++) {
          if (toks[j].kind === start) depth++;
          else if (toks[j].kind === shut && --depth === 0) break;
        }
      }
      const end = toks[Math.min(j, toks.length - 1)].end;
      out += f.slice(pos, t.start) + `_xlfn.SINGLE(${addXlfn(f.slice(t.end, end), renamed)})`;
      pos = end;
    } else if (t.kind === 'name' && renamed?.has(t.text.toLowerCase())) {
      out += f.slice(pos, t.start) + renamed.get(t.text.toLowerCase());
      pos = t.end;
    } else if ((t.kind === 'name' || (t.kind === 'func' && !FUNCS.has(t.text.toUpperCase()))) && LIKE_R1C1.test(t.text)) {
      out += f.slice(pos, t.start) + '_xlpm.' + t.text; // opens, and comes back as it was
      pos = t.end;
    }
  }
  return out + f.slice(pos);
}

/** Names bound by LET in a formula. */
function letNames(f: string): Set<string> {
  const out = new Set<string>();
  if (!/\bLET\s*\(/i.test(f)) return out;
  const walk = (n: Node): void => {
    if (n.k === 'call') {
      if (n.name === 'LET') n.args.forEach((a, i) => i % 2 === 0 && i < n.args.length - 1 && a.k === 'name' && out.add(a.name.toLowerCase()));
      n.args.forEach(walk);
    } else if (n.k === 'bin') {
      walk(n.l);
      walk(n.r);
    } else if (n.k === 'un' || n.k === 'pct') walk(n.x);
  };
  try {
    walk(parseFormula(f));
  } catch {
    /* not a formula we can read: nothing to mark */
  }
  return out;
}

function xlsxError(code: string): string {
  if (XLSX_ERRORS.has(code)) return code;
  return code === '#CIRC!' ? '#REF!' : '#VALUE!';
}

/** Names Excel would reject get a legal replacement; formulas are rewritten to match when saving. */
function legalNames(wb: Workbook): Map<string, string> {
  const out = new Map<string, string>();
  const taken = new Set(Array.from(wb.names.values()).map((n) => n.name.toLowerCase()));
  for (const def of wb.names.values()) {
    const l = def.name.toLowerCase();
    if (out.has(l) || isValidDefinedName(def.name)) continue;
    const base = '_' + def.name.replace(/[^\p{L}\p{N}_.]/gu, '_').slice(0, 240);
    let safe = base;
    for (let i = 2; taken.has(safe.toLowerCase()); i++) safe = base + '_' + i;
    taken.add(safe.toLowerCase());
    out.set(l, safe);
  }
  return out;
}

interface SheetExtras {
  beforeMargins: string; // <dataValidations> and <hyperlinks>
  afterMargins: string; // <legacyDrawing>
  rels: string;
  commentsXml?: string;
  vmlXml?: string;
  blocks: number; // VML shape-id blocks used
  drawingXml?: string;
  drawingRels?: string;
  charts: string[]; // chart part xml, numbered from firstChart
  tables: string[]; // table part xml, numbered from firstTable
}

function commentParts(notes: CellComment[], firstBlock: number): { commentsXml: string; vmlXml: string; blocks: number } {
  const authors: string[] = [];
  const authorId = (a: string) => {
    let i = authors.indexOf(a);
    if (i < 0) i = authors.push(a) - 1;
    return i;
  };
  let list = '';
  let shapes = '';
  notes.forEach((n, i) => {
    list += `<comment ref="${a1(n.r, n.c)}" authorId="${authorId(n.author)}" shapeId="0"><text><t xml:space="preserve">${escText(clipText(n.text, MAX_CELL_TEXT))}</t></text></comment>`;
    const id = (firstBlock + Math.floor(i / 1024)) * 1024 + (i % 1024) + 1;
    const left = Math.min(n.c + 1, MAX_COLS - 3);
    const top = Math.min(Math.max(n.r - 1, 0), MAX_ROWS - 5);
    shapes += `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:2pt;width:110pt;height:60pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${left}, 15, ${top}, 2, ${left + 2}, 15, ${top + 4}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${n.r}</x:Row><x:Column>${n.c}</x:Column></x:ClientData></v:shape>`;
  });
  const blocks = Math.ceil(notes.length / 1024);
  const idmap = Array.from({ length: blocks }, (_, i) => firstBlock + i).join(',');
  return {
    commentsXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors>${authors.map((a) => `<author>${escText(a)}</author>`).join('')}</authors><commentList>${list}</commentList></comments>`,
    vmlXml: `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idmap}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes}</xml>`,
    blocks,
  };
}

function sheetExtras(wb: Workbook, sheet: Sheet, index: number, firstBlock: number, firstChart: number, firstTable: number, formula: (f: string) => string): SheetExtras {
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relList: string[] = [];
  const addRel = (type: string, target: string, external = false) => {
    const id = `rId${relList.length + 1}`;
    relList.push(`<Relationship Id="${id}" Type="${REL}/${type}" Target="${esc(target)}"${external ? ' TargetMode="External"' : ''}/>`);
    return id;
  };
  let before = '';
  if (sheet.validations.length) {
    before += `<dataValidations count="${sheet.validations.length}">`;
    for (const v of sheet.validations) {
      const attrs = DV_ATTRS.filter((k) => v.attrs[k] !== undefined).map((k) => ` ${k}="${esc(v.attrs[k]).replace(BAD_ATTR, '')}"`).join('');
      before += `<dataValidation${attrs} sqref="${v.rects.map(rectText).join(' ')}">`;
      if (v.f1 !== undefined) before += `<formula1>${escText(ruleText(v.f1))}</formula1>`;
      if (v.f2 !== undefined) before += `<formula2>${escText(ruleText(v.f2))}</formula2>`;
      before += '</dataValidation>';
    }
    before += '</dataValidations>';
  }
  const links = sheet.hyperlinks.filter((h) => h.target || h.location).slice(0, MAX_HYPERLINKS);
  if (links.length) {
    before += '<hyperlinks>';
    for (const h of links) {
      before += `<hyperlink ref="${rectText(h.rect)}"`;
      if (h.target) before += ` r:id="${addRel('hyperlink', h.target, true)}"`;
      if (h.location) before += ` location="${esc(h.location)}"`;
      if (h.display) before += ` display="${esc(h.display)}"`;
      if (h.tooltip) before += ` tooltip="${esc(h.tooltip)}"`;
      before += '/>';
    }
    before += '</hyperlinks>';
  }
  const out: SheetExtras = { beforeMargins: before, afterMargins: '', rels: '', blocks: 0, charts: [], tables: [] };
  if (sheet.charts.length || sheet.keep.drawings?.length) {
    const d = drawingParts(sheet, firstChart);
    out.drawingXml = d.drawing;
    out.drawingRels = d.rels;
    out.charts = [...sheet.charts.map((ch) => chartRaw(ch) ?? chartXml(wb, ch)), ...d.kept];
    out.afterMargins += `<drawing r:id="${addRel('drawing', `../drawings/drawing${index}.xml`)}"/>`;
  }
  // one note per cell, in row then column order
  const byCell = new Map<number, CellComment>();
  for (const n of sheet.comments) if (!byCell.has(cellKey(n.r, n.c))) byCell.set(cellKey(n.r, n.c), n);
  const notes = Array.from(byCell.keys()).sort((a, b) => a - b).map((k) => byCell.get(k)!);
  if (notes.length) {
    const parts = commentParts(notes, firstBlock);
    out.commentsXml = parts.commentsXml;
    out.vmlXml = parts.vmlXml;
    out.blocks = parts.blocks;
    addRel('comments', `../comments${index}.xml`);
    out.afterMargins += `<legacyDrawing r:id="${addRel('vmlDrawing', `../drawings/vmlDrawing${index}.vml`)}"/>`;
  }
  if (sheet.tables.length) {
    out.tables = sheet.tables.map((t, i) => tableXml(wb, sheet, t, firstTable + i, formula));
    out.afterMargins += `<tableParts count="${out.tables.length}">${out.tables.map((_t, i) => `<tablePart r:id="${addRel('table', `../tables/table${firstTable + i}.xml`)}"/>`).join('')}</tableParts>`;
  }
  if (sheet.keep.sparklines) out.afterMargins += `<extLst>${sheet.keep.sparklines}</extLst>`;
  if (relList.length) out.rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relList.join('')}</Relationships>`;
  return out;
}

// eslint-disable-next-line no-control-regex
const BAD_ATTR = /[\x00-\x08\x0b\x0c\x0e-\x1f]/g;

const REV_BUILTIN = new Map<string, number>();
for (const [id, code] of Object.entries(BUILTIN_FORMATS)) if (!REV_BUILTIN.has(code)) REV_BUILTIN.set(code, parseInt(id, 10));

function hex6(c: string | undefined): string | undefined {
  if (!c) return undefined;
  const m = /^#?([0-9a-fA-F]{6})$/.exec(c.trim());
  return m ? 'FF' + m[1].toUpperCase() : undefined;
}

function num(n: number): string {
  return Number.isInteger(n) ? String(n) : String(parseFloat(n.toPrecision(17)));
}

export function writeXlsx(wb: Workbook): Uint8Array {
  linkCount = wb.keep.links?.length ?? 0;
  // with the file's own theme, "minor" may be another font than Calibri
  const scheme = wb.keep.theme || wb.keep.font ? '' : '<scheme val="minor"/>';
  // ----- styles -----
  const baseFont = wb.baseFont;
  const fonts: string[] = [`<font><sz val="${baseFont.size}"/><color theme="1"/><name val="${esc(baseFont.name)}"/><family val="2"/>` + scheme + '</font>'];
  const fontIdx = new Map<string, number>([[fonts[0], 0]]);
  const fills: string[] = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const fillIdx = new Map<string, number>();
  const borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const borderIdx = new Map<string, number>([[borders[0], 0]]);
  const numFmts: { id: number; code: string }[] = [];
  const numFmtIdx = new Map<string, number>();
  const xfs: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfMap = new Map<number, number>([[0, 0]]);

  const intern = (arr: string[], map: Map<string, number>, xml: string): number => {
    let i = map.get(xml);
    if (i === undefined) {
      i = arr.length;
      arr.push(xml);
      map.set(xml, i);
    }
    return i;
  };

  const styleXf = (si: number): number => {
    const got = xfMap.get(si);
    if (got !== undefined) return got;
    const st = wb.styleOf(si);
    // font
    let fx = '<font>';
    if (st.bold) fx += '<b/>';
    if (st.italic) fx += '<i/>';
    if (st.strike) fx += '<strike/>';
    const more = st.fontMore ?? '';
    if (st.underline && !/<u\b/.test(more)) fx += '<u/>';
    if (st.underline) fx += /<u\b[^>]*>/.exec(more)?.[0] ?? '';
    fx += /<vertAlign\b[^>]*>/.exec(more)?.[0] ?? '';
    fx += `<sz val="${st.size ?? baseFont.size}"/>`;
    const fc = hex6(st.color);
    fx += fc ? `<color rgb="${fc}"/>` : '<color theme="1"/>';
    fx += `<name val="${esc(st.font ?? baseFont.name)}"/><family val="2"/>`;
    if (!st.font) fx += scheme;
    fx += '</font>';
    const fontId = intern(fonts, fontIdx, fx);
    // fill
    let fillId = 0;
    const fcol = hex6(st.fill);
    if (fcol) fillId = intern(fills, fillIdx, `<fill><patternFill patternType="solid"><fgColor rgb="${fcol}"/><bgColor indexed="64"/></patternFill></fill>`);
    else if (st.pattern) fillId = intern(fills, fillIdx, st.pattern);
    const [diagAttrs, diag] = st.diagonal?.split('|') ?? ['', '<diagonal/>'];
    // border
    const side = (tag: string, b?: Border) => (b ? `<${tag} style="${b.as && BORDER_MAP[b.as] === b.style ? b.as : b.style}"><color rgb="${hex6(b.color) ?? 'FF000000'}"/></${tag}>` : `<${tag}/>`);
    const bx = `<border${diagAttrs}>${side('left', st.bl)}${side('right', st.br)}${side('top', st.bt)}${side('bottom', st.bb)}${diag}</border>`;
    const borderId = intern(borders, borderIdx, bx);
    // number format
    let nid = 0;
    if (st.fmt && st.fmt !== 'General') {
      const b = REV_BUILTIN.get(st.fmt);
      if (b !== undefined) nid = b;
      else {
        let id = numFmtIdx.get(st.fmt);
        if (id === undefined) {
          id = 164 + numFmts.length;
          numFmts.push({ id, code: st.fmt });
          numFmtIdx.set(st.fmt, id);
        }
        nid = id;
      }
    }
    let xf = `<xf numFmtId="${nid}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`;
    if (nid) xf += ' applyNumberFormat="1"';
    if (fontId) xf += ' applyFont="1"';
    if (fillId) xf += ' applyFill="1"';
    if (borderId) xf += ' applyBorder="1"';
    let inner = '';
    if (st.h || st.v || st.wrap || st.indent || st.align) {
      xf += ' applyAlignment="1"';
      inner = '<alignment';
      // a rarer alignment from the file stays as long as nobody picked another one
      const align = (st.align ?? '').replace(/ horizontal="(\w+)"/, (m, x) => (x === 'centerContinuous' ? (st.h === 'center' ? m : '') : st.h ? '' : m)).replace(/ vertical="\w+"/, (m) => (st.v ? '' : m));
      if (st.h && !align.includes(' horizontal=')) inner += ` horizontal="${st.h}"`;
      if (st.v) inner += ` vertical="${st.v === 'middle' ? 'center' : st.v}"`;
      if (st.wrap) inner += ' wrapText="1"';
      if (st.indent) inner += ` indent="${st.indent}"`;
      inner += align + '/>';
    }
    if (st.unlocked || st.hideFormula) {
      xf += ' applyProtection="1"';
      inner += `<protection${st.unlocked ? ' locked="0"' : ''}${st.hideFormula ? ' hidden="1"' : ''}/>`;
    }
    xf += inner ? `>${inner}</xf>` : '/>';
    const idx = xfs.length;
    xfs.push(xf);
    xfMap.set(si, idx);
    return idx;
  };

  // ----- shared strings -----
  const sstList: string[] = [];
  const sstIdx = new Map<string, number>();
  const sstOf = (s: string, runs?: string) => {
    const xml = `<si>${runs ?? `<t xml:space="preserve">${escText(s)}</t>`}</si>`;
    let i = sstIdx.get(xml);
    if (i === undefined) {
      i = sstList.length;
      sstList.push(xml);
      sstIdx.set(xml, i);
    }
    return i;
  };

  // ----- dxfs (conditional formats) -----
  const dxfs: string[] = [];
  const dxfIdx = new Map<string, number>();
  const dxfOf = (st: NonNullable<CFRule['style']>): number => {
    let x = '<dxf>';
    if (st.bold || st.italic || st.color) {
      const fc = hex6(st.color);
      x += '<font>' + (st.bold ? '<b/>' : '') + (st.italic ? '<i/>' : '') + (fc ? `<color rgb="${fc}"/>` : '') + '</font>';
    }
    const bg = hex6(st.fill);
    if (bg) x += `<fill><patternFill><bgColor rgb="${bg}"/></patternFill></fill>`;
    x += '</dxf>';
    return intern(dxfs, dxfIdx, x);
  };

  // ----- sheets -----
  const renamedNames = legalNames(wb);
  const sheetXmls: string[] = [];
  const usesArrays = { v: false };
  const extras: SheetExtras[] = [];
  let vmlBlock = 1;
  let chartNo = 1;
  let tableNo = 1;
  wb.sheets.forEach((sheet, sheetIdx) => {
    const rect = sheet.usedRect();
    let x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
    const tabRgb = hex6(sheet.tabColor);
    const keep = sheet.keep;
    if (tabRgb || keep.props) x += `<sheetPr>${tabRgb ? `<tabColor rgb="${tabRgb}"/>` : ''}${keep.props ?? ''}</sheetPr>`;
    x += `<dimension ref="${rect ? rectText(rect) : 'A1'}"/>`;
    x += '<sheetViews><sheetView workbookViewId="0"' + (sheet.showGrid ? '' : ' showGridLines="0"') + (sheet === wb.sheets[0] ? ' tabSelected="1"' : '') + (keep.view ?? '') + '>';
    if (sheet.freezeRows || sheet.freezeCols) {
      const tl = a1(sheet.freezeRows, sheet.freezeCols);
      const pane = sheet.freezeRows && sheet.freezeCols ? 'bottomRight' : sheet.freezeRows ? 'bottomLeft' : 'topRight';
      x += `<pane${sheet.freezeCols ? ` xSplit="${sheet.freezeCols}"` : ''}${sheet.freezeRows ? ` ySplit="${sheet.freezeRows}"` : ''} topLeftCell="${tl}" activePane="${pane}" state="frozen"/>`;
    }
    x += '</sheetView></sheetViews>';
    const defColAttr = sheet.cols.def !== 64 ? ` defaultColWidth="${num(Math.min(Math.round(((sheet.cols.def - 5) / 7) * 1e6) / 1e6, MAX_COL_WIDTH))}"` : '';
    x += `<sheetFormatPr${defColAttr} defaultRowHeight="${num(Math.min(sheet.rows.def * 0.75, MAX_ROW_POINTS))}"${keep.format ?? ''}${outlineAttrs(sheet)}/>`;
    x += colsXml(sheet, styleXf, num, MAX_COL_WIDTH);
    // rows
    const headers = tableHeaders(sheet); // a table's header cells must be text
    const keys = Array.from(new Set([...sheet.cells.keys(), ...headers.keys()])).sort((a, b) => a - b);
    const rowSet = new Set<number>(sheet.rows.sizes.keys());
    for (const r of Object.keys(keep.rows ?? {})) rowSet.add(+r);
    for (const k of keys) rowSet.add(keyRow(k));
    const rowList = Array.from(rowSet).sort((a, b) => a - b);
    x += '<sheetData>';
    let ki = 0;
    for (const r of rowList) {
      const sz = sheet.rows.sizes.get(r);
      let attrs = ` r="${r + 1}"`;
      if (sz === 0) attrs += ' hidden="1"';
      else if (sz !== undefined) attrs += ` ht="${num(Math.min(sz * 0.75, MAX_ROW_POINTS))}" customHeight="1"`;
      attrs += rowAttrs(keep.rows?.[r], styleXf);
      let cx = '';
      while (ki < keys.length && keyRow(keys[ki]) < r) ki++;
      while (ki < keys.length && keyRow(keys[ki]) === r) {
        const k = keys[ki++];
        let cell = sheet.cells.get(k) ?? { v: null };
        const header = headers.get(k);
        if (header !== undefined && (cell.v !== header || cell.f !== undefined)) cell = { v: header, s: cell.s };
        if (cell.sp !== undefined && cell.f === undefined && spillInTable(wb, sheet, keyRow(cell.sp), keyCol(cell.sp))) cell = { v: null, s: cell.s }; // comes back by calculating
        const fixed = totalConstant(sheet, k, cell);
        if (fixed !== undefined) cell = { v: cell.v, s: cell.s, f: fixed };
        const c = keyCol(k);
        let sAttr = cell.s ? ` s="${styleXf(cell.s)}"` : '';
        const ref = a1(r, c);
        const raw = typeof cell.v === 'number' && !Number.isFinite(cell.v) ? E.NUM : cell.v;
        const v = typeof raw === 'string' ? clipText(raw, MAX_CELL_TEXT) : raw;
        if (cell.f !== undefined) {
          // a table cannot hold a result of several cells in Excel
          const size = wb.spillSize(sheet, r, c);
          const sp = spillInTable(wb, sheet, r, c) ? undefined : size;
          const names = rangeNames(wb, sheet);
          const isArray = !!size || (!!cell.ast && needsArray(cell.ast, names));
          const bare = isArray ? null : unwrapSingle(cell.f);
          const text = escText(addXlfn(fileSRefs(wb, bare ?? cell.f, sheet, r, c), renamedNames));
          if (isArray) {
            // cm="1" points at the dynamic array record in metadata.xml
            usesArrays.v = true;
            sAttr += ' cm="1"';
          }
          const fx = text.length > MAX_FORMULA ? '' : isArray ? `<f t="array" ref="${sp ? rectText({ r1: r, c1: c, r2: r + sp.rows - 1, c2: c + sp.cols - 1 }) : ref}">${text}</f>` : `<f>${text}</f>`;
          if (typeof v === 'number') cx += `<c r="${ref}"${sAttr}>${fx}<v>${num(v)}</v></c>`;
          else if (typeof v === 'string') cx += `<c r="${ref}"${sAttr} t="str">${fx}<v>${escText(v)}</v></c>`;
          else if (typeof v === 'boolean') cx += `<c r="${ref}"${sAttr} t="b">${fx}<v>${v ? 1 : 0}</v></c>`;
          else if (v instanceof FErr) cx += `<c r="${ref}"${sAttr} t="e">${fx}<v>${esc(xlsxError(v.code))}</v></c>`;
          else cx += `<c r="${ref}"${sAttr}>${fx}</c>`;
        } else if (v === null) cx += `<c r="${ref}"${sAttr}/>`;
        else if (typeof v === 'number') cx += `<c r="${ref}"${sAttr}><v>${num(v)}</v></c>`;
        else if (typeof v === 'string') cx += `<c r="${ref}"${sAttr} t="s"><v>${sstOf(v, v === raw ? cell.rich : undefined)}</v></c>`;
        else if (typeof v === 'boolean') cx += `<c r="${ref}"${sAttr} t="b"><v>${v ? 1 : 0}</v></c>`;
        else cx += `<c r="${ref}"${sAttr} t="e"><v>${esc(xlsxError(v.code))}</v></c>`;
      }
      x += cx ? `<row${attrs}>${cx}</row>` : `<row${attrs}/>`;
    }
    x += '</sheetData>';
    x += protectionXml(keep) + filterXml(sheet);
    // Excel repairs a file with merged cells inside a table
    const merges = cleanMerges(sheet.merges).filter((m) => !sheet.tables.some((t) => m.r1 <= t.rect.r2 && m.r2 >= t.rect.r1 && m.c1 <= t.rect.c2 && m.c2 >= t.rect.c1));
    if (merges.length) x += `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${rectText(m)}"/>`).join('')}</mergeCells>`;
    let prio = 1;
    for (const rule of sheet.cf) {
      const sq = rectText(rule.rect);
      const dxf = rule.style ? ` dxfId="${dxfOf(rule.style)}"` : '';
      const st = dxf + (rule.stop ? ' stopIfTrue="1"' : '');
      let body = '';
      switch (rule.type) {
        case 'cell': {
          const opMap: Record<string, string> = { '>': 'greaterThan', '<': 'lessThan', '>=': 'greaterThanOrEqual', '<=': 'lessThanOrEqual', '=': 'equal', '<>': 'notEqual', between: 'between', notbetween: 'notBetween' };
          const two = rule.op === 'between' || rule.op === 'notbetween';
          const f1 = writeCfOperand(rule.v1);
          const f2 = writeCfOperand(rule.v2);
          if (!validCfFormula(f1) || (two && !validCfFormula(f2))) break;
          body = `<cfRule type="cellIs"${st} priority="${prio++}" operator="${opMap[rule.op ?? '>']}"><formula>${escText(ruleText(f1, renamedNames))}</formula>${two ? `<formula>${escText(ruleText(f2, renamedNames))}</formula>` : ''}</cfRule>`;
          break;
        }
        case 'formula': {
          const f = (rule.v1 ?? 'FALSE').trim().replace(/^=/, '');
          if (!validCfFormula(f)) break;
          body = `<cfRule type="expression"${st} priority="${prio++}"><formula>${escText(ruleText(f, renamedNames))}</formula></cfRule>`;
          break;
        }
        case 'text': {
          const first = a1(rule.rect.r1, rule.rect.c1);
          const t = rule.v1 ?? '';
          const q = `"${t.replace(/"/g, '""')}"`;
          const kind = { contains: ['containsText', 'containsText', `NOT(ISERROR(SEARCH(${q},${first})))`], notcontains: ['notContainsText', 'notContains', `ISERROR(SEARCH(${q},${first}))`], begins: ['beginsWith', 'beginsWith', `LEFT(${first},LEN(${q}))=${q}`], ends: ['endsWith', 'endsWith', `RIGHT(${first},LEN(${q}))=${q}`] }[rule.op ?? 'contains'] ?? ['containsText', 'containsText', `NOT(ISERROR(SEARCH(${q},${first})))`];
          body = `<cfRule type="${kind[0]}"${st} priority="${prio++}" operator="${kind[1]}" text="${esc(t)}"><formula>${escText(kind[2])}</formula></cfRule>`;
          break;
        }
        case 'top':
        case 'bottom':
          body = `<cfRule type="top10"${st} priority="${prio++}"${rule.percent ? ' percent="1"' : ''}${rule.type === 'bottom' ? ' bottom="1"' : ''} rank="${Math.max(1, Math.min(1000, Math.floor(rule.n ?? 10)))}"/>`;
          break;
        case 'above':
        case 'below':
          body = `<cfRule type="aboveAverage"${st} priority="${prio++}"${rule.type === 'below' ? ' aboveAverage="0"' : ''}${rule.equal ? ' equalAverage="1"' : ''}${rule.stdDev ? ` stdDev="${rule.stdDev}"` : ''}/>`;
          break;
        case 'dup':
          body = `<cfRule type="duplicateValues"${st} priority="${prio++}"/>`;
          break;
        case 'unique':
          body = `<cfRule type="uniqueValues"${st} priority="${prio++}"/>`;
          break;
        case 'scale': {
          // Excel needs 2 or 3 colours with a matching number of cfvo points
          const valid = (rule.colors ?? []).map(hex6).filter((c): c is string => !!c);
          const cols = valid.length < 2 ? ['FFF8696B', 'FF63BE7B'] : valid.length > 3 ? [valid[0], valid[valid.length >> 1], valid[valid.length - 1]] : valid;
          const own = rule.points?.length === cols.length && rule.points.every((q) => q.type !== 'formula' || validCfFormula((q.val ?? '').replace(/^=/, ''))) ? rule.points : null;
          const kinds = own ? own.map((q) => `<cfvo type="${q.type}"${q.val !== undefined ? ` val="${esc(q.type === 'formula' ? ruleText(q.val.replace(/^=/, ''), renamedNames) : q.val)}"` : ''}/>`) : cols.length === 3 ? ['<cfvo type="min"/>', '<cfvo type="percentile" val="50"/>', '<cfvo type="max"/>'] : ['<cfvo type="min"/>', '<cfvo type="max"/>'];
          body = `<cfRule type="colorScale" priority="${prio++}"><colorScale>${kinds.join('')}${cols.map((c) => `<color rgb="${c}"/>`).join('')}</colorScale></cfRule>`;
          break;
        }
        case 'bar':
          body = `<cfRule type="dataBar" priority="${prio++}"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="${hex6(rule.barColor) ?? 'FF638EC6'}"/></dataBar></cfRule>`;
          break;
        case 'icons': {
          const set = rule.iconSet && ICON_SETS.has(rule.iconSet) ? rule.iconSet : '3TrafficLights1';
          const n = parseInt(set, 10);
          const th = rule.thresholds?.length === n ? rule.thresholds : Array.from({ length: n }, (_, k) => ({ type: 'percent' as const, val: String(Math.round((k * 100) / n)), gt: false }));
          const cfvo = th.map((t) => `<cfvo type="${t.type}" val="${esc(t.val)}"${t.gt ? ' gte="0"' : ''}/>`).join('');
          body = `<cfRule type="iconSet" priority="${prio++}"><iconSet${set !== '3TrafficLights1' ? ` iconSet="${set}"` : ''}${rule.iconOnly ? ' showValue="0"' : ''}${rule.reverse ? ' reverse="1"' : ''}>${cfvo}</iconSet></cfRule>`;
          break;
        }
        default:
          break;
      }
      if (body) x += `<conditionalFormatting sqref="${sq}">${body}</conditionalFormatting>`;
    }
    const extra = sheetExtras(wb, sheet, sheetIdx + 1, vmlBlock, chartNo, tableNo, (f) => addXlfn(f, renamedNames));
    tableNo += extra.tables.length;
    vmlBlock += extra.blocks;
    chartNo += extra.charts.length;
    extras.push(extra);
    x += extra.beforeMargins;
    x += pageXml(keep);
    x += extra.afterMargins;
    x += '</worksheet>';
    sheetXmls.push(x);
  });

  // styles.xml
  let styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
  if (numFmts.length) styles += `<numFmts count="${numFmts.length}">${numFmts.map((n) => `<numFmt numFmtId="${n.id}" formatCode="${esc(n.code)}"/>`).join('')}</numFmts>`;
  styles += `<fonts count="${fonts.length}">${fonts.join('')}</fonts>`;
  styles += `<fills count="${fills.length}">${fills.join('')}</fills>`;
  styles += `<borders count="${borders.length}">${borders.join('')}</borders>`;
  styles += '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>';
  styles += `<cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>`;
  styles += '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>';
  styles += `<dxfs count="${dxfs.length}">${dxfs.join('')}</dxfs>`;
  styles += '</styleSheet>';

  const sstXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + sstList.length + '" uniqueCount="' + sstList.length + '">' +
    sstList.join('') + '</sst>';

  const firstShown = wb.sheets.findIndex((s) => !s.hidden);
  let wbx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + (wb.keep.protection ?? '') + '<bookViews><workbookView' + (firstShown > 0 ? ` firstSheet="${firstShown}" activeTab="${firstShown}"` : '') + '/></bookViews><sheets>';
  wb.sheets.forEach((s, i) => {
    wbx += `<sheet name="${esc(s.name)}" sheetId="${i + 1}"${s.hidden ? ' state="hidden"' : ''} r:id="rId${i + 1}"/>`;
  });
  wbx += '</sheets>';
  const links = (wb.keep.links ?? []).map((l) => (l.xml ? l : { xml: EMPTY_LINK, rels: '' }));
  if (links.length) wbx += `<externalReferences>${links.map((_l, i) => `<externalReference r:id="rIdX${i + 1}"/>`).join('')}</externalReferences>`;
  const nameList = Array.from(wb.names.values()).filter((n) => !(n.name.startsWith('_xlnm.') && n.refers.includes('#REF!')));
  if (nameList.length) {
    wbx += '<definedNames>';
    for (const n of nameList) {
      const local = n.scope === undefined ? -1 : wb.sheets.findIndex((s) => s.id === n.scope);
      if (n.scope !== undefined && local < 0) continue;
      const scopeAttr = local >= 0 ? ` localSheetId="${local}"` : '';
      wbx += `<definedName name="${esc(renamedNames.get(n.name.toLowerCase()) ?? n.name)}"${scopeAttr}${n.hidden ? ' hidden="1"' : ''}>${escText(addXlfn(fileSRefs(wb, n.refers, wb.sheets[Math.max(0, local)], -1, -1), renamedNames))}</definedName>`;
    }
    wbx += '</definedNames>';
  }
  wbx += `<calcPr calcId="191029"${wb.keep.calc ?? ''} fullCalcOnLoad="1"/></workbook>`;

  const n = wb.sheets.length;
  let rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
  for (let i = 0; i < n; i++) rels += `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`;
  rels += `<Relationship Id="rId${n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;
  rels += `<Relationship Id="rId${n + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`;
  if (usesArrays.v) rels += `<Relationship Id="rId${n + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>`;
  if (wb.keep.theme) rels += '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>';
  links.forEach((_l, i) => (rels += `<Relationship Id="rIdX${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink${i + 1}.xml"/>`));
  rels += '</Relationships>';

  let ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>';
  if (extras.some((e) => e.vmlXml)) ct += '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>';
  const media = usedMedia(wb);
  for (const [ext, type] of media.types) ct += `<Default Extension="${esc(ext)}" ContentType="${type}"/>`;
  ct += '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>';
  for (let i = 0; i < n; i++) {
    ct += `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    if (extras[i].commentsXml) ct += `<Override PartName="/xl/comments${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`;
    if (extras[i].drawingXml) ct += `<Override PartName="/xl/drawings/drawing${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`;
  }
  for (let k = 1; k < chartNo; k++) ct += `<Override PartName="/xl/charts/chart${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`;
  for (let k = 1; k < tableNo; k++) ct += `<Override PartName="/xl/tables/table${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`;
  if (wb.keep.theme) ct += '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>';
  links.forEach((_l, i) => (ct += `<Override PartName="/xl/externalLinks/externalLink${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>`));
  for (const d of wb.keep.docs ?? []) ct += `<Override PartName="/${d.path}" ContentType="${d.content}"/>`;
  if (usesArrays.v) ct += '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>';
  ct += '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>';

  const files: Record<string, Uint8Array> = {
    '[Content_Types].xml': strToU8(ct),
    '_rels/.rels': strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' + (wb.keep.docs ?? []).map((d, i) => `<Relationship Id="rId${i + 2}" Type="${esc(d.type)}" Target="${d.path}"/>`).join('') + '</Relationships>'),
    'xl/workbook.xml': strToU8(wbx),
    'xl/_rels/workbook.xml.rels': strToU8(rels),
    'xl/styles.xml': strToU8(styles),
    'xl/sharedStrings.xml': strToU8(sstXml),
  };
  if (wb.keep.theme) files['xl/theme/theme1.xml'] = strToU8(wb.keep.theme);
  for (const d of wb.keep.docs ?? []) files[d.path] = strToU8(d.xml);
  for (const [path, bytes] of media.files) files[path] = bytes;
  links.forEach((l, i) => {
    files[`xl/externalLinks/externalLink${i + 1}.xml`] = strToU8(l.xml);
    if (l.rels) files[`xl/externalLinks/_rels/externalLink${i + 1}.xml.rels`] = strToU8(l.rels);
  });
  let tableK = 1;
  for (const e of extras) for (const t of e.tables) files[`xl/tables/table${tableK++}.xml`] = strToU8(t);
  if (usesArrays.v) files['xl/metadata.xml'] = strToU8(METADATA_XML);
  sheetXmls.forEach((x, i) => (files[`xl/worksheets/sheet${i + 1}.xml`] = strToU8(x)));
  extras.forEach((e, i) => {
    if (e.rels) files[`xl/worksheets/_rels/sheet${i + 1}.xml.rels`] = strToU8(e.rels);
    if (e.commentsXml) files[`xl/comments${i + 1}.xml`] = strToU8(e.commentsXml);
    if (e.vmlXml) files[`xl/drawings/vmlDrawing${i + 1}.vml`] = strToU8(e.vmlXml);
    if (e.drawingXml) {
      files[`xl/drawings/drawing${i + 1}.xml`] = strToU8(e.drawingXml);
      files[`xl/drawings/_rels/drawing${i + 1}.xml.rels`] = strToU8(e.drawingRels!);
    }
  });
  let chartK = 1;
  for (const e of extras) for (const c of e.charts) files[`xl/charts/chart${chartK++}.xml`] = strToU8(c);
  return zipSync(files, { level: 6 });
}

export { colName, colIndex, MAX_ROWS };
export type { Rect };
