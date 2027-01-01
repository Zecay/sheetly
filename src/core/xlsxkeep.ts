// Reads and writes the parts of .xlsx files that Sheetly keeps without being able to edit them (see keep.ts).
import { MAX_COLS, MAX_ROWS, Rect, cellKey, parseRect, rectText } from './addr';
import { Anchor, ColKeep, Drawing, KeptPart, RowKeep, SheetKeep, Table, TableColumn, attrText, fileSRefs, filterOn, rawChildren, standaloneChart, toXml, withNamespaces } from './keep';
import { AutoFilter, DataValidation, Sheet, Workbook } from './model';
import { FErr, Value } from './values';
import { XNode, child, esc, escText, kids, parseXml } from './xml';

type Get = (name: string) => string | undefined;
type Resolve = (base: string, target: string) => string;
const on = (v: string | undefined) => v === '1' || v === 'true';
const relType = (r: XNode) => (r.attrs.Type ?? '').split('/').pop() ?? '';

/** Line breaks in table column names are written _x000a_. */
const decodeName = (s: string) => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16))).replace(/\r\n?/g, '\n');
const encodeName = (s: string) => s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005f_').replace(/[\x00-\x1f]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0')}_`);

// ---------------------------------------------------------------- losses

const LOST_PARTS: [RegExp, string][] = [
  [/^xl\/vbaProject\.bin$/i, 'Macros'],
  [/^xl\/pivotTables\//i, 'PivotTables: the numbers stay as plain cells'],
  [/^xl\/(slicers|timelines)\//i, 'Slicers and timelines'],
  [/^xl\/(ctrlProps|activeX)\//i, 'Buttons and other form controls'],
  [/^xl\/embeddings\//i, 'Embedded objects'],
  [/^xl\/threadedComments\//i, 'Comment threads: their text stays as notes'],
  [/^xl\/(connections\.xml|queryTables\/)/i, 'Data connections: the data stays as plain cells'],
  [/^xl\/model\//i, 'The data model'],
  [/^xl\/(chartsheets|dialogsheets|macrosheets)\//i, 'Chart sheets'],
  [/^xl\/charts\/chartEx/i, 'Newer chart types, such as waterfall, histogram and map'],
  [/^xl\/diagrams\//i, 'SmartArt'],
  [/^_xmlsignatures\//i, 'The digital signature'],
];

export function lostParts(files: Record<string, Uint8Array>): string[] {
  const names = Object.keys(files);
  return LOST_PARTS.filter(([re]) => names.some((n) => re.test(n))).map(([, text]) => text);
}
export function addLoss(wb: Workbook, text: string): void {
  if (!wb.keep.losses.includes(text)) wb.keep.losses.push(text);
}

// ---------------------------------------------------------------- reading

/** Theme, links to other workbooks, document properties and workbook protection. */
export function readWorkbookKeep(wb: Workbook, wbNode: XNode, rels: XNode[], files: Record<string, Uint8Array>, get: Get, resolve: Resolve): void {
  const keep = wb.keep;
  keep.losses = lostParts(files);
  const themeRel = rels.find((r) => relType(r) === 'theme');
  const themePath = themeRel && resolve('xl/workbook.xml', themeRel.attrs.Target);
  const theme = themePath && get(themePath);
  // a theme with its own pictures would need those too
  if (theme && !get(relsOf(themePath)) && !/\sr:(?:embed|link|id)\s*=/.test(theme)) keep.theme = theme;
  const links: { xml: string; rels: string }[] = [];
  for (const x of kids(child(wbNode, 'externalReferences'), 'externalReference')) {
    const rel = rels.find((r) => r.attrs.Id === (x.attrs['r:id'] ?? x.attrs.id));
    const path = rel && resolve('xl/workbook.xml', rel.attrs.Target);
    // the position is the number in [1]Sheet1!A1, so a missing part keeps its place
    links.push({ xml: (path && get(path)) || '', rels: (path && get(relsOf(path))) || '' });
  }
  if (links.length) keep.links = links;
  const prot = child(wbNode, 'workbookProtection');
  if (prot) keep.protection = toXml(prot);
  const calc = child(wbNode, 'calcPr');
  if (calc) keep.calc = attrText(calc.attrs, ['calcId', 'fullCalcOnLoad', 'calcCompleted', 'calcOnSave', 'forceFullCalc']) || undefined;
  const root = get('_rels/.rels');
  const docs: NonNullable<typeof keep.docs> = [];
  for (const r of root ? kids(parseXml(root), 'Relationship') : []) {
    const type = relType(r);
    if (type !== 'core-properties' && type !== 'custom-properties') continue;
    const path = resolve('', r.attrs.Target);
    const xml = get(path);
    if (xml) docs.push({ path: type === 'core-properties' ? 'docProps/core.xml' : 'docProps/custom.xml', type: r.attrs.Type, content: type === 'core-properties' ? 'application/vnd.openxmlformats-package.core-properties+xml' : 'application/vnd.openxmlformats-officedocument.custom-properties+xml', xml });
  }
  if (docs.length) keep.docs = docs;
}

export function relsOf(path: string): string {
  const i = path.lastIndexOf('/');
  return `${path.slice(0, i + 1)}_rels/${path.slice(i + 1)}.rels`;
}

/** Everything kept about one sheet. src is the sheet's xml text, root the same parsed. */
export function readSheetKeep(wb: Workbook, sheet: Sheet, root: XNode, src: string, path: string, xfStyle: number[], files: Record<string, Uint8Array>, get: Get, resolve: Resolve): void {
  const k: SheetKeep = {};
  const relXml = get(relsOf(path));
  const rels = relXml ? kids(parseXml(relXml), 'Relationship') : [];
  const styleOf = (s: string | undefined) => (s === undefined ? 0 : xfStyle[parseInt(s, 10)] ?? 0);

  const pr = child(root, 'sheetPr');
  const props = ['outlinePr', 'pageSetUpPr'].map((t) => child(pr, t)).filter((x): x is XNode => !!x).map((x) => toXml(x)).join('');
  if (props) k.props = props;
  const fmt = child(root, 'sheetFormatPr');
  if (fmt && on(fmt.attrs.zeroHeight)) k.format = ' zeroHeight="1"';
  const view = child(child(root, 'sheetViews'), 'sheetView');
  if (view) {
    const more = attrText(view.attrs, ['workbookViewId', 'showGridLines', 'tabSelected', 'topLeftCell', 'zoomToFit']);
    if (more) k.view = more;
  }

  // outline levels, and formatting of whole rows and columns
  const cols: ColKeep[] = [];
  for (const c of kids(child(root, 'cols'), 'col')) {
    const c1 = parseInt(c.attrs.min, 10) - 1;
    const c2 = Math.min(parseInt(c.attrs.max, 10), MAX_COLS) - 1;
    if (!(c1 >= 0 && c2 >= c1)) continue;
    const x: ColKeep = { c1, c2 };
    const l = parseInt(c.attrs.outlineLevel ?? '0', 10);
    if (l > 0) x.l = Math.min(7, l);
    if (on(c.attrs.collapsed)) x.c = 1;
    const s = styleOf(c.attrs.style);
    if (s) x.s = s;
    if (c2 - c1 > 2000) {
      if (c.attrs.width) x.w = parseFloat(c.attrs.width);
      if (on(c.attrs.hidden)) x.hidden = 1;
    }
    if (x.l || x.c || x.s || x.w !== undefined || x.hidden) cols.push(x);
  }
  if (cols.length) k.cols = cols;
  const rows: Record<number, RowKeep> = {};
  let r = -1;
  for (const row of kids(child(root, 'sheetData'), 'row')) {
    r = row.attrs.r ? parseInt(row.attrs.r, 10) - 1 : r + 1;
    const x: RowKeep = {};
    const l = parseInt(row.attrs.outlineLevel ?? '0', 10);
    if (l > 0) x.l = Math.min(7, l);
    if (on(row.attrs.collapsed)) x.c = 1;
    const s = on(row.attrs.customFormat) ? styleOf(row.attrs.s) : 0;
    if (s) x.s = s;
    if ((x.l || x.c || x.s) && r >= 0 && r < MAX_ROWS) rows[r] = x;
  }
  if (Object.keys(rows).length) k.rows = rows;

  const one = (tag: string, drop: string[] = []) => {
    const n = child(root, tag);
    return n ? toXml(n, drop) : undefined;
  };
  k.protection = one('sheetProtection');
  const ranges = kids(child(root, 'protectedRanges'), 'protectedRange').map((x) => ({ rects: rectList(x.attrs.sqref), attrs: attrText(x.attrs, ['sqref']) })).filter((x) => x.rects.length);
  if (ranges.length) k.protectedRanges = ranges;
  k.options = one('printOptions');
  k.margins = one('pageMargins');
  k.setup = one('pageSetup', ['id']);
  const hf = child(root, 'headerFooter');
  if (hf) {
    const text = toXml(hf);
    if (text.includes('&amp;G')) addLoss(wb, 'Pictures in page headers and footers');
    k.headerFooter = text.replace(/&amp;G/g, '');
  }
  const breaks = (tag: string, max: number) => {
    const list = kids(child(root, tag), 'brk')
      .map((b): [number, string] => [parseInt(b.attrs.id ?? '', 10), attrText(b.attrs, ['id'])])
      .filter(([i]) => i > 0 && i < max);
    return list.length ? list : undefined;
  };
  k.rowBreaks = breaks('rowBreaks', MAX_ROWS);
  k.colBreaks = breaks('colBreaks', MAX_COLS);
  if (child(root, 'scenarios')) addLoss(wb, 'Scenarios');
  if (child(root, 'picture')) addLoss(wb, 'The sheet background picture');
  if (child(root, 'controls')) addLoss(wb, 'Buttons and other form controls');
  if (child(root, 'oleObjects')) addLoss(wb, 'Embedded objects');

  for (const key of Object.keys(k) as (keyof SheetKeep)[]) if (k[key] === undefined) delete k[key];
  sheet.keep = k;
  readFilter(sheet, child(root, 'autoFilter'));
  readTables(wb, sheet, root, rels, path, get, resolve);
  readSheetExtensions(wb, sheet, src);
  try {
    readDrawings(wb, sheet, root, rels, path, files, get, resolve);
  } catch {
    addLoss(wb, 'Pictures and shapes');
  }
}

function rectList(s: string | undefined): Rect[] {
  return (s ?? '').split(/\s+/).map((x) => parseRect(x)).filter((x): x is Rect => !!x);
}

/** Filter criteria: lists of values become Sheetly's own, the rest is kept as written. */
function readFilter(sheet: Sheet, af: XNode | undefined): void {
  const f = sheet.filter;
  if (!af || !f) return;
  for (const fc of kids(af, 'filterColumn')) {
    const col = f.rect.c1 + parseInt(fc.attrs.colId ?? '', 10);
    if (!(col >= f.rect.c1 && col <= f.rect.c2)) continue;
    const list = child(fc, 'filters');
    if (list && list.children.every((x) => x.tag === 'filter')) {
      const set = new Set(list.children.map((x) => x.attrs.val ?? ''));
      if (on(list.attrs.blank)) set.add('');
      f.cols.set(col, set);
    } else if (child(fc, 'colorFilter')) continue; // points at a style that is numbered differently in the new file
    else if (fc.children.length) (f.kept ??= new Map()).set(col, fc.children.filter((x) => x.tag !== 'extLst').map((x) => toXml(x)).join(''));
  }
}

function readTables(wb: Workbook, sheet: Sheet, root: XNode, rels: XNode[], path: string, get: Get, resolve: Resolve): void {
  const list: Table[] = [];
  for (const p of kids(child(root, 'tableParts'), 'tablePart')) {
    const rel = rels.find((x) => x.attrs.Id === (p.attrs['r:id'] ?? p.attrs.id));
    const xml = rel && get(resolve(path, rel.attrs.Target));
    if (!xml) continue;
    const t = parseXml(xml);
    const rect = parseRect(t.attrs.ref ?? '');
    const name = t.attrs.displayName ?? t.attrs.name;
    const cols = kids(child(t, 'tableColumns'), 'tableColumn');
    if (!rect || !name || cols.length !== rect.c2 - rect.c1 + 1) {
      addLoss(wb, 'Some tables: the cells stay, but not as a table');
      continue;
    }
    const columns = cols.map((c): TableColumn => {
      const attrs: Record<string, string> = {};
      for (const a of ['totalsRowFunction', 'totalsRowLabel']) if (c.attrs[a] !== undefined) attrs[a] = c.attrs[a];
      const calc = child(c, 'calculatedColumnFormula');
      const total = child(c, 'totalsRowFormula');
      return { name: decodeName(c.attrs.name ?? ''), attrs, ...(calc && !on(calc.attrs.array) ? { calc: calc.text } : {}), ...(total ? { total: total.text } : {}) };
    });
    const af = child(t, 'autoFilter');
    const style = child(t, 'tableStyleInfo');
    const table: Table = { name, rect, header: t.attrs.headerRowCount !== '0', totals: parseInt(t.attrs.totalsRowCount ?? '0', 10) > 0, columns };
    if (af) table.filter = af.children.filter((x) => x.tag === 'filterColumn' && !child(x, 'colorFilter')).map((x) => toXml({ ...x, children: x.children.filter((y) => y.tag !== 'extLst') })).join('');
    if (style) table.style = style.attrs;
    for (let c = rect.c1; table.totals && c <= rect.c2; c++) {
      const cell = sheet.get(rect.r2, c);
      if (cell?.f !== undefined && CONSTANT.test(cell.f)) delete cell.f; // see totalConstant
    }
    list.push(table);
  }
  sheet.tables = list;
}

/** Extensions at the end of a sheet: sparklines, and rules that Excel stores apart because they read other sheets. */
function readSheetExtensions(wb: Workbook, sheet: Sheet, src: string): void {
  const end = /<\/(?:[\w.-]+:)?sheetData>|<(?:[\w.-]+:)?sheetData\s*\/>/.exec(src);
  if (!end || !src.includes('extLst', end.index)) return;
  const open = rawChildren(src.slice(0, Math.min(src.length, 20000)) + '>').open;
  const tail = `<x>${src.slice(end.index + end[0].length)}`;
  const ext = rawChildren(tail).list.filter((x) => x.tag === 'extLst').pop();
  if (!ext) return;
  const extOpen = /^<[^>]*>/.exec(ext.raw)![0];
  for (const { raw } of rawChildren(ext.raw).list) {
    const node = parseXml(raw);
    const body = node.children[0];
    if (!body) continue;
    if (body.tag === 'sparklineGroups') sheet.keep = { ...sheet.keep, sparklines: withNamespaces(raw, extOpen, open) };
    else if (body.tag === 'dataValidations') {
      for (const d of kids(body, 'dataValidation')) {
        const rects = rectList(child(d, 'sqref')?.text);
        if (!rects.length) continue;
        const attrs: Record<string, string> = {};
        for (const [a, v] of Object.entries(d.attrs)) if (!a.includes(':')) attrs[a] = v;
        const v: DataValidation = { rects, attrs };
        const f1 = child(child(d, 'formula1'), 'f')?.text;
        const f2 = child(child(d, 'formula2'), 'f')?.text;
        if (f1 !== undefined) v.f1 = f1;
        if (f2 !== undefined) v.f2 = f2;
        sheet.validations.push(v);
      }
    } else if (body.tag === 'conditionalFormattings') {
      // data bars are in the normal rules too, with fewer details
      if (kids(body, 'conditionalFormatting').some((c) => kids(c, 'cfRule').some((r) => r.attrs.type !== 'dataBar'))) addLoss(wb, 'Some conditional formatting rules');
    } else if (/^(slicerList|timelineRefs)$/.test(body.tag)) addLoss(wb, 'Slicers and timelines');
  }
}

const IMAGE_TYPES: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jfif: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff',
  emf: 'image/x-emf', wmf: 'image/x-wmf', svg: 'image/svg+xml', webp: 'image/webp', ico: 'image/x-icon', wdp: 'image/vnd.ms-photo',
};
const extOf = (name: string) => (/\.([^.]+)$/.exec(name)?.[1] ?? '').toLowerCase();

/** Pictures, shapes, and charts of a kind Sheetly cannot draw. Charts it can draw are read by xlsxchart.ts. */
function readDrawings(wb: Workbook, sheet: Sheet, root: XNode, rels: XNode[], path: string, files: Record<string, Uint8Array>, get: Get, resolve: Resolve): void {
  const did = child(root, 'drawing');
  const rel = did && rels.find((x) => x.attrs.Id === (did.attrs['r:id'] ?? did.attrs.id));
  if (!rel) return;
  const dpath = resolve(path, rel.attrs.Target);
  const xml = get(dpath);
  if (!xml) return;
  const drelXml = get(relsOf(dpath));
  const drels = drelXml ? kids(parseXml(drelXml), 'Relationship') : [];
  const doc = rawChildren(xml);
  const list: Drawing[] = [];
  let index = -1; // position among the anchors, as readSheetCharts counts them
  for (const { tag, raw } of doc.list) {
    if (!/Anchor$/.test(tag)) {
      if (tag === 'AlternateContent' && !/slicer|timeslicer|chartex/i.test(raw)) addLoss(wb, 'Some shapes');
      continue;
    }
    index++;
    if (sheet.charts.some((c) => c.anchor === index)) continue;
    const node = parseXml(raw);
    const parts: KeptPart[] = [];
    let ok = true;
    for (const id of new Set(Array.from(raw.matchAll(/\sr:\w+\s*=\s*"([^"]+)"/g), (m) => m[1]))) {
      const dr = drels.find((x) => x.attrs.Id === id);
      if (!dr) {
        ok = false;
        break;
      }
      const type = relType(dr);
      if (dr.attrs.TargetMode === 'External' || (type === 'hyperlink' && dr.attrs.Target.startsWith('#'))) {
        parts.push({ id, type, target: dr.attrs.Target });
        continue;
      }
      const target = resolve(dpath, dr.attrs.Target);
      const name = target.split('/').pop()!;
      if ((type === 'image' || type === 'hdphoto') && files[target] && IMAGE_TYPES[extOf(name)]) {
        wb.keep.media[name] = files[target];
        parts.push({ id, type: dr.attrs.Type, media: name });
        continue;
      }
      const chart = type === 'chart' ? standaloneChart(get(target) ?? '') : undefined;
      if (!chart) {
        ok = false;
        break;
      }
      parts.push({ id, type, chart });
    }
    const what = child(node, 'pic') ? 'picture' : child(node, 'graphicFrame') ? 'chart' : 'shape';
    if (!ok) {
      if (what === 'chart') {
        if (parts.length === 0 && drels.some((x) => /diagram/i.test(relType(x)))) addLoss(wb, 'SmartArt');
        else addLoss(wb, 'Some charts');
      } else addLoss(wb, what === 'picture' ? 'Some pictures' : 'Some shapes');
      continue;
    }
    const d: Drawing = { what, raw: withNamespaces(raw, doc.open).replace(/\smacro\s*=\s*"[^"]*"/g, ' macro=""'), parts };
    const at = (n: XNode | undefined): Anchor | undefined => {
      if (!n) return undefined;
      const v = (t: string) => parseInt(child(n, t)?.text ?? '0', 10) || 0;
      return { c: v('col'), dc: v('colOff'), r: v('row'), dr: v('rowOff') };
    };
    const from = at(child(node, 'from'));
    const to = at(child(node, 'to'));
    if (from) d.from = from;
    if (to) d.to = to;
    list.push(d);
  }
  if (list.length) sheet.keep = { ...sheet.keep, drawings: list };
}

// ---------------------------------------------------------------- writing

/** <cols>: widths, groups and column formatting. */
export function colsXml(sheet: Sheet, xf: (s: number) => number, num: (n: number) => string, maxWidth: number): string {
  const spans = sheet.keep.cols ?? [];
  const sizes = sheet.cols.sizes;
  if (!sizes.size && !spans.length) return '';
  const cut = new Set<number>();
  for (const i of sizes.keys()) cut.add(i).add(i + 1);
  for (const s of spans) cut.add(s.c1).add(s.c2 + 1);
  const at = Array.from(cut).sort((a, b) => a - b);
  const width = (px: number) => num(Math.max(0, Math.min(Math.round(((px - 5) / 7) * 1e6) / 1e6, maxWidth)));
  const out: { a: number; b: number; attrs: string }[] = [];
  for (let i = 0; i + 1 < at.length; i++) {
    const a = at[i];
    const b = at[i + 1] - 1;
    const px = sizes.get(a);
    const span: RowKeep & Partial<ColKeep> = {};
    for (const s of spans) if (s.c1 <= a && s.c2 >= a) Object.assign(span, s);
    if (px === undefined && span.c1 === undefined) continue;
    let attrs = '';
    if (px === 0 || (px === undefined && span.hidden)) attrs = ` width="${span.w !== undefined ? num(span.w) : '9.140625'}" hidden="1" customWidth="1"`;
    else if (px !== undefined) attrs = ` width="${width(px)}" customWidth="1"`;
    else if (span.w !== undefined) attrs = ` width="${num(span.w)}" customWidth="1"`;
    else attrs = ` width="${width(sheet.cols.def)}"`;
    if (span.s) attrs += ` style="${xf(span.s)}"`;
    if (span.l) attrs += ` outlineLevel="${span.l}"`;
    if (span.c) attrs += ' collapsed="1"';
    const last = out[out.length - 1];
    if (last && last.b === a - 1 && last.attrs === attrs) last.b = b;
    else out.push({ a, b, attrs });
  }
  return out.length ? `<cols>${out.map((c) => `<col min="${c.a + 1}" max="${c.b + 1}"${c.attrs}/>`).join('')}</cols>` : '';
}

export function rowAttrs(k: RowKeep | undefined, xf: (s: number) => number): string {
  if (!k) return '';
  return (k.s ? ` s="${xf(k.s)}" customFormat="1"` : '') + (k.l ? ` outlineLevel="${k.l}"` : '') + (k.c ? ' collapsed="1"' : '');
}
export function outlineAttrs(sheet: Sheet): string {
  const rows = Math.max(0, ...Object.values(sheet.keep.rows ?? {}).map((x) => x.l ?? 0));
  const cols = Math.max(0, ...(sheet.keep.cols ?? []).map((x) => x.l ?? 0));
  return (rows ? ` outlineLevelRow="${rows}"` : '') + (cols ? ` outlineLevelCol="${cols}"` : '');
}

export function protectionXml(k: SheetKeep): string {
  const ranges = k.protectedRanges?.length ? `<protectedRanges>${k.protectedRanges.map((p) => `<protectedRange${p.attrs} sqref="${p.rects.map(rectText).join(' ')}"/>`).join('')}</protectedRanges>` : '';
  return (k.protection ?? '') + ranges;
}
export function pageXml(k: SheetKeep): string {
  const breaks = (tag: string, list: [number, string][] | undefined) =>
    list?.length ? `<${tag} count="${list.length}" manualBreakCount="${list.filter(([, a]) => / man="(?:1|true)"/.test(a)).length}">${list.map(([i, a]) => `<brk id="${i}"${a}/>`).join('')}</${tag}>` : '';
  return (
    (k.options ?? '') + (k.margins ?? '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>') + (k.setup ?? '') + (k.headerFooter ?? '') +
    breaks('rowBreaks', k.rowBreaks) + breaks('colBreaks', k.colBreaks)
  );
}

const overlaps = (a: Rect, b: Rect) => a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1;

/** The sheet's filter with its criteria. Excel does not allow one on top of a table, which has its own. */
export function filterXml(sheet: Sheet): string {
  const f = sheet.filter;
  if (!f || sheet.tables.some((t) => overlaps(t.rect, f.rect))) return '';
  const body = filterBody(f);
  return `<autoFilter ref="${rectText(f.rect)}"${body ? `>${body}</autoFilter>` : '/>'}`;
}
function filterBody(f: AutoFilter): string {
  let body = '';
  for (let c = f.rect.c1; c <= f.rect.c2; c++) {
    const set = f.cols.get(c);
    const kept = f.kept?.get(c);
    if (set) {
      const vals = Array.from(set).filter((v) => v !== '');
      body += `<filterColumn colId="${c - f.rect.c1}"><filters${set.has('') || !vals.length ? ' blank="1"' : ''}>${vals.map((v) => `<filter val="${esc(v)}"/>`).join('')}</filters></filterColumn>`;
    } else if (kept) body += `<filterColumn colId="${c - f.rect.c1}">${kept}</filterColumn>`;
  }
  return body;
}

/** Header cells as a table needs them: text, filled in, and all different. Keyed by cell. */
export function tableHeaders(sheet: Sheet): Map<number, string> {
  const out = new Map<number, string>();
  for (const t of sheet.tables) if (t.header) t.columns.forEach((c, i) => out.set(cellKey(t.rect.r1, t.rect.c1 + i), c.name));
  return out;
}

const CONSTANT = /^(-?\d+(\.\d+)?(e[+-]?\d+)?|TRUE|FALSE|#[A-Z/0!]+[!?]?|#N\/A)$/i;
const TOTALS: Record<string, number> = { average: 101, countNums: 102, count: 103, max: 104, min: 105, sum: 109, stdDev: 107, var: 110 };
/** A number typed in a table's total row. Excel allows only texts and formulas there, so the file says =5 for 5. */
export function totalConstant(sheet: Sheet, key: number, cell: { v: Value; f?: string; sp?: number }): string | undefined {
  if (cell.f !== undefined || cell.sp !== undefined || cell.v === null || typeof cell.v === 'string' || !sheet.tables.some((t) => t.totals && inTotals(t, key))) return undefined;
  return cell.v instanceof FErr ? cell.v.code : typeof cell.v === 'boolean' ? (cell.v ? 'TRUE' : 'FALSE') : Number.isFinite(cell.v) ? String(cell.v) : '#NUM!';
}
const inTotals = (t: Table, key: number): boolean => key >= cellKey(t.rect.r2, t.rect.c1) && key <= cellKey(t.rect.r2, t.rect.c2);

export function tableXml(wb: Workbook, sheet: Sheet, t: Table, id: number, formula: (f: string) => string): string {
  const { rect } = t;
  const first = rect.r1 + (t.header ? 1 : 0);
  let x = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="${id}" name="${esc(t.name)}" displayName="${esc(t.name)}" ref="${rectText(rect)}"`;
  if (!t.header) x += ' headerRowCount="0"';
  x += t.totals ? ' totalsRowCount="1">' : ' totalsRowShown="0">';
  const on = sheet.filter && filterOn(sheet.filter.rect, t) ? filterBody(sheet.filter) : t.filter;
  if (t.header && on !== undefined) x += `<autoFilter ref="${rectText({ ...rect, r2: rect.r2 - (t.totals ? 1 : 0) })}"${on ? `>${on}</autoFilter>` : '/>'}`;
  x += `<tableColumns count="${t.columns.length}">`;
  t.columns.forEach((c, i) => {
    x += `<tableColumn id="${i + 1}" name="${esc(encodeName(c.name))}"`;
    const cell = t.totals ? sheet.get(rect.r2, rect.c1 + i) : undefined;
    const total = cell && (cell.f ?? totalConstant(sheet, cellKey(rect.r2, rect.c1 + i), cell));
    const known = c.attrs.totalsRowFunction;
    // the function named here has to be the one in the cell, or Excel refuses the file
    const fn = total === undefined ? undefined : TOTALS[known] && total.replace(/\s/g, '').toLowerCase() === `subtotal(${TOTALS[known]},${t.name}[${encodeName(c.name)}])`.replace(/\s/g, '').toLowerCase() ? known : 'custom';
    if (fn) x += ` totalsRowFunction="${esc(fn)}"`;
    else if (cell && cell.f === undefined && cell.sp === undefined && typeof cell.v === 'string' && cell.v) x += ` totalsRowLabel="${esc(encodeName(cell.v))}"`;
    const at = (f: string) => escText(formula(fileSRefs(wb, f, sheet, first, rect.c1 + i)));
    let body = c.calc !== undefined && !c.calc.includes('#REF!') ? `<calculatedColumnFormula>${at(c.calc)}</calculatedColumnFormula>` : '';
    if (fn === 'custom') body += `<totalsRowFormula>${escText(formula(fileSRefs(wb, total!, sheet, rect.r2, rect.c1 + i)))}</totalsRowFormula>`;
    x += body ? `>${body}</tableColumn>` : '/>';
  });
  x += '</tableColumns>';
  if (t.style) x += `<tableStyleInfo${attrText(t.style)}/>`;
  return x + '</table>';
}

export interface KeptDrawings {
  anchors: string;
  rels: string;
  charts: string[];
  nextId: number; // first free shape id
}
/** Kept drawings as anchors for the sheet's drawing part. Charts are numbered from firstChart. */
export function keptDrawings(sheet: Sheet, firstChart: number): KeptDrawings {
  const out: KeptDrawings = { anchors: '', rels: '', charts: [], nextId: 2 };
  let n = 0;
  for (const d of sheet.keep.drawings ?? []) {
    let raw = d.raw;
    const place = (tag: string, a: Anchor | undefined) => {
      if (!a) return;
      raw = raw.replace(new RegExp(`<([\\w.-]+:)?${tag}>[\\s\\S]*?</(?:[\\w.-]+:)?${tag}>`), (_m, p: string | undefined) => {
        const x = p ?? '';
        return `<${x}${tag}><${x}col>${a.c}</${x}col><${x}colOff>${a.dc}</${x}colOff><${x}row>${a.r}</${x}row><${x}rowOff>${a.dr}</${x}rowOff></${x}${tag}>`;
      });
    };
    place('from', d.from);
    place('to', d.to);
    const ids = new Map<string, string>();
    for (const p of d.parts) {
      const id = `rIdK${++n}`;
      ids.set(p.id, id);
      const type = p.type.includes('/') ? p.type : `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${p.type}`;
      let target = p.target ?? `../media/${p.media}`;
      if (p.chart !== undefined) {
        target = `../charts/chart${firstChart + out.charts.length}.xml`;
        out.charts.push(p.chart);
      }
      out.rels += `<Relationship Id="${id}" Type="${esc(type)}" Target="${esc(target)}"${p.target !== undefined && !p.target.startsWith('#') ? ' TargetMode="External"' : ''}/>`;
    }
    raw = raw.replace(/(\sr:\w+\s*=\s*")([^"]+)"/g, (m, a: string, id: string) => (ids.has(id) ? `${a}${ids.get(id)}"` : m));
    for (const m of raw.matchAll(/cNvPr\b[^>]*?\sid\s*=\s*"(\d+)"/g)) out.nextId = Math.max(out.nextId, parseInt(m[1], 10) + 1);
    out.anchors += raw;
  }
  return out;
}

/** Pictures used by the sheets that are still there, and the file types to declare. */
export function usedMedia(wb: Workbook): { files: [string, Uint8Array][]; types: [string, string][] } {
  const names = new Set<string>();
  for (const s of wb.sheets) for (const d of s.keep.drawings ?? []) for (const p of d.parts) if (p.media && wb.keep.media[p.media]) names.add(p.media);
  const types = new Map<string, string>();
  for (const n of names) types.set(extOf(n), IMAGE_TYPES[extOf(n)] ?? 'application/octet-stream');
  return { files: Array.from(names).map((n) => [`xl/media/${n}`, wb.keep.media[n]]), types: Array.from(types) };
}
