// Charts in .xlsx files: DrawingML drawing + chart parts. Writes what Sheetly draws and reads the common
// chart types from Excel (bar/column, line, area, pie, doughnut, scatter; 3-D and radar/bubble map to the closest).
import { MAX_COLS, MAX_ROWS, Rect, colName, parseRect } from './addr';
import { CHART_COLORS, refText } from './chart';
import { chartState, standaloneChart } from './keep';
import { keptDrawings } from './xlsxkeep';
import { Chart, ChartRef, ChartSeries, ChartType, Sheet, Workbook } from './model';
import { XNode, child, esc, escText, kids, parseXml } from './xml';

const EMU = 9525; // per px at 96 dpi
const C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function quoteSheet(name: string): string {
  return "'" + name.replace(/'/g, "''") + "'";
}

function refFormula(wb: Workbook, ref: ChartRef): string | null {
  const sheet = wb.sheetById(ref.sheet);
  if (!sheet) return null;
  const { r1, c1, r2, c2 } = ref.rect;
  const a = `$${colName(c1)}$${r1 + 1}`;
  const b = `$${colName(c2)}$${r2 + 1}`;
  return `${quoteSheet(sheet.name)}!${a}${r1 === r2 && c1 === c2 ? '' : ':' + b}`;
}

function cellsOf(wb: Workbook, ref: ChartRef): (number | string | null)[] {
  const sheet = wb.sheetById(ref.sheet);
  if (!sheet) return [];
  const out: (number | string | null)[] = [];
  const { r1, c1, r2, c2 } = ref.rect;
  for (let r = r1; r <= r2 && out.length < 4000; r++)
    for (let c = c1; c <= c2 && out.length < 4000; c++) {
      const v = sheet.get(r, c)?.v;
      out.push(typeof v === 'number' ? v : v === null || v === undefined ? null : String(v));
    }
  return out;
}

function numRef(wb: Workbook, ref: ChartRef, tag: string): string {
  const f = refFormula(wb, ref);
  if (!f) return '';
  const vals = cellsOf(wb, ref);
  const pts = vals.map((v, i) => (typeof v === 'number' && Number.isFinite(v) ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '')).join('');
  return `<c:${tag}><c:numRef><c:f>${escText(f)}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${pts}</c:numCache></c:numRef></c:${tag}>`;
}

function strRef(wb: Workbook, ref: ChartRef, tag: string): string {
  const f = refFormula(wb, ref);
  if (!f) return '';
  const vals = refText(wb, ref);
  return `<c:${tag}><c:strRef><c:f>${escText(f)}</c:f><c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${escText(v)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef></c:${tag}>`;
}

function seriesXml(wb: Workbook, ch: Chart, s: ChartSeries, k: number): string {
  const color = (s.color ?? CHART_COLORS[k % CHART_COLORS.length]).replace('#', '').toUpperCase();
  let x = `<c:ser><c:idx val="${k}"/><c:order val="${k}"/>`;
  if (typeof s.name === 'string') x += `<c:tx><c:v>${escText(s.name)}</c:v></c:tx>`;
  else if (s.name) x += strRef(wb, s.name, 'tx');
  const fill = `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
  const pie = ch.type === 'pie' || ch.type === 'doughnut';
  if (ch.type === 'line') x += `<c:spPr><a:ln w="28575" cap="rnd">${fill}<a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill}</c:spPr></c:marker>`;
  else if (ch.type === 'scatter') x += `<c:spPr><a:ln w="25400"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fill}</c:spPr></c:marker>`;
  else if (!pie) x += `<c:spPr>${fill}</c:spPr>`;
  if (ch.type === 'column' || ch.type === 'bar') x += '<c:invertIfNegative val="0"/>';
  if (ch.type === 'scatter') {
    if (s.cat) x += numRef(wb, s.cat, 'xVal');
    x += numRef(wb, s.val, 'yVal') + '<c:smooth val="0"/>';
  } else {
    if (s.cat) {
      const nums = cellsOf(wb, s.cat).every((v) => typeof v === 'number' || v === null);
      x += nums ? numRef(wb, s.cat, 'cat') : strRef(wb, s.cat, 'cat');
    }
    x += numRef(wb, s.val, 'val');
    if (ch.type === 'line') x += '<c:smooth val="0"/>';
  }
  return x + '</c:ser>';
}

export function chartXml(wb: Workbook, ch: Chart): string {
  const grouping = ch.grouping === 'stacked' ? 'stacked' : ch.grouping === 'percent' ? 'percentStacked' : null;
  const ser = ch.series.map((s, k) => seriesXml(wb, ch, s, k)).join('');
  const axIds = '<c:axId val="500000001"/><c:axId val="500000002"/>';
  let plot = '';
  const catAx = (pos: string, del = false) => `<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${del ? 1 : 0}"/><c:axPos val="${pos}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
  const valAx = (id: string, cross: string, pos: string, grid: boolean) => `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${grid ? '<c:majorGridlines/>' : ''}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:crossBetween val="${ch.type === 'scatter' ? 'midCat' : 'between'}"/></c:valAx>`;
  switch (ch.type) {
    case 'column':
    case 'bar':
      plot = `<c:barChart><c:barDir val="${ch.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping ?? 'clustered'}"/><c:varyColors val="0"/>${ser}<c:gapWidth val="150"/>${grouping ? '<c:overlap val="100"/>' : ''}${axIds}</c:barChart>`;
      plot += catAx(ch.type === 'bar' ? 'l' : 'b') + valAx('500000002', '500000001', ch.type === 'bar' ? 'b' : 'l', true);
      break;
    case 'line':
      plot = `<c:lineChart><c:grouping val="${grouping ?? 'standard'}"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${axIds}</c:lineChart>` + catAx('b') + valAx('500000002', '500000001', 'l', true);
      break;
    case 'area':
      plot = `<c:areaChart><c:grouping val="${grouping ?? 'standard'}"/><c:varyColors val="0"/>${ser}${axIds}</c:areaChart>` + catAx('b') + valAx('500000002', '500000001', 'l', true);
      break;
    case 'pie':
      plot = `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`;
      break;
    case 'doughnut':
      plot = `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
      break;
    case 'scatter':
      plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${axIds}</c:scatterChart>` + valAx('500000001', '500000002', 'b', false) + valAx('500000002', '500000001', 'l', true);
      break;
  }
  let title = '';
  if (ch.title) title = `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escText(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`;
  else if (ch.title === undefined && ch.series.length === 1 && ch.series[0].name) title = '<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>';
  else title = '<c:autoTitleDeleted val="1"/>';
  const legend = ch.legend ? '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>' : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${C_NS}" xmlns:a="${A_NS}" xmlns:r="${R_NS}"><c:roundedCorners val="0"/><c:chart>${title}<c:plotArea><c:layout/>${plot}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

/** Sheet px position -> cell + EMU offset. */
function cellAt(sheet: Sheet, axis: 'col' | 'row', px: number): { i: number; off: number } {
  const ax = axis === 'col' ? sheet.cols : sheet.rows;
  const max = axis === 'col' ? MAX_COLS : MAX_ROWS;
  const i = Math.min(max - 1, ax.at(Math.max(0, px), max));
  return { i, off: Math.max(0, Math.round((px - ax.top(i)) * EMU)) };
}

/** The drawing part (one anchor per chart) and its relationships. firstChart is the number of this sheet's first chart part. */
export function drawingParts(sheet: Sheet, firstChart: number): { drawing: string; rels: string; kept: string[] } {
  // pictures and shapes from the file go first, so charts stay on top as they are on screen
  const kept = keptDrawings(sheet, firstChart + sheet.charts.length);
  let anchors = kept.anchors;
  let rels = kept.rels;
  sheet.charts.forEach((ch, k) => {
    const x = sheet.cols.top(ch.at.c) + ch.at.dx;
    const y = sheet.rows.top(ch.at.r) + ch.at.dy;
    const from = { c: cellAt(sheet, 'col', x), r: cellAt(sheet, 'row', y) };
    const to = { c: cellAt(sheet, 'col', x + ch.w), r: cellAt(sheet, 'row', y + ch.h) };
    const pos = (p: typeof from) => `<xdr:col>${p.c.i}</xdr:col><xdr:colOff>${p.c.off}</xdr:colOff><xdr:row>${p.r.i}</xdr:row><xdr:rowOff>${p.r.off}</xdr:rowOff>`;
    anchors += `<xdr:twoCellAnchor editAs="oneCell"><xdr:from>${pos(from)}</xdr:from><xdr:to>${pos(to)}</xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${kept.nextId + k}" name="Chart ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="rId${k + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
    rels += `<Relationship Id="rId${k + 1}" Type="${R_NS}/chart" Target="../charts/chart${firstChart + k}.xml"/>`;
  });
  return {
    kept: kept.charts,
    drawing: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${A_NS}" xmlns:r="${R_NS}">${anchors}</xdr:wsDr>`,
    rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`,
  };
}

// ---------------------------------------------------------------- reading

function parseRef(wb: Workbook, home: Sheet, f: string | undefined): ChartRef | undefined {
  if (!f) return undefined;
  let t = f.trim().replace(/^\(|\)$/g, '');
  if (t.includes(',')) return undefined; // unions are not supported
  let sheet = home;
  const bang = t.lastIndexOf('!');
  if (bang >= 0) {
    let name = t.slice(0, bang);
    if (name.startsWith("'")) name = name.slice(1, -1).replace(/''/g, "'");
    const s = wb.sheetByName(name);
    if (!s) return undefined;
    sheet = s;
    t = t.slice(bang + 1);
  }
  const rect: Rect | null = parseRect(t.replace(/\$/g, ''));
  return rect ? { sheet: sheet.id, rect } : undefined;
}

function richText(n: XNode | undefined): string {
  if (!n) return '';
  let out = '';
  const walk = (x: XNode) => {
    if (x.tag === 't') out += x.text;
    else if (x.tag === 'p' && out) out += ' ';
    for (const k of x.children) walk(k);
  };
  walk(n);
  return out.trim();
}

function srgb(n: XNode | undefined): string | undefined {
  const fill = child(n, 'solidFill');
  const c = child(fill, 'srgbClr')?.attrs.val;
  return c && /^[0-9a-f]{6}$/i.test(c) ? '#' + c.toLowerCase() : undefined;
}

const TYPE_OF: Record<string, ChartType> = {
  barChart: 'column', bar3DChart: 'column', lineChart: 'line', line3DChart: 'line', stockChart: 'line', radarChart: 'line',
  areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut',
  scatterChart: 'scatter', bubbleChart: 'scatter',
};

export function readChart(wb: Workbook, home: Sheet, xml: string): Omit<Chart, 'id' | 'at' | 'w' | 'h'> | null {
  const space = parseXml(xml);
  if (space.tag !== 'chartSpace') return null;
  const chartN = child(space, 'chart');
  const plot = child(chartN, 'plotArea');
  if (!plot) return null;
  const tn = plot.children.find((x) => TYPE_OF[x.tag]);
  if (!tn) return null;
  let type = TYPE_OF[tn.tag];
  if (type === 'column' && child(tn, 'barDir')?.attrs.val === 'bar') type = 'bar';
  const g = child(tn, 'grouping')?.attrs.val;
  const grouping = g === 'stacked' ? 'stacked' : g === 'percentStacked' ? 'percent' : undefined;
  const series: ChartSeries[] = [];
  for (const s of kids(tn, 'ser')) {
    const valN = child(s, 'val') ?? child(s, 'yVal');
    const catN = child(s, 'cat') ?? child(s, 'xVal');
    const f = (n: XNode | undefined) => child(child(n, 'numRef') ?? child(n, 'strRef'), 'f')?.text;
    const val = parseRef(wb, home, f(valN));
    if (!val) continue;
    const ser: ChartSeries = { val };
    const cat = parseRef(wb, home, f(catN));
    if (cat) ser.cat = cat;
    const tx = child(s, 'tx');
    const txRef = parseRef(wb, home, child(child(tx, 'strRef'), 'f')?.text);
    if (txRef) ser.name = txRef;
    else if (child(tx, 'v')) ser.name = child(tx, 'v')!.text;
    const sp = child(s, 'spPr');
    const color = type === 'line' ? srgb(child(sp, 'ln')) ?? srgb(child(child(s, 'marker'), 'spPr')) : type === 'scatter' ? srgb(child(child(s, 'marker'), 'spPr')) ?? srgb(sp) : srgb(sp);
    if (color && type !== 'pie' && type !== 'doughnut') ser.color = color;
    series.push(ser);
  }
  if (!series.length) return null;
  const titleN = child(chartN, 'title');
  const deleted = child(chartN, 'autoTitleDeleted')?.attrs.val;
  let title: string | undefined;
  if (titleN) {
    const t = richText(child(titleN, 'tx'));
    title = t || undefined;
  } else if (deleted === '1' || deleted === 'true') title = '';
  return { type, grouping: type === 'pie' || type === 'doughnut' || type === 'scatter' ? undefined : grouping, title, legend: !!child(chartN, 'legend'), series };
}

/** Charts of a sheet: follows the sheet's drawing relationship to its anchors and chart parts. */
export function readSheetCharts(
  wb: Workbook,
  sheet: Sheet,
  root: XNode,
  sheetRels: XNode[],
  resolve: (base: string, target: string) => string,
  sheetPath: string,
  get: (name: string) => string | undefined,
): void {
  const did = child(root, 'drawing')?.attrs['r:id'] ?? child(root, 'drawing')?.attrs.id;
  if (!did) return;
  const rel = sheetRels.find((x) => x.attrs.Id === did);
  if (!rel) return;
  const drawingPath = resolve(sheetPath, rel.attrs.Target);
  const dxml = get(drawingPath);
  if (!dxml) return;
  const slash = drawingPath.lastIndexOf('/');
  const drelXml = get(`${drawingPath.slice(0, slash)}/_rels/${drawingPath.slice(slash + 1)}.rels`);
  const drels = drelXml ? kids(parseXml(drelXml), 'Relationship') : [];
  const wsDr = parseXml(dxml);
  if (wsDr.tag !== 'wsDr') return;
  const px = (emu: string | undefined) => (parseInt(emu ?? '0', 10) || 0) / EMU;
  let index = -1;
  for (const an of wsDr.children) {
    if (!/Anchor$/.test(an.tag)) continue;
    index++;
    const frame = child(an, 'graphicFrame');
    const chartRef = child(child(child(frame, 'graphic'), 'graphicData'), 'chart');
    const rid = chartRef?.attrs['r:id'] ?? chartRef?.attrs.id;
    const crel = rid ? drels.find((x) => x.attrs.Id === rid) : undefined;
    if (!crel) continue;
    const cxml = get(resolve(drawingPath, crel.attrs.Target));
    if (!cxml) continue;
    let c: ReturnType<typeof readChart> = null;
    try {
      c = readChart(wb, sheet, cxml);
    } catch {
      c = null;
    }
    if (!c) continue;
    // position
    const pt = (n: XNode | undefined) => ({
      c: Math.min(MAX_COLS - 1, parseInt(child(n, 'col')?.text ?? '0', 10) || 0),
      dx: px(child(n, 'colOff')?.text),
      r: Math.min(MAX_ROWS - 1, parseInt(child(n, 'row')?.text ?? '0', 10) || 0),
      dy: px(child(n, 'rowOff')?.text),
    });
    let at = { r: 0, c: 0, dx: 0, dy: 0 };
    let w = 480;
    let h = 288;
    if (an.tag === 'twoCellAnchor') {
      const f = pt(child(an, 'from'));
      const t = pt(child(an, 'to'));
      at = f;
      w = sheet.cols.top(t.c) + t.dx - (sheet.cols.top(f.c) + f.dx);
      h = sheet.rows.top(t.r) + t.dy - (sheet.rows.top(f.r) + f.dy);
    } else if (an.tag === 'oneCellAnchor') {
      at = pt(child(an, 'from'));
      const ext = child(an, 'ext');
      w = px(ext?.attrs.cx);
      h = px(ext?.attrs.cy);
    } else if (an.tag === 'absoluteAnchor') {
      const pos = child(an, 'pos');
      const ext = child(an, 'ext');
      const x = px(pos?.attrs.x);
      const y = px(pos?.attrs.y);
      const ci = sheet.cols.at(x, MAX_COLS);
      const ri = sheet.rows.at(y, MAX_ROWS);
      at = { c: ci, dx: x - sheet.cols.top(ci), r: ri, dy: y - sheet.rows.top(ri) };
      w = px(ext?.attrs.cx);
      h = px(ext?.attrs.cy);
    }
    const chart: Chart = { ...c, id: wb.nextChartId++, at: { r: at.r, c: at.c, dx: Math.round(at.dx), dy: Math.round(at.dy) }, w: Math.max(60, Math.round(w) || 480), h: Math.max(60, Math.round(h) || 288), anchor: index };
    chart.raw = standaloneChart(cxml);
    chart.rawState = chartState(chart);
    sheet.charts.push(chart);
  }
}

export { esc };
