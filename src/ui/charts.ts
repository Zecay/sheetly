// Charts on the sheet: an HTML layer over the grid with one canvas per chart. Click to select, drag to move,
// drag a handle to resize, Delete to remove, double-click (or right-click) to edit.
import { MAX_COLS, MAX_ROWS, Rect, parseRect, rectText } from '../core/addr';
import { CHART_TYPES, chartData, newChart, seriesFromRange } from '../core/chart';
import { Chart, ChartType } from '../core/model';
import { currentRegion } from '../core/ops';
import type { App } from './app';
import { CHART_DARK, CHART_LIGHT, drawChart } from './chartdraw';
import { h, messageBox, openDialog, showMenu } from './dom';

interface Box {
  el: HTMLElement;
  canvas: HTMLCanvasElement;
  key: string;
}

const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;
type Handle = (typeof HANDLES)[number];
const MIN_SIZE = 60;

export class ChartLayer {
  private layer: HTMLElement;
  private boxes = new Map<number, Box>();
  private selected: number | null = null;
  private dragging = false;

  constructor(private app: App) {
    this.layer = h('div', { class: 'chart-layer' });
    app.grid.area.append(this.layer);
    // keys for the selected chart, wherever focus is (ribbon clicks hand focus back to the grid)
    window.addEventListener(
      'keydown',
      (e) => {
        const id = this.selected;
        if (id === null || document.querySelector('.dlg-backdrop, .menu')) return;
        const t = e.target as HTMLElement;
        if (t.closest?.('input, textarea, select, [contenteditable="true"]') && !t.closest('.grid-input, #grid-area')) return;
        if (e.key === 'Delete' || e.key === 'Backspace') this.remove(id);
        else if (e.key === 'Escape') this.select(null);
        else if (e.key === 'Enter') this.edit(id);
        else if (e.ctrlKey || e.metaKey || e.altKey || e.key.startsWith('F')) return; // shortcuts (undo, save…) still work
        else if (e.key.length !== 1 && !e.key.startsWith('Arrow')) return;
        e.preventDefault();
        e.stopImmediatePropagation();
      },
      true,
    );
    // a click anywhere else drops the chart selection
    document.addEventListener(
      'pointerdown',
      (e) => {
        if (this.selected !== null && !(e.target as HTMLElement).closest?.('.chart-box, .menu, .dlg-backdrop')) this.select(null);
      },
      true,
    );
  }

  private chart(id: number): Chart | undefined {
    return this.app.sheet.charts.find((c) => c.id === id);
  }

  /** Called after every grid paint: place the charts of the active sheet and redraw the ones that changed. */
  sync(): void {
    if (this.dragging) return;
    const g = this.app.grid;
    const sheet = this.app.sheet;
    const z = g.zoom;
    this.layer.style.left = g.hw + 'px';
    this.layer.style.top = g.hh + 'px';
    const seen = new Set<number>();
    for (const ch of sheet.charts) {
      seen.add(ch.id);
      let box = this.boxes.get(ch.id);
      if (!box) {
        box = this.makeBox(ch.id);
        this.boxes.set(ch.id, box);
        this.layer.append(box.el);
      }
      const x = g.colX(Math.min(ch.at.c, MAX_COLS - 1)) + ch.at.dx * z - g.hw;
      const y = g.rowY(Math.min(ch.at.r, MAX_ROWS - 1)) + ch.at.dy * z - g.hh;
      const w = Math.max(MIN_SIZE, ch.w) * z;
      const hgt = Math.max(MIN_SIZE, ch.h) * z;
      Object.assign(box.el.style, { left: x + 'px', top: y + 'px', width: w + 'px', height: hgt + 'px' });
      box.el.classList.toggle('sel', this.selected === ch.id);
      const dpr = window.devicePixelRatio || 1;
      const key = `${JSON.stringify({ ...ch, raw: undefined, rawState: undefined })}|${this.app.wb.dataVersion}|${z}|${dpr}|${this.app.dark}|${sheet.id}`;
      if (key !== box.key) {
        box.key = key;
        this.paint(box, ch, w, hgt, dpr);
      }
    }
    for (const [id, box] of this.boxes)
      if (!seen.has(id)) {
        box.el.remove();
        this.boxes.delete(id);
        if (this.selected === id) this.selected = null;
      }
  }

  private paint(box: Box, ch: Chart, w: number, hgt: number, dpr: number): void {
    const cv = box.canvas;
    cv.width = Math.max(1, Math.round(w * dpr));
    cv.height = Math.max(1, Math.round(hgt * dpr));
    cv.style.width = w + 'px';
    cv.style.height = hgt + 'px';
    const ctx = cv.getContext('2d');
    if (!ctx) return;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    const z = this.app.grid.zoom;
    ctx.scale(z, z);
    try {
      drawChart(ctx, ch, chartData(this.app.wb, ch), w / z, hgt / z, this.app.dark ? CHART_DARK : CHART_LIGHT);
    } catch {
      /* a chart that cannot be drawn stays blank rather than breaking the sheet */
    }
  }

  select(id: number | null): void {
    this.selected = id;
    for (const [k, b] of this.boxes) b.el.classList.toggle('sel', k === id);
    if (id !== null) this.boxes.get(id)?.el.focus({ preventScroll: true });
    else if (document.activeElement?.closest?.('.chart-box')) this.app.grid.focusGrid();
  }

  private makeBox(id: number): Box {
    const canvas = h('canvas', {}) as HTMLCanvasElement;
    const el = h('div', { class: 'chart-box', tabindex: '-1' }, canvas, ...HANDLES.map((k) => h('div', { class: 'ch-h ch-' + k, 'data-h': k })));
    el.addEventListener('pointerdown', (e) => this.onPointerDown(e, id, el));
    // keep the grid's own mouse and touch handling (cell selection, editing, panning) off the chart
    el.addEventListener('dblclick', (e) => {
      e.stopPropagation();
      this.edit(id);
    });
    for (const t of ['mousedown', 'touchstart', 'touchmove', 'touchend'] as const) el.addEventListener(t, (e) => e.stopPropagation());
    el.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      e.stopPropagation();
      this.select(id);
      this.menu(id, e.clientX, e.clientY);
    });
    // scrolling over a chart scrolls the sheet
    el.addEventListener(
      'wheel',
      (e) => {
        e.preventDefault();
        this.app.grid.area.dispatchEvent(new WheelEvent('wheel', { deltaX: e.deltaX, deltaY: e.deltaY, deltaMode: e.deltaMode, ctrlKey: e.ctrlKey, metaKey: e.metaKey, shiftKey: e.shiftKey, clientX: e.clientX, clientY: e.clientY, cancelable: true }));
      },
      { passive: false },
    );
    return { el, canvas, key: '' };
  }

  private onPointerDown(e: PointerEvent, id: number, el: HTMLElement): void {
    if (e.button !== 0) return;
    const ch = this.chart(id);
    if (!ch) return;
    e.preventDefault();
    e.stopPropagation();
    this.select(id);
    const handle = (e.target as HTMLElement).dataset.h as Handle | undefined;
    const z = this.app.grid.zoom;
    const sx = e.clientX;
    const sy = e.clientY;
    const x0 = parseFloat(el.style.left);
    const y0 = parseFloat(el.style.top);
    const w0 = parseFloat(el.style.width);
    const h0 = parseFloat(el.style.height);
    let moved = false;
    let geo = { x: x0, y: y0, w: w0, h: h0 };
    el.setPointerCapture(e.pointerId);
    this.dragging = true;
    const onMove = (ev: PointerEvent) => {
      const dx = ev.clientX - sx;
      const dy = ev.clientY - sy;
      if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return;
      moved = true;
      let { x, y, w, h: hh } = { x: x0, y: y0, w: w0, h: h0 };
      const min = MIN_SIZE * z;
      if (!handle) {
        x += dx;
        y += dy;
      } else {
        if (handle.includes('e')) w = Math.max(min, w0 + dx);
        if (handle.includes('s')) hh = Math.max(min, h0 + dy);
        if (handle.includes('w')) {
          w = Math.max(min, w0 - dx);
          x = x0 + (w0 - w);
        }
        if (handle.includes('n')) {
          hh = Math.max(min, h0 - dy);
          y = y0 + (h0 - hh);
        }
        // Shift keeps the shape when dragging a corner
        if (ev.shiftKey && handle.length === 2) {
          const k = Math.max(w / w0, hh / h0);
          const nw = w0 * k;
          const nh = h0 * k;
          if (handle.includes('w')) x = x0 + (w0 - nw);
          if (handle.includes('n')) y = y0 + (h0 - nh);
          w = nw;
          hh = nh;
        }
      }
      geo = { x, y, w, h: hh };
      Object.assign(el.style, { left: x + 'px', top: y + 'px', width: w + 'px', height: hh + 'px' });
      el.querySelector('canvas')!.style.width = w + 'px';
      el.querySelector('canvas')!.style.height = hh + 'px';
    };
    const onUp = () => {
      el.removeEventListener('pointermove', onMove);
      el.removeEventListener('pointerup', onUp);
      el.removeEventListener('pointercancel', onUp);
      this.dragging = false;
      if (moved) this.commitGeometry(id, (geo.x - x0) / z, (geo.y - y0) / z, geo.w / z, geo.h / z);
      else this.sync();
    };
    el.addEventListener('pointermove', onMove);
    el.addEventListener('pointerup', onUp);
    el.addEventListener('pointercancel', onUp);
  }

  /** Apply a move (in sheet px) and a new size to the chart's cell anchor, as one undo step. */
  private commitGeometry(id: number, mx: number, my: number, w: number, hgt: number): void {
    const sheet = this.app.sheet;
    const ch = sheet.charts.find((x) => x.id === id);
    if (!ch) return;
    const x = Math.max(0, sheet.cols.top(ch.at.c) + ch.at.dx + mx);
    const y = Math.max(0, sheet.rows.top(ch.at.r) + ch.at.dy + my);
    const c = Math.min(MAX_COLS - 1, sheet.cols.at(x, MAX_COLS));
    const r = Math.min(MAX_ROWS - 1, sheet.rows.at(y, MAX_ROWS));
    const at = { r, c, dx: Math.round(Math.max(0, x - sheet.cols.top(c))), dy: Math.round(Math.max(0, y - sheet.rows.top(r))) };
    this.app.wb.transact(
      'Move chart',
      () => {
        ch.at = at;
        ch.w = Math.round(w);
        ch.h = Math.round(hgt);
      },
      true,
    );
    this.select(id);
  }

  remove(id: number): void {
    const sheet = this.app.sheet;
    this.app.wb.transact('Delete chart', () => {
      sheet.charts = sheet.charts.filter((c) => c.id !== id);
    }, true);
    this.select(null);
  }

  private menu(id: number, x: number, y: number): void {
    const ch = this.chart(id);
    if (!ch) return;
    showMenu(x, y, [
      { label: 'Edit Chart…', cmd: () => this.edit(id) },
      { label: 'Change Chart Type', submenu: CHART_TYPES.map((t) => ({ label: t.name, checked: ch.type === t.type, cmd: () => this.update(id, 'Change chart type', (c) => (c.type = t.type)) })) },
      { label: ch.legend ? 'Hide Legend' : 'Show Legend', cmd: () => this.update(id, 'Legend', (c) => (c.legend = !c.legend)) },
      { sep: true },
      { label: 'Delete Chart', cmd: () => this.remove(id) },
    ]);
  }

  private update(id: number, label: string, fn: (c: Chart) => void): void {
    const sheet = this.app.sheet;
    this.app.wb.transact(label, () => {
      const ch = sheet.charts.find((c) => c.id === id);
      if (ch) fn(ch);
    }, true);
  }

  /** Insert a chart of the selected cells (or the block of data around the active cell). */
  insert(type: ChartType): void {
    const app = this.app;
    const sheet = app.sheet;
    let rect: Rect = app.grid.range;
    if (rect.r1 === rect.r2 && rect.c1 === rect.c2) rect = currentRegion(sheet, rect.r1, rect.c1);
    if (rect.r2 - rect.r1 > 100000 || rect.c2 - rect.c1 > 1000) rect = { ...rect, r2: Math.min(rect.r2, sheet.maxRow), c2: Math.min(rect.c2, sheet.maxCol) };
    const ch = newChart(app.wb, sheet, rect, type, { r: rect.r1, c: Math.min(MAX_COLS - 1, rect.c2 + 2) });
    if (!ch) {
      void messageBox('Sheetly', 'Select the cells with the numbers you want to chart (with their labels), then pick a chart type.');
      return;
    }
    // don't hide an earlier chart: step down and right past any chart already at this spot
    while (sheet.charts.some((c) => c.at.r === ch.at.r && c.at.c === ch.at.c && Math.abs(c.at.dx - ch.at.dx) < 8 && Math.abs(c.at.dy - ch.at.dy) < 8)) {
      ch.at.dx += 24;
      ch.at.dy += 24;
    }
    app.wb.transact('Insert chart', () => sheet.charts.push(ch), true);
    app.grid.scrollIntoView(ch.at.r, ch.at.c);
    requestAnimationFrame(() => this.select(ch.id));
  }

  /** The chart dialog: type, title, data range, series direction, legend. */
  edit(id: number): void {
    const app = this.app;
    const sheet = app.sheet;
    const ch = this.chart(id);
    if (!ch) return;
    const type = h('select', { class: 'txt' }, ...CHART_TYPES.map((t) => h('option', { value: t.type, selected: t.type === ch.type }, t.name))) as HTMLSelectElement;
    const grouping = h('select', { class: 'txt' }, h('option', { value: '', selected: !ch.grouping }, 'Side by side'), h('option', { value: 'stacked', selected: ch.grouping === 'stacked' }, 'Stacked'), h('option', { value: 'percent', selected: ch.grouping === 'percent' }, '100% stacked')) as HTMLSelectElement;
    const title = h('input', { class: 'txt', type: 'text', value: ch.title ?? '', placeholder: '(none)' }) as HTMLInputElement;
    // the data range: the block covering every series on this sheet
    const refs = ch.series.flatMap((s) => [s.val, s.cat, typeof s.name === 'object' ? s.name : undefined]).filter((x): x is NonNullable<typeof x> => !!x && x.sheet === sheet.id);
    const cover = refs.length ? refs.map((r) => r.rect).reduce((a, b) => ({ r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) })) : null;
    const range = h('input', { class: 'txt', type: 'text', value: cover ? rectText(cover) : '', spellcheck: 'false' }) as HTMLInputElement;
    const firstVal = ch.series[0]?.val.rect;
    const wasRows = !!firstVal && firstVal.r1 === firstVal.r2 && firstVal.c2 > firstVal.c1;
    const byRows = h('select', { class: 'txt' }, h('option', { value: 'cols', selected: !wasRows }, 'Columns'), h('option', { value: 'rows', selected: wasRows }, 'Rows')) as HTMLSelectElement;
    const legend = h('input', { type: 'checkbox', checked: ch.legend }) as HTMLInputElement;
    const syncGrouping = () => (grouping.disabled = !['column', 'bar', 'line', 'area'].includes(type.value));
    type.addEventListener('change', syncGrouping);
    syncGrouping();
    const row = (label: string, el: HTMLElement) => h('div', { class: 'chart-row' }, h('label', { class: 'lbl' }, label), el);
    openDialog({
      title: 'Chart',
      width: 380,
      content: h('div', { class: 'chart-dlg' },
        row('Chart type:', type),
        row('Bars and lines:', grouping),
        row('Title:', title),
        row('Data range:', range),
        row('Series in:', byRows),
        h('label', { class: 'rb-check' }, legend, 'Show legend'),
      ),
      buttons: [
        {
          label: 'OK',
          primary: true,
          onClick: () => {
            const text = range.value.trim().replace(/^=/, '').replace(/\$/g, '').replace(/^.*!/, '');
            const rect = text ? parseRect(text) : cover;
            if (!rect) {
              void messageBox('Sheetly', 'The data range is not valid. Type a range like A1:C10.');
              return false;
            }
            const changedRange = !cover || rectText(rect) !== rectText(cover) || (byRows.value === 'rows') !== wasRows;
            const series = changedRange ? seriesFromRange(app.wb, sheet, rect, byRows.value === 'rows') : null;
            if (series && !series.length) {
              void messageBox('Sheetly', 'There are no numbers in that range to chart.');
              return false;
            }
            this.update(id, 'Edit chart', (c) => {
              c.type = type.value as ChartType;
              c.grouping = grouping.disabled || !grouping.value ? undefined : (grouping.value as 'stacked' | 'percent');
              // empty keeps the automatic title (a single series' name) unless there was a typed title to clear
              c.title = title.value.trim() || (ch.title === undefined ? undefined : '');
              c.legend = legend.checked;
              if (series) c.series = series;
            });
          },
        },
        { label: 'Cancel' },
      ],
    });
  }
}
