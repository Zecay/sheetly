// Draws a chart on a canvas: column, bar, line, area, pie, doughnut and scatter.
import type { ChartData } from '../core/chart';
import type { Chart } from '../core/model';
import { formatValue } from '../core/numfmt';

export interface ChartColors {
  bg: string;
  text: string;
  muted: string;
  grid: string;
  axis: string;
}

export const CHART_LIGHT: ChartColors = { bg: '#ffffff', text: '#404040', muted: '#595959', grid: '#d9d9d9', axis: '#bfbfbf' };
export const CHART_DARK: ChartColors = { bg: '#262626', text: '#e6e6e6', muted: '#bdbdbd', grid: '#404040', axis: '#595959' };

const FONT = 'Calibri, Carlito, "Segoe UI", "Helvetica Neue", "Liberation Sans", Arial, sans-serif';

/** Round axis bounds and a step of 1, 2 or 5 x 10^n. */
export function niceScale(min: number, max: number, maxTicks = 8): { lo: number; hi: number; step: number } {
  if (!Number.isFinite(min) || !Number.isFinite(max)) return { lo: 0, hi: 1, step: 0.2 };
  if (min === max) {
    if (min === 0) return { lo: 0, hi: 1, step: 0.2 };
    const pad = Math.abs(min) * 0.1;
    min -= pad;
    max += pad;
  }
  const span = max - min;
  const raw = span / Math.max(2, maxTicks);
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const norm = raw / mag;
  const step = (norm <= 1 ? 1 : norm <= 2 ? 2 : norm <= 2.5 ? 2.5 : norm <= 5 ? 5 : 10) * mag;
  const lo = Math.floor(min / step + 1e-9) * step;
  const hi = Math.ceil(max / step - 1e-9) * step;
  return { lo, hi: hi === lo ? lo + step : hi, step };
}

function axisLabel(v: number, fmt: string | undefined, percent: boolean): string {
  if (percent) return Math.round(v * 100) + '%';
  if (fmt && fmt !== 'General' && !/[dmyhs]/i.test(fmt.replace(/"[^"]*"/g, ''))) {
    try {
      return formatValue(v, fmt).text;
    } catch {
      /* fall through */
    }
  }
  const a = Math.abs(v);
  if (a >= 1e9) return +(v / 1e9).toFixed(2) + 'B';
  if (a >= 1e6) return +(v / 1e6).toFixed(2) + 'M';
  if (a >= 1e4) return Math.round(v).toLocaleString('en-US');
  return String(+v.toPrecision(6));
}

function ellipsis(ctx: CanvasRenderingContext2D, s: string, w: number): string {
  if (ctx.measureText(s).width <= w) return s;
  let lo = 0;
  let hi = s.length;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (ctx.measureText(s.slice(0, mid) + '…').width <= w) lo = mid;
    else hi = mid - 1;
  }
  return lo ? s.slice(0, lo) + '…' : '';
}

/** Draw the chart into a w x h box (CSS px) on ctx, already scaled for the device pixel ratio. */
export function drawChart(ctx: CanvasRenderingContext2D, chart: Chart, data: ChartData, w: number, h: number, col: ChartColors): void {
  ctx.save();
  ctx.fillStyle = col.bg;
  ctx.fillRect(0, 0, w, h);
  ctx.textBaseline = 'middle';
  const pad = 10;
  let top = pad;
  let bottom = h - pad;
  const left = pad;
  const right = w - pad;
  // title
  if (data.title) {
    ctx.font = `600 15px ${FONT}`;
    ctx.fillStyle = col.text;
    ctx.textAlign = 'center';
    ctx.fillText(ellipsis(ctx, data.title, w - 2 * pad), w / 2, top + 10);
    top += 28;
  }
  const pie = chart.type === 'pie' || chart.type === 'doughnut';
  // legend (bottom)
  const legendItems = pie ? data.cats.map((name, i) => ({ name, color: pieColor(data, i) })) : data.series.map((s) => ({ name: s.name, color: s.color }));
  if (chart.legend && legendItems.length) {
    ctx.font = `12px ${FONT}`;
    const items = legendItems.slice(0, 40).map((it) => ({ ...it, label: ellipsis(ctx, it.name, 140) }));
    const widths = items.map((it) => 14 + ctx.measureText(it.label).width + 14);
    const lines: { items: typeof items; width: number }[] = [];
    let cur: typeof items = [];
    let cw = 0;
    items.forEach((it, i) => {
      if (cur.length && cw + widths[i] > w - 2 * pad) {
        lines.push({ items: cur, width: cw });
        cur = [];
        cw = 0;
      }
      cur.push(it);
      cw += widths[i];
    });
    if (cur.length) lines.push({ items: cur, width: cw });
    const shown = lines.slice(0, 3);
    let y = bottom - (shown.length - 1) * 18 - 6;
    bottom = y - 14;
    ctx.textAlign = 'left';
    for (const line of shown) {
      let x = (w - line.width) / 2;
      for (const it of line.items) {
        ctx.fillStyle = it.color;
        if (chart.type === 'line' || chart.type === 'scatter') ctx.fillRect(x, y - 1.5, 12, 3);
        else ctx.fillRect(x + 2, y - 4, 8, 8);
        ctx.fillStyle = col.muted;
        ctx.fillText(it.label, x + 14, y);
        x += 14 + ctx.measureText(it.label).width + 14;
      }
      y += 18;
    }
  }
  if (bottom - top < 30 || right - left < 40) {
    ctx.restore();
    return;
  }
  if (pie) drawPie(ctx, chart, data, left, top, right, bottom, col);
  else drawAxes(ctx, chart, data, left, top, right, bottom, col);
  ctx.restore();
}

function pieColor(data: ChartData, i: number): string {
  const s = data.series[0];
  void s;
  const base = ['#4472c4', '#ed7d31', '#a5a5a5', '#ffc000', '#5b9bd5', '#70ad47', '#264478', '#9e480e', '#636363', '#997300', '#255e91', '#43682b'];
  return base[i % base.length];
}

function drawPie(ctx: CanvasRenderingContext2D, chart: Chart, data: ChartData, l: number, t: number, r: number, b: number, col: ChartColors) {
  const s = data.series[0];
  if (!s) return;
  const vals = s.values.map((v) => (v !== null && v > 0 ? v : 0));
  const total = vals.reduce((a, v) => a + v, 0);
  const cx = (l + r) / 2;
  const cy = (t + b) / 2;
  const rad = Math.max(10, Math.min(r - l, b - t) / 2 - 4);
  if (total <= 0) {
    ctx.strokeStyle = col.grid;
    ctx.beginPath();
    ctx.arc(cx, cy, rad, 0, Math.PI * 2);
    ctx.stroke();
    return;
  }
  let a0 = -Math.PI / 2;
  vals.forEach((v, i) => {
    if (!v) return;
    const a1 = a0 + (v / total) * Math.PI * 2;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, rad, a0, a1);
    ctx.closePath();
    ctx.fillStyle = pieColor(data, i);
    ctx.fill();
    ctx.strokeStyle = col.bg;
    ctx.lineWidth = 1.5;
    ctx.stroke();
    a0 = a1;
  });
  if (chart.type === 'doughnut') {
    ctx.beginPath();
    ctx.arc(cx, cy, rad * 0.5, 0, Math.PI * 2);
    ctx.fillStyle = col.bg;
    ctx.fill();
  }
  // percent labels on big slices
  ctx.font = `600 11px ${FONT}`;
  ctx.textAlign = 'center';
  ctx.fillStyle = '#ffffff';
  a0 = -Math.PI / 2;
  vals.forEach((v) => {
    if (!v) return;
    const frac = v / total;
    const mid = a0 + frac * Math.PI;
    a0 += frac * Math.PI * 2;
    if (frac < 0.05) return;
    const rr = chart.type === 'doughnut' ? rad * 0.75 : rad * 0.62;
    ctx.fillText(Math.round(frac * 100) + '%', cx + Math.cos(mid) * rr, cy + Math.sin(mid) * rr);
  });
}

function drawAxes(ctx: CanvasRenderingContext2D, chart: Chart, data: ChartData, l: number, t: number, r: number, b: number, col: ChartColors) {
  const horizontal = chart.type === 'bar';
  const stacked = chart.grouping === 'stacked' || chart.grouping === 'percent';
  const percent = chart.grouping === 'percent';
  const n = Math.max(1, ...data.series.map((s) => s.values.length));
  const scatterX = chart.type === 'scatter' && data.xs && data.xs.some((x) => x !== null);
  // value range
  let min = Infinity;
  let max = -Infinity;
  if (stacked) {
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      let tot = 0;
      for (const s of data.series) {
        const v = s.values[i] ?? 0;
        if (v >= 0) pos += v;
        else neg += v;
        tot += Math.abs(v);
      }
      if (percent) {
        max = Math.max(max, tot ? pos / tot : 0);
        min = Math.min(min, tot ? neg / tot : 0);
      } else {
        max = Math.max(max, pos);
        min = Math.min(min, neg);
      }
    }
  } else
    for (const s of data.series)
      for (const v of s.values)
        if (v !== null) {
          min = Math.min(min, v);
          max = Math.max(max, v);
        }
  if (min === Infinity) {
    min = 0;
    max = 1;
  }
  if (chart.type !== 'scatter' && chart.type !== 'line') {
    min = Math.min(0, min);
    max = Math.max(0, max);
  } else if (min > 0 && min < max * 0.6) min = 0;
  const vs = percent ? { lo: Math.min(0, Math.floor(min * 10) / 10), hi: Math.max(0, Math.ceil(max * 10) / 10) || 1, step: 0.1 } : niceScale(min, max, horizontal ? Math.max(3, Math.floor((r - l) / 80)) : Math.max(3, Math.floor((b - t) / 40)));
  if (percent && (vs.hi - vs.lo) / vs.step > 10) vs.step = 0.2;
  // leave room above the tallest bar or point, like Excel
  if (!percent && max > 0 && vs.hi - max < vs.step * 0.05) vs.hi += vs.step;
  if (!percent && min < 0 && min - vs.lo < vs.step * 0.05) vs.lo -= vs.step;
  // x scale for scatter
  let xs = { lo: 0, hi: 1, step: 1 };
  if (scatterX) {
    const vals = data.xs!.filter((x): x is number => x !== null);
    xs = niceScale(vals.reduce((a, v) => Math.min(a, v), Infinity), vals.reduce((a, v) => Math.max(a, v), -Infinity), Math.max(3, Math.floor((r - l) / 80)));
  }
  ctx.font = `11px ${FONT}`;
  // value-axis labels width / category labels height
  const valLabels: { v: number; text: string }[] = [];
  for (let v = vs.lo, k = 0; v <= vs.hi + vs.step / 1000 && k < 60; v += vs.step, k++) valLabels.push({ v, text: axisLabel(+v.toPrecision(12), data.fmt, percent) });
  const valW = Math.max(...valLabels.map((x) => ctx.measureText(x.text).width));
  const catTexts = scatterX ? [] : data.cats.slice(0, n);
  let pl = l;
  let pb = b;
  let catRot = false;
  if (horizontal) {
    const cw = Math.min((r - l) * 0.35, Math.max(0, ...catTexts.map((c) => ctx.measureText(c).width)));
    pl = l + cw + 8;
    pb = b - 16;
  } else {
    pl = l + valW + 8;
    const slot = (r - pl) / n;
    const widest = Math.max(0, ...catTexts.map((c) => ctx.measureText(c).width));
    catRot = !scatterX && widest > slot - 4 && n > 1;
    pb = b - (catRot ? Math.min(60, widest * 0.72 + 10) : 18);
  }
  const pr = r;
  const pt = t + 4;
  if (pr - pl < 20 || pb - pt < 20) return;
  const valPos = (v: number) => (horizontal ? pl + ((v - vs.lo) / (vs.hi - vs.lo)) * (pr - pl) : pb - ((v - vs.lo) / (vs.hi - vs.lo)) * (pb - pt));
  // gridlines + value labels
  ctx.lineWidth = 1;
  ctx.fillStyle = col.muted;
  for (const lab of valLabels) {
    const p = Math.round(valPos(lab.v)) + 0.5;
    ctx.strokeStyle = Math.abs(lab.v) < vs.step / 1000 ? col.axis : col.grid;
    ctx.beginPath();
    if (horizontal) {
      ctx.moveTo(p, pt);
      ctx.lineTo(p, pb);
    } else {
      ctx.moveTo(pl, p);
      ctx.lineTo(pr, p);
    }
    ctx.stroke();
    if (horizontal) {
      ctx.textAlign = 'center';
      ctx.fillText(lab.text, p, pb + 9);
    } else {
      ctx.textAlign = 'right';
      ctx.fillText(lab.text, pl - 6, p);
    }
  }
  // category axis line
  ctx.strokeStyle = col.axis;
  ctx.beginPath();
  if (horizontal) {
    ctx.moveTo(pl + 0.5, pt);
    ctx.lineTo(pl + 0.5, pb);
  } else {
    const zero = Math.round(valPos(Math.max(vs.lo, Math.min(vs.hi, 0)))) + 0.5;
    ctx.moveTo(pl, zero);
    ctx.lineTo(pr, zero);
  }
  ctx.stroke();
  // category labels
  const catLen = horizontal ? pb - pt : pr - pl;
  const slot = catLen / n;
  const catPos = (i: number) => (horizontal ? pt + slot * (i + 0.5) : pl + slot * (i + 0.5));
  ctx.fillStyle = col.muted;
  if (scatterX) {
    for (let v = xs.lo, k = 0; v <= xs.hi + xs.step / 1000 && k < 60; v += xs.step, k++) {
      const p = Math.round(pl + ((v - xs.lo) / (xs.hi - xs.lo)) * (pr - pl)) + 0.5;
      ctx.strokeStyle = col.grid;
      ctx.beginPath();
      ctx.moveTo(p, pt);
      ctx.lineTo(p, pb);
      ctx.stroke();
      ctx.textAlign = 'center';
      ctx.fillText(axisLabel(+v.toPrecision(12), undefined, false), p, pb + 9);
    }
  } else {
    const every = Math.max(1, Math.ceil((horizontal ? 14 : catRot ? 14 : 40) / Math.max(1, slot)));
    for (let i = 0; i < n; i += every) {
      const text = catTexts[i] ?? '';
      if (horizontal) {
        ctx.textAlign = 'right';
        ctx.fillText(ellipsis(ctx, text, pl - l - 8), pl - 6, catPos(i));
      } else if (catRot) {
        ctx.save();
        ctx.translate(catPos(i), pb + 6);
        ctx.rotate(-Math.PI / 4);
        ctx.textAlign = 'right';
        ctx.fillText(ellipsis(ctx, text, 80), 0, 0);
        ctx.restore();
      } else {
        ctx.textAlign = 'center';
        ctx.fillText(ellipsis(ctx, text, slot * every - 2), catPos(i), pb + 9);
      }
    }
  }
  // data
  ctx.save();
  ctx.beginPath();
  ctx.rect(pl - 4, pt - 4, pr - pl + 8, pb - pt + 8);
  ctx.clip();
  const ns = data.series.length;
  const totals = (i: number) => data.series.reduce((a, s) => a + Math.abs(s.values[i] ?? 0), 0);
  if (chart.type === 'column' || chart.type === 'bar') {
    const group = slot * 0.7;
    const bw = stacked ? group : group / Math.max(1, ns);
    const posAcc = new Array(n).fill(0);
    const negAcc = new Array(n).fill(0);
    data.series.forEach((s, k) => {
      ctx.fillStyle = s.color;
      for (let i = 0; i < n; i++) {
        let v = s.values[i];
        if (v === null || v === undefined) continue;
        if (percent) {
          const tot = totals(i);
          v = tot ? v / tot : 0;
        }
        let a: number;
        let z: number;
        if (stacked) {
          const base = v >= 0 ? posAcc[i] : negAcc[i];
          a = valPos(base);
          z = valPos(base + v);
          if (v >= 0) posAcc[i] += v;
          else negAcc[i] += v;
        } else {
          a = valPos(Math.max(vs.lo, Math.min(vs.hi, 0)));
          z = valPos(v);
        }
        const c0 = (horizontal ? pt : pl) + slot * i + (slot - group) / 2 + (stacked ? 0 : bw * k);
        if (horizontal) ctx.fillRect(Math.min(a, z), c0, Math.abs(z - a), Math.max(1, bw - 1));
        else ctx.fillRect(c0, Math.min(a, z), Math.max(1, bw - 1), Math.abs(z - a));
      }
    });
  } else if (chart.type === 'line' || chart.type === 'area') {
    const acc = new Array(n).fill(0);
    const prevTop: number[][] = [];
    data.series.forEach((s, k) => {
      const pts: ([number, number] | null)[] = [];
      for (let i = 0; i < n; i++) {
        let v = s.values[i];
        if (v === null || v === undefined) {
          pts.push(chart.type === 'area' || stacked ? [catPos(i), valPos(acc[i])] : null);
          continue;
        }
        if (percent) {
          const tot = totals(i);
          v = tot ? v / tot : 0;
        }
        if (stacked) {
          acc[i] += v;
          v = acc[i];
        }
        pts.push([catPos(i), valPos(v as number)]);
      }
      if (chart.type === 'area') {
        const base = stacked && k > 0 ? prevTop[k - 1] : null;
        ctx.beginPath();
        let started = false;
        pts.forEach((p, i) => {
          if (!p) return;
          if (!started) {
            ctx.moveTo(p[0], base ? base[i] : valPos(Math.max(vs.lo, 0)));
            started = true;
          }
          ctx.lineTo(p[0], p[1]);
        });
        for (let i = n - 1; i >= 0; i--) {
          const p = pts[i];
          if (!p) continue;
          ctx.lineTo(p[0], base ? base[i] : valPos(Math.max(vs.lo, 0)));
        }
        ctx.closePath();
        ctx.globalAlpha = stacked ? 0.9 : 0.6;
        ctx.fillStyle = s.color;
        ctx.fill();
        ctx.globalAlpha = 1;
        prevTop[k] = pts.map((p) => (p ? p[1] : valPos(0)));
      }
      ctx.strokeStyle = s.color;
      ctx.lineWidth = 2.25;
      ctx.beginPath();
      let pen = false;
      for (const p of pts) {
        if (!p) {
          pen = false;
          continue;
        }
        if (pen) ctx.lineTo(p[0], p[1]);
        else ctx.moveTo(p[0], p[1]);
        pen = true;
      }
      ctx.stroke();
      if (chart.type === 'line' && n <= 60) {
        ctx.fillStyle = s.color;
        for (const p of pts) {
          if (!p) continue;
          ctx.beginPath();
          ctx.arc(p[0], p[1], 2.8, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    });
  } else if (chart.type === 'scatter') {
    data.series.forEach((s) => {
      ctx.fillStyle = s.color;
      for (let i = 0; i < s.values.length; i++) {
        const v = s.values[i];
        if (v === null) continue;
        let x: number;
        if (scatterX) {
          const xv = data.xs![i];
          if (xv === null || xv === undefined) continue;
          x = pl + ((xv - xs.lo) / (xs.hi - xs.lo)) * (pr - pl);
        } else x = catPos(i);
        ctx.beginPath();
        ctx.arc(x, valPos(v), 3.5, 0, Math.PI * 2);
        ctx.fill();
      }
    });
  }
  ctx.restore();
}
