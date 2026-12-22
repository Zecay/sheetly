// Things that belong to a cell besides its value: notes, links and dropdown lists, plus the dialogs of the Data tab.
import { MAX_COLS, MAX_ROWS, Rect, a1, colName, parseCell } from '../core/addr';
import { compareValues } from '../core/eval';
import { parseInput } from '../core/input';
import { DataValidation } from '../core/model';
import { formatValue } from '../core/numfmt';
import { applyInput, applyStyle, currentRegion, displayText } from '../core/ops';
import { shiftFormula } from '../core/parser';
import {
  Link, goalSeek, isSafeUrl, linkAt, linkRecordAt, listChoices, parseLink, removeDuplicates, ruleFormula, setValidation, splitOverwrites, splitText, textToColumns, validationAt,
} from '../core/tools';
import type { App } from './app';
import { detectHeader } from './app';
import { h, messageBox, openDialog, showPopup, closeMenus, toast } from './dom';
import { openUrl } from './fsapi';
import { icon } from './icons';
import { isMac } from './platform';

const LINK_COLOR = '#0563c1';
const oneCell = (r: number, c: number): Rect => ({ r1: r, c1: c, r2: r, c2: c });
const text = (value = '', width = '100%') => h('input', { type: 'text', class: 'txt', value, style: { width } }) as HTMLInputElement;
const label = (t: string) => h('label', { class: 'lbl' }, t);
const check = (t: string, checked: boolean) => {
  const i = h('input', { type: 'checkbox', checked }) as HTMLInputElement;
  return { i, el: h('label', { class: 'rb-check', style: { padding: '1px 0' } }, i, t) };
};
const pick = (options: [string, string][], value: string) => {
  const s = h('select', {}, options.map(([v, l]) => h('option', { value: v }, l))) as HTMLSelectElement;
  s.value = value;
  return s;
};

/** Hover box and dropdown arrow drawn over the grid. */
export class CellExtras {
  private tip = h('div', { class: 'cell-tip', style: { display: 'none' } });
  private arrow = h('button', { class: 'cell-drop', type: 'button', title: 'Pick from the list (Alt+Down)', tabindex: '-1', html: icon('chevron', 10), style: { display: 'none' } });
  private hovered = '';
  private timer = 0;

  constructor(private app: App) {
    const area = app.grid.area;
    area.append(this.tip, this.arrow);
    this.arrow.addEventListener('mousedown', (e) => {
      e.preventDefault();
      e.stopPropagation();
    });
    this.arrow.addEventListener('click', (e) => {
      e.stopPropagation();
      this.openList();
    });
    area.addEventListener('mouseleave', () => this.hover(null));
  }

  /** Called with the cell under the pointer, or null. */
  hover(at: { r: number; c: number } | null): void {
    const key = at ? at.r + ',' + at.c : '';
    if (key === this.hovered) return;
    this.hovered = key;
    clearTimeout(this.timer);
    this.tip.style.display = 'none';
    if (at) this.timer = window.setTimeout(() => this.showTip(at.r, at.c), 350);
    else this.sync();
  }

  private showTip(r: number, c: number): void {
    const { sheet, wb, grid } = this.app;
    if (grid.editor.active) return;
    const note = sheet.comments.find((n) => n.r === r && n.c === c);
    const link = linkAt(wb, sheet, r, c);
    if (!note && !link) return this.sync();
    const parts: HTMLElement[] = [];
    if (note) parts.push(h('div', { class: 'note' }, note.text));
    if (link) parts.push(h('div', {}, link.tip || link.url || link.place || '', h('div', { class: 'hint' }, `${isMac ? '⌘' : 'Ctrl'}+Click to open`)));
    this.place(r, c, parts);
  }

  private place(r: number, c: number, parts: HTMLElement[]): void {
    const { grid } = this.app;
    const box = grid.cellRect(r, c);
    this.tip.replaceChildren(...parts);
    this.tip.style.display = '';
    const area = grid.area;
    const x = Math.min(box.x + box.w + 8, area.clientWidth - this.tip.offsetWidth - 20);
    let y = box.y + 2;
    if (x < box.x + box.w) y = box.y + box.h + 6; // no room beside the cell
    this.tip.style.left = Math.max(2, x) + 'px';
    this.tip.style.top = Math.max(2, Math.min(y, area.clientHeight - this.tip.offsetHeight - 20)) + 'px';
  }

  /** After each paint: keep the arrow and the input message at the selected cell. */
  sync(): void {
    const { sheet, grid } = this.app;
    const { r, c } = grid.active;
    const v = grid.editor.active ? undefined : validationAt(sheet, r, c);
    const m = grid.expandForMerges(oneCell(r, c));
    const box = grid.rectPx(m);
    const seen = box.w > 0 && box.h > 0 && box.x + box.w > grid.hw && box.y + box.h > grid.hh && box.x + box.w < grid.area.clientWidth && box.y < grid.area.clientHeight;
    const list = !!v && v.attrs.type === 'list' && v.attrs.showDropDown !== '1' && v.attrs.showDropDown !== 'true';
    this.arrow.style.display = list && seen ? '' : 'none';
    if (list && seen) {
      const sz = Math.min(20, Math.max(14, box.h));
      Object.assign(this.arrow.style, { left: box.x + box.w + 1 + 'px', top: box.y + box.h - sz + 'px', width: sz + 'px', height: sz + 'px' });
    }
    if (this.hovered && this.tip.style.display !== 'none' && !this.tip.classList.contains('prompt')) return;
    const prompt = v && seen && on(v.attrs.showInputMessage) && (v.attrs.prompt || v.attrs.promptTitle);
    this.tip.classList.toggle('prompt', !!prompt);
    if (prompt) this.place(m.r2, m.c2, [h('div', {}, v!.attrs.promptTitle ? h('b', {}, v!.attrs.promptTitle) : null, h('div', { class: 'note' }, v!.attrs.prompt ?? ''))]);
    else this.tip.style.display = 'none';
  }

  /** Alt+Down: choices of the active cell. Returns false when it has none. */
  openList(): boolean {
    const { sheet, wb, grid } = this.app;
    const { r, c } = grid.active;
    const items = listChoices(wb, sheet, r, c);
    if (!items) return false;
    if (!items.length) {
      toast('This list has no choices.');
      return true;
    }
    const box = grid.rectPx(grid.expandForMerges(oneCell(r, c)));
    const ar = grid.area.getBoundingClientRect();
    const anchor = h('div', { style: { position: 'fixed', left: ar.left + box.x + 'px', top: ar.top + box.y + 'px', width: '0', height: box.h + 'px' } });
    document.body.append(anchor);
    const now = displayText(wb, sheet.get(r, c));
    let at = Math.max(0, items.indexOf(now));
    const rows = items.map((t, i) => {
      const el = h('div', { class: 'menu-item' }, h('span', { class: 'mi-label' }, t));
      el.addEventListener('mouseenter', () => mark(i));
      el.addEventListener('click', () => choose(i));
      return el;
    });
    const mark = (i: number) => {
      at = i;
      rows.forEach((el, k) => el.classList.toggle('on', k === i));
    };
    const done = () => {
      document.removeEventListener('keydown', keys, true);
      closeMenus();
      grid.focusGrid();
    };
    const choose = (i: number) => {
      done();
      const p = parseInput(items[i]);
      const bad = this.app.commitCell(r, c, p.f !== undefined ? "'" + items[i] : items[i]);
      if (bad) void messageBox('Sheetly', bad);
      grid.invalidate();
    };
    const keys = (e: KeyboardEvent) => {
      if (!rows[0].isConnected) {
        document.removeEventListener('keydown', keys, true);
        return;
      }
      if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
        mark(Math.max(0, Math.min(items.length - 1, at + (e.key === 'ArrowDown' ? 1 : -1))));
        rows[at].scrollIntoView({ block: 'nearest' });
      } else if (e.key === 'Enter' || e.key === 'Tab') choose(at);
      else if (e.key === 'Escape') done();
      else return;
      e.preventDefault();
      e.stopPropagation();
    };
    const wrap = h('div', { class: 'pick-list', style: { minWidth: Math.max(80, box.w) + 'px' } }, ...rows);
    showPopup(anchor, wrap);
    anchor.remove();
    mark(at);
    rows[at].scrollIntoView({ block: 'nearest' });
    document.addEventListener('keydown', keys, true);
    return true;
  }

  // ---------------------------------------------------------------- links

  openLink(r = this.app.grid.active.r, c = this.app.grid.active.c): boolean {
    const link = linkAt(this.app.wb, this.app.sheet, r, c);
    if (!link) return false;
    void follow(this.app, link);
    return true;
  }
}

const on = (v: string | undefined) => v === '1' || v === 'true';

async function follow(app: App, link: Link): Promise<void> {
  if (link.place) return app.goToText(link.place);
  const url = link.url ?? '';
  if (!isSafeUrl(url)) return void messageBox('Sheetly', `Sheetly only opens web and email links. This one points to:\n\n${url}`);
  try {
    await openUrl(url);
  } catch (e) {
    void messageBox('Sheetly', `The link could not be opened.\n\n${(e as Error)?.message ?? e}`);
  }
}

export function openLinkDialog(app: App): void {
  const { wb, sheet } = app;
  const rect = app.grid.expandForMerges(app.grid.range);
  const { r, c } = app.grid.active;
  const cell = sheet.get(r, c);
  const rec = linkRecordAt(sheet, r, c);
  const single = rect.r1 === rect.r2 && rect.c1 === rect.c2 || !!sheet.merges.find((m) => m.r1 === rect.r1 && m.c1 === rect.c1 && m.r2 === rect.r2 && m.c2 === rect.c2);
  const shown = text(displayText(wb, cell));
  const canType = single && cell?.f === undefined && (cell === undefined || cell.v === null || typeof cell.v === 'string');
  shown.disabled = !canType;
  const addr = text(rec ? (rec.target ?? '') + (rec.location ? '#' + rec.location : '') : '');
  addr.placeholder = 'https://example.com, name@example.com or Sheet2!A1';
  const err = h('div', { class: 'err' });
  openDialog({
    title: rec ? 'Edit Link' : 'Insert Link',
    width: 420,
    content: h('div', {}, label('Address:'), addr, label('Text to display:'), shown, err),
    buttons: [
      {
        label: 'OK',
        primary: true,
        onClick: () => {
          const link = parseLink(wb, sheet, addr.value);
          if (!link) {
            err.textContent = 'Type a web address, an email address or a cell reference.';
            return false;
          }
          if (link.url && !isSafeUrl(link.url)) {
            err.textContent = 'Only web (http, https) and email addresses can be linked.';
            return false;
          }
          const at = link.url ? link.url.indexOf('#') : -1;
          wb.transact('Insert link', () => {
            cutLinks(app, rect);
            sheet.hyperlinks.push({ rect: { ...rect }, target: link.url && at >= 0 ? link.url.slice(0, at) : link.url, location: link.place ?? (at >= 0 ? link.url!.slice(at + 1) : undefined), tooltip: rec?.tooltip });
            if (canType) {
              const t = shown.value || addr.value.trim();
              if (t !== displayText(wb, cell)) applyInput(wb, sheet, r, c, parseInput(t).f !== undefined || typeof parseInput(t).v !== 'string' ? "'" + t : t);
            }
            applyStyle(wb, sheet, rect, { color: LINK_COLOR, underline: true });
          }, true);
          app.grid.invalidate();
        },
      },
      ...(rec ? [{ label: 'Remove Link', onClick: () => removeLinks(app) }] : []),
      { label: 'Cancel' },
    ],
  });
  setTimeout(() => addr.focus(), 0);
}

function cutLinks(app: App, rect: Rect): void {
  const s = app.sheet;
  s.hyperlinks = s.hyperlinks.filter((x) => x.rect.r1 > rect.r2 || x.rect.r2 < rect.r1 || x.rect.c1 > rect.c2 || x.rect.c2 < rect.c1);
}

export function removeLinks(app: App): void {
  const { wb, sheet } = app;
  const rect = app.grid.expandForMerges(app.grid.range);
  if (!sheet.hyperlinks.some((x) => x.rect.r1 <= rect.r2 && x.rect.r2 >= rect.r1 && x.rect.c1 <= rect.c2 && x.rect.c2 >= rect.c1)) return;
  wb.transact('Remove link', () => {
    for (const x of sheet.hyperlinks)
      if (x.rect.r1 <= rect.r2 && x.rect.r2 >= rect.r1 && x.rect.c1 <= rect.c2 && x.rect.c2 >= rect.c1) applyStyle(wb, sheet, x.rect, { color: null, underline: null });
    cutLinks(app, rect);
  }, true);
  app.grid.invalidate();
}

// -------------------------------------------------------------------- notes

export function openNote(app: App): void {
  const { wb, sheet } = app;
  const { r, c } = app.grid.active;
  const old = sheet.comments.find((n) => n.r === r && n.c === c);
  const ta = h('textarea', { class: 'txt note-edit', rows: '6' }) as HTMLTextAreaElement;
  ta.value = old?.text ?? '';
  openDialog({
    title: `${old ? 'Edit' : 'New'} Note - ${a1(r, c)}`,
    width: 340,
    content: h('div', {}, ta),
    buttons: [
      {
        label: 'OK',
        primary: true,
        onClick: () => {
          const t = ta.value.trimEnd();
          if (t === (old?.text ?? '')) return;
          wb.transact(old ? 'Edit note' : 'New note', () => {
            sheet.comments = sheet.comments.filter((n) => n.r !== r || n.c !== c);
            if (t) sheet.comments.push({ r, c, author: old?.author ?? '', text: t });
          }, true);
          app.grid.invalidate();
        },
      },
      { label: 'Cancel' },
    ],
  });
}

export function deleteNotes(app: App): void {
  const { sheet } = app;
  const rects = app.grid.ranges;
  const hit = (n: { r: number; c: number }) => rects.some((x) => n.r >= x.r1 && n.r <= x.r2 && n.c >= x.c1 && n.c <= x.c2);
  if (!sheet.comments.some(hit)) return toast('There are no notes in the selection.');
  app.wb.transact('Delete note', () => (sheet.comments = sheet.comments.filter((n) => !hit(n))), true);
  app.grid.invalidate();
}

export function nextNote(app: App, dir: 1 | -1): void {
  const { sheet, grid } = app;
  if (!sheet.comments.length) return toast('This sheet has no notes.');
  const key = (r: number, c: number) => r * MAX_COLS + c;
  const list = sheet.comments.slice().sort((a, b) => key(a.r, a.c) - key(b.r, b.c));
  const cur = key(grid.active.r, grid.active.c);
  const next = dir > 0 ? list.find((n) => key(n.r, n.c) > cur) ?? list[0] : list.filter((n) => key(n.r, n.c) < cur).pop() ?? list[list.length - 1];
  grid.select(next.r, next.c);
  grid.scrollIntoView(next.r, next.c);
  app.cellExtras.hover({ r: next.r, c: next.c });
}

// -------------------------------------------------------------------- data validation

const TYPES: [string, string][] = [['none', 'Any value'], ['whole', 'Whole number'], ['decimal', 'Decimal'], ['list', 'List'], ['date', 'Date'], ['time', 'Time'], ['textLength', 'Text length'], ['custom', 'Custom']];
const OPS: [string, string][] = [
  ['between', 'between'], ['notBetween', 'not between'], ['equal', 'equal to'], ['notEqual', 'not equal to'], ['greaterThan', 'greater than'], ['lessThan', 'less than'],
  ['greaterThanOrEqual', 'greater than or equal to'], ['lessThanOrEqual', 'less than or equal to'],
];

export function openValidation(app: App): void {
  const { wb, sheet, grid } = app;
  const rects = grid.ranges.map((x) => grid.expandForMerges(x));
  const { r, c } = grid.active;
  const rule = validationAt(sheet, r, c);
  const a = rule?.attrs ?? {};
  /** Stored formula -> what the box shows, seen from the active cell. */
  const show = (f: string | undefined, type: string): string => {
    if (f === undefined) return '';
    const inline = /^"((?:[^"]|"")*)"$/.exec(f.trim());
    if (type === 'list' && inline) return inline[1].replace(/""/g, '"');
    if (/^[-+]?[\d.]+(e[-+]?\d+)?$/i.test(f.trim())) return type === 'date' ? formatValue(+f, 'm/d/yyyy').text : type === 'time' ? formatValue(+f, 'h:mm:ss').text : f.trim();
    return '=' + ruleFormula(rule!, f, r, c);
  };
  const type = pick(TYPES, a.type ?? 'none');
  const op = pick(OPS, a.operator ?? 'between');
  const f1 = text(show(rule?.f1, a.type));
  const f2 = text(show(rule?.f2, a.type));
  const blank = check('Ignore blank', rule ? on(a.allowBlank) : true);
  const drop = check('In-cell dropdown', !on(a.showDropDown));
  const l1 = label('');
  const l2 = label('Maximum:');
  const opRow = h('div', {}, label('Data:'), op);
  const box1 = h('div', {}, l1, f1);
  const box2 = h('div', {}, l2, f2);
  const err = h('div', { class: 'err' });
  const sync = () => {
    const t = type.value;
    const two = op.value === 'between' || op.value === 'notBetween';
    const compares = !['none', 'list', 'custom'].includes(t);
    opRow.style.display = compares ? '' : 'none';
    box1.style.display = t === 'none' ? 'none' : '';
    box2.style.display = compares && two ? '' : 'none';
    drop.el.style.display = t === 'list' ? '' : 'none';
    blank.el.style.display = t === 'none' ? 'none' : '';
    l1.textContent = t === 'list' ? 'Source (Yes, No, Maybe or =A1:A5):' : t === 'custom' ? 'Formula:' : two ? 'Minimum:' : op.value.startsWith('greater') ? 'Minimum:' : op.value.startsWith('less') ? 'Maximum:' : 'Value:';
  };
  type.addEventListener('change', sync);
  op.addEventListener('change', sync);
  sync();
  const showIn = check('Show input message when the cell is selected', rule ? on(a.showInputMessage) : true);
  const inTitle = text(a.promptTitle);
  const inMsg = h('textarea', { class: 'txt', rows: '3', style: { width: '100%' } }) as HTMLTextAreaElement;
  inMsg.value = a.prompt ?? '';
  const showErr = check('Show error alert after invalid data is entered', rule ? on(a.showErrorMessage) : true);
  const style = pick([['stop', 'Stop'], ['warning', 'Warning'], ['information', 'Information']], a.errorStyle ?? 'stop');
  const errTitle = text(a.errorTitle);
  const errMsg = h('textarea', { class: 'txt', rows: '3', style: { width: '100%' } }) as HTMLTextAreaElement;
  errMsg.value = a.error ?? '';

  /** Box text -> stored formula relative to the first selected cell, or null when it makes no sense. */
  const store = (t: string, kind: string): string | null => {
    const v = t.trim();
    if (!v) return null;
    if (v.startsWith('=') || kind === 'custom') {
      try {
        const f = parseInput('=' + v.replace(/^=/, '')).f;
        return f === undefined ? null : shiftFormula(f, rects[0].r1 - r, rects[0].c1 - c);
      } catch {
        return null;
      }
    }
    if (kind === 'list') {
      const items = v.split(',').map((x) => x.trim()).filter(Boolean).join(',');
      return items && items.length <= 255 ? '"' + items.replace(/"/g, '""') + '"' : null;
    }
    const n = parseInput(v).v;
    return typeof n === 'number' ? String(n) : null;
  };
  const save = (): boolean => {
    const t = type.value;
    if (t === 'none' && !inMsg.value && !inTitle.value) {
      wb.transact('Data validation', () => setValidation(sheet, rects, null), true);
      return true;
    }
    const next: Omit<DataValidation, 'rects'> = { attrs: { type: t } };
    if (t !== 'none') {
      const x = store(f1.value, t);
      if (x === null) {
        err.textContent = t === 'list' ? 'Type the choices separated by commas (up to 255 characters), or a range such as =A1:A5.' : t === 'custom' ? 'Type a formula that gives TRUE or FALSE.' : 'Type a value or a formula.';
        return false;
      }
      next.f1 = x;
      if (t !== 'list' && t !== 'custom') {
        next.attrs.operator = op.value;
        if (op.value === 'between' || op.value === 'notBetween') {
          const y = store(f2.value, t);
          if (y === null) {
            err.textContent = 'Type a maximum value or a formula.';
            return false;
          }
          if (Number.isFinite(+x) && Number.isFinite(+y) && compareValues(+x, +y) > 0) {
            err.textContent = 'The maximum must be greater than or equal to the minimum.';
            return false;
          }
          next.f2 = y;
        }
      }
    }
    const set = (k: string, v: string) => v && (next.attrs[k] = v);
    if (blank.i.checked) next.attrs.allowBlank = '1';
    if (t === 'list' && !drop.i.checked) next.attrs.showDropDown = '1';
    if (showIn.i.checked) next.attrs.showInputMessage = '1';
    if (showErr.i.checked) next.attrs.showErrorMessage = '1';
    if (style.value !== 'stop') next.attrs.errorStyle = style.value;
    set('promptTitle', inTitle.value.trim().slice(0, 32));
    set('prompt', inMsg.value.trim().slice(0, 255));
    set('errorTitle', errTitle.value.trim().slice(0, 32));
    set('error', errMsg.value.trim().slice(0, 225));
    wb.transact('Data validation', () => setValidation(sheet, rects, next), true);
    return true;
  };
  const panes: [string, HTMLElement][] = [
    ['Settings', h('div', {}, label('Allow:'), type, opRow, box1, box2, h('div', { style: { marginTop: '8px' } }, blank.el, drop.el))],
    ['Input Message', h('div', {}, showIn.el, label('Title:'), inTitle, label('Input message:'), inMsg)],
    ['Error Alert', h('div', {}, showErr.el, label('Style:'), style, label('Title:'), errTitle, label('Error message:'), errMsg)],
  ];
  const bar = h('div', { class: 'dtabs' });
  const body = h('div', { class: 'dpane', style: { minHeight: '210px' } });
  panes.forEach(([name, el], i) => {
    const b = h('button', { type: 'button', class: i ? '' : 'on' }, name);
    b.addEventListener('click', () => {
      body.replaceChildren(el);
      Array.from(bar.children).forEach((x) => x.classList.toggle('on', x === b));
    });
    bar.append(b);
  });
  body.append(panes[0][1]);
  openDialog({
    title: 'Data Validation',
    width: 400,
    content: h('div', {}, bar, body, err),
    buttons: [
      { label: 'Clear All', onClick: () => {
        wb.transact('Clear validation', () => setValidation(sheet, rects, null), true);
        grid.invalidate();
      } },
      { label: 'OK', primary: true, onClick: () => {
        if (!save()) return false;
        grid.invalidate();
      } },
      { label: 'Cancel' },
    ],
  });
}

// -------------------------------------------------------------------- Remove Duplicates, Text to Columns, Goal Seek

/** The selection, or the data around it when one cell is selected; never past the used cells. */
function dataRect(app: App): Rect | null {
  const { sheet, grid } = app;
  let rg = grid.range;
  if (rg.r1 === rg.r2 && rg.c1 === rg.c2) rg = currentRegion(sheet, grid.active.r, grid.active.c);
  const u = sheet.usedRect();
  if (!u || rg.r1 > u.r2 || rg.c1 > u.c2) return null;
  return { r1: rg.r1, c1: rg.c1, r2: Math.min(rg.r2, u.r2, MAX_ROWS - 1), c2: Math.min(rg.c2, u.c2) };
}

export function openRemoveDuplicates(app: App): void {
  const { wb, sheet } = app;
  const rect = dataRect(app);
  if (!rect || rect.r1 === rect.r2) return void messageBox('Sheetly', 'Select the rows you want to check first.');
  app.grid.selectRect(rect);
  const header = check('My data has headers', detectHeader(wb, sheet, rect));
  const list = h('div', { class: 'listbox', style: { height: '160px' } });
  const boxes: HTMLInputElement[] = [];
  const render = () => {
    const was = boxes.map((b) => b.checked);
    boxes.length = 0;
    list.replaceChildren();
    for (let c = rect.c1; c <= rect.c2; c++) {
      const b = check((header.i.checked && displayText(wb, sheet.get(rect.r1, c))) || `Column ${colName(c)}`, was[c - rect.c1] ?? true);
      boxes.push(b.i);
      list.append(b.el);
    }
  };
  header.i.addEventListener('change', render);
  render();
  const err = h('div', { class: 'err' });
  openDialog({
    title: 'Remove Duplicates',
    width: 320,
    content: h('div', {}, h('div', { style: { marginBottom: '6px' } }, 'Rows that are the same in every checked column are removed. The first one stays.'), header.el, list, err),
    buttons: [
      {
        label: 'OK',
        primary: true,
        onClick: () => {
          const cols = boxes.flatMap((b, i) => (b.checked ? [rect.c1 + i] : []));
          if (!cols.length) {
            err.textContent = 'Check at least one column.';
            return false;
          }
          const { removed, kept } = removeDuplicates(wb, sheet, rect, cols, header.i.checked);
          app.grid.invalidate();
          setTimeout(() => void messageBox('Sheetly', removed ? `${removed.toLocaleString('en-US')} duplicate ${removed === 1 ? 'row' : 'rows'} removed; ${kept.toLocaleString('en-US')} unique ${kept === 1 ? 'row' : 'rows'} left.` : 'No duplicates found.'), 0);
        },
      },
      { label: 'Cancel' },
    ],
  });
}

export function openTextToColumns(app: App): void {
  const { wb, sheet, grid } = app;
  const rg = grid.range;
  if (rg.c1 !== rg.c2) return void messageBox('Sheetly', 'Text to Columns splits one column at a time. Select cells in a single column.');
  const rect = { ...rg, r2: Math.min(rg.r2, sheet.maxRow) };
  const first: string[] = [];
  for (let r = rect.r1; r <= rect.r2 && first.length < 6; r++) {
    const t = displayText(wb, sheet.get(r, rect.c1));
    if (t) first.push(t);
  }
  if (!first.length) return void messageBox('Sheetly', 'Select the cells with the text you want to split.');
  const guess = ['\t', ';', ',', ' '].find((d) => first.some((t) => t.includes(d)));
  const ds: [string, ReturnType<typeof check>][] = [['\t', check('Tab', guess === '\t')], [';', check('Semicolon', guess === ';')], [',', check('Comma', guess === ',')], [' ', check('Space', guess === ' ')]];
  const other = text('', '40px');
  other.maxLength = 1;
  const merge = check('Treat consecutive delimiters as one', guess === ' ');
  const preview = h('div', { class: 'listbox', style: { height: '130px', overflow: 'auto', marginTop: '8px' } });
  const delims = () => [...ds.filter(([, b]) => b.i.checked).map(([d]) => d), ...(other.value ? [other.value] : [])];
  const render = () => preview.replaceChildren(h('table', { class: 'table-list' }, h('tbody', {}, ...first.map((t) => h('tr', {}, ...splitText(t, delims(), merge.i.checked).map((p) => h('td', {}, p.trim())))))));
  for (const b of [...ds.map(([, x]) => x), merge]) b.i.addEventListener('change', render);
  other.addEventListener('input', render);
  render();
  openDialog({
    title: 'Text to Columns',
    width: 400,
    content: h('div', {}, h('div', { style: { display: 'flex', gap: '12px', flexWrap: 'wrap', alignItems: 'center' } }, ...ds.map(([, b]) => b.el), 'Other:', other), merge.el, preview),
    buttons: [
      {
        label: 'OK',
        primary: true,
        onClick: async () => {
          const d = delims();
          if (!d.length) return;
          if (splitOverwrites(wb, sheet, rect, d, merge.i.checked) && (await messageBox('Sheetly', "There's already data to the right. Do you want to replace it?", ['Replace', 'Cancel'])) !== 'Replace') return false;
          grid.selectRect(textToColumns(wb, sheet, rect, d, merge.i.checked));
          grid.invalidate();
        },
      },
      { label: 'Cancel' },
    ],
  });
}

export function openGoalSeek(app: App): void {
  const { wb, sheet, grid } = app;
  const goal = text(a1(grid.active.r, grid.active.c), '120px');
  const to = text('', '120px');
  const by = text('', '120px');
  const err = h('div', { class: 'err' });
  const line = (l: string, i: HTMLElement) => h('div', { class: 'form-row' }, h('label', { style: { minWidth: '130px' } }, l), i);
  openDialog({
    title: 'Goal Seek',
    width: 320,
    content: h('div', {}, line('Set cell:', goal), line('To value:', to), line('By changing cell:', by), err),
    buttons: [
      {
        label: 'OK',
        primary: true,
        onClick: () => {
          const fail = (m: string) => {
            err.textContent = m;
            return false;
          };
          const g = parseCell(goal.value.trim());
          const ch = parseCell(by.value.trim());
          const want = parseInput(to.value.trim()).v;
          if (!g || sheet.get(g.r, g.c)?.f === undefined) return fail('The first cell must contain a formula.');
          if (typeof want !== 'number') return fail('Type a number to reach.');
          if (!ch) return fail('Type the cell to change, such as B2.');
          if (sheet.get(ch.r, ch.c)?.f !== undefined) return fail('The cell to change must hold a value, not a formula.');
          const res = goalSeek(wb, sheet, g, want, ch);
          setTimeout(() => void (async () => {
            const name = a1(g.r, g.c);
            const num = (n: number | null) => (n === null ? '?' : formatValue(n, 'General').text);
            const msg = res.found ? `Goal Seek found a solution.\n\n${a1(ch.r, ch.c)} = ${num(res.input)}\n${name} = ${num(res.result)}` : `Goal Seek could not reach ${num(want)}. The closest was:\n\n${a1(ch.r, ch.c)} = ${num(res.input)}\n${name} = ${num(res.result)}`;
            if (res.result !== null && (await messageBox('Goal Seek', msg, ['Keep', 'Cancel'])) !== 'Keep') return;
            if (res.result === null) return void messageBox('Goal Seek', `${name} does not give a number.`);
            wb.transact('Goal Seek', () => wb.setValue(sheet, ch.r, ch.c, res.input));
            grid.invalidate();
          })(), 0);
        },
      },
      { label: 'Cancel' },
    ],
  });
}

