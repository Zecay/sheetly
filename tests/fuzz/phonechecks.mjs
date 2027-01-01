// Fixed checks of every touch gesture: npm run fuzz:ui -- checks=1 [shots=folder]
import { writeFileSync } from 'node:fs';
import path from 'node:path';

export async function phoneChecks({ s, js, touch, swipe, type, key, sleep, shots, size }) {
  const results = [];
  const check = (name, ok, info = '') => results.push(`${ok ? 'ok  ' : 'FAIL'} ${size.join('x')} ${name}${ok ? '' : '  got ' + JSON.stringify(info)}`);
  const shot = async (name) => {
    if (!shots) return;
    const r = await s('Page.captureScreenshot', { format: 'png' });
    writeFileSync(path.join(shots, `${size.join('x')}-${name}.png`), Buffer.from(r.data, 'base64'));
  };
  const at = (r, c) => js(`(() => { const g = sheetly.grid, b = document.getElementById('grid-area').getBoundingClientRect(), p = g.rectPx({ r1: ${r}, c1: ${c}, r2: ${r}, c2: ${c} }); return { x: b.left + p.x + p.w / 2, y: b.top + p.y + p.h / 2, right: b.left + p.x + p.w, bottom: b.top + p.y + p.h }; })()`);
  const sel = () => js(`(() => { const r = sheetly.grid.range; return [r.r1, r.c1, r.r2, r.c2].join(); })()`);
  const val = (r, c) => js(`sheetly.sheet.get(${r}, ${c})?.v ?? null`);
  const tap = async (p) => (await swipe(p), await sleep(60));
  const center = (q) => js(`(() => { const e = ${q}; if (!e) return null; e.scrollIntoView?.({ block: 'nearest', inline: 'nearest' }); const b = e.getBoundingClientRect(); return { x: b.left + b.width / 2, y: b.top + b.height / 2, w: b.width, h: b.height }; })()`);
  const reset = async () => {
    for (let i = 0; i < 3; i++) await key('Escape');
    await js(`sheetly.sheet.scrollX = 0, sheetly.sheet.scrollY = 0, sheetly.grid.setZoom(1), sheetly.grid.select(0, 0), sheetly.grid.invalidate()`);
    await sleep(450);
  };
  await shot('start');

  await tap(await at(2, 1));
  check('tap selects the cell', (await sel()) === '2,1,2,1', await sel());
  await sleep(450);
  await tap(await at(2, 1));
  check('tapping it again edits it', await js('sheetly.grid.editor.active'));
  check('the text box has focus, so the keyboard opens', await js(`/TEXTAREA|INPUT/.test(document.activeElement.tagName)`));
  await type('42');
  await shot('editing');
  await key('Enter');
  check('typed text lands in the cell', (await val(2, 1)) === 42, await val(2, 1));

  await reset();
  const d = await at(4, 1);
  await swipe(d);
  await swipe(d);
  check('double tap edits', await js('sheetly.grid.editor.active'));
  await reset();

  await swipe(await at(6, 1), await at(0, 1));
  await sleep(50);
  check('swipe up scrolls down', await js('sheetly.sheet.scrollY > 50 && sheetly.sheet.scrollX === 0'), await js('[sheetly.sheet.scrollX, sheetly.sheet.scrollY]'));
  check('swipe does not change the selection', (await sel()) === '0,0,0,0', await sel());
  await sleep(900);
  await reset();

  await swipe(await at(1, 0), await at(3, 2), true);
  check('hold and drag selects cells', (await sel()) === '1,0,3,2', await sel());
  await reset();

  await js(`sheetly.wb.transact('t', () => { sheetly.wb.setValue(sheetly.sheet, 0, 0, 1); sheetly.wb.setValue(sheetly.sheet, 1, 0, 2); }), sheetly.grid.selectRect({ r1: 0, c1: 0, r2: 1, c2: 0 })`);
  await sleep(60);
  const h = await at(1, 0);
  const to = await at(4, 0);
  await swipe({ x: h.right, y: h.bottom }, { x: h.right, y: to.y });
  check('the fill handle fills a series', (await val(4, 0)) === 5, [await val(2, 0), await val(4, 0)]);
  await reset();

  await swipe(await at(3, 1), null, true);
  await sleep(80);
  const menu = await center(`document.querySelector('.menu')`);
  check('a long press opens the menu', !!menu);
  check('the menu fits on the screen', (await js('__inPage.look()')).length === 0, await js('__inPage.look()'));
  await shot('menu');
  const small = await js(`[...document.querySelectorAll('.menu-item')].filter((e) => e.getBoundingClientRect().height && e.getBoundingClientRect().height < 24).length`);
  check('menu rows are big enough for a finger', small === 0, small);
  await reset();

  const a = await at(2, 0);
  const b = await at(6, 1);
  await touch('touchStart', [a.x, a.y], [b.x, b.y]);
  for (let k = 1; k <= 4; k++) await touch('touchMove', [a.x - k * 6, a.y - k * 6], [b.x + k * 12, b.y + k * 12]);
  await touch('touchEnd');
  check('pinch zooms in', await js('sheetly.grid.zoom > 1.1'), await js('sheetly.grid.zoom'));
  await reset();

  for (const name of ['Home', 'Insert', 'Data']) {
    const t = await center(`[...document.querySelectorAll('#tabs button, #tabs [role=tab]')].find((e) => e.textContent.trim() === '${name}')`);
    await tap(t);
    await sleep(250);
    const rb = await js(`document.getElementById('ribbon').getBoundingClientRect().height`);
    check(`tapping ${name} shows its ribbon`, rb > 40, rb);
    await shot('ribbon-' + name.toLowerCase());
  }
  if (size[0] <= 760 || size[1] <= 480) {
    await tap(await at(5, 1));
    await sleep(300);
    const rb = await js(`document.getElementById('ribbon').getBoundingClientRect().height`);
    check('tapping the sheet folds the ribbon away', rb < 10, rb);
  }

  await js(`sheetly.grid.selectRect({ r1: 0, c1: 0, r2: 4, c2: 0 }); void sheetly.run('formatCells')`);
  await sleep(250);
  await shot('format-cells');
  const ok = await center(`[...document.querySelectorAll('.dlg-foot button')].find((e) => e.textContent === 'OK')`);
  check('the OK button of Format Cells is on the screen', ok && ok.y < size[1] && ok.x < size[0], ok);
  if (ok) await tap(ok);
  check('tapping OK closes it', await js(`!document.querySelector('.dlg-backdrop')`));
  await js(`sheetly.openBackstage ? sheetly.openBackstage() : document.querySelector('#tabs button')?.click()`);
  await sleep(250);
  await shot('file');
  const wide = await js('document.documentElement.scrollWidth - innerWidth');
  check('the page is not wider than the screen', wide <= 0, wide);
  return results;
}
