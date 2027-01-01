// Random clicker: opens Sheetly in hidden browser pages and clicks, types, drags and presses keys at random.
// npm run fuzz:ui [-- seconds=60 pages=6 steps=80 from=1]
// npm run fuzz:ui -- phone=1         the same with taps, swipes, long presses and pinches on phone-sized pages
// npm run fuzz:ui -- checks=1        check every touch gesture, and the recovery copies of several tabs
// npm run fuzz:ui -- seed=123        play one session again and list every step (add phone=1 if it was a phone session)
// Needs Chrome, Edge or a Playwright browser. Set BROWSER=path to choose one. Your own browser profile is not used.
import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { createServer } from 'node:http';
import { homedir, tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'vite';
import { phoneChecks } from './phonechecks.mjs';

const opt = Object.fromEntries(process.argv.slice(2).map((a) => a.split('=')));
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', '..');
const tmp = mkdtempSync(path.join(tmpdir(), 'sheetly-clicker-'));
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function findBrowser() {
  if (process.env.BROWSER) return process.env.BROWSER;
  const pw = path.join(process.env.LOCALAPPDATA ?? path.join(homedir(), '.cache'), 'ms-playwright');
  const found = [];
  if (existsSync(pw))
    for (const d of readdirSync(pw).filter((x) => x.startsWith('chromium_headless_shell')).sort().reverse())
      for (const sub of readdirSync(path.join(pw, d))) for (const exe of ['chrome-headless-shell.exe', 'chrome-headless-shell', 'headless_shell']) found.push(path.join(pw, d, sub, exe));
  found.push('C:/Program Files/Google/Chrome/Application/chrome.exe', 'C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe', '/usr/bin/google-chrome', '/usr/bin/chromium', '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome');
  const hit = found.find((f) => existsSync(f));
  if (!hit) throw new Error('No browser found. Set BROWSER to the path of Chrome or Edge.');
  return hit;
}

// ---------------------------------------------------------------- the app and the browser

await build({ root, mode: 'fuzz', logLevel: 'error', build: { outDir: path.join(tmp, 'app'), emptyOutDir: true, sourcemap: false, minify: false } });
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml' };
const server = createServer((q, a) => {
  const f = path.join(tmp, 'app', q.url === '/' ? 'index.html' : decodeURIComponent(q.url.split('?')[0]));
  if (!f.startsWith(tmp) || !existsSync(f)) return void a.writeHead(404).end();
  a.writeHead(200, { 'content-type': TYPES[path.extname(f)] ?? 'application/octet-stream' }).end(readFileSync(f));
});
await new Promise((r) => server.listen(0, '127.0.0.1', r));
const url = `http://127.0.0.1:${server.address().port}/`;
const profile = path.join(tmp, 'profile');
const browser = spawn(findBrowser(), ['--headless', '--remote-debugging-port=0', `--user-data-dir=${profile}`, '--no-first-run', '--mute-audio', '--disable-gpu', '--disable-extensions', 'about:blank'], { stdio: 'ignore' });
process.on('exit', () => browser.kill());
let port = '';
for (let i = 0; i < 100 && !port; i++) {
  await sleep(100);
  try {
    port = readFileSync(path.join(profile, 'DevToolsActivePort'), 'utf8');
  } catch { /* not started yet */ }
}
const [p, wsPath] = port.trim().split('\n');
const ws = new WebSocket(`ws://127.0.0.1:${p}${wsPath}`);
await new Promise((ok, no) => ((ws.onopen = ok), (ws.onerror = no)));
let nextId = 1;
const waiting = new Map();
const listeners = new Map();
ws.onmessage = (e) => {
  const m = JSON.parse(e.data);
  if (m.id) {
    const w = waiting.get(m.id);
    waiting.delete(m.id);
    if (w) m.error ? w.no(new Error(m.error.message)) : w.ok(m.result);
  } else listeners.get(m.sessionId)?.(m);
};
function send(method, params = {}, sessionId, timeout = 30000) {
  const id = nextId++;
  return new Promise((ok, no) => {
    const t = setTimeout(() => no(new Error('FROZEN: no answer to ' + method)), timeout);
    waiting.set(id, { ok: (v) => (clearTimeout(t), ok(v)), no: (x) => (clearTimeout(t), no(x)) });
    ws.send(JSON.stringify({ id, method, params, sessionId }));
  });
}

// ---------------------------------------------------------------- runs inside the page

const SETUP = `
  window.print = () => {};
  window.open = () => null;
  window.showOpenFilePicker = window.showSaveFilePicker = () => Promise.reject(new DOMException('no', 'AbortError'));
  HTMLInputElement.prototype.showPicker = () => {};
  const click = HTMLElement.prototype.click;
  HTMLElement.prototype.click = function () { if (this instanceof HTMLInputElement && this.type === 'file') { this.dispatchEvent(new Event('cancel')); return; } return click.call(this); };
  window.__inPage = {
    // something to click: inside the newest dialog or menu most of the time
    target(r1, r2, r3) {
      const sel = 'button, input, select, textarea, label, [role=tab], .mi, .menu-item, .li, td, .swatch';
      const tops = [...document.querySelectorAll('.dlg-backdrop, .menu, .rb-pop')].filter((e) => e.offsetParent !== null || e.getClientRects().length);
      const top = tops.length && r1 < 0.85 ? tops[tops.length - 1] : document.body;
      let list = [...top.querySelectorAll(sel)].filter((e) => {
        const b = e.getBoundingClientRect();
        if (b.width < 2 || b.height < 2 || b.right < 0 || b.bottom < 0 || b.left > innerWidth || b.top > innerHeight || e.id.startsWith('win-')) return false;
        const at = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2);
        return at && (e.contains(at) || at.contains(e));
      });
      if (!list.length) return null;
      const e = list[Math.floor(r2 * list.length)];
      const b = e.getBoundingClientRect();
      return { x: b.left + b.width / 2, y: b.top + b.height / 2, label: (e.tagName.toLowerCase() + (e.id ? '#' + e.id : '') + ' ' + (e.title || e.getAttribute('aria-label') || (e.closest('[data-tip]') && JSON.parse(e.closest('[data-tip]').dataset.tip)[0]) || e.textContent || e.value || e.className || '')).trim().slice(0, 50) };
    },
    grid() {
      const b = document.getElementById('grid-area').getBoundingClientRect();
      return { x: b.left, y: b.top, w: b.width, h: b.height };
    },
    look() {
      const out = [];
      for (const d of document.querySelectorAll('.dlg, .menu')) {
        const b = d.getBoundingClientRect();
        if (b.width && (b.left < -2 || b.top < -2 || b.right > innerWidth + 2 || b.bottom > innerHeight + 2)) out.push('OFF SCREEN: ' + d.className + ' ' + (d.querySelector('.dlg-title')?.textContent ?? d.textContent).slice(0, 40) + ' ' + [b.left, b.top, b.right, b.bottom].map(Math.round) + ' of ' + innerWidth + 'x' + innerHeight);
      }
      for (const m of document.querySelectorAll('.msg-text')) if (/went wrong|couldn't/.test(m.textContent)) out.push('MESSAGE: ' + m.textContent.slice(0, 200));
      const shown = document.body.innerText;
      const bad = /(^|[^\\w"'])(undefined|NaN|\\[object Object\\])(?![\\w(])/.exec(shown);
      if (bad) out.push('SHOWS ' + bad[2] + ': ' + shown.slice(Math.max(0, bad.index - 50), bad.index + 40).replace(/\\n/g, ' | '));
      return out;
    },
    async finish() {
      const app = window.sheetly;
      const keys = (v) => JSON.stringify(v.sheets.map((s) => [s.name, [...s.cells].filter(([, c]) => c.sp === undefined && (c.f !== undefined || c.v !== null)).map(([k, c]) => [k, c.f ?? String(c.v)]).sort((a, b) => a[0] - b[0])]));
      if (document.querySelector('.dlg-backdrop')) return ['STUCK DIALOG: ' + document.querySelector('.dlg-title').textContent];
      const wb = app.wb;
      const now = keys(wb);
      let n = 0;
      while (wb.canUndo()) { wb.undo(); n++; }
      while (n-- > 0) wb.redo();
      if (keys(wb) !== now) return ['UNDO AND REDO CHANGED THE WORKBOOK'];
      return [];
    },
  };
  true`;

// ---------------------------------------------------------------- one session

let until = Infinity;

const PHONES = [[390, 844], [360, 640], [412, 915], [844, 390], [768, 1024]];
const WORDS = ['12', '3.5', 'abc', '=A1+1', '=SUM(A1:B3)', '=1/0', '=SEQUENCE(3,2)', '=A1:A3*2', 'TRUE', '1/2/2024', '50%', '=', '=SUM(', 'x y', '-', 'A1:C4', '999999999999', '😀'];
const KEYS = ['Enter', 'Tab', 'Escape', 'Delete', 'Backspace', 'F2', 'F4', 'F9', 'ArrowDown', 'ArrowUp', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageDown', 'PageUp', ' '];
const CHORDS = ['c:z', 'c:y', 'c:c', 'c:x', 'c:v', 'c:b', 'c:i', 'c:u', 'c:a', 'c:d', 'c:r', 'c:f', 'c:h', 'c:k', 'c:1', 'c:g', 'c:-', 'c:=', 'c:9', 'c:0', 'cs:9', 'cs:0', 'cs:l', 'c:Home', 'c:End', 'c:ArrowDown', 'c:ArrowRight', 's:ArrowDown', 's:ArrowRight', 's:F2', 's:F3', 'a:ArrowDown', 'c: ', 's: ', 'c:PageDown', 'c:`', 'c:;', 'a:=', 'c:F3'];
const CODES = { Enter: 13, Tab: 9, Escape: 27, Delete: 46, Backspace: 8, ArrowDown: 40, ArrowUp: 38, ArrowLeft: 37, ArrowRight: 39, Home: 36, End: 35, PageDown: 34, PageUp: 33, ' ': 32, '-': 189, '=': 187, ';': 186, '`': 192 };

function random(seed) {
  let s = seed >>> 0;
  return () => {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = Math.imul(s ^ (s >>> 15), s | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

async function session(seed, steps, tell) {
  const rnd = random(seed * 7919);
  const int = (a, b) => a + Math.floor(rnd() * (b - a + 1));
  const pick = (l) => l[int(0, l.length - 1)];
  const problems = new Map();
  const log = [];
  const note = (text) => {
    const key = text.replace(/http:\S+\//g, '').slice(0, 300);
    if (!problems.has(key)) problems.set(key, log.slice(-6).join(' > '));
    tell?.('   !! ' + key);
  };
  const { browserContextId } = await send('Target.createBrowserContext');
  const { targetId } = await send('Target.createTarget', { url: 'about:blank', browserContextId });
  const { sessionId } = await send('Target.attachToTarget', { targetId, flatten: true });
  const s = (m, q, t) => send(m, q, sessionId, t);
  const js = async (expression) => {
    const r = await s('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true });
    if (r.exceptionDetails) throw new Error('CRASH: ' + (r.exceptionDetails.exception?.description ?? r.exceptionDetails.text));
    return r.result.value;
  };
  listeners.set(sessionId, (m) => {
    if (m.method === 'Runtime.exceptionThrown') note('CRASH: ' + (m.params.exceptionDetails.exception?.description ?? m.params.exceptionDetails.text).split('\n').slice(0, 5).join(' '));
    if (m.method === 'Runtime.consoleAPICalled' && m.params.type === 'error') note('ERROR: ' + m.params.args.map((a) => a.description ?? a.value).join(' ').slice(0, 300));
    if (m.method === 'Debugger.paused') {
      tell?.('   stuck in: ' + m.params.callFrames.slice(0, 12).map((f) => f.functionName || '(no name)').join(' < '));
      void s('Debugger.resume').catch(() => {});
    }
    if (m.method === 'Inspector.targetCrashed') note('THE PAGE DIED');
    if (m.method === 'Page.javascriptDialogOpening') void s('Page.handleJavaScriptDialog', { accept: true }).catch(() => {});
  });
  try {
    await send('Browser.setDownloadBehavior', { behavior: 'deny', browserContextId });
    await s('Runtime.enable');
    if (tell) await s('Debugger.enable'); // to see where the page is stuck
    await s('Page.enable');
    const phone = !!(opt.phone || opt.checks);
    const size = opt.checks ? PHONES[seed] : pick(phone ? PHONES : [[1280, 800], [1280, 800], [900, 600], [700, 480], [1600, 950]]);
    await s('Emulation.setDeviceMetricsOverride', { width: size[0], height: size[1], deviceScaleFactor: 1, mobile: phone });
    if (phone) await s('Emulation.setTouchEmulationEnabled', { enabled: true, maxTouchPoints: 5 });
    await s('Page.addScriptToEvaluateOnNewDocument', { source: SETUP });
    await s('Page.navigate', { url }, 90000); // the first load can be slow on a busy PC
    for (let i = 0; i < 60 && !(await js('!!window.sheetly').catch(() => false)); i++) await sleep(100);
    tell?.(`window ${size.join('x')}`);
    const mouse = (type, x, y, more = {}) => s('Input.dispatchMouseEvent', { type, x, y, button: 'left', buttons: type === 'mouseReleased' ? 0 : 1, clickCount: 1, ...more });
    const touch = (type, ...points) => s('Input.dispatchTouchEvent', { type, touchPoints: points.map(([x, y], id) => ({ x, y, id })) });
    /** Put a finger down, wait, move it, and lift it. */
    const swipe = async (a, b, hold) => {
      await touch('touchStart', [a.x, a.y]);
      if (hold) await sleep(520);
      for (let k = 1; b && k <= 5; k++) await touch('touchMove', [a.x + ((b.x - a.x) * k) / 5, a.y + ((b.y - a.y) * k) / 5]);
      await touch('touchEnd');
    };
    const click = async (x, y, more = {}) => {
      if (phone) {
        for (let i = 0; i < (more.clickCount ?? 1); i++) await swipe({ x, y }, null, more.button === 'right');
        return;
      }
      await s('Input.dispatchMouseEvent', { type: 'mouseMoved', x, y });
      for (let i = 1; i <= (more.clickCount ?? 1); i++) {
        await mouse('mousePressed', x, y, { ...more, clickCount: i });
        await mouse('mouseReleased', x, y, { ...more, clickCount: i });
      }
    };
    const key = async (k, mod = 0) => {
      const q = { key: k, code: /^[a-z]$/.test(k) ? 'Key' + k.toUpperCase() : /^\d$/.test(k) ? 'Digit' + k : k, modifiers: mod, windowsVirtualKeyCode: CODES[k] ?? (/^F\d+$/.test(k) ? 111 + +k.slice(1) : k.toUpperCase().charCodeAt(0)) };
      await s('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...q });
      if (k === 'Enter') await s('Input.dispatchKeyEvent', { type: 'char', text: '\r', ...q });
      await s('Input.dispatchKeyEvent', { type: 'keyUp', ...q });
    };
    const type = async (t) => {
      for (const ch of t) await s('Input.dispatchKeyEvent', { type: 'keyDown', text: ch, key: ch }), await s('Input.dispatchKeyEvent', { type: 'keyUp', key: ch });
    };
    if (opt.checks) {
      for (const line of await phoneChecks({ s, js, touch, swipe, type, key, sleep, shots: opt.shots, size })) {
        console.log(line);
        if (line.startsWith('FAIL')) note(line);
      }
      return problems;
    }
    for (let i = 0; i < steps && Date.now() < until; i++) {
      const what = rnd();
      const g = await js('__inPage.grid()');
      // mostly the top left of the grid, where the data is
      const spot = () => ({ x: g.x + rnd() ** 1.6 * (g.w - 4) + 2, y: g.y + rnd() ** 1.6 * (g.h - 4) + 2 });
      let did = '';
      if (what < 0.42) {
        const t = await js(`__inPage.target(${rnd()}, ${rnd()})`);
        if (!t) continue;
        did = `click "${t.label}"`;
        log.push(did);
        await click(t.x, t.y, rnd() < 0.05 ? { button: 'right' } : {});
      } else if (what < 0.52) {
        const q = spot();
        const n = rnd();
        did = `${n < 0.25 ? 'double-' : n < 0.5 ? 'right-' : ''}click grid ${Math.round(q.x - g.x)},${Math.round(q.y - g.y)}`;
        log.push(did);
        await click(q.x, q.y, n < 0.25 ? { clickCount: 2 } : n < 0.5 ? { button: 'right', buttons: 2 } : { modifiers: pick([0, 0, 2, 8]) });
      } else if (what < 0.6) {
        const a = spot();
        const b = spot();
        const hold = phone && rnd() < 0.4;
        const pinch = phone && !hold && rnd() < 0.3;
        did = `${hold ? 'hold and ' : pinch ? 'pinch ' : ''}drag grid ${[a.x - g.x, a.y - g.y, b.x - g.x, b.y - g.y].map(Math.round)}`;
        log.push(did);
        if (pinch) {
          await touch('touchStart', [a.x, a.y], [b.x, b.y]);
          const f = 0.4 + rnd() * 1.4;
          for (let k = 1; k <= 4; k++) await touch('touchMove', [a.x, a.y], [a.x + (b.x - a.x) * (1 + ((f - 1) * k) / 4), a.y + (b.y - a.y) * (1 + ((f - 1) * k) / 4)]);
          await touch('touchEnd');
        } else if (phone) await swipe(a, b, hold);
        else await mouse('mousePressed', a.x, a.y);
        for (let k = 1; !phone && k <= 4; k++) await mouse('mouseMoved', a.x + ((b.x - a.x) * k) / 4, a.y + ((b.y - a.y) * k) / 4);
        if (!phone) await mouse('mouseReleased', b.x, b.y);
      } else if (what < 0.76) {
        const w = pick(WORDS);
        did = `type "${w}"`;
        log.push(did);
        await type(w);
        if (rnd() < 0.7) await key('Enter');
      } else if (what < 0.88) {
        const k = pick(KEYS);
        did = `press ${k}`;
        log.push(did);
        await key(k);
      } else if (what < 0.98) {
        const [m, k] = pick(CHORDS).split(/:(.*)/s);
        did = `press ${m.replace('c', 'Ctrl+').replace('s', 'Shift+').replace('a', 'Alt+')}${k}`;
        log.push(did);
        await key(k, (m.includes('a') ? 1 : 0) + (m.includes('c') ? 2 : 0) + (m.includes('s') ? 8 : 0));
      } else {
        did = 'scroll';
        log.push(did);
        const q = spot();
        await s('Input.dispatchMouseEvent', { type: 'mouseWheel', x: q.x, y: q.y, deltaX: 0, deltaY: int(-600, 900), modifiers: pick([0, 0, 2]) });
      }
      tell?.(`${i + 1}. ${did}`);
      const t0 = Date.now();
      for (const x of await js('new Promise((r) => requestAnimationFrame(() => r(__inPage.look())))')) note(x);
      if (Date.now() - t0 > 8000) note('SLOW: the page stopped for ' + Math.round((Date.now() - t0) / 1000) + ' s');
    }
    for (let i = 0; i < 6; i++) await key('Escape');
    log.push('undo and redo everything');
    tell?.('undo and redo everything');
    for (const x of await js('__inPage.finish()')) note(x);
    for (const k of ['xlsx', 'sheetly', 'csv', 'tsv', 'html', 'ods', 'xls']) {
      log.push('save as ' + k);
      tell?.('save as ' + k);
      await js(`void window.sheetly.encode('${k}')`);
    }
  } catch (e) {
    note(String(e.message ?? e).split('\n').slice(0, 5).join(' '));
    if (tell && /FROZEN/.test(e.message)) {
      await s('Debugger.pause', {}, 5000).catch(() => {});
      await sleep(2000);
    }
  }
  listeners.delete(sessionId);
  await send('Target.disposeBrowserContext', { browserContextId }).catch(() => {});
  return problems;
}

// ---------------------------------------------------------------- recovery copies of several tabs

async function tabChecks() {
  const out = [];
  const check = (name, ok, got = '') => out.push(`${ok ? 'ok  ' : 'FAIL'} tabs: ${name}${ok ? '' : '  got ' + JSON.stringify(got)}`);
  const { browserContextId } = await send('Target.createBrowserContext');
  const tab = async () => {
    const { targetId } = await send('Target.createTarget', { url, browserContextId });
    const { sessionId } = await send('Target.attachToTarget', { targetId, flatten: true });
    await send('Runtime.enable', {}, sessionId);
    const js = async (expression) => (await send('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true }, sessionId)).result.value;
    for (let i = 0; i < 100 && !(await js('!!window.sheetly')); i++) await sleep(100);
    await sleep(600);
    const press = (label) => js(`(() => { const b = [...document.querySelectorAll('.dlg-foot button')].find((e) => e.textContent === '${label}'); b?.click(); return !!b; })()`);
    const edit = (v) => js(`sheetly.wb.transact('t', () => sheetly.wb.setValue(sheetly.sheet, 0, 0, '${v}')), sheetly.autosave()`);
    return { js, press, edit, asks: () => js(`/Recovery/.test(document.querySelector('.dlg')?.textContent)`), value: () => js('sheetly.sheet.get(0, 0)?.v ?? null'), close: async () => (await send('Target.closeTarget', { targetId }), await sleep(300)) };
  };
  await tab(); // stays open: the storage of a private window is gone with its last tab
  const one = await tab();
  await one.edit('first');
  const two = await tab();
  check('a second tab does not offer the work of the first', !(await two.asks()));
  await two.edit('second');
  await two.close();
  const three = await tab();
  check('work of a closed tab is offered', await three.asks());
  await three.press('Recover');
  await sleep(300);
  check('the right work comes back', (await three.value()) === 'second', await three.value());
  await three.close();
  await one.close();
  const four = await tab();
  check('both are still there', await four.asks());
  await four.press('Discard');
  await sleep(300);
  check('after Discard the next one is offered', await four.asks());
  await four.press('Recover');
  await sleep(300);
  check('recovered work stays safe after another crash', ['first', 'second'].includes(await four.value()), await four.value());
  await four.close();
  const five = await tab();
  await five.press('Discard');
  await sleep(300);
  check('nothing is offered twice', !(await five.asks()));
  await send('Target.disposeBrowserContext', { browserContextId });
  return out;
}

// ---------------------------------------------------------------- run

const steps = +(opt.steps ?? 80);
const all = new Map();
let count = 0;
if (opt.checks) {
  for (const line of await tabChecks()) {
    console.log(line);
    if (line.startsWith('FAIL')) all.set(line, '');
  }
  for (const found of await Promise.all(PHONES.map((_, i) => session(i, 0)))) for (const [k, v] of found) all.set(k, v);
  for (const k of all.keys()) if (!k.startsWith('FAIL')) console.log(k);
  console.log(all.size ? `\n${all.size} problems.` : '\nAll checks passed.');
} else if (opt.seed) {
  await session(+opt.seed, steps, console.log);
  count = 1;
} else {
  until = Date.now() + +(opt.seconds ?? 60) * 1000;
  let seed = +(opt.from ?? Date.now() % 1e6);
  await Promise.all(Array.from({ length: +(opt.pages ?? 6) }, async () => {
    while (Date.now() < until) {
      const n = seed++;
      for (const [k, v] of await session(n, steps)) {
        const kind = k.replace(/:\d+:\d+|\d+/g, '#').slice(0, 130);
        const old = all.get(kind);
        if (old) old.count++;
        else all.set(kind, { text: k, steps: v, seed: n, count: 1 });
      }
      count++;
    }
  }));
  for (const b of [...all.values()].sort((a, c) => c.count - a.count)) console.log(`\n[${b.count}x] seed=${b.seed}\n  ${b.text}\n  after: ${b.steps}`);
  console.log(`\n${count} sessions of ${steps} steps, ${all.size} kinds of problem.`);
}
await send('Browser.close').catch(() => {});
server.close();
await new Promise((r) => (browser.exitCode === null ? browser.once('exit', r) : r()));
rmSync(tmp, { recursive: true, force: true, maxRetries: 10, retryDelay: 200 });
process.exit(all.size ? 1 : 0);
