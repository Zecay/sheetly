// npm run fuzz [-- seconds=30 workers=4 from=1]     play many random sessions at once
// npm run fuzz -- seed=123 [show=1]                 play one session again (show: list the formulas after each step)
import { fork } from 'node:child_process';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { rolldown } from 'rolldown';

const opt = Object.fromEntries(process.argv.slice(2).map((a) => a.split('=')));
const here = path.dirname(fileURLToPath(import.meta.url));
const out = mkdtempSync(path.join(tmpdir(), 'sheetly-fuzz-'));
process.on('exit', () => rmSync(out, { recursive: true, force: true }));
const bundle = await rolldown({ input: { engine: path.join(here, 'engine.ts'), worker: path.join(here, 'worker.ts') }, platform: 'node' });
await bundle.write({ sourcemap: true, dir: out, format: 'esm', entryFileNames: '[name].mjs', chunkFileNames: '[name].mjs' });

if (opt.seed) {
  const { play, session } = await import(pathToFileURL(path.join(out, 'engine.mjs')).href);
  let steps = session(+opt.seed);
  if (opt.keep !== undefined) steps = opt.keep.split(',').filter(Boolean).map((i) => steps[+i]);
  const r = play(+opt.seed, steps, opt.show ? console.log : undefined);
  console.log(r.steps.map((s, i) => `${i + 1}. ${s}`).join('\n') + '\n' + (r.error ?? 'No problem found.'));
  process.exit(r.error ? 1 : 0);
}

const seconds = +(opt.seconds ?? 30);
const workers = +(opt.workers ?? 4);
const from = +(opt.from ?? (Date.now() % 1e9));
const bugs = new Map();
let total = 0;
await Promise.all(Array.from({ length: workers }, (_, i) => new Promise((resolve) => {
  const p = fork(path.join(out, 'worker.mjs'), { execArgv: ['--max-old-space-size=300', '--enable-source-maps'], silent: true });
  let at = 0;
  let clean = false;
  let err = '';
  let timer;
  const alive = () => {
    clearTimeout(timer);
    timer = setTimeout(() => {
      add({ kind: 'hang', seed: at, error: 'stuck for a minute', steps: [], keep: [] });
      clean = true;
      p.kill();
    }, 60000);
  };
  p.stderr.on('data', (d) => (err += d));
  p.on('message', (m) => {
    alive();
    if (m.at) {
      at = m.at;
      total++;
    }
    if (m.bug) add(m.bug);
    if (m.again && bugs.has(m.again)) bugs.get(m.again).count++;
    if (m.done !== undefined) clean = true;
  });
  p.on('exit', (code) => {
    clearTimeout(timer);
    if (!clean) add({ kind: 'process died', seed: at, error: `exit ${code} ${err.slice(0, 500)}`, steps: [], keep: [] });
    resolve();
  });
  alive();
  p.send({ from: from + i, step: workers, ms: seconds * 1000 });
})));
function add(b) {
  const old = bugs.get(b.kind);
  if (old) old.count++;
  if (!old || b.steps.length < old.steps.length) bugs.set(b.kind, { ...b, count: old?.count ?? 1 });
}
const list = [...bugs.values()].sort((a, b) => b.count - a.count);
for (const b of list) console.log(`\n[${b.count}x] seed=${b.seed} keep=${b.keep.join(',')}\n  ${b.steps.join(' > ')}\n  ${b.error}`);
console.log(`\n${total} sessions of 30 steps, ${list.length} kinds of problem.`);
process.exit(list.length ? 1 : 0);
