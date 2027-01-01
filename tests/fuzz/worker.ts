import { kindOf, play, session, shrink } from './engine';

declare const process: { send(m: unknown, done?: () => void): void; on(e: 'message', f: (m: any) => void): void; exit(code: number): void };
declare const setImmediate: (f: () => void) => void;

const seen = new Set<string>();
const say = (m: unknown) => new Promise<void>((ok) => process.send(m, () => setImmediate(ok))); // waits, so the message really leaves before a possible crash
process.on('message', async (m: { from: number; step: number; ms: number }) => {
  const end = performance.now() + m.ms;
  for (let seed = m.from; performance.now() < end; seed += m.step) {
    await say({ at: seed });
    const steps = session(seed);
    const res = play(seed, steps);
    if (!res.error) continue;
    const kind = kindOf(res.error);
    if (seen.has(kind)) {
      await say({ again: kind });
      continue;
    }
    seen.add(kind);
    const small = shrink(seed, steps, kind);
    const last = play(seed, small);
    await say({ bug: { kind, seed, error: last.error ?? res.error, steps: last.steps, keep: small.map((x) => steps.indexOf(x)) } });
  }
  await say({ done: true });
  process.exit(0);
});
