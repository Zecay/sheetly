import { describe, expect, it, vi } from 'vitest';

async function load(ua: string) {
  vi.resetModules();
  vi.stubGlobal('navigator', { userAgent: ua, platform: '' });
  const m = await import('../src/ui/platform');
  vi.unstubAllGlobals();
  return m;
}

describe('platform labels', () => {
  it('keeps Ctrl labels on Windows and Linux', async () => {
    for (const ua of ['Mozilla/5.0 (Windows NT 10.0; Win64; x64)', 'Mozilla/5.0 (X11; Linux x86_64)']) {
      const p = await load(ua);
      expect(p.isMac).toBe(false);
      expect(p.keyLabel('Ctrl+Shift+L')).toBe('Ctrl+Shift+L');
    }
    expect((await load('Mozilla/5.0 (X11; Linux x86_64)')).isLinux).toBe(true);
    expect((await load('Mozilla/5.0 (Linux; Android 14)')).isLinux).toBe(false);
  });

  it('uses Mac symbols on macOS', async () => {
    const p = await load('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)');
    expect(p.isMac).toBe(true);
    expect(p.keyLabel('Ctrl+S')).toBe('⌘S');
    expect(p.keyLabel('Ctrl+Shift+L')).toBe('⇧⌘L');
    expect(p.keyLabel('Ctrl+Shift++')).toBe('⇧⌘+');
    expect(p.keyLabel('Ctrl+Shift+>')).toBe('⇧⌘>');
    expect(p.keyLabel('F5')).toBe('F5');
    expect(p.keyLabel('')).toBe('');
  });
});
