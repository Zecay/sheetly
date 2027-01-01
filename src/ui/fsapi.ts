// Platform layer. Desktop app: Tauri commands. Browser (web build): File System Access API where it exists
// (Chrome/Edge), <input type=file> + download elsewhere (Firefox/Safari). Nothing here touches the network.

export const isTauri = typeof window !== 'undefined' && '__TAURI_INTERNALS__' in window;

async function invoke(cmd: string, args?: any, opts?: any): Promise<unknown> {
  const m = await import('@tauri-apps/api/core');
  return m.invoke(cmd, args, opts);
}

const MAX_READ_BYTES = 256 * 1024 * 1024;
const w = (typeof window !== 'undefined' ? window : {}) as any;
/** True when the browser can open and save in place (Chrome, Edge). */
export const hasFilePicker = !isTauri && typeof w.showOpenFilePicker === 'function' && typeof w.showSaveFilePicker === 'function';
/** Save writes to a real file only on desktop or with the File System Access API; otherwise it downloads a copy. */
export const savesInPlace = isTauri || hasFilePicker;

// Handles of files opened/saved through the browser pickers, keyed by the "path" (file name) the app uses.
const handles = new Map<string, any>();

export interface FileFilter {
  name: string;
  extensions: string[];
}

export const OPEN_FILTERS: FileFilter[] = [
  { name: 'Spreadsheets', extensions: ['xlsx', 'csv', 'sheetly', 'ods', 'xls', 'tsv', 'txt', 'html', 'htm'] },
  { name: 'Excel Workbook', extensions: ['xlsx'] },
  { name: 'CSV (Comma delimited)', extensions: ['csv'] },
  { name: 'Sheetly Workbook', extensions: ['sheetly'] },
  { name: 'OpenDocument Spreadsheet', extensions: ['ods'] },
  { name: 'Excel 97-2003 Workbook', extensions: ['xls'] },
  { name: 'Text (Tab delimited)', extensions: ['tsv', 'txt'] },
  { name: 'Web Page', extensions: ['html', 'htm'] },
];

export function baseName(path: string): string {
  return path.split(/[\\/]/).pop() ?? path;
}
export function ext(path: string): string {
  const m = /\.([^.\\/]+)$/.exec(path);
  return m ? m[1].toLowerCase() : '';
}

function pickerTypes(filters: FileFilter[]): any[] {
  const mime: Record<string, string> = {
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    csv: 'text/csv',
    sheetly: 'application/json',
    tsv: 'text/tab-separated-values',
    html: 'text/html',
    ods: 'application/vnd.oasis.opendocument.spreadsheet',
    xls: 'application/vnd.ms-excel',
    txt: 'text/plain',
    htm: 'text/html',
  };
  return filters.map((f) => ({
    description: f.name,
    accept: Object.fromEntries(f.extensions.map((e) => [mime[e] ?? 'application/octet-stream', ['.' + e]])),
  }));
}
const isAbort = (e: unknown) => !!e && (e as any).name === 'AbortError';

export async function pickOpen(): Promise<{ path: string } | { file: File } | null> {
  if (hasFilePicker) {
    try {
      const [hd] = await w.showOpenFilePicker({
        multiple: false,
        types: pickerTypes([OPEN_FILTERS[0]]),
      });
      handles.set(hd.name, hd);
      return { path: hd.name };
    } catch (e) {
      if (isAbort(e)) return null;
      // anything else: fall through to the <input> picker
    }
  }
  if (isTauri) {
    const { open } = await import('@tauri-apps/plugin-dialog');
    const p = await open({ multiple: false, filters: OPEN_FILTERS });
    if (!p) return null;
    return { path: typeof p === 'string' ? p : (p as any).path };
  }
  return new Promise((resolve) => {
    const inp = document.createElement('input');
    inp.type = 'file';
    inp.accept = OPEN_FILTERS[0].extensions.map((e) => '.' + e).join(',');
    inp.onchange = () => resolve(inp.files && inp.files[0] ? { file: inp.files[0] } : null);
    inp.addEventListener('cancel', () => resolve(null));
    inp.click();
  });
}

export async function pickSave(defaultName: string, filters: FileFilter[]): Promise<string | null> {
  if (isTauri) {
    const { save } = await import('@tauri-apps/plugin-dialog');
    const p = await save({ defaultPath: defaultName, filters });
    return p ?? null;
  }
  if (hasFilePicker) {
    try {
      const hd = await w.showSaveFilePicker({ suggestedName: defaultName, types: pickerTypes(filters) });
      handles.set(hd.name, hd);
      return hd.name;
    } catch (e) {
      if (isAbort(e)) return null;
    }
  }
  return defaultName; // plain download
}

/** Open a web or mail link outside the app. The caller checks the address. */
export async function openUrl(url: string): Promise<void> {
  if (isTauri) await invoke('open_url', { url });
  else window.open(url, '_blank', 'noopener,noreferrer');
}

export async function readBytes(path: string): Promise<Uint8Array> {
  if (!isTauri) {
    const hd = handles.get(path);
    if (!hd) throw new Error('This file is no longer available. Use Open to pick it again.');
    const f: File = await hd.getFile();
    if (f.size > MAX_READ_BYTES) throw new Error('File is too large to open (over 256 MB)');
    return new Uint8Array(await f.arrayBuffer());
  }
  const buf = (await invoke('read_file', { path })) as ArrayBuffer;
  return new Uint8Array(buf);
}

export async function writeBytes(path: string, bytes: Uint8Array): Promise<void> {
  if (isTauri) {
    await invoke('write_file', bytes, { headers: { path: encodeURIComponent(path) } });
    return;
  }
  const hd = handles.get(path);
  if (hd) {
    try {
      const wr = await hd.createWritable();
      try {
        await wr.write(bytes as BlobPart);
      } catch (e) {
        await wr.abort?.().catch?.(() => {});
        throw e;
      }
      await wr.close();
      return;
    } catch (e) {
      if (!(e instanceof DOMException) || e.name === 'QuotaExceededError') throw e;
      // permission lost or the file is gone: drop the handle and download instead
      handles.delete(path);
    }
  }
  const blob = new Blob([bytes as BlobPart]);
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = baseName(path);
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

export async function fileExists(path: string): Promise<boolean> {
  if (!isTauri) return false;
  try {
    return (await invoke('path_exists', { path })) as boolean;
  } catch {
    return false;
  }
}

export async function cliFile(): Promise<string | null> {
  if (!isTauri) return null;
  try {
    return ((await invoke('cli_file')) as string | null) ?? null;
  } catch {
    return null;
  }
}

// ---- app data (autosave recovery) ----
// Desktop: files in the app data folder. Browser: IndexedDB (localStorage is too small for big workbooks).
let dbp: Promise<IDBDatabase> | null = null;
function db(): Promise<IDBDatabase> {
  dbp ??= new Promise((resolve, reject) => {
    const rq = indexedDB.open('sheetly', 1);
    rq.onupgradeneeded = () => rq.result.createObjectStore('data');
    rq.onsuccess = () => resolve(rq.result);
    rq.onerror = () => reject(rq.error);
  });
  return dbp;
}
async function idb<T>(mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const d = await db();
  return new Promise((resolve, reject) => {
    const tx = d.transaction('data', mode);
    const rq = fn(tx.objectStore('data'));
    tx.oncomplete = () => resolve(rq.result);
    tx.onerror = tx.onabort = () => reject(tx.error);
  });
}

export async function dataWrite(name: string, text: string): Promise<void> {
  if (!isTauri) {
    await idb('readwrite', (s) => s.put(text, name));
    return;
  }
  await invoke('data_write', new TextEncoder().encode(text), { headers: { name } });
}
export async function dataRead(name: string): Promise<string | null> {
  if (!isTauri) {
    try {
      const v = await idb('readonly', (s) => s.get(name));
      return typeof v === 'string' ? v : null;
    } catch {
      return null;
    }
  }
  try {
    if (!((await invoke('data_exists', { name })) as boolean)) return null;
    const buf = (await invoke('data_read', { name })) as ArrayBuffer;
    return new TextDecoder().decode(new Uint8Array(buf));
  } catch {
    return null;
  }
}
export async function dataDelete(name: string): Promise<void> {
  if (!isTauri) {
    try {
      await idb('readwrite', (s) => s.delete(name));
    } catch {
      /* ignore */
    }
    return;
  }
  try {
    await invoke('data_delete', { name });
  } catch {
    /* ignore */
  }
}

// ---- recovery copies ----
// Every window or browser tab has its own copy, and a lock that lives as long as it does. So a new window offers
// only what a crashed one left behind, and never touches the copy of a window that is still open.
const webLocks = (): LockManager | undefined => (typeof navigator === 'undefined' ? undefined : navigator.locks);
/** Hold a lock until the tab is gone. False when another tab has it. */
function holdLock(name: string): Promise<boolean> {
  return new Promise((resolve) => {
    webLocks()!
      .request(name, { ifAvailable: true }, (lock) => {
        resolve(!!lock);
        return lock ? new Promise<void>(() => {}) : undefined;
      })
      .catch(() => resolve(false));
  });
}
let own: Promise<string> | null = null;
/** The name this window keeps its recovery copy under. */
export function recoveryName(): Promise<string> {
  own ??= (async () => {
    try {
      if (isTauri) return (await invoke('recovery_own')) as string;
      if (!webLocks()) return 'recovery.json';
      const name = `recovery-${Date.now()}-${Math.random().toString(36).slice(2)}.json`;
      await holdLock(name);
      return name;
    } catch {
      return 'recovery.json';
    }
  })();
  return own;
}
/** Copies left by windows that are gone, newest first. */
export async function recoveryLeft(): Promise<string[]> {
  try {
    if (isTauri) return (await invoke('recovery_left')) as string[];
    const keys = (await idb('readonly', (s) => s.getAllKeys())).map(String).filter((k) => /^recovery(-.*)?\.json$/.test(k));
    const held = new Set((await webLocks()?.query())?.held?.map((l) => l.name));
    return keys.filter((k) => !held.has(k)).sort().reverse();
  } catch {
    return [];
  }
}
/** Take over a leftover copy; false when another window was faster. */
export async function recoveryClaim(name: string): Promise<boolean> {
  try {
    if (isTauri) return (await invoke('recovery_claim', { name })) as boolean;
    return !webLocks() || (await holdLock(name));
  } catch {
    return false;
  }
}

// ---- recent files ----
export interface Recent {
  path: string;
  name: string;
  time: number;
}
// The browser cannot reopen a file by path, so the web build keeps no recent list.
export function loadRecent(): Recent[] {
  if (!isTauri) return [];
  try {
    const v: unknown = JSON.parse(localStorage.getItem('sheetly.recent') ?? '[]');
    if (!Array.isArray(v)) return [];
    return v.filter((r): r is Recent => !!r && typeof r.path === 'string').map((r) => ({ path: r.path, name: typeof r.name === 'string' ? r.name : baseName(r.path), time: typeof r.time === 'number' ? r.time : 0 }));
  } catch {
    return [];
  }
}
export function pushRecent(path: string): void {
  if (!isTauri) return;
  try {
    const list = loadRecent().filter((r) => r.path !== path);
    list.unshift({ path, name: baseName(path), time: Date.now() });
    localStorage.setItem('sheetly.recent', JSON.stringify(list.slice(0, 12)));
  } catch {
    /* ignore */
  }
}
export function removeRecent(path: string): void {
  try {
    localStorage.setItem('sheetly.recent', JSON.stringify(loadRecent().filter((r) => r.path !== path)));
  } catch {
    /* ignore */
  }
}
