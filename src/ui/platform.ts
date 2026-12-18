// Which OS the app runs on, and labels that differ per OS (shortcut keys, PDF printer name).

const nav = (typeof navigator !== 'undefined' ? navigator : { userAgent: '', platform: '' }) as Navigator & { userAgentData?: { platform?: string } };
const plat = `${nav.userAgentData?.platform ?? ''} ${nav.platform ?? ''} ${nav.userAgent ?? ''}`;

/** macOS, and iPad/iPhone (their keyboards use Cmd too). */
export const isMac = /Mac|iPhone|iPad|iPod/i.test(plat);
export const isLinux = !isMac && /Linux|X11|CrOS/i.test(plat) && !/Android/i.test(plat);

/** The "copy while dragging" modifier: Ctrl on Windows/Linux, Option (or Cmd) on a Mac. */
export function copyDragKey(e: MouseEvent): boolean {
  return isMac ? e.altKey || e.metaKey : e.ctrlKey;
}

/** The "add to selection" modifier: Ctrl on Windows/Linux, Cmd on a Mac (Ctrl+click is a right-click there). */
export function addKey(e: MouseEvent): boolean {
  return isMac ? e.metaKey : e.ctrlKey || e.metaKey;
}

/** Shortcut text for the user's OS: "Ctrl+Shift+L" stays as is on Windows/Linux and becomes "⇧⌘L" on a Mac. */
export function keyLabel(s: string): string {
  if (!isMac || !s) return s;
  let rest = s;
  let ctrl = false;
  let shift = false;
  let alt = false;
  for (;;) {
    const m = /^(Ctrl|Shift|Alt)\+(?=.)/.exec(rest);
    if (!m) break;
    if (m[1] === 'Ctrl') ctrl = true;
    else if (m[1] === 'Shift') shift = true;
    else alt = true;
    rest = rest.slice(m[0].length);
  }
  return `${alt ? '⌥' : ''}${shift ? '⇧' : ''}${ctrl ? '⌘' : ''}${rest}`;
}

/** Name of the "print to a PDF file" printer in the desktop app's print dialog. */
export const pdfPrinter = isMac ? 'PDF > Save as PDF' : isLinux ? 'Print to File (PDF)' : 'Microsoft Print to PDF';
