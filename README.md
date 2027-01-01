# Sheetly

A small, fast, offline spreadsheet for Windows. It looks and feels like a modern desktop spreadsheet:
ribbon tabs, a formula bar with `fx`, name box, a virtualized grid of 1,048,576 rows × 16,384 columns (A to XFD),
sheet tabs, a status bar with Average / Count / Sum, zoom, and light and dark mode.

**[Use Sheetly in your browser](https://zecay.dev/sheetly/)** (nothing to install) · **[Download for Windows](https://zecay.dev/download/sheetly/)** · More projects: [zecay.dev](https://zecay.dev)

> **Early alpha (0.3.0-alpha).** Expect bugs. Please open an issue if you find one. See [CHANGELOG.md](CHANGELOG.md).
>
> **Testing status:** the Linux and macOS builds have **not been tested** at all yet, so they may not start or may
> behave oddly. Windows is the main platform, but it can still have bugs too, especially in newer features such as
> the extra export formats. Reports from any platform are very welcome.

Sheetly is an independent project and is not affiliated with Microsoft. It never connects to the internet and collects no data.
Released under the [MIT license](LICENSE).

## Install

1. Get `Sheetly_0.3.0_x64-setup.exe` (the installer) from the [Releases page](https://github.com/Zecay/sheetly/releases). It is about 1.2 MB.
2. Double-click it. It installs for your user only, so no administrator password is needed.
3. **Windows SmartScreen will warn you.** Sheetly is not code-signed (a signing certificate costs money), so Windows
   shows *"Windows protected your PC"*. This is expected for any unsigned app.
   - Click **More info**
   - Click **Run anyway**
4. Start Sheetly from the Start menu.

Requirements: Windows 10 or 11 with the Microsoft Edge WebView2 runtime. Windows 11 and up-to-date Windows 10 already have it.
If the installer says it is missing, install the "Evergreen" WebView2 runtime from Microsoft once.

If you received the bare `sheetly.exe` instead, just double-click it (same SmartScreen steps). It needs no installer.

**Linux and macOS (experimental, untested):** the GitHub build workflow also makes an `.AppImage` / `.deb` and a
`.dmg`. They are not code-signed: on a Mac, right-click Sheetly > **Open** the first time. Testers are welcome (issue #2).

## What you can do

- **Grid**: smooth scrolling, click / drag / Shift / Ctrl selection, arrow keys, Ctrl+arrows, Home, Ctrl+Home/End,
  PageUp/PageDown, F2 to edit, type to replace, Esc to cancel, Delete to clear, resizable rows and columns
  (double-click the border to autofit), freeze panes.
- **Formulas**: `+ - * / ^ & = <> < > <= >= %`, `$A$1` references, ranges, `Sheet2!A1`, named ranges, the errors
  `#DIV/0! #REF! #NAME? #VALUE! #N/A #NUM! #CIRC!`, and about 260 functions (SUM, AVERAGE, COUNTIF(S), SUMIF(S),
  IF, IFS, IFERROR, VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, TEXT, TEXTJOIN, DATE, TODAY, PMT, IRR, NETWORKDAYS and many more).
  Arrays spill like in current Excel (FILTER, SORT, UNIQUE, SEQUENCE, `A1#`).
  Typing `=` shows an autocomplete list with argument hints, and references are colour-coded while you edit.
  Only the cells affected by a change are recalculated.
- **Editing**: undo/redo (200 steps), copy / cut / paste (tables keep their formatting to and from Excel and Word),
  fill handle (copies, adjusts references, continues 1,2,3 / Mon,Tue / Jan,Feb / Item 1, Item 2),
  insert and delete rows and columns with formulas updated, Find & Replace, sort, AutoFilter, notes, links.
- **Data tools**: data validation with dropdown lists, Remove Duplicates, Text to Columns, Goal Seek.
- **Formatting**: font, size, bold / italic / underline / strikethrough, colours, borders, alignment, wrap, merge,
  number formats (General, Number, Currency, Accounting, Percent, Date, Time, Fraction, Scientific, Text, Custom),
  the Format Cells dialog (Ctrl+1), Format Painter, conditional formatting (highlight rules, top/bottom, data bars,
  colour scales, icon sets) and cell styles.
- **Charts**: column, bar, line, area, pie, doughnut and scatter charts (Insert tab), stacked and 100 % stacked,
  that update when the data changes. Drag to move, drag the handles to resize, double-click to edit.
  Charts are saved in `.xlsx` and `.sheetly` files, and charts in Excel files open in Sheetly.
- **Files**: open and save `.xlsx`, `.csv`, `.tsv`, `.ods`, `.xls` (Excel 97-2003), `.html` and Sheetly's own
  `.sheetly`. Formulas in `.xls` files open as their results. Multiple sheets (add, rename, delete,
  reorder, colour, hide), recent files, autosave recovery every minute, print or save as PDF.
- **File safety**: tables, protection, page setup, pictures, sparklines and other things Sheetly cannot edit stay in your
  `.xlsx` files. Macros and PivotTables cannot be kept, and Sheetly warns you before saving over them.
- **Compatibility**: compared with desktop Excel on more than 35,000 questions, and with Word. [What works and what gets lost](COMPATIBILITY.md).
- **Polish**: zoom 10–400 % (also Ctrl + mouse wheel), right-click menus, tooltips on ribbon buttons, Excel-style
  keyboard shortcuts, dark mode (View tab).

## Build it yourself

Needs Node.js 18+ and Rust (stable), plus, on Windows, the Visual Studio "Desktop development with C++" workload
(MSVC + Windows SDK); on Linux, the WebKitGTK packages (`libwebkit2gtk-4.1-dev libappindicator3-dev librsvg2-dev patchelf`
on Debian/Ubuntu); on macOS, the Xcode command line tools. `.github/workflows/build.yml` builds all three: push a
`v*` tag for a draft release, or run it by hand from the Actions tab.

```powershell
npm install
npm test                # formula engine, file formats and editing tests
npm run fuzz            # random edits, saves and undos in the engine, to find bugs
npm run fuzz:ui         # random clicks and typing in hidden browser pages (needs Chrome or Edge)
                        # add "-- phone=1" for touch, "-- checks=1" for fixed touch and recovery checks
npm run tauri build     # produces the installer and the exe
```

Output:

- `src-tauri/target/release/sheetly.exe` (portable, 3.2 MB)
- `src-tauri/target/release/bundle/nsis/Sheetly_0.3.0_x64-setup.exe` (installer, 1.2 MB)

The release profile uses `opt-level = "s"`, `lto = true`, `codegen-units = 1`, `strip = true`, `panic = "abort"`.

## Project layout

- `src/core/` – the spreadsheet engine with no DOM dependency: parser, evaluator, functions, dependency graph and
  recalculation, number formats, editing operations, `.xlsx` / `.csv` / native readers and writers, conditional formats.
- `src/ui/` – canvas grid, cell editor, ribbon, dialogs, file menu, printing.
- `src-tauri/` – the Rust shell: a window plus a few commands for reading and writing files and opening web links.
- `tests/` – unit tests (`npm test`) and random testers (`tests/fuzz/`).
