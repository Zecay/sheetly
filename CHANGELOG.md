# Changelog

All notable changes to Sheetly are listed here, newest first.
Sheetly is in early **alpha**: expect bugs, and please report them in the GitHub issues.

## 0.3.0-alpha

Added:

- File > Export can now write Text (Tab delimited) `.tsv`, Web Page `.html`, OpenDocument Spreadsheet `.ods` and Excel 97-2003 `.xls`, in the desktop app and the browser version. `.xls` keeps values and formatting; formulas are saved as their results. Exporting does not change the file you are working on.
- The browser version works with touch on phones and tablets: tap to select, swipe to scroll, pinch to zoom, double tap to edit, long press for the right-click menu, and a fold-away ribbon on small screens. Your work is also kept when you switch away from the browser tab.
- Groundwork for Linux and macOS: an automatic build for Windows, Linux (`.AppImage`, `.deb`) and macOS (`.dmg`). On a Mac, Sheetly uses the system window buttons, shows shortcuts as ⌘ keys, uses Cmd+click to add to a selection and Option-drag to copy cells, and opens files double-clicked in Finder. Fonts fall back to look-alikes where Calibri or Segoe UI are not installed. These builds have not been tested on Linux or macOS yet.
- Shift+Ctrl+Z (Shift+Cmd+Z on a Mac) also redoes.
- Sheetly opens every format it can save: `.tsv`, `.ods`, `.xls` and `.html` tables, as well as `.xlsx`, `.csv` and `.sheetly`. Save As offers all of them. Formulas in `.xls` files open as their results. Sheetly warns once before saving to a format that loses sheets, formulas or charts.
- Charts: column, bar, line, area, pie, doughnut and scatter (Insert > Charts), side by side, stacked or 100% stacked. They follow the data as it changes, and you can move, resize, edit (double-click or right-click) and delete them, with undo. Charts are saved in `.xlsx` and `.sheetly` files, and charts in Excel files open in Sheetly.
- Icon sets in conditional formatting (Home > Conditional Formatting > Icon Sets), all 17 of Excel's sets. Icon sets in `.xlsx` files are kept when you open and save them.
- When the window is too narrow for the whole ribbon, groups on the right fold into a single button that opens the group below it, instead of being cut off.
- About 130 more functions, for around 260 in total: finance (PMT, NPV, IRR, XIRR...), statistics (PERCENTILE, CORREL, FORECAST, NORM.DIST...), dates (NETWORKDAYS, WORKDAY, WEEKNUM, YEARFRAC...), text (TEXTSPLIT, TEXTBEFORE, TEXTAFTER...), SUBTOTAL, AGGREGATE, INDIRECT, OFFSET, HYPERLINK, LET, matrix functions and more.
- Formulas that spill over several cells, as in current Excel: FILTER, SORT, UNIQUE, SEQUENCE, `=A1:A5*2`, array constants like `{1,2;3,4}`, `A1#` for a whole result, `@` for one value, and `#SPILL!` when something is in the way. They are saved to `.xlsx` as dynamic arrays.
- Data validation (Data > Data Validation): dropdown lists (Alt+Down opens them), limits for numbers, dates, times and text length, custom formulas, input messages and error alerts. Rules in `.xlsx` files now work.
- Notes (Review > New Note, Shift+F2) with a red corner and a hover box, and links (Insert > Link, Ctrl+K; Ctrl+click opens them). Only web and email links, and places in the workbook, can be opened. Notes and links in `.xlsx` files are now shown.
- Data > Remove Duplicates, Text to Columns and Goal Seek.
- Hide and unhide sheets (right-click a sheet tab). Hidden sheets in `.xlsx` files stay hidden.
- Typing `1 1/2`, `Jan 5`, `5-Jan` or `Mar 2024` gives a number or date, as in Excel.

Changed:

- A range used where one value is expected, such as `=A1:A5`, now spills instead of showing the value of the same row. Write `=@A1:A5` for the old result. Formulas in existing `.xlsx` files keep their old result; in `.sheetly` files they spill.

Fixed:

- Functions given single cells treat them like Excel: `SUM(A1,B1)` skips text, `AVERAGE` skips blanks, `COUNTA` of an empty cell is 0, and `COUNTIF` and `SUMIF` work on one cell.
- `COUNTIF` and `SUMIF` count empty cells below the last used row, and a number also matches the same number stored as text.
- Results of LOOKUP in a table, TRUNC, MODE, RIGHT, CEILING, FLOOR, WEEKDAY types 11 to 17 and DATEDIF "YD". Results too large for a number show `#NUM!`, `=1.1*3=3.3` is TRUE, and 2/30/2024 stays text.
- Replace keeps hidden decimals and times, and wildcards work when replacing and with "Match entire cell contents".
- Paste Special > Transpose turns relative references too. Filling "Apr, May" continues with Jun, and filling one date counts up by a day.
- Removing a filter gives rows their own height back, deleting frozen rows or columns shrinks the frozen area, and a time shows without a date in the formula bar.
- With manual calculation, a formula shows its result when you type it.
- Copying cells that contain line breaks pastes correctly into other programs.

## 0.2.1-alpha

Fixed:

- Comments, hyperlinks and data validation now stay with their cells when you sort, cut and paste, drag, or insert and delete shifted cells. Undo restores them.
- Conditional formatting saved to `.xlsx` keeps top/bottom, above/below average and all text rules. Text and formula values are written the way Excel expects.
- Opening `.xlsx` files keeps rule priority, stop-if-true, rules on several ranges, percent rankings, and blank, error and date rules. Icon sets are not supported yet.
- Conditional formatting follows moved cells and inserted or deleted rows, and cell-value formulas apply relative to each cell.
- Moving cells to another sheet keeps their formulas and references pointing at the right sheet.

## 0.2.0-alpha

Added:

- Appearance panel (File > Options > Appearance, or View > Appearance) that changes the real app live.
- 28 pre-built themes, one-click themes from a single color, "Surprise me", and your own saved themes.
- Full color control over the top bar, ribbon, sheet, headers, gridlines, selection, menus and text, with gradients.
- Wallpapers (gradient or your own picture), 12 textures, and adjustable see-through sheet and toolbars.
- 10 animated backgrounds including Black Hole, Aurora and Retro Sun, with speed, amount and performance settings. They pause when Sheetly is minimized or not focused.
- Interface font, text size, rounded corners, and optional menu and dialog animations.

Fixed:

- The first cell of a multi-cell selection is now highlighted with the rest, with a thin outline marking the active cell.
- The sheet no longer flashes black when it is resized, such as when opening the Appearance panel.
- Borders on merged cells no longer disappear: fills are painted first, so a neighbouring cell or merge cannot erase them. Borders added in dark mode are now stored as black and shown light on the dark background, so they stay visible on coloured fills and in other apps.
- Saved `.xlsx` files avoid more causes of Excel's repair prompt: invalid or too-long sheet names, overlapping merges, invalid names, unsupported error codes, bad colour scales, and values over Excel's row height, column width and cell text limits.
- Opening `.xlsx` files: 1904-date workbooks, ISO date cells, sheet-scoped names and default column widths are now read correctly.
- Hyperlinks, comments and data validation from opened `.xlsx` files are now kept when saving. Sheetly does not show or edit them yet.

## 0.1.0-alpha (first public release)

First public version.

- Virtualized grid of 1,048,576 rows x 16,384 columns, selection, keyboard, editing, resizing, freeze panes.
- Formula engine with dependency graph, about 130 functions, autocomplete with argument hints, coloured references, named ranges.
- Undo/redo, clipboard (also tab-separated text), fill handle, insert/delete, find/replace, sort and filter.
- Formatting, Format Cells, format painter, conditional formatting, cell styles.
- Multiple sheets, `.xlsx` / `.csv` / `.sheetly` files, autosave recovery, recent files.
- Zoom, context menus, tooltips, shortcuts, print to PDF, dark mode.
- Hardening: limits on nested formulas, huge selections and hostile files, atomic saves, safer recovery.
- Borders menu with icons; "Merge cells" option in Format Cells > Alignment; borders on merged cells draw correctly.
- Windows installer about 1.2 MB, portable exe about 3.4 MB.

Known gaps: no charts; Windows only (Linux, macOS and phones planned); the UI has only been tested by hand on a few files.

