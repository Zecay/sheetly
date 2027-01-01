# What works between Sheetly and Excel, Word and other programs

Checked in January 2027 against the desktop versions of Excel and Word (Microsoft 365, US English settings, Windows).
Nothing here was checked in LibreOffice, Google Sheets, or Excel on a Mac or in another language.

## In short

| Going between Sheetly and… | Values | Formulas | Looks | What gets lost |
| --- | --- | --- | --- | --- |
| Excel `.xlsx` | exact | kept | kept | macros, PivotTables, slicers (Sheetly warns first) |
| `.ods` | exact | kept, except links to other workbooks and table names | mostly kept | see [below](#ods) |
| Excel 97-2003 `.xls` | exact | become their results | mostly kept | see [below](#xls) |
| `.csv`, `.tsv` | as shown | become their results | lost | everything except the text of one sheet |
| Web page `.html` | as shown | become their results | mostly kept | see [below](#web-pages) |
| Copy and paste with Excel and Word | exact | inside Sheetly only | kept | see [below](#copy-and-paste) |

240 workbooks with random contents were made in every format and opened in Excel, twice. Excel opened all of them without a
repair message and read the same values, apart from formulas that refer to themselves and the cases listed here.

## Calculating

The same questions were put to Excel and Sheetly:

| | Questions | Different |
| --- | --- | --- |
| Formulas, around 260 functions with normal and odd arguments | 21,640 | 76 |
| Number formats | 3,614 | 13 |
| Typed text: what becomes a number, date, time or formula | 291 | 9 |
| Fill handle series | 4,460 | 6 |
| Sort order | 22 lists, both ways | 0 |
| Formulas after inserting, deleting and moving cells | 1,000 | 9 |
| Copied formulas | 182 | 4 |
| Cells colored by 200 conditional formatting rules | 4,060 | 2 |

Excel's answers are saved in [tests/excel](tests/excel), so `npm test` compares Sheetly with Excel even on a computer without it.
Every difference is listed in [known.json](tests/excel/known.json); a new one makes the test fail.

The differences that are left:

- `RATE`, `IRR` and `XIRR` sometimes find an answer where Excel gives up, or the other way around, for odd cash flows.
- `#CIRC!` is Sheetly's own. Excel shows a message and 0.
- A few formats such as `TEXT(1,2.5)`, and the last digits of extremely large numbers.
- On purpose: `€5` and `5 €` become numbers, and so do digits of other scripts.

Functions that Sheetly does not have: `LAMBDA` and its helpers (`MAP`, `REDUCE`, `BYROW`…), `LINEST`, `TREND`, `GROWTH`, `CELL`,
`CONVERT`, `BASE`, `DECIMAL`, `DEC2BIN` and its relatives, `ROMAN`, `ARABIC`, `ERF`, `GAMMALN`, `TRIMMEAN`, `CONFIDENCE`, `MIRR`, `DB`, bond
prices, complex numbers and statistical tests such as `T.TEST`. They show `#NAME?`, but stay in the file, so Excel can still calculate them.

## `.xlsx`

A file made by Excel was opened in Sheetly, saved, and compared in Excel: 5,856 of 5,877 properties were the same. The others:

- rows with automatic height get a fixed one
- four theme color shades were off by 1 of 255
- a single-cell Ctrl+Shift+Enter formula becomes a normal one, with the same result

Kept but not shown in Sheetly: pictures, shapes, sparklines, some chart types, pattern and gradient fills, rotated text,
mixed formatting inside a cell, page setup, groups, and protection (which Sheetly does not enforce).

## `.ods`

Kept both ways: values, formulas, number formats, fonts, colors, borders, merged cells, sizes, names, tab colors, and hidden sheets, rows and columns.

Lost: notes, links, charts, dropdown lists, color rules, filters, frozen panes, zoom, protection, names that belong to one sheet,
pattern fills, diagonal borders, rotated text, and double underline.

## `.xls`

Kept both ways: values, number formats, fonts, borders, merged cells, sizes, frozen panes and hidden sheets. Colors come from a small palette, so some shades change a little.

Lost: formulas (their results stay), names, notes, links, charts, dropdown lists, color rules and filters.

## `.csv` and `.tsv`

Same as Excel, except that Excel leaves out empty columns on the left, and fills cells that are too narrow with a different number of `#`.

## Web pages

A web page holds what the cells show, so `0.33` stays 0.33 and not 1/3. Excel saves a workbook as several files: open `sheet001.html`
in the folder next to the page. Sheetly says so if you open the wrong one.

## Copy and paste

Checked through files with the same contents as the clipboard, not by pressing Ctrl+C and Ctrl+V in both programs.

- **Sheetly to Excel**: exact values, number formats, fonts, colors, borders and merged cells. Formulas arrive as results.
- **Sheetly to Word**: fonts, sizes, colors, borders, alignment and merged cells.
- **Word to Sheetly**: tables with their formatting. Numbers and dates become real numbers and dates. A table with text around it arrives as plain text.
- **Excel to Sheetly**: values, number formats and formatting. Formulas arrive as results.

Copying inside Sheetly does not take merged cells along yet.

## Not checked

Printing, Excel for Mac and the web, other languages, and files with passwords.
