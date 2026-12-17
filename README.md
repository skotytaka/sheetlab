# SheetLab — spreadsheet exercises inside an HTML page

A spreadsheet built for **exercises**: a task's block of a workbook (layout, column widths, formats, merged cells, other sheets as tabs), the student types formulas, and **Check** says for every cell what is wrong and why. The formulas use the same syntax and function names as common spreadsheet programs such as Microsoft Excel, so what students practise here works there. Plain JavaScript, no libraries, no server: one HTML file that works offline, on a PC, an iPad or a phone.

**▶ [Try the demo](https://skotytaka.github.io/sheetlab/)** · used in [StudyBook Builder](https://github.com/skotytaka/studybook-builder) · sister project: [StatLab – statistics commands in the browser](https://github.com/skotytaka/statlab)

*The engine is called XLSIM inside the code (`xlsim-engine.js`, `window.XLSIM`, CSS classes `xl-…`).*

## Features
- **Formula engine** (no `eval`): 105 functions — financial (FV, PV, PMT, NPER, RATE, NPV, IRR, IPMT, PPMT, SLN, SYD, EFFECT, NOMINAL), statistical (AVERAGE, STDEV.S, VAR.S, CORREL, SLOPE, INTERCEPT, RSQ, FORECAST.LINEAR, NORM.DIST, T.INV.2T …), lookup (VLOOKUP, INDEX, MATCH), logical, text and date functions; the usual error values (#DIV/0!, #VALUE!, #REF! …), the usual operator precedence (`=-2^2` is 4), the 1900 date system, number formats, references to other sheets.
- **Mouse and keyboard as people expect from a spreadsheet**: typing in the cell, Enter / Edit / Point modes, pointing at cells while writing a formula, F2, F4 ($), fill handle in four directions with series, long drags with auto-scroll, Ctrl+arrows, Ctrl+C / X / V with the system clipboard, Alt+= AutoSum, Ctrl+Z / Y, row and column headers, column resizing, right-click menu, status bar (Average, Count, Sum).
- **Function help** while typing: the arguments of the function, autocomplete, and a dialog to pick a function and fill in its arguments (fx, Shift+F3). All descriptions are written for SheetLab.
- **Checking**: an answer passes when it is a formula with the required function and gives the model's value on the original numbers **and on new random numbers**; follow-up errors are told apart from the cell that causes them; a right number typed by hand counts but is marked yellow; a block filled by one copied formula is reported as one item.
- **Hints in three steps** (function → structure → formula), **Solution** with explained model formulas, **New numbers**, **Reset**, **Full screen** with a task panel, progress per part.
- Comma notation (`=IF(A1>B1,25)`, the default) or semicolon notation (`=IF(A1>B1;25)`, decimal comma, as in many European versions), switchable.
- **Static version** for print and without JavaScript: the task as a table and the solution.
- Light and dark mode, touch screens, 390 px phones.

## Quick start
```html
<link rel="stylesheet" href="src/xlsim.css">           <!-- or inline it -->
<div class="xl-ex" id="demo-xl1" data-solution="demo-xl1-sol">
  <script type="application/json" class="xl-data">
  { "id": "demo-xl1", "title": "Future value", "locale": "en", "range": "B2:C6",
    "cells": { "B2": "Deposit", "C2": {"v": 1000, "fmt": "#,##0.00"}, "B3": "Rate", "C3": {"v": 0.05, "fmt": "0.00%"},
               "B4": "Years", "C4": {"v": 3, "fmt": "0"}, "B6": "Future value" },
    "answers": { "C6": { "model": "=FV(C3,C4,,-C2)", "fmt": "#,##0.00", "require": ["FV"],
                         "hints": ["Function FV.", "FV(rate, nper, pmt, pv)", "=FV(C3,C4,,-C2)"] } },
    "vary": { "C2": {"min": 500, "max": 5000, "step": 100} } }
  </script>
</div>
<details id="demo-xl1-sol"><summary>Solution</summary> … </details>
<script src="src/xlsim-engine.js"></script>
<script src="src/xlsim-fninfo.js"></script>
<script src="src/xlsim-ui.js"></script>
```
Every `div.xl-ex` with its JSON becomes a sheet. For a whole page use Node: `src/blocks.js` makes the exercise HTML with its static table (`exerciseHtml(ex, solutionId)`) and the inlined block (`xlsimBlock()`); `build/build_demo.js` builds the demo this way.

## Exercise data
Documented at the top of the exercise section of `src/xlsim-engine.js` ("Exercise JSON"); `build/build_demo.js` has five complete examples. Main fields: `locale` (`"en"` or `"sk"` = semicolon notation), `range`, `cells` (labels and given numbers with formats), `answers` (`model`, `alt`, `require`, `fmt`, `label`, `explain`, `hints`), `vary`, `cols`, `styles`, `merge`, `sheets`, `groups`, `stored` (results a spreadsheet program stored in the workbook, checked by the tests), `free: true` for a practice sheet.

## Tests
```bash
node test/test.js                 # engine: 370 checks (functions against published reference values, spreadsheet quirks, checker)
python3 test/uitest.py            # 64 checks with real mouse and key events in Chromium (pip install playwright)
node build/build_demo.js          # rebuilds docs/index.html
```
With `python3 tools/make_fixtures.py <workbook.xlsx> …` the tests also recompute every formula of your own workbooks and compare with the results your spreadsheet program stored. The fixtures stay on your computer (`.gitignore`): don't publish workbooks you got from others.

## Language
Everything is in English. The exercise texts (titles, hints, explanations) come from your exercise data, so they can be in any language.

## Limits
Charts, pivot tables, Solver, conditional formatting, array formulas and Ctrl+click multi-area selection are not simulated.

## License and trademarks
MIT — see [LICENSE](LICENSE).

SheetLab is an independent, open-source teaching tool. It is **not affiliated with, endorsed by or sponsored by Microsoft**, and it contains no Microsoft code, help texts, icons or other material. Microsoft and Excel are trademarks of the Microsoft group of companies; they are named here only to say which program the exercises prepare for. Function names and formula syntax are used because formulas only work when they are written the standard way.
