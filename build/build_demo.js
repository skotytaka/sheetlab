#!/usr/bin/env node
'use strict';
/* Builds docs/index.html — the public demo page (GitHub Pages serves the docs/ folder):
 *   node build/build_demo.js
 * Every task and number on the page is made up for the demo. The page is one self-contained file (works offline). */
const fs = require('fs'), path = require('path');
const D = path.join(__dirname, '..');
const B = require('../src/blocks.js'), X = require('../src/xlsim-engine.js');
const esc = X.esc, EUR = '#,##0.00" €"';

/* 1 · simple and compound interest: functions, hints and a worked solution */
const ex1 = {
  id: 'demo-xl1', title: 'Simple and compound interest', locale: 'en', range: 'B5:D15', cols: { B: 24, C: 14, D: 34 },
  styles: { B5: 'h', B7: 'h2', C7: 'h2', D7: 'h2', B12: 'h2', C12: 'h2', D12: 'h2' }, merge: ['B5:D5'],
  cells: {
    B5: 'Task 1 – a deposit for three years', B7: 'Input', C7: 'Value', D7: 'Note',
    B9: 'Deposit (PV)', C9: { v: 1000, fmt: EUR }, D9: 'amount deposited',
    B10: 'Annual interest rate (i)', C10: { v: 0.05, fmt: '0.00%' }, D10: 'per year',
    B11: 'Number of years (n)', C11: { v: 3, fmt: '0' }, D11: 'whole years',
    B12: 'Result', C12: 'Value', D12: 'How',
    B13: 'FV – simple interest', D13: 'interest always on the deposit only',
    B14: 'FV – compound interest', D14: 'the FV function',
    B15: 'Difference', D15: 'compound − simple'
  },
  answers: {
    C13: { model: '=C9*(1+C10*C11)', fmt: EUR, require: [], label: 'simple',
      explain: 'With simple interest the interest is the same every year: PV · i. After n years, n · PV · i has been added.',
      hints: ['No function needed – the formula is FV = PV · (1 + n · i).', 'Multiply the deposit in C9 by (1 + C10 · C11).', '=C9*(1+C10*C11)'] },
    C14: { model: '=FV(C10,C11,,-C9)', fmt: EUR, require: ['FV'], label: 'compound',
      explain: 'FV(rate, nper, pmt, pv). The deposit is money paid out, hence -C9; the result is a positive amount received at the end.',
      hints: ['The FV function.', 'FV(rate, nper, pmt, pv) – there is no regular payment (pmt) here, leave it empty.', '=FV(C10,C11,,-C9)'] },
    C15: { model: '=C14-C13', fmt: EUR, require: [], label: 'difference',
      explain: 'The difference is interest on interest: with compound interest the interest is added to the principal and earns interest the next year too.',
      hints: ['Subtract the results.', 'Compound (C14) minus simple (C13).', '=C14-C13'] }
  },
  vary: { C9: { min: 500, max: 20000, step: 100 }, C10: { min: 0.01, max: 0.12, step: 0.005 }, C11: { min: 2, max: 15, step: 1 } },
  solutionBy: 'own'
};

/* 2 · one formula copied down: absolute and relative references */
const ex2 = {
  id: 'demo-xl2', title: 'One formula, three rows – practise the $', locale: 'en', range: 'A1:C8', cols: { A: 12, B: 16, C: 14 },
  styles: { A5: 'h2', B5: 'h2', C5: 'h2', A6: 'l', A7: 'l', A8: 'l' },
  cells: { B1: 'Deposit (PV)', C1: { v: 30000, fmt: EUR }, B2: 'Annual rate (i)', C2: { v: 0.06, fmt: '0.00%' }, B3: 'Years (t)', C3: { v: 3, fmt: '0' },
    A5: 'Compounding', B5: 'm (times a year)', C5: 'FV', A6: 'monthly', B6: { v: 12, fmt: '0' }, A7: 'quarterly', B7: { v: 4, fmt: '0' }, A8: 'yearly', B8: { v: 1, fmt: '0' } },
  answers: {},
  vary: { C1: { min: 5000, max: 100000, step: 1000 }, C2: { min: 0.01, max: 0.12, step: 0.005 }, C3: { min: 1, max: 15, step: 1 } },
  solutionBy: 'own'
};
['C6', 'C7', 'C8'].forEach((a, i) => {
  const r = 6 + i;
  ex2.answers[a] = { model: `=FV($C$2/B${r},$C$3*B${r},,-$C$1)`, fmt: EUR, require: ['FV'], label: ['monthly', 'quarterly', 'yearly'][i],
    explain: 'The rate, the years and the deposit are the same for every row – hence $C$2, $C$3, $C$1. The number of compoundings B' + r + ' must move when the formula is copied – no $.',
    hints: ['The FV function; write the formula once in C6 and drag it down with the fill handle.', 'Lock the inputs that must not move when copied with $ (the F4 key).', `=FV($C$2/B${r},$C$3*B${r},,-$C$1)`] };
});

/* 3 · a value from another sheet (tab under the sheet) */
const ex3 = {
  id: 'demo-xl3', title: 'Sales from a price list on another sheet', locale: 'en', range: 'B2:E7', cols: { B: 16, C: 12, D: 12, E: 14 }, sheet: 'Sales',
  styles: { B2: 'h2', C2: 'h2', D2: 'h2', E2: 'h2', B7: 'l' },
  cells: { B2: 'Product', C2: 'Units sold', D2: 'Price', E2: 'Revenue', B3: 'Cup', C3: { v: 120, fmt: '0' }, B4: 'Teapot', C4: { v: 35, fmt: '0' }, B5: 'Saucer', C5: { v: 90, fmt: '0' }, B7: 'Total' },
  sheets: [{ name: 'Prices', range: 'A1:B4', cols: { A: 14, B: 10 }, styles: { A1: 'h2', B1: 'h2' },
    cells: { A1: 'Product', B1: 'Price', A2: 'Cup', B2: { v: 6.5, fmt: EUR }, A3: 'Teapot', B3: { v: 24, fmt: EUR }, A4: 'Saucer', B4: { v: 3.2, fmt: EUR } } }],
  answers: {
    D3: { model: '=Prices!B2', fmt: EUR, label: 'price of a cup', explain: 'A reference to a cell on another sheet: the sheet name, an exclamation mark, the address.', hints: ['Type = and click the Prices tab under the sheet.', 'Click the price of a cup and press Enter.', '=Prices!B2'] },
    D4: { model: '=Prices!B3', fmt: EUR, label: 'price of a teapot', explain: 'The same as D3.', hints: ['Like D3.', 'The Prices tab, the price of a teapot.', '=Prices!B3'] },
    D5: { model: '=Prices!B4', fmt: EUR, label: 'price of a saucer', explain: 'The same as D3.', hints: ['Like D3.', 'The Prices tab, the price of a saucer.', '=Prices!B4'] },
    E3: { model: '=C3*D3', fmt: EUR, label: 'revenue – cup', explain: 'Revenue = quantity × price.', hints: ['Multiply the units by the price.', 'C3 times D3, then drag down.', '=C3*D3'] },
    E4: { model: '=C4*D4', fmt: EUR, label: 'revenue – teapot', explain: 'Revenue = quantity × price.', hints: ['Like E3.', 'C4 times D4.', '=C4*D4'] },
    E5: { model: '=C5*D5', fmt: EUR, label: 'revenue – saucer', explain: 'Revenue = quantity × price.', hints: ['Like E3.', 'C5 times D5.', '=C5*D5'] },
    E7: { model: '=SUM(E3:E5)', fmt: EUR, require: ['SUM'], label: 'total', explain: 'The sum of the revenue of all products.', hints: ['The SUM function (Alt+= inserts it for you).', 'Add E3 to E5.', '=SUM(E3:E5)'] }
  },
  vary: { C3: { min: 10, max: 300, step: 1 }, C4: { min: 5, max: 80, step: 1 }, C5: { min: 10, max: 200, step: 1 } },
  solutionBy: 'own'
};

/* 4 · a wide sheet: one formula copied across 25 columns and down 12 rows (long drags, auto-scroll, fill handle) */
const regions = ['North', 'South', 'East', 'West', 'Centre', 'Coast', 'Hills', 'Lowland', 'Harbour', 'Airport', 'Old Town', 'Park'];
const ex4 = { id: 'demo-xl4', title: 'Year-on-year sales growth of twelve branches', locale: 'en', range: 'A3:AA30', cols: { A: 11 }, cells: { A3: 'Sales (thousand €)', A18: 'Growth (%)' },
  styles: { A3: 'h2', A18: 'h2' }, answers: {}, solutionBy: 'own', groups: [{ range: 'C19:AA30', label: 'growth of all branches', explain: 'One formula =C5/B5-1 copied right and down: the references are relative, they move with the cell.' }] };
let seed = 7; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
for (let c = 2; c <= 27; c++) { const col = X.colName(c); ex4.cells[col + '4'] = { v: 2000 + c - 1, fmt: '0' }; }
regions.forEach((rg, i) => {
  const r = 5 + i, q = 19 + i; let v = 400 + Math.round(rnd() * 600);
  ex4.cells['A' + r] = rg; ex4.cells['A' + q] = rg;
  for (let c = 2; c <= 27; c++) {
    const col = X.colName(c);
    ex4.cells[col + r] = { v, fmt: '#,##0' };
    v = Math.round(v * (1 + (rnd() - 0.35) * 0.12));
    if (c >= 3) ex4.answers[col + q] = { model: `=${col}${r}/${X.colName(c - 1)}${r}-1`, fmt: '0.0%', label: rg + ' ' + (2000 + c - 1),
      explain: 'Growth = this year\'s sales / last year\'s sales − 1.', hints: ['No function needed.', 'In C19 divide C5 by B5 and subtract 1; then use the fill handle right and down.', '=C5/B5-1'] };
  }
});
ex4.cells.A4 = 'Year';

/* 5 · a free sheet */
const ex5 = { id: 'demo-xl5', title: 'Free sheet', locale: 'en', range: 'A1:H15', free: true, cells: { A1: 'Try anything:' } };

[ex1, ex2, ex3, ex4, ex5].forEach(e => { const errs = X.validateExercise(JSON.parse(JSON.stringify(e))); if (errs.length) throw new Error(errs.join('\n')); });

function solution(ex, id) {
  const m = X.buildSheet(JSON.parse(JSON.stringify(ex)), null, null, true);
  const keys = Object.keys(ex.answers), list = keys.length > 12 ? keys.slice(0, 3) : keys;
  const items = list.map(a => {
    const d = ex.answers[a], p = X.parseAddr(a), v = m.text(p.r, p.c);
    return `<li><b>${a}</b>${d.label ? ' · ' + esc(d.label) : ''}: <code>${esc(d.model)}</code> = ${esc(v)}</li>`;
  });
  if (list.length < keys.length) items.push(`<li>… and the same for ${keys.length - list.length} more cells (the formula copied right and down).</li>`);
  return `<details id="${id}"><summary>Solution</summary>\n<ul>${items.join('\n')}</ul>\n</details>`;
}
function task(no, title, q, ex, opts) {
  const tid = 'demo-u' + no, sol = tid + '-sol';
  return `<div class="task" id="${tid}"><div class="task-h"><span class="tn">${esc(no)}</span><span class="tt">${esc(title)}</span><span class="ty">Sheet</span></div>\n` +
    `<p class="task-q">${q}</p>\n${B.exerciseHtml(ex, sol, opts)}\n` +
    (Object.keys(ex.answers || {}).length ? solution(ex, sol) : `<details id="${sol}"><summary>Ideas</summary><p>Try <code>=-2^2</code> (gives 4), <code>=ROUND(2.675,2)</code>, <code>=DATE(2026,10,1)</code>, <code>=1/0</code>, <code>=A1</code> in cell A1 (a circular reference), the fill handle on 1, 2 and a drag, Alt+=, Ctrl+arrows, F4.</p></details>`) + '\n</div>';
}

const css = fs.readFileSync(path.join(D, 'demo', 'book.css'), 'utf8');
const html = `<!DOCTYPE html>
<html lang="en" data-pal="emerald">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="description" content="SheetLab – a spreadsheet for exercises inside an HTML page: formulas, functions, mouse and keyboard, and a checker that explains mistakes.">
<title>SheetLab · spreadsheet exercises in the browser · demo</title>
<style>
${css}
</style></head>
<body>
<header class="cover">
  <div class="cover-in">
    <p class="kicker">SheetLab ${X.VERSION} · open source</p>
    <h1>Spreadsheet exercises in the browser</h1>
    <p class="sub">A sheet with a task, formula checking, hints and solutions</p>
    <p class="meta"><a href="https://github.com/skotytaka/sheetlab">Source code on GitHub</a> · <a href="https://skotytaka.github.io/statlab/">StatLab, the statistics companion</a></p>
  </div>
</header>
<main>
<section id="guide"><h2>What to try</h2>
<ol>
<li><b>Writing a formula:</b> click a cell and start typing <code>=</code>. While typing, click another cell – its address is inserted. Enter confirms, Esc cancels. While you type a function, its arguments are shown; the <b>fx</b> button opens a dialog with every function.</li>
<li><b>Check</b> says for each cell what is wrong and why (follow-up errors too). <b>Hint</b> helps in three steps, <b>Solution</b> shows the model formulas, <b>New numbers</b> changes the inputs (the formula must work for them too), <b>Reset</b> starts again.</li>
<li><b>Mouse and keyboard as you know them:</b> the fill handle in four directions, long drags that scroll the sheet, Ctrl+arrows, F2, F4 ($ signs), Ctrl+C / Ctrl+V, Alt+= (AutoSum), Ctrl+Z.</li>
<li><b>Another sheet:</b> in task 3 type <code>=</code> in D3, click the “Prices” tab under the sheet and then the price.</li>
<li><b>Notation:</b> the button switches between commas (<code>=IF(A1&gt;B1,25)</code>) and semicolons (<code>=IF(A1&gt;B1;25)</code>, as in many European versions).</li>
<li><b>Full screen</b> – the task and the checking move to a panel next to the sheet. On an iPad: tap a cell to select it, tap again to edit.</li>
<li><b>Without scripts and in print</b> a static table and the solution are shown – nothing is lost.</li>
</ol>
</section>

<section id="tasks" class="ch-b" data-n="1">
<header class="part part-b"><span class="part-badge">1</span><span class="part-title">Tasks</span><span class="part-note">made-up tasks for the demo</span><span class="xl-progress"></span></header>
${task('1', 'Simple and compound interest', 'Compute the future value of a deposit with simple and with compound interest, and the difference.', ex1, { head: 'Sheet · B5–D15' })}
${task('2', 'One formula, three rows – practise the $', 'Write the formula only in C6 so that you can drag it to C7 and C8.', ex2, { head: 'Sheet · A1–C8' })}
${task('3', 'Sales from a price list on another sheet', 'The prices are on the sheet “Prices” (the tab under the sheet). Fill in the prices with a reference, compute the revenue and the total.', ex3, { head: 'Sheet Sales · B2–E7' })}
${task('4', 'Year-on-year sales growth', 'In rows 19 – 30 compute the year-on-year growth of each branch. Write the formula in C19 and drag it right to column AA and down.', ex4, { head: 'Sheet · A3–AA30' })}
${task('5', 'Free sheet', 'No task – try whatever you like.', ex5, { head: 'Free sheet · A1–H15' })}

<div class="cx" id="demo-cx1"><p class="cx-q"><span class="tn">6</span><span>Which function returns the monthly payment of a loan?</span></p>
<ol class="cx-opts"><li>FV</li><li>PMT</li><li>NPER</li></ol>
<details class="cx-ans"><summary>Answer</summary><p><b>PMT</b> – <i>payment</i>; FV is the future value and NPER the number of periods.</p></details>
<script type="application/json" class="cx-data">{"type":"choice","correct":1}</script></div>
</section>
<p class="muted">SheetLab is an independent, open-source simulation for teaching. It is not affiliated with, endorsed by or sponsored by Microsoft; Microsoft Excel is a trademark of the Microsoft group of companies and is named only to describe what the exercises practise.</p>
</main>
<footer class="foot"><span>SheetLab ${X.VERSION} · MIT License</span><span>All tasks and numbers are made up</span></footer>
${B.xlsimBlock()}
${B.codexBlock()}
</body></html>
`;
fs.mkdirSync(path.join(D, 'docs'), { recursive: true });
fs.writeFileSync(path.join(D, 'docs', 'index.html'), html, 'utf8');
console.log('docs/index.html', Math.round(html.length / 1024), 'KB, XLSIM', X.VERSION);
