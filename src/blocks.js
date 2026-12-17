#!/usr/bin/env node
'use strict';
/* Builds the blocks the books inline:
 *   XLSIM  — engine + sheet UI + sheet CSS (books with Excel exercises), states the engine version
 *   STSIM  — Stata simulator from _system/stsim/ (books with Stata exercises, div.st-ex), states the engine version.
 *            Ready for the build of STSIM: it needs stsim-engine.js (exports VERSION), stsim-ui.js, stsim.css and, when present,
 *            stsim-data.js; until _system/stsim/ has them a book with Stata exercises cannot be updated (and check.js fails it).
 *   CODEX  — checker for code exercises and checked questions
 * and the HTML of an exercise from its JSON.
 *
 *   node _system/xlsim/src/blocks.js --update <book.html>   refresh XLSIM / CODEX blocks in a book (adds or removes them as needed)
 *   node _system/xlsim/src/blocks.js --static <book.html>   rebuild every Excel exercise's static table from its JSON (after editing the data)
 *   node _system/xlsim/src/blocks.js --test                 run the engine tests first (exit 1 on failure)
 */
const fs = require('fs');
const path = require('path');
const X = require('./xlsim-engine.js');
const D = __dirname;
const read = f => fs.readFileSync(path.join(D, f), 'utf8');

function xlsimBlock() {
  return '<!-- BEGIN XLSIM -->\n' +
    `<div id="xlsim" hidden data-xlsim-version="${X.VERSION}"></div>\n` +
    `<style>/* XLSIM ${X.VERSION} */\n${read('xlsim.css')}</style>\n` +
    `<script>/* XLSIM engine ${X.VERSION} */\n${read('xlsim-engine.js')}</script>\n` +
    `<script>/* XLSIM function help ${X.VERSION} */\n${read('xlsim-fninfo.js')}</script>\n` +
    `<script>/* XLSIM sheet UI ${X.VERSION} */\n${read('xlsim-ui.js')}</script>\n` +
    '<!-- END XLSIM -->';
}
/* STSIM next to XLSIM: _system/stsim when this file is _system/xlsim/src/blocks.js (a clone of each repository) */
const STSIM_DIR = [path.join(D, '..', '..', 'stsim'), path.join(D, '..', 'stsim')].find(p => fs.existsSync(path.join(p, 'stsim-engine.js'))) || path.join(D, '..', '..', 'stsim');
function stsimBlock() {
  const rs = f => fs.readFileSync(path.join(STSIM_DIR, f), 'utf8');
  const has = f => fs.existsSync(path.join(STSIM_DIR, f));
  for (const f of ['stsim-engine.js', 'stsim-ui.js', 'stsim.css']) if (!has(f)) throw new Error('STSIM is not built: _system/stsim/' + f + ' is missing');
  const ver = require(path.join(STSIM_DIR, 'stsim-engine.js')).VERSION;
  if (!ver) throw new Error('stsim-engine.js must export VERSION');
  return '<!-- BEGIN STSIM -->\n' +
    `<div id="stsim" hidden data-stsim-version="${ver}"></div>\n` +
    `<style>/* STSIM ${ver} */\n${rs('stsim.css')}</style>\n` +
    (has('stsim-data.js') ? `<script>/* STSIM data */\n${rs('stsim-data.js')}</script>\n` : '') +
    `<script>/* STSIM engine ${ver} */\n${rs('stsim-engine.js')}</script>\n` +
    `<script>/* STSIM window UI ${ver} */\n${rs('stsim-ui.js')}</script>\n` +
    '<!-- END STSIM -->';
}
function codexBlock() {
  return '<!-- BEGIN CODEX -->\n' +
    `<style>\n${read('codex.css')}</style>\n<script>\n${read('codex.js')}</script>\n` +
    '<!-- END CODEX -->';
}
const esc = X.esc;
const STATIC_NOTE = 'Without scripts and in print this table is shown; compute the yellow cells with a question mark by formula — the solution is below.';
/* the HTML of one Excel exercise (design README, "Excel tasks"); solutionId = id of the <details> with the worked solution
   that follows it. opts: head ("Sheet 1 · B5–E15"; default from the range), note (a hint shown with the sheet too),
   intro (a line above the sheet). The static table and its note are only seen without scripts and in print. */
function exerciseHtml(ex, solutionId, opts) {
  opts = typeof opts === 'string' ? { intro: opts } : (opts || {});
  const errs = X.validateExercise(JSON.parse(JSON.stringify(ex)));
  if (errs.length) throw new Error('exercise ' + ex.id + ' is invalid:\n  ' + errs.join('\n  '));
  const json = JSON.stringify(ex).replace(/</g, '\\u003c');
  const head = opts.head || 'Sheet · ' + String(ex.range).replace(':', '–');
  return `<div class="xl-ex" id="${esc(ex.id)}" data-solution="${esc(solutionId)}">\n` +
    `<p class="xl-head"><span class="xl-tag">Sheet</span>${esc(head)}</p>\n` +
    (opts.intro ? `<p class="xl-intro">${opts.intro}</p>\n` : '') +
    `<div class="xl-static">${X.staticTable(ex)}\n<p class="xl-note">${STATIC_NOTE}</p></div>\n` +
    (opts.note ? `<p class="xl-note">${opts.note}</p>\n` : '') +
    `<script type="application/json" class="xl-data">${json}</script>\n</div>`;
}
/* every .xl-static of a book (or sample) rebuilt from the exercise's JSON; the note inside it is kept */
function closingDiv(html, open) {                    // index just after the </div> that closes the <div at `open`
  const re = /<div\b|<\/div>/g; re.lastIndex = open;
  let depth = 0, m;
  while ((m = re.exec(html))) { if (m[0] === '</div>') { if (--depth === 0) return m.index + 6; } else depth++; }
  return -1;
}
function refreshStatic(html) {
  let n = 0, out = '', at = 0;
  const reEx = /<div class="xl-ex"[^>]*\sid="([^"]+)"[^>]*>/g;
  let m;
  while ((m = reEx.exec(html))) {
    const exEnd = closingDiv(html, m.index);
    if (exEnd < 0) throw new Error(m[1] + ': the exercise <div> is not closed');
    const chunk = html.slice(m.index, exEnd);
    const js = (/<script type="application\/json" class="xl-data">([\s\S]*?)<\/script>/.exec(chunk) || [])[1];
    const st = chunk.indexOf('<div class="xl-static">');
    if (!js || st < 0) continue;
    let ex; try { ex = JSON.parse(js); } catch (e) { throw new Error(m[1] + ': exercise data are not valid JSON'); }
    const errs = X.validateExercise(JSON.parse(JSON.stringify(ex)));
    if (errs.length) throw new Error('exercise ' + m[1] + ' is invalid:\n  ' + errs.join('\n  '));
    const stEnd = closingDiv(chunk, st), inner = chunk.slice(st + '<div class="xl-static">'.length, stEnd - 6);
    const note = (/\n?<p class="xl-note">[\s\S]*?<\/p>\s*$/.exec(inner) || [''])[0];
    out += html.slice(at, m.index) + chunk.slice(0, st) + '<div class="xl-static">' + X.staticTable(ex) + note + '</div>' + chunk.slice(stEnd);
    at = exEnd; reEx.lastIndex = exEnd; n++;
  }
  return { html: out + html.slice(at), count: n };
}
/* replace or insert a marked block just before </body>, or remove it */
function setBlock(html, name, content) {
  const re = new RegExp(`\\n?<!-- BEGIN ${name} -->[\\s\\S]*?<!-- END ${name} -->\\n?`);
  html = html.replace(re, '\n');
  if (!content) return html.replace(/\n{3,}<\/body>/, '\n</body>');
  return html.replace(/\s*<\/body>/, () => '\n' + content + '\n</body>');   // function: '$&', "$'" in the code must stay literal
}
function updateBook(file) {
  let html = fs.readFileSync(file, 'utf8');
  const hasXl = /class="xl-ex"/.test(html), hasCx = /class="cx"/.test(html) || /class="cx /.test(html);
  html = setBlock(html, 'XLSIM', hasXl ? xlsimBlock() : null);
  const hasSt = /class="st-ex"/.test(html);
  html = setBlock(html, 'STSIM', hasSt ? stsimBlock() : null);
  html = setBlock(html, 'CODEX', hasCx ? codexBlock() : null);
  fs.writeFileSync(file, html, 'utf8');
  return { xlsim: hasXl, stsim: hasSt, codex: hasCx };
}
module.exports = { xlsimBlock, stsimBlock, codexBlock, exerciseHtml, refreshStatic, setBlock, updateBook, VERSION: X.VERSION };

if (require.main === module) {
  const a = process.argv.slice(2);
  if (a[0] === '--update' && a[1]) { console.log(JSON.stringify(updateBook(a[1]))); }
  else if (a[0] === '--static' && a[1]) {
    const r = refreshStatic(fs.readFileSync(a[1], 'utf8'));
    fs.writeFileSync(a[1], r.html, 'utf8');
    console.log(JSON.stringify({ static: r.count }));
  }
  else if (a[0] === '--test') { require('child_process').execFileSync(process.execPath, [path.join(D, '..', 'test', 'test.js')], { stdio: 'inherit' }); }
  else console.log('usage: node _system/xlsim/src/blocks.js --update <book.html> | --static <book.html> | --test');
}
