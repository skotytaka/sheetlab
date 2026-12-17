#!/usr/bin/env node
'use strict';
/* Tests for the XLSIM engine:  node test/test.js
 * 1) Excel behaviour students trip over, 2) every function against known Excel results
 * (published reference values), 3) optional: the results Excel stored in your own workbooks
 * (test/fixtures/workbooks.json, made by tools/make_fixtures.py; skipped when absent), 4) copying, F4, notation, display, checker. */
const path = require('path');
const fs = require('fs');
const X = require('../src/xlsim-engine.js');

let pass = 0, fail = 0;
const fails = [];
function ok(name, cond, info) { if (cond) pass++; else { fail++; fails.push(name + (info !== undefined ? '  → ' + info : '')); } }
function near(a, b, tol) { return typeof a === 'number' && Math.abs(a - b) <= (tol === undefined ? 1e-9 * Math.max(1, Math.abs(b)) : tol); }
function show(v) { return X.isErr(v) ? v.code : JSON.stringify(v); }

/* evaluate a formula on a small sheet; cells: {A1: value or '=formula'} */
function calc(formula, cells, loc) {
  const s = new X.Sheet({ loc: loc || 'sk' });
  for (const [a, v] of Object.entries(cells || {})) {
    const p = X.parseAddr(a);
    if (typeof v === 'string' && v[0] === '=') { const e = s.setInput(p.r, p.c, v); if (e) throw new Error(a + ': ' + e.message); }
    else s.setValue(p.r, p.c, v);
  }
  const e = s.setInput(50, 26, formula);
  if (e) return { syntax: e.message };
  s.recalc();
  return s.value(50, 26);
}
function eq(name, formula, expected, cells, opts) {
  opts = opts || {};
  let v;
  try { v = calc(formula, cells, opts.loc); } catch (e) { ok(name, false, 'threw ' + e.message); return; }
  if (typeof expected === 'number') ok(name, near(v, expected, opts.tol), formula + ' = ' + show(v) + ', expected ' + expected);
  else if (expected instanceof X.XLError) ok(name, X.isErr(v) && v.code === expected.code, formula + ' = ' + show(v) + ', expected ' + expected.code);
  else ok(name, v === expected, formula + ' = ' + show(v) + ', expected ' + JSON.stringify(expected));
}
const E = X.ERR;

/* ---------- 1. Excel details students trip over ---------- */
eq('negation before power', '=-2^2', 4);
eq('minus as subtraction', '=0-2^2', -4);
eq('power is left-associative', '=2^3^2', 64);
eq('percent divides by 100', '=50%', 0.5);
eq('percent binds before power', '=2^50%', Math.SQRT2);
eq('TRUE counts as 1 in arithmetic', '=TRUE+1', 2);
eq('SUM ignores TRUE and text in a range', '=SUM(A1:A4)', 3, { A1: 1, A2: true, A3: 'abc', A4: 2 });
eq('SUM counts TRUE typed as an argument', '=SUM(1;TRUE)', 2);
eq('SUM of numeric text argument', '=SUM("3";1)', 4);
eq('SUM of non-numeric text argument', '=SUM("x";1)', E.VALUE);
eq('ROUND half away from zero (negative)', '=ROUND(-2,5;0)', -3);
eq('ROUND 2,675 to 2 places', '=ROUND(2,675;2)', 2.68);
eq('ROUND 2,5 → 3', '=ROUND(2,5;0)', 3);
eq('NPV starts discounting in period 1', '=NPV(10%;-10000;3000;4200;6800)', 1188.4434123352207, null, { tol: 1e-6 });
eq('NPV with period-0 flow outside', '=NPV(8%;A2:A6)+A1', 1922.061554932363, { A1: -40000, A2: 8000, A3: 9200, A4: 10000, A5: 12000, A6: 14500 }, { tol: 1e-6 });
eq('PV sign convention (payments out → positive PV)', '=PV(0,08/12;12*20;500;;0)', -59777.14585118638, null, { tol: 1e-6 });
eq('FV sign convention', '=FV(0,06/12;10;-200;-500;1)', 2581.4033740601, null, { tol: 1e-6 });
eq('PMT sign convention', '=PMT(0,08/12;10;10000)', -1037.0320893591606, null, { tol: 1e-6 });
eq('RATE iterates (monthly)', '=RATE(4*12;-200;8000)', 0.007701472488246008, null, { tol: 1e-9 });
eq('RATE without convergence → #NUM!', '=RATE(10;100;100)', E.NUM);
eq('IRR iterates', '=IRR(A1:A6)', 0.08663094803653171, { A1: -70000, A2: 12000, A3: 15000, A4: 18000, A5: 21000, A6: 26000 }, { tol: 1e-7 });
eq('IRR without a sign change → #NUM!', '=IRR(A1:A3)', E.NUM, { A1: 100, A2: 50, A3: 20 });

/* ---------- 2. operators, types, errors ---------- */
eq('precedence * before +', '=1+2*3', 7);
eq('parentheses', '=(1+2)*3', 9);
eq('concatenation', '="a"&"b"', 'ab');
eq('concatenation of a decimal (sk)', '="x"&1,5', 'x1,5');
eq('concatenation of a decimal (en)', '="x"&1.5', 'x1.5', null, { loc: 'en' });
eq('& binds after +', '=1+2&3', '33');
eq('comparison is case-insensitive', '="abc"="ABC"', true);
eq('number < text', '=5<"a"', true);
eq('text < logical', '="z"<FALSE', true);
eq('blank equals 0', '=A1=0', true);
eq('blank equals ""', '=A1=""', true);
eq('blank in arithmetic', '=A1+1', 1);
eq('numeric text in arithmetic', '="2"*3', 6);
eq('text in arithmetic → #VALUE!', '="a"+1', E.VALUE);
eq('division by zero', '=1/0', E.DIV0);
eq('division by a blank cell', '=1/A1', E.DIV0);
eq('unknown function → #NAME?', '=FOO(1)', E.NAME);
eq('undefined name → #NAME?', '=sadzba*2', E.NAME);
eq('error propagates', '=A1+1', E.DIV0, { A1: '=1/0' });
eq('0^0 → #NUM!', '=0^0', E.NUM);
eq('negative root → #NUM!', '=(-8)^(1/3)', E.NUM);
eq('SQRT of negative → #NUM!', '=SQRT(-1)', E.NUM);
eq('formula referencing a blank cell shows 0', '=A1', 0);
eq('multi-cell range in a single cell → #VALUE!', '=A1:A2', E.VALUE, { A1: 1, A2: 2 });
eq('array arithmetic inside SUMPRODUCT', '=SUMPRODUCT((A1:A3>1)*B1:B3)', 50, { A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 });
eq('slovak notation: comma is decimal', '=1,5*2', 3);
eq('english notation: point is decimal', '=1.5*2', 3, null, { loc: 'en' });
eq('english notation separators', '=ROUND(2.675,2)', 2.68, null, { loc: 'en' });
ok('slovak notation rejects comma separator', (calc('=ROUND(A1,2)', {}) || {}).syntax !== undefined);
ok('english notation rejects semicolon', (calc('=ROUND(A1;2)', {}, 'en') || {}).syntax !== undefined);
ok('missing parenthesis is a syntax error', (calc('=SUM(1;2', {}) || {}).syntax !== undefined);
ok('too few arguments is a syntax error', (calc('=PMT(1;2)', {}) || {}).syntax !== undefined);
{
  const s = new X.Sheet();
  s.setInput(1, 1, '=B1+1'); s.setInput(1, 2, '=A1*2'); s.recalc();
  ok('circular reference is reported', s.circular.length > 0, JSON.stringify(s.circular));
  ok('circular reference cell shows 0', s.value(1, 1) === 0 || s.value(1, 2) === 0);
}
{
  const s = new X.Sheet();
  s.setValue(1, 1, 10); s.setInput(2, 1, '=A1*2'); s.setInput(3, 1, '=A2+A1'); s.recalc();
  ok('recalculation in dependency order', s.value(3, 1) === 30);
  s.setValue(1, 1, 1); s.recalc();
  ok('recalculation after an input change', s.value(3, 1) === 3);
}

/* ---------- 3. functions (published reference values) ---------- */
// math
eq('SUM range', '=SUM(A1:A3)', 6, { A1: 1, A2: 2, A3: 3 });
eq('PRODUCT', '=PRODUCT(A1:A3;2)', 4500, { A1: 5, A2: 15, A3: 30 });
eq('ROUND doc 1', '=ROUND(2,15;1)', 2.2);
eq('ROUND doc 2', '=ROUND(2,149;1)', 2.1);
eq('ROUND doc 3', '=ROUND(-1,475;2)', -1.48);
eq('ROUND doc 4', '=ROUND(21,5;-1)', 20);
eq('ROUND doc 5', '=ROUND(626,3;-3)', 1000);
eq('ROUND doc 6', '=ROUND(1,98;-1)', 0);
eq('ROUND doc 7', '=ROUND(-50,55;-2)', -100);
eq('ROUNDUP doc', '=ROUNDUP(3,2;0)', 4);
eq('ROUNDUP negative', '=ROUNDUP(-3,14159;1)', -3.2);
eq('ROUNDUP tens', '=ROUNDUP(31415,92654;-2)', 31500);
eq('ROUNDDOWN doc', '=ROUNDDOWN(3,14159;3)', 3.141);
eq('ROUNDDOWN negative', '=ROUNDDOWN(-3,14159;1)', -3.1);
eq('INT negative', '=INT(-8,9)', -9);
eq('TRUNC negative', '=TRUNC(-8,9)', -8);
eq('MOD sign follows divisor', '=MOD(-3;2)', 1);
eq('MOD doc', '=MOD(3;-2)', -1);
eq('MOD by zero', '=MOD(3;0)', E.DIV0);
eq('ABS', '=ABS(-4)', 4);
eq('SQRT', '=SQRT(16)', 4);
eq('POWER', '=POWER(5;2)', 25);
eq('EXP', '=EXP(1)', Math.E);
eq('LN', '=LN(86)', 4.454347296253507);
eq('LOG default base 10', '=LOG(10)', 1);
eq('LOG base 2', '=LOG(8;2)', 3, null, { tol: 1e-12 });
eq('LOG10', '=LOG10(1E5)', 5);
eq('PI', '=PI()', Math.PI);
eq('SIGN', '=SIGN(-0,00001)', -1);
eq('SUMSQ', '=SUMSQ(3;4)', 25);
eq('SUMPRODUCT doc', '=SUMPRODUCT(A1:B3;C1:D3)', 156, { A1: 3, B1: 4, A2: 8, B2: 6, A3: 1, B3: 9, C1: 2, D1: 7, C2: 6, D2: 7, C3: 5, D3: 3 });
eq('SUMPRODUCT size mismatch', '=SUMPRODUCT(A1:A2;B1:B3)', E.VALUE, { A1: 1, A2: 2, B1: 1, B2: 2, B3: 3 });
// statistics
const STD = { A1: 1345, A2: 1301, A3: 1368, A4: 1322, A5: 1310, A6: 1370, A7: 1318, A8: 1350, A9: 1303, A10: 1299 };
eq('STDEV.S doc', '=STDEV.S(A1:A10)', 27.46391571984349, STD, { tol: 1e-9 });
eq('STDEV alias', '=STDEV(A1:A10)', 27.46391571984349, STD, { tol: 1e-9 });
eq('STDEV.P doc', '=STDEV.P(A1:A10)', 26.054558142482477, STD, { tol: 1e-9 });
eq('VAR.S doc', '=VAR.S(A1:A10)', 754.2666666666667, STD, { tol: 1e-8 });
eq('VAR.P doc', '=VAR.P(A1:A10)', 678.84, STD, { tol: 1e-8 });
eq('AVERAGE', '=AVERAGE(A1:A5)', 11, { A1: 10, A2: 7, A3: 9, A4: 27, A5: 2 });
eq('AVERAGE with extra arg', '=AVERAGE(A1:A5;5)', 10, { A1: 10, A2: 7, A3: 9, A4: 27, A5: 2 });
eq('AVERAGE of no numbers', '=AVERAGE(A1:A2)', E.DIV0, { A1: 'a' });
eq('MIN', '=MIN(A1:A5)', 2, { A1: 10, A2: 7, A3: 9, A4: 27, A5: 2 });
eq('MAX with arg', '=MAX(A1:A5;30)', 30, { A1: 10, A2: 7, A3: 9, A4: 27, A5: 2 });
eq('MAX of empty', '=MAX(A1:A2)', 0);
eq('MEDIAN odd', '=MEDIAN(A1:A5)', 3, { A1: 1, A2: 2, A3: 3, A4: 4, A5: 5 });
eq('MEDIAN even', '=MEDIAN(A1:A6)', 3.5, { A1: 1, A2: 2, A3: 3, A4: 4, A5: 5, A6: 6 });
eq('COUNT range', '=COUNT(A1:A5)', 2, { A1: 1, A2: 'x', A3: true, A4: 4 });
eq('COUNT direct args', '=COUNT(1;"2";TRUE;"x")', 3);
eq('COUNTA', '=COUNTA(A1:A5)', 4, { A1: 1, A2: 'x', A3: true, A4: 4 });
eq('COUNTBLANK', '=COUNTBLANK(A1:A5)', 1, { A1: 1, A2: 'x', A3: true, A4: 4 });
eq('CORREL doc', '=CORREL(A1:A5;B1:B5)', 0.9970544855015815, { A1: 3, A2: 2, A3: 4, A4: 5, A5: 6, B1: 9, B2: 7, B3: 12, B4: 15, B5: 17 }, { tol: 1e-12 });
eq('PEARSON alias', '=PEARSON(A1:A5;B1:B5)', 0.9970544855015815, { A1: 3, A2: 2, A3: 4, A4: 5, A5: 6, B1: 9, B2: 7, B3: 12, B4: 15, B5: 17 }, { tol: 1e-12 });
const REG = { A1: 2, A2: 3, A3: 9, A4: 1, A5: 8, A6: 7, A7: 5, B1: 6, B2: 5, B3: 11, B4: 7, B5: 5, B6: 4, B7: 4 };
eq('SLOPE doc', '=SLOPE(A1:A7;B1:B7)', 0.305555556, REG, { tol: 1e-9 });
eq('INTERCEPT doc', '=INTERCEPT(A1:A7;B1:B7)', 0.0483871, { A1: 2, A2: 3, A3: 9, A4: 1, A5: 8, B1: 6, B2: 5, B3: 11, B4: 7, B5: 5 }, { tol: 1e-7 });
eq('RSQ doc', '=RSQ(A1:A7;B1:B7)', 0.05795, REG, { tol: 1e-5 });
const FCST = { A1: 6, A2: 7, A3: 9, A4: 15, A5: 21, B1: 20, B2: 28, B3: 31, B4: 38, B5: 40 };
eq('FORECAST.LINEAR doc', '=FORECAST.LINEAR(30;A1:A5;B1:B5)', 10.607253, FCST, { tol: 1e-6 });
eq('FORECAST alias', '=FORECAST(30;A1:A5;B1:B5)', 10.607253, FCST, { tol: 1e-6 });
eq('FORECAST.LINEAR = INTERCEPT + SLOPE·x', '=FORECAST.LINEAR(30;A1:A5;B1:B5)-(INTERCEPT(A1:A5;B1:B5)+SLOPE(A1:A5;B1:B5)*30)', 0, FCST, { tol: 1e-9 });
eq('FORECAST.LINEAR #DIV/0!', '=FORECAST.LINEAR(1;A1:A2;B1:B2)', E.DIV0, { A1: 1, A2: 2, B1: 3, B2: 3 });
eq('SKEW doc', '=SKEW(A1:A10)', 0.359543, { A1: 3, A2: 4, A3: 5, A4: 2, A5: 3, A6: 4, A7: 5, A8: 6, A9: 4, A10: 7 }, { tol: 1e-6 });
eq('KURT doc', '=KURT(A1:A10)', -0.1518, { A1: 3, A2: 4, A3: 5, A4: 2, A5: 3, A6: 4, A7: 5, A8: 6, A9: 4, A10: 7 }, { tol: 1e-4 });
eq('GEOMEAN doc', '=GEOMEAN(A1:A7)', 5.476986969, { A1: 4, A2: 5, A3: 8, A4: 7, A5: 11, A6: 4, A7: 3 }, { tol: 1e-8 });
eq('LARGE', '=LARGE(A1:A5;2)', 10, { A1: 10, A2: 7, A3: 9, A4: 27, A5: 2 });
eq('SMALL', '=SMALL(A1:A5;2)', 7, { A1: 10, A2: 7, A3: 9, A4: 27, A5: 2 });
eq('PERCENTILE.INC doc', '=PERCENTILE.INC(A1:A4;0,3)', 1.9, { A1: 1, A2: 3, A3: 2, A4: 4 }, { tol: 1e-12 });
eq('QUARTILE.INC doc', '=QUARTILE.INC(A1:A8;1)', 3.5, { A1: 1, A2: 2, A3: 4, A4: 7, A5: 8, A6: 9, A7: 10, A8: 12 }, { tol: 1e-12 });
eq('RANK.EQ descending', '=RANK.EQ(A2;A1:A5)', 2, { A1: 7, A2: 3.5, A3: 3.5, A4: 1, A5: 2 });
eq('RANK.EQ ascending doc', '=RANK.EQ(A1;A1:A5;1)', 5, { A1: 7, A2: 3.5, A3: 3.5, A4: 1, A5: 2 });
eq('T.INV.2T doc', '=T.INV.2T(0,546449;60)', 0.606533, null, { tol: 1e-6 });
eq('T.INV.2T = Stata invttail(319;0,025)', '=T.INV.2T(0,05;319)', 1.9674284, null, { tol: 1e-6 });
eq('T.INV.2T = Stata invttail(530;0,025)', '=T.INV.2T(0,05;530)', 1.96445, null, { tol: 1e-5 });
eq('T.INV = Stata invttail(319;0,05)', '=T.INV(0,95;319)', 1.6496443, null, { tol: 1e-6 });
eq('T.DIST cumulative doc', '=T.DIST(60;1;TRUE)', 0.99469533, null, { tol: 1e-8 });
eq('T.DIST density doc', '=T.DIST(8;3;FALSE)', 0.00073691, null, { tol: 1e-8 });
eq('T.DIST.2T doc', '=T.DIST.2T(1,959999998;60)', 0.054645, null, { tol: 1e-6 });
eq('T.DIST.RT doc', '=T.DIST.RT(1,959999998;60)', 0.027322, null, { tol: 1e-6 });
eq('two-sided p of Stata ttest (t = 2,7611; df 319)', '=T.DIST.2T(2,7611;319)', 0.0061, null, { tol: 1e-4 });
eq('NORM.S.DIST doc', '=NORM.S.DIST(1,333333;TRUE)', 0.908788726, null, { tol: 1e-9 });
eq('NORM.S.INV doc', '=NORM.S.INV(0,908789)', 1.3333347, null, { tol: 1e-6 });
eq('NORM.DIST doc', '=NORM.DIST(42;40;1,5;TRUE)', 0.9087888, null, { tol: 1e-7 });
eq('NORM.INV doc', '=NORM.INV(0,908789;40;1,5)', 42.000002, null, { tol: 1e-5 });
// conditional
const CI = { A1: 'apples', A2: 'oranges', A3: 'peaches', A4: 'apples', B1: 32, B2: 54, B3: 75, B4: 86 };
eq('COUNTIF text', '=COUNTIF(A1:A4;"apples")', 2, CI);
eq('COUNTIF by cell', '=COUNTIF(A1:A4;A3)', 1, CI);
eq('COUNTIF >55', '=COUNTIF(B1:B4;">55")', 2, CI);
eq('COUNTIF <> cell', '=COUNTIF(B1:B4;"<>"&B3)', 3, CI);
eq('COUNTIF wildcard', '=COUNTIF(A1:A4;"*es")', 4, CI);
eq('COUNTIF ?', '=COUNTIF(A1:A4;"?pples")', 2, CI);
const SI = { A1: 100000, A2: 200000, A3: 300000, A4: 400000, B1: 7000, B2: 14000, B3: 21000, B4: 28000 };
eq('SUMIF with sum range', '=SUMIF(A1:A4;">160000";B1:B4)', 63000, SI);
eq('SUMIF without sum range', '=SUMIF(A1:A4;">160000")', 900000, SI);
eq('SUMIF equal', '=SUMIF(A1:A4;300000;B1:B4)', 21000, SI);
eq('AVERAGEIF doc', '=AVERAGEIF(B1:B4;"<23000")', 14000, { B1: 7000, B2: 14000, B3: 21000, B4: 28000 });
eq('AVERAGEIF none', '=AVERAGEIF(B1:B4;">99000")', E.DIV0, { B1: 7000 });
eq('COUNTIFS', '=COUNTIFS(A1:A4;"apples";B1:B4;">50")', 1, CI);
eq('SUMIFS', '=SUMIFS(B1:B4;A1:A4;"apples";B1:B4;"<50")', 32, CI);
// logical
eq('IF true', '=IF(1>0;"áno";"nie")', 'áno');
eq('IF false without else', '=IF(1<0;"áno")', false);
eq('IF empty else → 0', '=IF(1<0;"áno";)', 0);
eq('IF evaluates only the chosen branch', '=IF(TRUE;1;1/0)', 1);
eq('IF with text condition', '=IF("x";1;2)', E.VALUE);
eq('AND', '=AND(TRUE;1>0)', true);
eq('AND false', '=AND(TRUE;FALSE)', false);
eq('OR', '=OR(FALSE;1)', true);
eq('AND without logical values', '=AND(A1:A2)', E.VALUE, { A1: 'a' });
eq('NOT', '=NOT(FALSE)', true);
eq('IFERROR catches', '=IFERROR(1/0;"chyba")', 'chyba');
eq('IFERROR passes', '=IFERROR(4/2;"chyba")', 2);
eq('IFNA', '=IFNA(NA();5)', 5);
eq('ISNUMBER', '=ISNUMBER(A1)', true, { A1: 3 });
eq('ISBLANK', '=ISBLANK(A1)', true);
eq('ISERROR', '=ISERROR(1/0)', true);
// lookup
const LK = { A1: 0.457, A2: 0.525, A3: 0.606, A4: 0.675, A5: 0.746, A6: 0.835, B1: 3.55, B2: 3.25, B3: 2.93, B4: 2.75, B5: 2.57, B6: 2.38, C1: 500, C2: 400, C3: 300, C4: 250, C5: 200, C6: 150 };
eq('VLOOKUP approximate doc', '=VLOOKUP(1;A1:C6;2)', 2.38, LK);
eq('VLOOKUP approximate doc 2', '=VLOOKUP(1;A1:C6;3;TRUE)', 150, LK);
eq('VLOOKUP exact doc', '=VLOOKUP(0,7;A1:C6;3;FALSE)', E.NA, LK);
eq('VLOOKUP below the first value', '=VLOOKUP(0,1;A1:C6;2;TRUE)', E.NA, LK);
eq('VLOOKUP column too large', '=VLOOKUP(0,5;A1:C6;4)', E.REF, LK);
eq('VLOOKUP column 0', '=VLOOKUP(0,5;A1:C6;0)', E.VALUE, LK);
eq('VLOOKUP exact text', '=VLOOKUP("b";A1:B3;2;0)', 20, { A1: 'a', A2: 'b', A3: 'c', B1: 10, B2: 20, B3: 30 });
eq('HLOOKUP', '=HLOOKUP("b";A1:C2;2;FALSE)', 20, { A1: 'a', B1: 'b', C1: 'c', A2: 10, B2: 20, C2: 30 });
eq('MATCH exact', '=MATCH(41;B1:B4;0)', 4, { B1: 25, B2: 38, B3: 40, B4: 41 });
eq('MATCH approximate', '=MATCH(39;B1:B4;1)', 2, { B1: 25, B2: 38, B3: 40, B4: 41 });
eq('MATCH descending', '=MATCH(40;B1:B4;-1)', E.NA, { B1: 25, B2: 38, B3: 40, B4: 41 });
eq('INDEX doc', '=INDEX(A1:B2;2;2)', 'Pears', { A1: 'Apples', B1: 'Lemons', A2: 'Bananas', B2: 'Pears' });
eq('INDEX single column', '=INDEX(A1:A3;2)', 20, { A1: 10, A2: 20, A3: 30 });
eq('INDEX single row', '=INDEX(A1:C1;3)', 30, { A1: 10, B1: 20, C1: 30 });
eq('INDEX out of range', '=INDEX(A1:A3;5)', E.REF, { A1: 10 });
eq('INDEX + MATCH', '=INDEX(C1:C6;MATCH(0,606;A1:A6;0))', 300, LK);
eq('CHOOSE', '=CHOOSE(2;"a";"b";"c")', 'b');
eq('CONCATENATE', '=CONCATENATE("a";1;TRUE)', 'a1TRUE');
eq('LEN', '=LEN("spreadsheet")', 11);
// financial
eq('FV doc 1', '=FV(A2/12;A3;A4;A5;A6)', 2581.4033740601, { A2: 0.06, A3: 10, A4: -200, A5: -500, A6: 1 }, { tol: 1e-6 });
eq('FV doc 2', '=FV(A2/12;A3;A4)', 12682.503013196972, { A2: 0.12, A3: 12, A4: -1000 }, { tol: 1e-6 });
eq('FV doc 3', '=FV(A2/12;A3;A4;;A5)', 82846.24637190059, { A2: 0.11, A3: 35, A4: -2000, A5: 1 }, { tol: 1e-6 });
eq('FV doc 4', '=FV(A2/12;A3;A4;A5;A6)', 2301.4018303408993, { A2: 0.06, A3: 12, A4: -100, A5: -1000, A6: 1 }, { tol: 1e-6 });
eq('FV with zero rate', '=FV(0;10;-100;-1000)', 2000);
eq('PV doc', '=PV(A2/12;12*A4;A1;;0)', -59777.14585118638, { A1: 500, A2: 0.08, A4: 20 }, { tol: 1e-6 });
eq('PV zero rate', '=PV(0;10;-100)', 1000);
eq('PMT doc 1', '=PMT(A2/12;A3;A4)', -1037.0320893591606, { A2: 0.08, A3: 10, A4: 10000 }, { tol: 1e-6 });
eq('PMT doc 2 (type 1)', '=PMT(A2/12;A3;A4;0;1)', -1030.1643271779744, { A2: 0.08, A3: 10, A4: 10000 }, { tol: 1e-6 });
eq('PMT doc 3 (saving)', '=PMT(A2/12;A3*12;0;A4)', -129.0811608679973, { A2: 0.06, A3: 18, A4: 50000 }, { tol: 1e-6 });
eq('PMT zero rate', '=PMT(0;10;1000)', -100);
eq('NPER doc 1', '=NPER(A2/12;A3;A4;A5;1)', 59.67386567, { A2: 0.12, A3: -100, A4: -1000, A5: 10000 }, { tol: 1e-7 });
eq('NPER doc 2', '=NPER(A2/12;A3;A4;A5)', 60.08212285, { A2: 0.12, A3: -100, A4: -1000, A5: 10000 }, { tol: 1e-7 });
eq('NPER doc 3', '=NPER(A2/12;A3;A4)', -9.57859404, { A2: 0.12, A3: -100, A4: -1000 }, { tol: 1e-7 });
eq('NPER impossible → #NUM!', '=NPER(10%;-50;1000)', E.NUM);
eq('RATE annual', '=RATE(4*12;-200;8000)*12', 0.09241767, null, { tol: 1e-7 });
eq('RATE with fv', '=RATE(10;0;-1000;2000)', 0.0717734625, null, { tol: 1e-9 });
eq('IRR doc 4 years', '=IRR(A1:A5)', -0.021244848, { A1: -70000, A2: 12000, A3: 15000, A4: 18000, A5: 21000 }, { tol: 1e-7 });
eq('IRR doc with guess', '=IRR(A1:A3;-10%)', -0.443506941, { A1: -70000, A2: 12000, A3: 15000 }, { tol: 1e-7 });
eq('NPV doc 2 with extra flow', '=NPV(8%;A2:A6;-9000)+A1', -3749.4650870155246, { A1: -40000, A2: 8000, A3: 9200, A4: 10000, A5: 12000, A6: 14500 }, { tol: 1e-6 });
eq('EFFECT doc', '=EFFECT(0,0525;4)', 0.053542667, null, { tol: 1e-9 });
eq('EFFECT invalid', '=EFFECT(-0,1;4)', E.NUM);
eq('NOMINAL doc', '=NOMINAL(0,053543;4)', 0.052500319, null, { tol: 1e-9 });
eq('IPMT doc', '=IPMT(0,1/12;1;3*12;8000)', -66.66666667, null, { tol: 1e-7 });
eq('IPMT doc 2', '=IPMT(0,1;3;3;8000)', -292.4471299, null, { tol: 1e-6 });
eq('PPMT doc', '=PPMT(0,1/12;1;2*12;2000)', -75.62318601, null, { tol: 1e-7 });
eq('PPMT doc 2', '=PPMT(0,08;10;10;200000)', -27598.05346, null, { tol: 1e-4 });
eq('SLN doc', '=SLN(30000;7500;10)', 2250);
eq('SYD doc', '=SYD(30000;7500;10;10)', 409.0909091, null, { tol: 1e-7 });

/* ---------- 4. optional: results Excel stored in your own workbooks ---------- */
const fx = path.join(__dirname, 'fixtures', 'workbooks.json');
if (fs.existsSync(fx)) {
  const books = JSON.parse(fs.readFileSync(fx, 'utf8'));
  let n = 0;
  for (const b of books) for (const [sheetName, cells] of Object.entries(b.sheets)) {
    const s = new X.Sheet({ loc: 'en' });
    for (const [a, d] of Object.entries(cells)) {
      const p = X.parseAddr(a);
      if (d.f) { const e = s.setInput(p.r, p.c, d.f); if (e) ok(b.file + ' ' + sheetName + '!' + a + ' parses', false, e.message); }
      else s.setValue(p.r, p.c, d.v, d.fmt);
    }
    s.recalc();
    for (const [a, d] of Object.entries(cells)) {
      if (!d.f) continue;
      const p = X.parseAddr(a), v = s.value(p.r, p.c);
      n++;
      ok(path.basename(b.file) + ' ' + sheetName + '!' + a + ' ' + d.f, near(v, d.stored, 1e-11 * Math.max(1, Math.abs(d.stored))), show(v) + ' vs stored ' + d.stored);
      /* the same formula typed in Slovak notation gives the same value */
      const sk = X.convertNotation(d.f, 'en', 'sk');
      const s2 = s.clone(); s2.loc = 'sk';
      const e2 = s2.setInput(p.r, p.c, sk); s2.recalc();
      ok('slovak notation ' + sk, !e2 && near(s2.value(p.r, p.c), d.stored, 1e-11 * Math.max(1, Math.abs(d.stored))), e2 ? e2.message : show(s2.value(p.r, p.c)));
    }
  }
  ok('workbook fixtures contain formulas', n > 0, n);
} else console.log('(no test/fixtures/workbooks.json — tools/make_fixtures.py makes it from your own workbooks; skipped)');

/* ---------- 5. copying, F4, notation, display ---------- */
ok('copy down shifts relative refs', X.shiftFormula('=B16/K16', 1, 0, 'sk') === '=B17/K17');
ok('copy keeps absolute refs', X.shiftFormula('=B16/$K$16', 1, 0, 'sk') === '=B17/$K$16');
ok('copy with mixed refs', X.shiftFormula('=$B16*C$2', 2, 3, 'sk') === '=$B18*F$2');
ok('copy shifts ranges', X.shiftFormula('=SUM(A1:A3)', 0, 1, 'sk') === '=SUM(B1:B3)');
ok('copy off the sheet → #REF!', X.shiftFormula('=A1+1', -1, 0, 'sk') === '=#REF!+1');
ok('copy keeps text in quotes', X.shiftFormula('="A1"&A1', 1, 0, 'sk') === '="A1"&A2');
ok('copied #REF! evaluates to #REF!', X.isErr(calc('=#REF!+1')) && calc('=#REF!+1').code === '#REF!');
{
  let t = '=A1*2', r;
  r = X.cycleRef(t, 3, 'sk'); ok('F4 1 → $A$1', r && r.text === '=$A$1*2', r && r.text);
  r = X.cycleRef(r.text, r.caret, 'sk'); ok('F4 2 → A$1', r && r.text === '=A$1*2', r && r.text);
  r = X.cycleRef(r.text, r.caret, 'sk'); ok('F4 3 → $A1', r && r.text === '=$A1*2', r && r.text);
  r = X.cycleRef(r.text, r.caret, 'sk'); ok('F4 4 → A1', r && r.text === '=A1*2', r && r.text);
}
ok('notation sk → en', X.convertNotation('=ROUND(A1*1,5;2)', 'sk', 'en') === '=ROUND(A1*1.5,2)');
ok('notation en → sk', X.convertNotation('=FV(C23/2,C24*C25,0,-C22)', 'en', 'sk') === '=FV(C23/2;C24*C25;0;-C22)');
ok('display money (sk)', X.display(1762.3416832, '#,##0.00" €"', 'sk') === '1 762,34 €', X.display(1762.3416832, '#,##0.00" €"', 'sk'));
ok('display money (en)', X.display(1762.3416832, '#,##0.00" €"', 'en') === '1,762.34 €');
ok('display percent', X.display(0.125, '0.00%', 'sk') === '12,50%');
ok('display integer', X.display(5.4, '0', 'sk') === '5');
ok('display negative', X.display(-59777.1458, '#,##0.00', 'sk') === '-59 777,15');
ok('display general', X.display(586660.096, 'General', 'sk') === '586660,096');
ok('display general long', X.display(1 / 3, 'General', 'sk') === '0,3333333333');
ok('display general big', X.display(828178990123, 'General', 'sk') === '8,28179E+11', X.display(828178990123, 'General', 'sk'));
ok('display error', X.display(E.DIV0, '0.00', 'sk') === '#DIV/0!');
ok('display boolean', X.display(true, null, 'sk') === 'TRUE');
ok('display rounds half away from zero', X.display(2.675, '0.00', 'sk') === '2,68');
ok('typed "1 234,5" is a number (sk)', X.textToNumber('1 234,5', 'sk') === 1234.5);
ok('typed "12%" is 0,12', X.textToNumber('12%', 'sk') === 0.12);
ok('typed "1.5" is text in sk', X.textToNumber('1.5', 'sk') === null);
ok('typed "1,234.5" is a number (en)', X.textToNumber('1,234.5', 'en') === 1234.5);

/* ---------- 6. exercise checker ---------- */
const EX = {
  id: 'T1-xl1', range: 'B5:D12', locale: 'sk',
  cells: { B5: 'Vklad', C5: { v: 1000, fmt: '#,##0.00" €"' }, B6: 'Sadzba', C6: { v: 0.12, fmt: '0.00%' }, B7: 'Roky', C7: { v: 5, fmt: '0' },
           B9: 'm', C9: { v: 12, fmt: '0' }, C10: { v: 4, fmt: '0' } },
  answers: {
    D9: { model: '=FV($C$6/C9;$C$7*C9;;-$C$5)', fmt: '#,##0.00" €"', require: ['FV'], hints: ['a', 'b', 'c'] },
    D10: { model: '=FV($C$6/C10;$C$7*C10;;-$C$5)', fmt: '#,##0.00" €"', require: ['FV'], hints: ['a', 'b', 'c'] }
  },
  vary: { C5: { min: 500, max: 5000, step: 100 }, C6: { min: 0.02, max: 0.15, step: 0.01 }, C7: { min: 2, max: 10, step: 1 } }
};
ok('validateExercise accepts a good exercise', X.validateExercise(EX).length === 0, X.validateExercise(EX).join('; '));
{ // 2.0.3: groups of answer cells
  const G = JSON.parse(JSON.stringify(EX));
  const ans = Object.keys(G.answers);
  G.groups = [{ range: ans[0] + ':' + ans[0], label: 'skupina' }];
  ok('groups: a group of answer cells validates', X.validateExercise(JSON.parse(JSON.stringify(G))).length === 0, X.validateExercise(JSON.parse(JSON.stringify(G))).join('; '));
  const G2 = JSON.parse(JSON.stringify(EX)); G2.groups = [{ range: 'A1:A1' }];
  ok('groups: a cell that is not an answer is reported', X.validateExercise(G2).some(m => /not an answer cell/.test(m)), X.validateExercise(G2).join('; '));
  const G3 = JSON.parse(JSON.stringify(EX)); G3.groups = [{ range: ans[0] + ':' + ans[0] }, { range: ans[0] + ':' + ans[0] }];
  ok('groups: a cell in two groups is reported', X.validateExercise(G3).some(m => /in two groups/.test(m)));
}
{
  let r = X.checkExercise(EX, { D9: '=FV($C$6/C9;$C$7*C9;;-$C$5)', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: correct formulas pass', r.allOk, JSON.stringify(r.cells));
  r = X.checkExercise(EX, { D9: '1816,70', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: a typed right number counts, yellow (2.4.0)', r.cells.D9.ok && r.cells.D9.part && /typed by hand.*FV/.test(r.cells.D9.reason) && r.allOk && r.partial === 1, r.cells.D9.reason);
  r = X.checkExercise(EX, { D9: '1816,71', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: a typed wrong number is still wrong', !r.cells.D9.ok && !r.cells.D9.part && /not a formula/.test(r.cells.D9.reason), r.cells.D9.reason);
  r = X.checkExercise(EX, { D9: '=C5*(1+C6/C9)^(C7*C9)', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: right value without the required function counts, yellow', r.cells.D9.ok && r.cells.D9.part && /task wants the function FV/.test(r.cells.D9.reason), r.cells.D9.reason);
  r = X.checkExercise(EX, { D9: '=C5*(1+C6/C9)^(C7*C9)+1', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: required function missing and value wrong stays red', !r.cells.D9.ok && /FV/.test(r.cells.D9.reason), r.cells.D9.reason);
  r = X.checkExercise(EX, { D9: '=FV(C6/C9;C7*C9;;-C5)', D10: '=FV(C7/C10;C8*C10;;-C6)' });
  ok('checker: shifted reference (missing $) is explained', !r.cells.D10.ok && /\$/.test(r.cells.D10.reason), r.cells.D10.reason);
  r = X.checkExercise(EX, { D9: '=FV(0,12/C9;5*C9;;-1000)', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: hard-coded inputs right for these numbers count, yellow', r.cells.D9.ok && r.cells.D9.part && /instead of a reference to cell C5/.test(r.cells.D9.reason), r.cells.D9.reason);
  r = X.checkExercise(EX, { D9: '=FV(0,12/C9;5*C9;;-1000)', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' }, { inputs: X.genInputs(EX, 99) });
  ok('checker: hard-coded inputs after Nové čísla are wrong', !r.cells.D9.ok, JSON.stringify(r.cells.D9));
  r = X.checkExercise(EX, { D9: '=FV($C$6/C9;$C$7*C9;;-$C$5)/0', D10: '' });
  ok('checker: error value is named', !r.cells.D9.ok && /#DIV\/0!/.test(r.cells.D9.reason) && /empty/.test(r.cells.D10.reason), r.cells.D9.reason);
  r = X.checkExercise(EX, { D9: '=ROUND(FV($C$6/C9;$C$7*C9;;-$C$5);2)', D10: '=FV($C$6/C10;$C$7*C10;;-$C$5)' });
  ok('checker: a value within rounding passes', r.cells.D9.ok, r.cells.D9.reason);
  const bad = JSON.parse(JSON.stringify(EX)); bad.vary.C9 = { min: 1, max: 12, step: 1 }; bad.answers.D9.model = '=FV($C$6/12;$C$7*12;;-$C$5)';
  ok('validateExercise: vary input not referenced', X.validateExercise(bad).some(m => /not referenced/.test(m)), X.validateExercise(bad).join('; '));
  const st = JSON.parse(JSON.stringify(EX)); st.stored = { D9: 1816.6967 };
  ok('validateExercise: stored result mismatch', X.validateExercise(st).some(m => /Excel stored/.test(m)));
}

/* ---------- 6. since 1.1.0: accepted alternatives (alt) and Goal Seek ---------- */
{
  const BZ = {
    id: 'T-xl2', title: 'bod zvratu', locale: 'sk', range: 'B23:D37',
    cells: { D23: { v: 1200, fmt: '#,##0" ks"' }, D24: { v: 6300, fmt: '#,##0" p.j."' }, D25: { v: 1250000, fmt: '#,##0" p.j."' }, D26: { v: 4600, fmt: '#,##0" p.j."' } },
    answers: {
      D31: { model: '=D25/(D24-D26)', fmt: '#,##0.00" ks"', hints: ['a', 'b', 'c'] },
      D32: { model: '=ROUNDUP(D31;0)', fmt: '#,##0" ks"', require: ['ROUNDUP'], hints: ['a', 'b', 'c'] },
      D33: { model: '=D31/D23', alt: ['=D32/D23'], fmt: '0.00%', hints: ['a', 'b', 'c'] }
    },
    vary: { D25: { min: 800000, max: 1600000, step: 10000 }, D26: { min: 3500, max: 5200, step: 10 } }
  };
  ok('alt: exercise with alternatives validates', X.validateExercise(JSON.parse(JSON.stringify(BZ))).length === 0, X.validateExercise(JSON.parse(JSON.stringify(BZ))).join('; '));
  let r = X.checkExercise(BZ, { D31: '=D25/(D24-D26)', D32: '=ROUNDUP(D31;0)', D33: '=D31/D23' });
  ok('alt: the model passes', r.allOk, JSON.stringify(r.cells));
  r = X.checkExercise(BZ, { D31: '=D25/(D24-D26)', D32: '=ROUNDUP(D31;0)', D33: '=D32/D23' });
  ok('alt: the alternative (rounded first) passes', r.cells.D33.ok, r.cells.D33.reason);
  r = X.checkExercise(BZ, { D31: '=D25/(D24-D26)', D32: '=ROUNDUP(D31;0)', D33: '=D31/D24' });
  ok('alt: a wrong formula still fails', !r.cells.D33.ok, r.cells.D33.reason);
  r = X.checkExercise(BZ, { D31: '=D25/(D24-D26)', D32: '=ROUND(D31;0)', D33: '=D31/D23' });
  ok('alt: required ROUNDUP is enforced', !r.cells.D32.ok && /ROUNDUP/.test(r.cells.D32.reason), r.cells.D32.reason);
  const badAlt = JSON.parse(JSON.stringify(BZ)); badAlt.answers.D33.alt = ['=D31/(D23'];
  ok('alt: unreadable alternative is reported', X.validateExercise(badAlt).some(m => /alternative/.test(m)), X.validateExercise(badAlt).join('; '));
  const wrongAlt = JSON.parse(JSON.stringify(BZ)); wrongAlt.answers.D33.alt = ['=D31/(D23-1200)'];
  ok('alt: alternative returning an error is reported', X.validateExercise(wrongAlt).some(m => /alternative .* returns #DIV\/0!/.test(m)), X.validateExercise(wrongAlt).join('; '));
  eq('ROUNDUP pieces', '=ROUNDUP(1250000/1700;0)', 736);

  /* Goal Seek: Belanová (2021), príklad 1 — zisk pri objeme q = 0 => q = BZ = 1 180 000 / (6 250 − 4 710) = 766,2338 t */
  const GS = { id: 'T-xl3', locale: 'sk', range: 'B9:D24', goalSeek: true,
    cells: { D10: { v: 6250 }, D11: { v: 1180000 }, D12: { v: 4710 }, D15: { v: 1000 } },
    answers: { D24: { model: '=D10*D15-(D11+D12*D15)', fmt: '#,##0" p.j."', hints: ['a', 'b', 'c'] } } };
  let g = X.goalSeek(GS, null, { D24: '=D10*D15-(D11+D12*D15)' }, 'D24', 0, 'D15');
  ok('goal seek: break-even volume', g.ok && near(g.x, 1180000 / 1540, 1e-6) && near(g.value, 0, 1e-6), JSON.stringify(g));
  g = X.goalSeek(GS, null, { D24: '=D10*D15-(D11+D12*D15)' }, 'D24', 620000, 'D15');
  ok('goal seek: volume for a required profit', g.ok && near(g.x, 1800000 / 1540, 1e-6), JSON.stringify(g));
  g = X.goalSeek(GS, null, { D24: '=D10*D15-(D11+D12*D15)' }, 'D15', 0, 'D24');
  ok('goal seek: set cell must hold a formula', !g.ok && /formula/.test(g.reason), JSON.stringify(g));
  g = X.goalSeek(GS, null, { D24: '=D10*D15-(D11+D12*D15)', D20: '5' }, 'D24', 0, 'D20');
  ok('goal seek: changing cell that the formula does not use fails', !g.ok, JSON.stringify(g));
  ok('solve1D: square root', near(X.solve1D(x => x * x, 2, 1).x, Math.SQRT2, 1e-7));
  ok('solve1D: no solution is reported', X.solve1D(x => Math.exp(x), -1, 0).ok === false);
  /* RATE-like problem: PV of an annuity equals a price (Excel: =RATE(2;-3000;5206,61) ≈ 10 %) */
  ok('solve1D: annuity rate', near(X.solve1D(i => 3000 / (1 + i) + 3000 / Math.pow(1 + i, 2), 5206.6116, 0.05).x, 0.1, 1e-6));
}

/* ---------- 7. since 2.0.0: dates, other sheets, text answers, follow-up errors, the workbook's layout ---------- */
{
  /* dates: Excel serial numbers (1900 system); known values from Excel */
  eq('DATE 1. 10. 2026', '=DATE(2026;10;1)', 46296);
  eq('DATE 1. 1. 1999', '=DATE(1999;1;1)', 36161);
  eq('DATE 1. 3. 1900 (after the fake 29. 2. 1900)', '=DATE(1900;3;1)', 61);
  eq('DATE 28. 2. 1900', '=DATE(1900;2;28)', 59);
  eq('DATE month 13 rolls into the next year', '=DATE(2026;13;1)', 46388);
  eq('DATE day 0 = last day of the month before', '=DATE(2026;1;0)', 46022);
  eq('DATE two-digit year + 1900', '=DATE(99;1;1)', 36161);
  eq('DATE year 10000 → #NUM!', '=DATE(10000;1;1)', E.NUM);
  eq('YEAR', '=YEAR(46296)', 2026);
  eq('MONTH', '=MONTH(46296)', 10);
  eq('DAY', '=DAY(46296)', 1);
  eq('MONTH/DAY of the fake 29. 2. 1900', '=MONTH(60)*100+DAY(60)', 229);
  eq('YEAR of a negative serial → #NUM!', '=YEAR(-1)', E.NUM);
  eq('months in the first year of depreciation', '=13-MONTH(A1)', 3, { A1: 46296 });
  eq('DATE from parts of another date', '=DATE(YEAR(A1);MONTH(A1)+3;DAY(A1))', 46388, { A1: 46296 });
  ok('date format: d". "m". "yyyy', X.display(46296, 'd". "m". "yyyy', 'sk') === '1. 10. 2026', X.display(46296, 'd". "m". "yyyy', 'sk'));
  ok('date format: dd.mm.yyyy', X.display(46296, 'dd.mm.yyyy', 'sk') === '01.10.2026');
  ok('date format detection', X.isDateFmt('d". "m". "yyyy') && X.isDateFmt('dd.mm.yy') && !X.isDateFmt('0.00') && !X.isDateFmt('#,##0" €"') && !X.isDateFmt('0" rokov"'));
  {
    const s = new X.Sheet({ loc: 'sk' }); s.setValue(1, 1, 46296, 'd". "m". "yyyy');
    ok('formula bar shows a given date as 1. 10. 2026', s.input(1, 1) === '1. 10. 2026', s.input(1, 1));
  }

  /* references to other sheets */
  const toks = X.tokenize("'3 Úloha 9'!C22+Data!$A$1", 'sk').filter(t => t.t === 'ref');
  ok('tokenize: quoted and plain sheet names', toks.length === 2 && toks[0].sheet === '3 Úloha 9' && toks[0].r === 22 && toks[0].c === 3 && toks[1].sheet === 'Data' && toks[1].ca && toks[1].ra, JSON.stringify(toks));
  ok("tokenize: '' inside a sheet name", X.tokenize("'Jano''s'!B2", 'sk')[0].sheet === "Jano's");
  const wb = () => {
    const o = new X.Sheet({ loc: 'sk', name: '3 Úloha 9' }); o.setValue(22, 3, 5000); o.setValue(34, 4, 8750); o.setValue(1, 1, 1); o.setValue(2, 1, 2); o.setValue(3, 1, 3); o.recalc();
    const s = new X.Sheet({ loc: 'sk', name: '4 Úlohy 10 a 11' }); s.link(o); s.setValue(1, 2, 100); return s;
  };
  function calcWb(f) { const s = wb(); const e = s.setInput(50, 26, f); if (e) return { syntax: e.message }; s.recalc(); return s.value(50, 26); }
  ok('another sheet: a cell', calcWb("='3 Úloha 9'!C22*2") === 10000);
  ok('another sheet: a range', calcWb("=SUM('3 Úloha 9'!A1:A3)") === 6);
  ok('another sheet: the name is case-insensitive', calcWb("='3 úloha 9'!D34") === 8750);
  ok('own sheet named in the reference', calcWb("='4 Úlohy 10 a 11'!B1+1") === 101);
  ok('unknown sheet → #REF!', X.isErr(calcWb("='Hárok7'!A1")) && calcWb("='Hárok7'!A1").code === '#REF!');
  ok('syntax: missing !', /exclamation mark/.test((calcWb("='3 Úloha 9'C22") || {}).syntax || ''));
  ok('syntax: missing address', /cell address/.test((calcWb("='3 Úloha 9'!") || {}).syntax || ''));
  ok('syntax: unterminated name', /unterminated/.test((calcWb("='3 Úloha 9!C22") || {}).syntax || ''));
  ok('syntax: a range over two sheets', /one sheet/.test((calcWb("=SUM(A1:'3 Úloha 9'!A3)") || {}).syntax || ''));
  ok('copying keeps the sheet name', X.shiftFormula("='3 Úloha 9'!C22+B1", 1, 0, 'sk') === "='3 Úloha 9'!C23+B2" && X.shiftFormula("=SUM(Data!A1:A3)", 0, 1, 'sk') === '=SUM(Data!B1:B3)' && X.shiftFormula("='3 Úloha 9'!$C$22", 5, 5, 'sk') === "='3 Úloha 9'!$C$22");
  ok('notation keeps ; inside a quoted sheet name', X.convertNotation("=SUM('a;b'!A1:A2;1,5)", 'sk', 'en') === "=SUM('a;b'!A1:A2,1.5)", X.convertNotation("=SUM('a;b'!A1:A2;1,5)", 'sk', 'en'));
  { const r = X.cycleRef("='3 Úloha 9'!C22", 14, 'sk'); ok('F4 on a reference to another sheet', r && r.text === "='3 Úloha 9'!$C$22", r && r.text); }
  ok('refsUsed names the sheet', JSON.stringify(X.refsUsed(X.parse("Data!A1+B2", 'sk'))) === JSON.stringify([{ r: 1, c: 1, sheet: 'Data' }, { r: 2, c: 2, sheet: null }]));
  ok('sheet prefix as Excel writes it', X.sheetPrefix('Data') === 'Data!' && X.sheetPrefix('3 Úloha 9') === "'3 Úloha 9'!" && X.sheetPrefix("Jano's") === "'Jano''s'!" && X.sheetPrefix('A1') === "'A1'!");

  /* an exercise that reads another sheet (úloha 11 ← úloha 9) */
  const T11 = { id: 'T-xl11', locale: 'sk', range: 'B43:E46', sheet: '4 Úlohy 10 a 11',
    sheets: [{ name: '3 Úloha 9', range: 'B20:D34', cells: { B20: 'Odpisy', C22: { v: 5000, fmt: '#,##0.00' }, D34: { v: 8750, fmt: '#,##0.00' } } }],
    cells: { B44: 'Odpisy (z úlohy 9)', B45: 'EBIT', C45: { v: 20000 }, D45: { v: 20000 } },
    answers: { C44: { model: "='3 Úloha 9'!C22", hints: ['a', 'b', 'c'] }, D44: { model: "='3 Úloha 9'!D34", hints: ['a', 'b', 'c'] },
               C46: { model: '=C45-C44', hints: ['a', 'b', 'c'] }, D46: { model: '=D45-D44', hints: ['a', 'b', 'c'] } },
    vary: { C45: { min: 10000, max: 30000, step: 1000 } }, stored: { C46: 15000, D46: 11250 } };
  ok('sheets: the exercise validates', X.validateExercise(JSON.parse(JSON.stringify(T11))).length === 0, X.validateExercise(JSON.parse(JSON.stringify(T11))).join('; '));
  let r11 = X.checkExercise(T11, { C44: "='3 Úloha 9'!C22", D44: "='3 úloha 9'!D34", C46: '=C45-C44', D46: '=D45-D44' });
  ok('sheets: references to the other sheet pass', r11.allOk, JSON.stringify(r11.cells));
  r11 = X.checkExercise(T11, { C44: '=5000', D44: "='3 Úloha 9'!D34", C46: '=C45-C44', D46: '=D45-D44' });
  ok('sheets: a typed number instead of the reference passes only by chance — still right here', r11.cells.C44.ok);
  const bad11 = JSON.parse(JSON.stringify(T11)); bad11.answers.C44.model = "='3 Úloha 8'!C22";
  ok('sheets: a model reading an unlisted sheet is reported', X.validateExercise(bad11).some(m => /not in sheets/.test(m)), X.validateExercise(bad11).join('; '));
  const out11 = JSON.parse(JSON.stringify(T11)); out11.answers.C44.model = "='3 Úloha 9'!C40";
  ok('sheets: a model reading outside the other range is reported', X.validateExercise(out11).some(m => /outside that sheet/.test(m)), X.validateExercise(out11).join('; '));
  const R11 = JSON.parse(JSON.stringify(T11)); R11.sheets[0].results = { C22: R11.sheets[0].cells.C22 }; delete R11.sheets[0].cells.C22;
  ok('sheets: filled-in results of the other sheet validate', X.validateExercise(JSON.parse(JSON.stringify(R11))).length === 0, X.validateExercise(JSON.parse(JSON.stringify(R11))).join('; '));
  ok('sheets: a result can be read like any cell', X.checkExercise(R11, { C44: "='3 Úloha 9'!C22", D44: "='3 Úloha 9'!D34", C46: '=C45-C44', D46: '=D45-D44' }).allOk);
  ok('sheets: results are yellow in the static version', /class="xl-rv n">5\s000,00/.test(X.staticTable(R11)), X.staticTable(R11));
  const R11b = JSON.parse(JSON.stringify(R11)); R11b.sheets[0].cells.C22 = { v: 1 };
  ok('sheets: a result that is also a cell is reported', X.validateExercise(R11b).some(m => /also in cells/.test(m)));
  const st11 = X.staticTable(T11);
  ok('sheets: the static version shows both sheets', /Sheet “4 Úlohy 10 a 11”/.test(st11) && /Sheet “3 Úloha 9” · read-only/.test(st11) && (st11.match(/<table>/g) || []).length === 2 && /8\s750,00/.test(st11), st11);

  /* text answers (áno/nie in a yellow cell) */
  const TX = { id: 'T-xl12', locale: 'sk', range: 'B9:D15',
    cells: { B9: 'Skupina', D9: { v: 0 }, B10: 'Vstupná cena', D10: { v: 1000 }, B15: 'a) zrýchlené odpisovanie?' },
    answers: { D15: { type: 'text', model: '="nie"', accept: ['nie', 'nie je'], hints: ['a', 'b', 'c'] },
               D14: { type: 'text', model: '=IF(D10>1500;"áno";"nie")', hints: ['a', 'b', 'c'] } },
    vary: { D10: { min: 500, max: 3000, step: 100 } } };
  ok('text: the exercise validates', X.validateExercise(JSON.parse(JSON.stringify(TX))).length === 0, X.validateExercise(JSON.parse(JSON.stringify(TX))).join('; '));
  let rt = X.checkExercise(TX, { D15: 'Nie', D14: 'NIE ' });
  ok('text: case and spaces ignored', rt.allOk, JSON.stringify(rt.cells));
  rt = X.checkExercise(TX, { D15: 'nie je', D14: '="nie"' });
  ok('text: a listed synonym and a formula giving the word pass', rt.allOk, JSON.stringify(rt.cells));
  rt = X.checkExercise(TX, { D15: 'áno', D14: '' });
  ok('text: wrong word and empty cell', !rt.cells.D15.ok && /wrong/.test(rt.cells.D15.reason) && /empty/.test(rt.cells.D14.reason), JSON.stringify(rt.cells));
  rt = X.checkExercise(TX, { D15: 'nie', D14: 'nie' }, { inputs: { D10: 2000 } });
  ok('text: the word follows the model on new numbers', !rt.cells.D14.ok && rt.cells.D15.ok, JSON.stringify(rt.cells));
  rt = X.checkExercise(TX, { D15: 'ano', D14: 'áno' }, { inputs: { D10: 2000 } });
  ok('text: accents ignored (ano = áno); a synonym list does not cover another word', rt.cells.D14.ok && !rt.cells.D15.ok, JSON.stringify(rt.cells));
  const txBad = JSON.parse(JSON.stringify(TX)); txBad.answers.D15.accept = ['áno'];
  ok('text: model word missing from accept is reported', X.validateExercise(txBad).some(m => /not in accept/.test(m)), X.validateExercise(txBad).join('; '));
  const txNum = JSON.parse(JSON.stringify(TX)); txNum.answers.D15.model = '=D9+1';
  ok('text: a model giving a number is reported', X.validateExercise(txNum).some(m => /not a word/.test(m)), X.validateExercise(txNum).join('; '));

  /* follow-up errors: a right formula fed by a wrong cell */
  const FU = { id: 'T-xl13', locale: 'sk', range: 'B9:D13', cells: { B9: 'Cena', D9: { v: 100 } },
    answers: { D10: { model: '=D9*2', hints: ['a', 'b', 'c'] }, D11: { model: '=D10+1', hints: ['a', 'b', 'c'] }, D12: { model: '=D11*D9', hints: ['a', 'b', 'c'] } },
    vary: { D9: { min: 50, max: 200, step: 10 } } };
  let rf = X.checkExercise(FU, { D10: '=D9*3', D11: '=D10+1', D12: '=D11*D9' });
  ok('follow-up: the first mistake keeps its reason', !rf.cells.D10.ok && rf.cells.D10.reason === 'wrong value', rf.cells.D10.reason);
  ok('follow-up: a right formula names the wrong cell above', !rf.cells.D11.ok && /formula is right.*cell D10 — fix that one first/.test(rf.cells.D11.reason), rf.cells.D11.reason);
  ok('follow-up: two steps down it still names D10', /cell D10/.test(rf.cells.D12.reason), rf.cells.D12.reason);
  rf = X.checkExercise(FU, { D10: '=D9*3', D11: '=D10+2', D12: '=D11*D9' });
  ok('follow-up: a wrong formula is not called right', rf.cells.D11.reason === 'wrong value' && /cell D11/.test(rf.cells.D12.reason), JSON.stringify(rf.cells));

  /* the workbook's layout in the static table and its validation */
  const LY = { id: 'T-xl14', locale: 'sk', range: 'B5:E12', cols: { B: 21, C: 7 }, merge: ['B5:E5', 'B6:E6'],
    styles: { B5: 'h', B6: 'i', B8: 'l', B10: 'h2', C10: 'h2', B12: 'l' },
    cells: { B5: 'Úloha 1 – vklad', B6: 'Vložíme 1 000 € na 5 rokov; aká bude budúca hodnota pri 12 % ročne?', B8: 'Vklad', C8: { v: 1000, fmt: '#,##0" €"' },
             B10: 'Výsledok', C10: 'Hodnota', B12: 'Budúca hodnota (FV)' },
    answers: { C12: { model: '=C8*1,12^5', fmt: '#,##0.00" €"', hints: ['a', 'b', 'c'] } } };
  ok('layout: the exercise validates', X.validateExercise(JSON.parse(JSON.stringify(LY))).length === 0, X.validateExercise(JSON.parse(JSON.stringify(LY))).join('; '));
  const ly = X.staticTable(LY);
  ok('layout: merged cells and styles in the static table', /<td colspan="4" class="st-h xl-wide">Úloha 1 – vklad<\/td>/.test(ly) && /class="st-i xl-wide"/.test(ly) && /class="st-l">Vklad/.test(ly) && /class="xl-giv n">1\s000\s€/.test(ly), ly);
  ok('layout: empty rows left out, the answer cell marked', !/<th class="n">7<\/th>/.test(ly) && !/<th class="n">9<\/th>/.test(ly) && /class="xl-ans">\?<\/td>/.test(ly), ly);
  const lyBad = JSON.parse(JSON.stringify(LY)); lyBad.cols.H = 9; lyBad.styles.B8 = 'bold'; lyBad.merge.push('B7:C8'); lyBad.merge.push('B8:C8');
  const lyErr = X.validateExercise(lyBad).join('; ');
  ok('layout: wrong cols, styles and merges are reported', /column H/.test(lyErr) && /unknown style "bold"/.test(lyErr) && /several rows/.test(lyErr) && /covered by B8:C8 but holds data/.test(lyErr), lyErr);
  const own = JSON.parse(JSON.stringify(LY)); own.solutionBy = 'claude';
  ok('solutionBy "claude" (old books) still valid', X.validateExercise(own).length === 0);
  own.solutionBy = 'me';
  ok('solutionBy other values reported', X.validateExercise(own).some(m => /solutionBy/.test(m)));
}

/* ---------- 2.3.0: function help (ScreenTip, Function Arguments, Insert Function) ---------- */
{
  const F = require('../src/xlsim-fninfo.js');
  const names = Object.keys(X.FUNCS).concat(Object.keys(X.ALIASES));
  ok('fninfo: every engine function and alias has Excel\'s texts', names.every(n => F.INFO[n]), names.filter(n => !F.INFO[n]).join(', '));
  ok('fninfo: no entry for a function the engine lacks', Object.keys(F.INFO).every(n => X.FUNCS[n] || X.ALIASES[n]), Object.keys(F.INFO).filter(n => !X.FUNCS[n] && !X.ALIASES[n]).join(', '));
  ok('fninfo: every entry has a category, description and argument texts', Object.keys(F.INFO).every(n => { const i = F.INFO[n]; return F.CATEGORIES.includes(i.cat) && /\.$/.test(i.desc) && i.args.every(a => a.n && a.d); }));
  ok('fninfo: argument count agrees with the engine (optional ones too)', Object.keys(F.INFO).every(n => { const i = F.INFO[n], f = X.FUNCS[X.ALIASES[n] || n]; return (i.rep ? i.max : i.args.length) === f.max && (i.opt === f.min || n === 'IF'); }),
    Object.keys(F.INFO).filter(n => { const i = F.INFO[n], f = X.FUNCS[X.ALIASES[n] || n]; return !((i.rep ? i.max : i.args.length) === f.max && (i.opt === f.min || n === 'IF')); }).join(', '));
  const tip = (n, l, c) => F.tipParts(n, l, c).map(p => p.arg === c ? '**' + p.t + '**' : p.t).join('');
  ok('ScreenTip: ROUNDUP(number, num_digits), first argument bold', tip('ROUNDUP', 'en', 0) === 'ROUNDUP(**number**, num_digits)', tip('ROUNDUP', 'en', 0));
  ok('ScreenTip: Slovak separator', tip('ROUNDUP', 'sk', 1) === 'ROUNDUP(number; **num_digits**)', tip('ROUNDUP', 'sk', 1));
  ok('ScreenTip: optional arguments in brackets', tip('PMT', 'en', 0) === 'PMT(**rate**, nper, pv, [fv], [type])', tip('PMT', 'en', 0));
  ok('ScreenTip: a repeating argument grows', tip('SUM', 'en', 0) === 'SUM(**number1**, [number2], ...)' && tip('SUM', 'en', 2) === 'SUM(number1, number2, **number3**, [number4], ...)', tip('SUM', 'en', 2));
  ok('ScreenTip: pairs of criteria', tip('SUMIFS', 'en', 0) === 'SUMIFS(**sum_range**, criteria_range1, criteria1, [criteria_range2, criteria2], ...)', tip('SUMIFS', 'en', 0));
  ok('Insert Function signature', F.signature('ROUNDUP', 'en') === 'ROUNDUP(number,num_digits)' && F.signature('SUM', 'sk') === 'SUM(number1;number2;...)', F.signature('SUM', 'sk'));
  ok('argList: Number1 … Number4', F.argList(F.INFO.SUM, 4).map(a => a.n).join() === 'number1,number2,number3,number4');
  const f = '=IF(ROUND(A1*2;1)>B2;SUM(C1:C3;"a;b");0)';
  let c = X.callAt(f, 14, 'sk');
  ok('callAt: innermost call and its argument', c.name === 'ROUND' && c.arg === 0 && c.args.map(a => a.text).join('|') === 'A1*2|1', JSON.stringify(c));
  c = X.callAt(f, 23, 'sk');
  ok('callAt: separators inside inner calls and quotes are not counted', c.name === 'IF' && c.arg === 1 && c.args.length === 3 && c.args[1].text === 'SUM(C1:C3;"a;b")', JSON.stringify(c));
  c = X.callAt('=ROUNDUP(', 9, 'en');
  ok('callAt: an unclosed call', c.name === 'ROUNDUP' && c.close === -1 && c.args.length === 1);
  ok('callsIn: outermost first', X.callsIn(f, 'sk').map(x => x.name).join() === 'IF,ROUND,SUM');
  ok('wordAt: a name being typed, not a cell or a text', X.wordAt('=ROU').prefix === 'ROU' && X.wordAt('=A1+ro').prefix === 'ro' && X.wordAt('=A1') === null && X.wordAt('="ROU') === null);
  const sh = new X.Sheet({ loc: 'sk' });
  sh.setInput(1, 1, '72,1'); sh.setInput(2, 1, '62,5'); sh.setInput(3, 1, '=A1+A2'); sh.recalc();
  let e = sh.evalText('A1:A2');
  ok('evalText: a reference stays a range', e.v instanceof X.XLRange && e.v.rows === 2 && e.v.vals[1][0] === 62.5);
  e = sh.evalText('ROUNDUP(A3;0)');
  ok('evalText: a function on the calculated sheet', e.v === 135, JSON.stringify(e));
  ok('evalText: unreadable text gives an error, not an exception', !!sh.evalText('ROUNDUP(A1;').error || sh.evalText('1,,2').error !== undefined);
}


/* ---------- 2.6.0: entry normalisation, cut and paste, texts in the English notation ---------- */
{
  ok('normalize: capitals and closing parentheses', X.normalizeInput('=sum(a1:a3', 'en') === '=SUM(A1:A3)', X.normalizeInput('=sum(a1:a3', 'en'));
  ok('normalize: nested, two missing', X.normalizeInput('=round(sum(b2,$c$3),2', 'en') === '=ROUND(SUM(B2,$C$3),2)', X.normalizeInput('=round(sum(b2,$c$3),2', 'en'));
  ok('normalize: text and unknown names stay', X.normalizeInput('=if(a1>0,"ok",foo(1))', 'en') === '=IF(A1>0,"ok",foo(1))', X.normalizeInput('=if(a1>0,"ok",foo(1))', 'en'));
  ok('normalize: Slovak notation, sheet name kept', X.normalizeInput("=roundup('3 Úloha'!c2;0)", 'sk') === "=ROUNDUP('3 Úloha'!C2;0)", X.normalizeInput("=roundup('3 Úloha'!c2;0)", 'sk'));
  ok('normalize: not a formula / unreadable unchanged', X.normalizeInput('abc', 'en') === 'abc' && X.normalizeInput('=1;2', 'en') === '=1;2');
  ok('normalize: true', X.normalizeInput('=if(true,1,0)', 'en') === '=IF(TRUE,1,0)');
  const blk = { r1: 2, c1: 2, r2: 3, c2: 3 };
  ok('moveRefs: a reference into the block follows it', X.moveRefs('=B2*$C$3+D9', blk, 5, 1, 'en') === '=C7*$D$8+D9', X.moveRefs('=B2*$C$3+D9', blk, 5, 1, 'en'));
  ok('moveRefs: a range inside moves, one outside stays', X.moveRefs('=SUM(B2:C3)+SUM(B2:B9)', blk, 1, 0, 'en') === '=SUM(B3:C4)+SUM(B2:B9)', X.moveRefs('=SUM(B2:C3)+SUM(B2:B9)', blk, 1, 0, 'en'));
  ok('moveRefs: another sheet stays', X.moveRefs("=Data!B2+B2", blk, 1, 0, 'en') === '=Data!B2+B3');
  ok('locText: separators and decimals inside calls', X.locText('To isté dá =FV(C10;C11;;-C9) a ROUND(x;2) — 1,5 % mimo', 'en') === 'To isté dá =FV(C10,C11,,-C9) a ROUND(x,2) — 1,5 % mimo', X.locText('To isté dá =FV(C10;C11;;-C9) a ROUND(x;2) — 1,5 % mimo', 'en'));
  ok('locText: decimal comma inside a call', X.locText('=ROUND(C5*1,21;2)', 'en') === '=ROUND(C5*1.21,2)', X.locText('=ROUND(C5*1,21;2)', 'en'));
  ok('locText: a name before a space and Slovak words', X.locText('funkcia RSQ (známe y; známe x); HDP (2023; 2024)', 'en') === 'funkcia RSQ (známe y, známe x); HDP (2023; 2024)', X.locText('funkcia RSQ (známe y; známe x); HDP (2023; 2024)', 'en'));
  ok('locText: Slovak notation unchanged', X.locText('FV(a; b)', 'sk') === 'FV(a; b)');
  const sd = new X.Sheet({ loc: 'en' }); sd.setValue(1, 1, 46000, 'd.m.yyyy');
  ok('date in the formula bar, English notation', sd.input(1, 1) === '12/9/2025', sd.input(1, 1));
}

/* ---------- report ---------- */
console.log(`xlsim ${X.VERSION} tests: ${pass} passed, ${fail} failed`);
fails.forEach(f => console.log('  FAIL ' + f));
process.exit(fail ? 1 : 0);
