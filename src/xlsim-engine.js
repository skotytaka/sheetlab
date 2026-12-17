/* SheetLab engine (XLSIM) — a spreadsheet formula engine for exercises in HTML pages.
 * Plain JavaScript, no libraries, no DOM, no eval. Runs in browsers and in Node.js (tests, checks).
 * Notation: 'en' ("," between arguments, decimal point; the default) or 'sk' (";" between arguments, decimal comma,
 * as in many European language versions of spreadsheet programs).
 * Independent implementation written from public behaviour descriptions; not affiliated with Microsoft. */
(function (root) {
'use strict';

var VERSION = '2.6.0';

/* ------------------------------------------------------------------ errors */
function XLError(code) { this.code = code; }
XLError.prototype.toString = function () { return this.code; };
var ERR = {
  DIV0: new XLError('#DIV/0!'), VALUE: new XLError('#VALUE!'), REF: new XLError('#REF!'),
  NAME: new XLError('#NAME?'), NA: new XLError('#N/A'), NUM: new XLError('#NUM!'), NULL: new XLError('#NULL!')
};
var ERR_BY_CODE = {};
Object.keys(ERR).forEach(function (k) { ERR_BY_CODE[ERR[k].code] = ERR[k]; });
function isErr(v) { return v instanceof XLError; }

/* ------------------------------------------------------- ranges and arrays */
function XLRange(vals, ref) {            // vals: 2-D array of scalar values; ref: {r1,c1,r2,c2} or null (computed array)
  this.vals = vals; this.ref = ref || null;
  this.rows = vals.length; this.cols = vals.length ? vals[0].length : 0;
}
XLRange.prototype.flat = function () { var out = []; this.vals.forEach(function (r) { r.forEach(function (v) { out.push(v); }); }); return out; };
function isRange(v) { return v instanceof XLRange; }

/* --------------------------------------------------------------- addresses */
var MAXR = 1048576, MAXC = 16384;
function colName(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
function colNum(s) { s = s.toUpperCase(); var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }
function parseAddr(a) {
  var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(a).trim());
  if (!m) return null;
  return { r: parseInt(m[2], 10), c: colNum(m[1]) };
}
function addr(r, c) { return colName(c) + r; }
function parseRangeAddr(s) {
  var p = String(s).split(':'); var a = parseAddr(p[0]), b = parseAddr(p[1] || p[0]);
  if (!a || !b) return null;
  return { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
}

/* ------------------------------------------------------------- tokenizer */
var RE_REF = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_.(])/;
var RE_IDENT = /^[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*/;
var RE_ERRLIT = /^(#DIV\/0!|#VALUE!|#REF!|#NAME\?|#N\/A|#NUM!|#NULL!)/i;

function tokenize(src, loc) {
  var dec = loc === 'en' ? '.' : ',';
  var sep = loc === 'en' ? ',' : ';';
  var toks = [], i = 0, m;
  var reNum = loc === 'en' ? /^(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?/ : /^(\d+(,\d*)?|,\d+)([eE][+-]?\d+)?/;
  while (i < src.length) {
    var ch = src[i], rest = src.slice(i);
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === ' ') {
      m = /^[\s ]+/.exec(rest); toks.push({ t: 'ws', s: m[0], p: i }); i += m[0].length; continue;
    }
    if (ch === '"') {
      var j = i + 1, str = '';
      for (;;) {
        if (j >= src.length) throw new SyntaxErr('unterminated text in quotes', i);
        if (src[j] === '"') { if (src[j + 1] === '"') { str += '"'; j += 2; continue; } break; }
        str += src[j]; j++;
      }
      toks.push({ t: 'str', v: str, s: src.slice(i, j + 1), p: i }); i = j + 1; continue;
    }
    if (ch === "'") {                                   // 'Sheet name'!C22 — a reference to another sheet
      var q = i + 1, nm = '';
      for (;;) {
        if (q >= src.length) throw new SyntaxErr('unterminated sheet name in apostrophes', i);
        if (src[q] === "'") { if (src[q + 1] === "'") { nm += "'"; q += 2; continue; } break; }
        nm += src[q]; q++;
      }
      if (src[q + 1] !== '!') throw new SyntaxErr('an exclamation mark is missing after the sheet name, e.g. \'' + nm + '\'!C22', q + 1);
      var tq = sheetRefToken(src, q + 2, nm, src.slice(i, q + 2), i);
      if (!tq) throw new SyntaxErr('a cell address must follow the sheet name, e.g. \'' + nm + '\'!C22', q + 2);
      toks.push(tq); i += tq.s.length; continue;
    }
    if ((m = RE_ERRLIT.exec(rest))) { toks.push({ t: 'err', v: ERR_BY_CODE[m[0].toUpperCase()], s: m[0], p: i }); i += m[0].length; continue; }
    if ((m = reNum.exec(rest)) && !(ch === dec && !/\d/.test(src[i + 1] || ''))) {
      var txt = m[0];
      toks.push({ t: 'num', v: parseFloat(txt.replace(',', '.')), s: txt, p: i }); i += txt.length; continue;
    }
    if (ch === '$' || /[A-Za-z]/.test(ch)) {
      if ((m = RE_REF.exec(rest))) {
        var r = parseInt(m[4], 10), c = colNum(m[2]);
        if (r >= 1 && r <= MAXR && c >= 1 && c <= MAXC) {
          toks.push({ t: 'ref', r: r, c: c, ca: m[1] === '$', ra: m[3] === '$', s: m[0], p: i }); i += m[0].length; continue;
        }
      }
    }
    if ((m = RE_IDENT.exec(rest))) {
      var name = m[0], after = src[i + name.length];
      if (after === '!') {                              // Data!A1 — a sheet name without spaces needs no apostrophes
        var tn = sheetRefToken(src, i + name.length + 1, name, name + '!', i);
        if (!tn) throw new SyntaxErr('a cell address must follow the sheet name, e.g. ' + name + '!C22', i + name.length + 1);
        toks.push(tn); i += tn.s.length; continue;
      }
      if (after === '(') { toks.push({ t: 'func', v: name.toUpperCase(), s: name, p: i }); i += name.length; continue; }
      var up = name.toUpperCase();
      if (up === 'TRUE' || up === 'PRAVDA') { toks.push({ t: 'bool', v: true, s: name, p: i }); i += name.length; continue; }
      if (up === 'FALSE' || up === 'NEPRAVDA') { toks.push({ t: 'bool', v: false, s: name, p: i }); i += name.length; continue; }
      toks.push({ t: 'name', v: name, s: name, p: i }); i += name.length; continue;
    }
    if (ch === '<' || ch === '>') {
      var two = src.substr(i, 2);
      if (two === '<=' || two === '>=' || two === '<>') { toks.push({ t: 'op', v: two, s: two, p: i }); i += 2; continue; }
      toks.push({ t: 'op', v: ch, s: ch, p: i }); i++; continue;
    }
    if ('+-*/^&=%:'.indexOf(ch) >= 0) { toks.push({ t: 'op', v: ch, s: ch, p: i }); i++; continue; }
    if (ch === '(') { toks.push({ t: 'lp', s: ch, p: i }); i++; continue; }
    if (ch === ')') { toks.push({ t: 'rp', s: ch, p: i }); i++; continue; }
    if (ch === sep) { toks.push({ t: 'sep', s: ch, p: i }); i++; continue; }
    if (loc !== 'en' && ch === ',') throw new SyntaxErr('a comma cannot be here — in semicolon notation arguments are separated by a semicolon ;', i);
    if (loc === 'en' && ch === ';') throw new SyntaxErr('a semicolon cannot be here — in English notation arguments are separated by a comma ,', i);
    if (ch === '.' && loc !== 'en') throw new SyntaxErr('decimal point — in semicolon notation write a decimal comma (1,5)', i);
    throw new SyntaxErr('unknown character “' + ch + '”', i);
  }
  return toks;
}
/* the reference after a sheet prefix: pre = "'Task 9'!" or "Data!", at = where the address starts */
function sheetRefToken(src, at, sheet, pre, p) {
  var m = RE_REF.exec(src.slice(at));
  if (!m) return null;
  var r = parseInt(m[4], 10), c = colNum(m[2]);
  if (r < 1 || r > MAXR || c < 1 || c > MAXC) return null;
  return { t: 'ref', r: r, c: c, ca: m[1] === '$', ra: m[3] === '$', sheet: sheet, pre: pre, s: pre + m[0], p: p };
}
/* a sheet name as Excel writes it in a formula: apostrophes when it has anything but letters, digits, _ and . */
function sheetPrefix(name) {
  return /^[A-Za-z_À-ɏ][A-Za-z0-9_.À-ɏ]*$/.test(name) && !RE_REF.test(name) ? name + '!' : "'" + String(name).replace(/'/g, "''") + "'!";
}
function sameSheet(a, b) { return String(a || '').toLowerCase() === String(b || '').toLowerCase(); }
function SyntaxErr(msg, pos) { this.message = msg; this.pos = pos; this.syntax = true; }
SyntaxErr.prototype.toString = function () { return this.message; };

/* ---------------------------------------------------------------- parser */
var BIN = { ':': 80, '^': 50, '*': 40, '/': 40, '+': 30, '-': 30, '&': 20, '=': 10, '<>': 10, '<': 10, '>': 10, '<=': 10, '>=': 10 };
var PREFIX_BP = 70, PCT_BP = 60;

function parse(src, loc) {
  var all = tokenize(src, loc);
  var toks = all.filter(function (t) { return t.t !== 'ws'; });
  var pos = 0;
  function peek() { return toks[pos]; }
  function next() { return toks[pos++]; }
  function expr(rbp) {
    var t = next();
    if (!t) throw new SyntaxErr('the formula is incomplete', src.length);
    var left = nud(t);
    for (;;) {
      var n = peek();
      if (!n || n.t !== 'op') break;
      if (n.v === '%') { if (PCT_BP <= rbp) break; next(); left = { t: 'pct', e: left }; continue; }
      var bp = BIN[n.v];
      if (bp === undefined || bp <= rbp) break;
      next();
      if (n.v === ':') {
        var rt = next();
        if (!rt || rt.t !== 'ref' || left.t !== 'ref') throw new SyntaxErr('a range must look like A1:B5', n.p);
        if (rt.sheet && !sameSheet(rt.sheet, left.sheet)) throw new SyntaxErr('a range must be on one sheet, e.g. \'' + (left.sheet || rt.sheet) + '\'!A1:B5', n.p);
        left = { t: 'range', a: left, b: { t: 'ref', r: rt.r, c: rt.c, ra: rt.ra, ca: rt.ca, sheet: left.sheet }, sheet: left.sheet };
        continue;
      }
      left = { t: 'bin', op: n.v, l: left, r: expr(bp) };
    }
    return left;
  }
  function nud(t) {
    switch (t.t) {
      case 'num': return { t: 'num', v: t.v };
      case 'str': return { t: 'str', v: t.v };
      case 'bool': return { t: 'bool', v: t.v };
      case 'err': return { t: 'err', v: t.v };
      case 'ref': return t.sheet ? { t: 'ref', r: t.r, c: t.c, ra: t.ra, ca: t.ca, sheet: t.sheet } : { t: 'ref', r: t.r, c: t.c, ra: t.ra, ca: t.ca };
      case 'name': return { t: 'name', v: t.v };
      case 'op':
        if (t.v === '-' || t.v === '+') return { t: 'un', op: t.v, e: expr(PREFIX_BP) };
        throw new SyntaxErr('operator “' + t.v + '” in the wrong place', t.p);
      case 'lp': {
        var e = expr(0); var c = next();
        if (!c || c.t !== 'rp') throw new SyntaxErr('a closing parenthesis ) is missing', c ? c.p : src.length);
        return { t: 'paren', e: e };
      }
      case 'func': {
        var lp = next(); // '('
        var args = [];
        if (peek() && peek().t === 'rp') { next(); return { t: 'func', name: t.v, args: args }; }
        for (;;) {
          var p = peek();
          if (p && (p.t === 'sep' || p.t === 'rp')) args.push({ t: 'missing' });
          else args.push(expr(0));
          var s = next();
          if (!s) throw new SyntaxErr('a closing parenthesis ) is missing after the arguments of ' + t.v, src.length);
          if (s.t === 'rp') break;
          if (s.t !== 'sep') throw new SyntaxErr('a separator is missing between arguments: ' + (loc === 'en' ? ',' : ';'), s.p);
        }
        return { t: 'func', name: t.v, args: args };
      }
      case 'rp': throw new SyntaxErr('an extra closing parenthesis )', t.p);
      case 'sep': throw new SyntaxErr('an argument separator outside a function', t.p);
    }
    throw new SyntaxErr('unexpected character', t.p);
  }
  if (!toks.length) throw new SyntaxErr('empty formula', 0);
  var ast = expr(0);
  if (pos < toks.length) {
    var x = toks[pos];
    throw new SyntaxErr(x.t === 'rp' ? 'an extra closing parenthesis )' : 'an operator is missing before “' + x.s + '”', x.p);
  }
  validateArity(ast);
  return ast;
}

function walk(ast, fn) {
  if (!ast) return;
  fn(ast);
  if (ast.e) walk(ast.e, fn);
  if (ast.l) { walk(ast.l, fn); walk(ast.r, fn); }
  if (ast.args) ast.args.forEach(function (a) { walk(a, fn); });
}
function validateArity(ast) {
  walk(ast, function (n) {
    if (n.t !== 'func') return;
    var f = FUNCS[n.name] || FUNCS[ALIASES[n.name]];
    if (!f) return;                                   // unknown → #NAME? when evaluated, like Excel
    if (n.args.length < f.min) throw new SyntaxErr('function ' + n.name + ' has too few arguments (at least ' + f.min + ')', 0);
    if (f.max >= 0 && n.args.length > f.max) throw new SyntaxErr('function ' + n.name + ' has too many arguments (at most ' + f.max + ')', 0);
  });
}
function functionsUsed(ast) {
  var s = {};
  walk(ast, function (n) { if (n.t === 'func') s[ALIASES[n.name] || n.name] = true; });
  return Object.keys(s);
}
function refsUsed(ast) {        // list of {r,c,sheet} for every cell the formula references (ranges expanded; sheet null = own)
  var out = [];
  walk(ast, function (n) {
    if (n.t === 'ref') out.push({ r: n.r, c: n.c, sheet: n.sheet || null });
    if (n.t === 'range') {
      for (var r = Math.min(n.a.r, n.b.r); r <= Math.max(n.a.r, n.b.r); r++)
        for (var c = Math.min(n.a.c, n.b.c); c <= Math.max(n.a.c, n.b.c); c++) out.push({ r: r, c: c, sheet: n.sheet || null });
    }
  });
  return out;
}

/* ------------------------------------------------- text ↔ number by locale */
function textToNumber(s, loc) {
  if (typeof s !== 'string') return null;
  var t = s.trim().replace(/ /g, ' ');
  if (!t) return null;
  var pct = false;
  if (/%$/.test(t)) { pct = true; t = t.slice(0, -1).trim(); }
  t = t.replace(/\s*(€|EUR|p\.j\.|Sk|USD|\$)$/i, '');
  var re = loc === 'en'
    ? /^[+-]?(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?([eE][+-]?\d+)?$/
    : /^[+-]?(\d{1,3}( \d{3})+|\d+)?(,\d+)?([eE][+-]?\d+)?$/;
  if (!re.test(t) || !/\d/.test(t)) return null;
  var norm = loc === 'en' ? t.replace(/,/g, '') : t.replace(/ /g, '').replace(',', '.');
  var v = parseFloat(norm);
  if (!isFinite(v)) return null;
  return pct ? v / 100 : v;
}

function fmtGeneral(v, loc) {
  if (v === 0) return '0';
  var a = Math.abs(v), s;
  if (a >= 1e11 || a < 1e-9) {
    s = v.toExponential(5).replace(/\.?0+e/, 'e');
    var mm = /^(-?[\d.]+)e([+-])(\d+)$/.exec(s);
    s = mm[1] + 'E' + mm[2] + (mm[3].length < 2 ? '0' + mm[3] : mm[3]);
  } else {
    s = String(parseFloat(v.toPrecision(10)));
    if (/e/.test(s)) s = parseFloat(v.toPrecision(10)).toFixed(10).replace(/\.?0+$/, '');
  }
  return loc === 'en' ? s : s.replace('.', ',');
}

/* number formats: General, 0, 0.00, #,##0, #,##0.00, 0%, 0.00%, optional literal suffix "…" */
function parseFormat(fmt) {
  if (!fmt || /^general$/i.test(fmt)) return { general: true };
  var m = /^(#,##)?0(?:\.(0+))?(%)?\s*(?:"([^"]*)"|\\?(\s?[^\d#0".%]+))?$/.exec(fmt.trim());
  if (!m) return { general: true };
  return { thousands: !!m[1], dec: m[2] ? m[2].length : 0, pct: !!m[3], suffix: m[4] !== undefined ? m[4] : (m[5] || '') };
}
function fmtNumber(v, fmt, loc) {
  var f = parseFormat(fmt);
  if (f.general) return fmtGeneral(v, loc);
  var x = f.pct ? v * 100 : v;
  var neg = x < 0; x = Math.abs(x);
  var s = roundHalfAway(x, f.dec).toFixed(f.dec);
  var parts = s.split('.'), ip = parts[0], dp = parts[1];
  if (f.thousands) {
    var tsep = loc === 'en' ? ',' : ' ';
    ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, tsep);
  }
  var out = ip + (dp ? (loc === 'en' ? '.' : ',') + dp : '');
  if (neg && /[1-9]/.test(out)) out = '-' + out;
  return out + (f.pct ? '%' : '') + f.suffix;
}
/* dates: Excel serial numbers in the 1900 system (1. 1. 1900 = 1), with Excel's fake 29. 2. 1900 (= 60, Lotus 1-2-3) */
var DAY0 = Date.UTC(1899, 11, 31), MSDAY = 864e5, MAXSERIAL = 2958465;   // 31. 12. 9999
function serialToYMD(s) {
  s = Math.floor(s);
  if (s === 0) return { y: 1900, m: 1, d: 0 };
  if (s === 60) return { y: 1900, m: 2, d: 29 };
  var dt = new Date(DAY0 + (s < 60 ? s : s - 1) * MSDAY);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
}
function ymdToSerial(y, m, d) {
  if (y >= 0 && y < 1900) y += 1900;
  var dt = new Date(0); dt.setUTCFullYear(y, m - 1, d); dt.setUTCHours(0, 0, 0, 0);   // months and days overflow like DATE
  var days = Math.round((dt.getTime() - DAY0) / MSDAY);
  return days >= 60 ? days + 1 : days;
}
function bareFmt(f) { return String(f).replace(/"[^"]*"/g, '').replace(/\\./g, ''); }
function isDateFmt(f) { if (!f || typeof f !== 'string') return false; var b = bareFmt(f); return /[dy]/i.test(b) && /m/i.test(b) && !/[0#?]/.test(b); }
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function fmtDate(v, f) {
  var p = serialToYMD(v), out = '', i = 0, m;
  while (i < f.length) {
    var ch = f[i];
    if (ch === '"') { var j = f.indexOf('"', i + 1); if (j < 0) j = f.length; out += f.slice(i + 1, j); i = j + 1; continue; }
    if (ch === '\\') { out += f[i + 1] || ''; i += 2; continue; }
    if ((m = /^(yyyy|yy|mm|m|dd|d)/i.exec(f.slice(i)))) {
      var t = m[1].toLowerCase();
      out += t === 'yyyy' ? p.y : t === 'yy' ? String(p.y).slice(-2) : t === 'mm' ? pad2(p.m) : t === 'm' ? p.m : t === 'dd' ? pad2(p.d) : p.d;
      i += m[1].length; continue;
    }
    out += ch; i++;
  }
  return out;
}
function display(v, fmt, loc) {
  if (v === null || v === undefined) return '';
  if (isErr(v)) return v.code;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return isDateFmt(fmt) && v >= 0 && v <= MAXSERIAL ? fmtDate(v, fmt) : fmtNumber(v, fmt, loc);
  if (isRange(v)) return ERR.VALUE.code;
  return String(v);
}

/* --------------------------------------------------------------- rounding */
function roundHalfAway(x, d) {          // Excel ROUND: half away from zero on the 15-digit decimal value
  d = Math.trunc(d);
  var neg = x < 0, a = Math.abs(x);
  var p = Math.pow(10, Math.abs(d));
  var y = d >= 0 ? a * p : a / p;
  y = parseFloat(y.toPrecision(15));
  var r = Math.floor(y + 0.5);
  r = d >= 0 ? r / p : r * p;
  if (d > 0) r = parseFloat(r.toFixed(d));
  return neg ? -r : r;
}
function roundDir(x, d, up) {
  d = Math.trunc(d);
  var neg = x < 0, a = Math.abs(x), p = Math.pow(10, Math.abs(d));
  var y = d >= 0 ? a * p : a / p;
  y = parseFloat(y.toPrecision(15));
  var r = up ? Math.ceil(y) : Math.floor(y);
  r = d >= 0 ? r / p : r * p;
  if (d > 0) r = parseFloat(r.toFixed(d));
  return neg ? -r : r;
}

/* ------------------------------------------------------------ coercions */
function scalar(v) {
  if (isRange(v)) {
    if (v.rows === 1 && v.cols === 1) return v.vals[0][0];
    return ERR.VALUE;
  }
  return v;
}
function toNum(v, ctx) {
  v = scalar(v);
  if (isErr(v)) return v;
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  var n = textToNumber(String(v), ctx.loc);
  return n === null ? ERR.VALUE : n;
}
function toBool(v, ctx) {
  v = scalar(v);
  if (isErr(v)) return v;
  if (v === null || v === undefined) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  var u = String(v).toUpperCase();
  if (u === 'TRUE' || u === 'PRAVDA') return true;
  if (u === 'FALSE' || u === 'NEPRAVDA') return false;
  return ERR.VALUE;
}
function toText(v, ctx) {
  v = scalar(v);
  if (isErr(v)) return v;
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (typeof v === 'number') return fmtGeneral(v, ctx.loc);
  return String(v);
}
function chk(v) { if (isErr(v)) throw v; return v; }   // used inside functions: throw the error up

/* ------------------------------------------------------------ evaluator */
function evaluate(ast, ctx) {
  try { return ev(ast, ctx); }
  catch (e) { if (isErr(e)) return e; throw e; }
}
function ev(n, ctx) {
  switch (n.t) {
    case 'num': case 'str': case 'bool': case 'err': return n.v;
    case 'missing': return null;
    case 'paren': return ev(n.e, ctx);
    case 'name': return ERR.NAME;
    case 'ref':
      if (n.sheet && !(ctx.has && ctx.has(n.sheet))) return ERR.REF;          // no such sheet
      return new XLRange([[ctx.get(n.r, n.c, n.sheet)]], { r1: n.r, c1: n.c, r2: n.r, c2: n.c });
    case 'range': {
      if (n.sheet && !(ctx.has && ctx.has(n.sheet))) return ERR.REF;
      var r1 = Math.min(n.a.r, n.b.r), r2 = Math.max(n.a.r, n.b.r), c1 = Math.min(n.a.c, n.b.c), c2 = Math.max(n.a.c, n.b.c);
      var vals = [];
      for (var r = r1; r <= r2; r++) { var row = []; for (var c = c1; c <= c2; c++) row.push(ctx.get(r, c, n.sheet)); vals.push(row); }
      return new XLRange(vals, { r1: r1, c1: c1, r2: r2, c2: c2 });
    }
    case 'un': {
      var x = ev(n.e, ctx);
      if (n.op === '+') return x;
      return mapUnary(x, function (v) { var k = toNum(v, ctx); return isErr(k) ? k : -k; });
    }
    case 'pct': return mapUnary(ev(n.e, ctx), function (v) { var k = toNum(v, ctx); return isErr(k) ? k : k / 100; });
    case 'bin': return binop(n.op, ev(n.l, ctx), ev(n.r, ctx), ctx);
    case 'func': {
      var name = ALIASES[n.name] || n.name;
      var f = FUNCS[name];
      if (!f) return ERR.NAME;
      return f.fn(n.args, ctx);
    }
  }
  return ERR.VALUE;
}
function mapUnary(x, f) {
  if (isRange(x) && !(x.rows === 1 && x.cols === 1)) return new XLRange(x.vals.map(function (r) { return r.map(f); }));
  return f(scalar(x));
}
function binop(op, a, b, ctx) {
  var ra = isRange(a) && !(a.rows === 1 && a.cols === 1), rb = isRange(b) && !(b.rows === 1 && b.cols === 1);
  if (ra || rb) {                                       // element-wise (array) arithmetic
    var R = Math.max(ra ? a.rows : 1, rb ? b.rows : 1), C = Math.max(ra ? a.cols : 1, rb ? b.cols : 1);
    var out = [];
    for (var i = 0; i < R; i++) {
      var row = [];
      for (var j = 0; j < C; j++) {
        var x = ra ? pick(a, i, j) : scalar(a), y = rb ? pick(b, i, j) : scalar(b);
        row.push(binScalar(op, x, y, ctx));
      }
      out.push(row);
    }
    return new XLRange(out);
  }
  return binScalar(op, scalar(a), scalar(b), ctx);
}
function pick(rg, i, j) {
  var ii = rg.rows === 1 ? 0 : i, jj = rg.cols === 1 ? 0 : j;
  if (ii >= rg.rows || jj >= rg.cols) return ERR.NA;
  return rg.vals[ii][jj];
}
function binScalar(op, a, b, ctx) {
  if (op === '&') {
    var sa = toText(a, ctx); if (isErr(sa)) return sa;
    var sb = toText(b, ctx); if (isErr(sb)) return sb;
    return sa + sb;
  }
  if (op === '=' || op === '<>' || op === '<' || op === '>' || op === '<=' || op === '>=') {
    if (isErr(a)) return a; if (isErr(b)) return b;
    var c = compare(a, b);
    switch (op) {
      case '=': return c === 0; case '<>': return c !== 0; case '<': return c < 0;
      case '>': return c > 0; case '<=': return c <= 0; case '>=': return c >= 0;
    }
  }
  var x = toNum(a, ctx); if (isErr(x)) return x;
  var y = toNum(b, ctx); if (isErr(y)) return y;
  var r;
  switch (op) {
    case '+': r = x + y; break;
    case '-': r = x - y; break;
    case '*': r = x * y; break;
    case '/': if (y === 0) return ERR.DIV0; r = x / y; break;
    case '^':
      if (x === 0 && y === 0) return ERR.NUM;
      if (x === 0 && y < 0) return ERR.DIV0;
      r = Math.pow(x, y); break;
  }
  if (typeof r !== 'number' || !isFinite(r)) return ERR.NUM;
  return r;
}
function typeRank(v) { return typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2; }
function compare(a, b) {                               // Excel: numbers < text < logical; text case-insensitive
  if (a === null || a === undefined) a = (typeof b === 'string') ? '' : (typeof b === 'boolean') ? false : 0;
  if (b === null || b === undefined) b = (typeof a === 'string') ? '' : (typeof a === 'boolean') ? false : 0;
  var ta = typeRank(a), tb = typeRank(b);
  if (ta !== tb) return ta < tb ? -1 : 1;
  if (ta === 1) { var x = a.toUpperCase(), y = b.toUpperCase(); return x < y ? -1 : x > y ? 1 : 0; }
  if (ta === 2) return a === b ? 0 : (a ? 1 : -1);
  return a < b ? -1 : a > b ? 1 : 0;
}

/* -------------------------------------------------------- function helpers */
function argVal(n, ctx) { return ev(n, ctx); }
function argNum(n, ctx, dflt) {                        // a scalar numeric argument
  if (!n || n.t === 'missing') { if (dflt === undefined) return 0; return dflt; }
  var v = toNum(ev(n, ctx), ctx); return chk(v);
}
function argBool(n, ctx, dflt) {
  if (!n || n.t === 'missing') return dflt;
  return chk(toBool(ev(n, ctx), ctx));
}
function isRefNode(n) { return n && (n.t === 'ref' || n.t === 'range'); }
/* Collect numbers following Excel's SUM rules:
 * direct arguments: numbers, logicals and numeric text count; other text → #VALUE!
 * references/arrays: only numbers count; text, logicals and blanks are ignored; errors propagate */
function collectNums(args, ctx, opts) {
  opts = opts || {};
  var out = [];
  args.forEach(function (n) {
    if (n.t === 'missing') { if (opts.missingZero) out.push(0); return; }
    var v = ev(n, ctx);
    if (isRange(v)) {                                   // reference or array: only numbers count
      v.flat().forEach(function (x) {
        if (isErr(x)) throw x;
        if (typeof x === 'number') out.push(x);
      });
      return;
    }
    if (isErr(v)) throw v;
    if (v === null || v === undefined) { out.push(0); return; }
    if (typeof v === 'number') { out.push(v); return; }
    if (typeof v === 'boolean') { out.push(v ? 1 : 0); return; }
    var k = textToNumber(v, ctx.loc);
    if (k === null) { if (opts.skipBadText) return; throw ERR.VALUE; }
    out.push(k);
  });
  return out;
}
function flatArg(n, ctx) {                              // any argument → flat list of raw values
  var v = ev(n, ctx);
  if (isRange(v)) return v.flat();
  return [v];
}
function rangeArg(n, ctx) {
  var v = ev(n, ctx);
  if (isRange(v)) return v;
  return new XLRange([[v]]);
}
function sum(a) { var s = 0; for (var i = 0; i < a.length; i++) s += a[i]; return s; }
function mean(a) { return sum(a) / a.length; }
function devsq(a) { var m = mean(a), s = 0; for (var i = 0; i < a.length; i++) s += (a[i] - m) * (a[i] - m); return s; }
function sorted(a) { return a.slice().sort(function (x, y) { return x - y; }); }
function numRes(r) { if (typeof r !== 'number' || !isFinite(r)) throw ERR.NUM; return r; }

/* criteria for COUNTIF / SUMIF / AVERAGEIF(S) */
function makeCriterion(crit, ctx) {
  crit = scalar(crit);
  if (isErr(crit)) throw crit;
  if (typeof crit === 'number' || typeof crit === 'boolean') {
    return function (v) { return v !== null && v !== undefined && typeof v === typeof crit && v === crit; };
  }
  var s = crit === null || crit === undefined ? '' : String(crit);
  var m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(s), op = m[1] || '=', rhs = m[2];
  var num = textToNumber(rhs, ctx.loc);
  if (num !== null && rhs.trim() !== '') {
    return function (v) {
      if (typeof v !== 'number') {
        if (op === '<>') return true;
        if (typeof v === 'string') { var k = textToNumber(v, ctx.loc); if (k === null) return false; v = k; }
        else return false;
      }
      switch (op) { case '=': return v === num; case '<>': return v !== num; case '<': return v < num;
        case '>': return v > num; case '<=': return v <= num; case '>=': return v >= num; }
    };
  }
  var up = rhs.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') {
    var b = up === 'TRUE';
    return function (v) { var r = (typeof v === 'boolean' && v === b); return op === '<>' ? !r : r; };
  }
  if (op === '=' || op === '<>') {
    var re = wildcardRe(rhs);
    return function (v) {
      var r;
      if (rhs === '') r = (v === null || v === undefined || v === '');
      else r = typeof v === 'string' && re.test(v);
      return op === '<>' ? !r : r;
    };
  }
  return function (v) {
    if (typeof v !== 'string') return false;
    var c = compare(v, rhs);
    switch (op) { case '<': return c < 0; case '>': return c > 0; case '<=': return c <= 0; case '>=': return c >= 0; }
  };
}
function wildcardRe(p) {
  var out = '';
  for (var i = 0; i < p.length; i++) {
    var ch = p[i];
    if (ch === '~' && i + 1 < p.length) { out += p[i + 1].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); i++; }
    else if (ch === '*') out += '[\\s\\S]*';
    else if (ch === '?') out += '[\\s\\S]';
    else out += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp('^' + out + '$', 'i');
}

/* ------------------------------------------------------- financial maths */
function fvCalc(r, n, pmt, pv, type) {
  if (r === 0) return -(pv + pmt * n);
  var f = Math.pow(1 + r, n);
  return -(pv * f + pmt * (1 + r * type) * (f - 1) / r);
}
function pvCalc(r, n, pmt, fv, type) {
  if (r === 0) return -(fv + pmt * n);
  var f = Math.pow(1 + r, n);
  return -(fv + pmt * (1 + r * type) * (f - 1) / r) / f;
}
function pmtCalc(r, n, pv, fv, type) {
  if (n === 0) throw ERR.NUM;
  if (r === 0) return -(pv + fv) / n;
  var f = Math.pow(1 + r, n);
  return -(fv + pv * f) * r / ((1 + r * type) * (f - 1));
}
function nperCalc(r, pmt, pv, fv, type) {
  if (r === 0) { if (pmt === 0) throw ERR.NUM; return -(pv + fv) / pmt; }
  var a = pmt * (1 + r * type);
  var num = a - fv * r, den = a + pv * r;
  if (den === 0 || num / den <= 0 || 1 + r <= 0) throw ERR.NUM;
  return Math.log(num / den) / Math.log(1 + r);
}
function rateCalc(n, pmt, pv, fv, type, guess) {
  var r = guess;
  function f(x) {
    if (Math.abs(x) < 1e-12) return pv + pmt * n + fv;
    var g = Math.pow(1 + x, n);
    return pv * g + pmt * (1 + x * type) * (g - 1) / x + fv;
  }
  for (var i = 0; i < 20; i++) {
    var y = f(r), h = Math.max(1e-7, Math.abs(r) * 1e-6);
    var d = (f(r + h) - f(r - h)) / (2 * h);
    if (!isFinite(y) || !isFinite(d) || d === 0) throw ERR.NUM;
    var nr = r - y / d;
    if (!isFinite(nr) || nr <= -1) throw ERR.NUM;
    if (Math.abs(nr - r) < 1e-7) return nr;
    r = nr;
  }
  throw ERR.NUM;
}
function npvCalc(r, vals) { var s = 0; for (var i = 0; i < vals.length; i++) s += vals[i] / Math.pow(1 + r, i + 1); return s; }
function irrCalc(vals, guess) {
  var pos = vals.some(function (v) { return v > 0; }), neg = vals.some(function (v) { return v < 0; });
  if (!pos || !neg) throw ERR.NUM;
  var r = guess;
  for (var i = 0; i < 20; i++) {
    var f = 0, d = 0;
    for (var t = 0; t < vals.length; t++) {
      var p = Math.pow(1 + r, t);
      f += vals[t] / p; d -= t * vals[t] / (p * (1 + r));
    }
    if (!isFinite(f) || !isFinite(d) || d === 0) throw ERR.NUM;
    var nr = r - f / d;
    if (!isFinite(nr) || nr <= -1) throw ERR.NUM;
    if (Math.abs(nr - r) < 1e-7) return nr;
    r = nr;
  }
  throw ERR.NUM;
}

/* --------------------------------------------------- distributions (t, normal) */
function gammaln(x) {
  var c = [76.18009172947146, -86.50532032941677, 24.01409824083091, -1.231739572450155, 0.1208650973866179e-2, -0.5395239384953e-5];
  var y = x, tmp = x + 5.5; tmp -= (x + 0.5) * Math.log(tmp);
  var ser = 1.000000000190015;
  for (var j = 0; j < 6; j++) ser += c[j] / ++y;
  return -tmp + Math.log(2.5066282746310005 * ser / x);
}
function betacf(a, b, x) {
  var MAXIT = 300, EPS = 3e-16, FPMIN = 1e-300;
  var qab = a + b, qap = a + 1, qam = a - 1, c = 1, d = 1 - qab * x / qap;
  if (Math.abs(d) < FPMIN) d = FPMIN; d = 1 / d; var h = d;
  for (var m = 1; m <= MAXIT; m++) {
    var m2 = 2 * m, aa = m * (b - m) * x / ((qam + m2) * (a + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN; c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d; h *= d * c;
    aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2));
    d = 1 + aa * d; if (Math.abs(d) < FPMIN) d = FPMIN; c = 1 + aa / c; if (Math.abs(c) < FPMIN) c = FPMIN;
    d = 1 / d; var del = d * c; h *= del;
    if (Math.abs(del - 1) < EPS) break;
  }
  return h;
}
function ibeta(x, a, b) {
  if (x <= 0) return 0; if (x >= 1) return 1;
  var bt = Math.exp(gammaln(a + b) - gammaln(a) - gammaln(b) + a * Math.log(x) + b * Math.log(1 - x));
  if (x < (a + 1) / (a + b + 2)) return bt * betacf(a, b, x) / a;
  return 1 - bt * betacf(b, a, 1 - x) / b;
}
function tcdf(t, df) { var x = df / (df + t * t); var p = 0.5 * ibeta(x, df / 2, 0.5); return t > 0 ? 1 - p : p; }
function tpdf(t, df) { return Math.exp(gammaln((df + 1) / 2) - gammaln(df / 2)) / Math.sqrt(df * Math.PI) * Math.pow(1 + t * t / df, -(df + 1) / 2); }
function tinv(p, df) {                                  // inverse of the left-tail CDF
  if (p <= 0 || p >= 1) throw ERR.NUM;
  var lo = -1e3, hi = 1e3;
  for (var i = 0; i < 200; i++) { var mid = (lo + hi) / 2; if (tcdf(mid, df) < p) lo = mid; else hi = mid; if (hi - lo < 1e-13) break; }
  return (lo + hi) / 2;
}
function erf(x) {                                       // high-precision via series / continued fraction
  var t = Math.abs(x);
  if (t < 2.5) {
    var sumv = t, term = t, n = 0;
    do { n++; term *= -t * t / n; var add = term / (2 * n + 1); sumv += add; } while (Math.abs(add) > 1e-17 * Math.abs(sumv) && n < 200);
    var r = 2 / Math.sqrt(Math.PI) * sumv; return x < 0 ? -r : r;
  }
  var f = 0; for (var k = 60; k >= 1; k--) f = k / 2 / (t + f);
  var rr = 1 - Math.exp(-t * t) / Math.sqrt(Math.PI) / (t + f); return x < 0 ? -rr : rr;
}
function ncdf(z) { return 0.5 * (1 + erf(z / Math.SQRT2)); }
function npdf(z) { return Math.exp(-z * z / 2) / Math.sqrt(2 * Math.PI); }
function ninv(p) {
  if (p <= 0 || p >= 1) throw ERR.NUM;
  var lo = -40, hi = 40;
  for (var i = 0; i < 200; i++) { var mid = (lo + hi) / 2; if (ncdf(mid) < p) lo = mid; else hi = mid; if (hi - lo < 1e-14) break; }
  return (lo + hi) / 2;
}

/* --------------------------------------------------------------- functions */
var FUNCS = {}, ALIASES = { 'STDEV': 'STDEV.S', 'VAR': 'VAR.S', 'PERCENTILE': 'PERCENTILE.INC', 'QUARTILE': 'QUARTILE.INC', 'PEARSON': 'CORREL', 'RANK': 'RANK.EQ', 'TINV': 'T.INV.2T', 'FORECAST': 'FORECAST.LINEAR' };
function def(name, min, max, fn) { FUNCS[name] = { min: min, max: max, fn: function (args, ctx) { try { return fn(args, ctx); } catch (e) { if (isErr(e)) return e; throw e; } } }; }

/* math */
def('SUM', 1, 255, function (a, c) { return sum(collectNums(a, c)); });
def('PRODUCT', 1, 255, function (a, c) { var v = collectNums(a, c); return v.reduce(function (p, x) { return p * x; }, v.length ? 1 : 0); });
def('SUMSQ', 1, 255, function (a, c) { return sum(collectNums(a, c).map(function (x) { return x * x; })); });
def('ABS', 1, 1, function (a, c) { return Math.abs(argNum(a[0], c)); });
def('SQRT', 1, 1, function (a, c) { var x = argNum(a[0], c); if (x < 0) throw ERR.NUM; return Math.sqrt(x); });
def('POWER', 2, 2, function (a, c) { return binScalar('^', argNum(a[0], c), argNum(a[1], c), c); });
def('EXP', 1, 1, function (a, c) { return numRes(Math.exp(argNum(a[0], c))); });
def('LN', 1, 1, function (a, c) { var x = argNum(a[0], c); if (x <= 0) throw ERR.NUM; return Math.log(x); });
def('LOG', 1, 2, function (a, c) { var x = argNum(a[0], c), b = argNum(a[1], c, 10); if (x <= 0 || b <= 0) throw ERR.NUM; if (b === 1) throw ERR.DIV0; return Math.log(x) / Math.log(b); });
def('LOG10', 1, 1, function (a, c) { var x = argNum(a[0], c); if (x <= 0) throw ERR.NUM; return Math.log(x) / Math.LN10; });
def('INT', 1, 1, function (a, c) { return Math.floor(argNum(a[0], c)); });
def('TRUNC', 1, 2, function (a, c) { return roundDir(argNum(a[0], c), argNum(a[1], c, 0), false); });
def('MOD', 2, 2, function (a, c) { var x = argNum(a[0], c), d = argNum(a[1], c); if (d === 0) throw ERR.DIV0; return x - d * Math.floor(x / d); });
def('SIGN', 1, 1, function (a, c) { var x = argNum(a[0], c); return x > 0 ? 1 : x < 0 ? -1 : 0; });
def('PI', 0, 0, function () { return Math.PI; });
def('ROUND', 2, 2, function (a, c) { return roundHalfAway(argNum(a[0], c), argNum(a[1], c)); });
def('ROUNDUP', 2, 2, function (a, c) { return roundDir(argNum(a[0], c), argNum(a[1], c), true); });
def('ROUNDDOWN', 2, 2, function (a, c) { return roundDir(argNum(a[0], c), argNum(a[1], c), false); });
def('SUMPRODUCT', 1, 255, function (a, c) {
  var arrs = a.map(function (n) { return rangeArg(n, c); });
  var R = arrs[0].rows, C = arrs[0].cols;
  arrs.forEach(function (x) { if (x.rows !== R || x.cols !== C) throw ERR.VALUE; });
  var s = 0;
  for (var i = 0; i < R; i++) for (var j = 0; j < C; j++) {
    var p = 1;
    for (var k = 0; k < arrs.length; k++) { var v = arrs[k].vals[i][j]; if (isErr(v)) throw v; p *= (typeof v === 'number') ? v : 0; }
    s += p;
  }
  return s;
});

/* statistics */
def('AVERAGE', 1, 255, function (a, c) { var v = collectNums(a, c); if (!v.length) throw ERR.DIV0; return mean(v); });
def('MIN', 1, 255, function (a, c) { var v = collectNums(a, c); return v.length ? Math.min.apply(null, v) : 0; });
def('MAX', 1, 255, function (a, c) { var v = collectNums(a, c); return v.length ? Math.max.apply(null, v) : 0; });
def('MEDIAN', 1, 255, function (a, c) { var v = sorted(collectNums(a, c)); if (!v.length) throw ERR.NUM; var m = v.length >> 1; return v.length % 2 ? v[m] : (v[m - 1] + v[m]) / 2; });
def('COUNT', 1, 255, function (a, c) {
  var k = 0;
  a.forEach(function (n) {
    if (n.t === 'missing') return;
    var v = ev(n, c);
    if (isRange(v)) { v.flat().forEach(function (x) { if (typeof x === 'number') k++; }); return; }
    v = scalar(v);
    if (typeof v === 'number' || typeof v === 'boolean') k++;
    else if (typeof v === 'string' && textToNumber(v, c.loc) !== null) k++;
  });
  return k;
});
def('COUNTA', 1, 255, function (a, c) {
  var k = 0;
  a.forEach(function (n) {
    if (n.t === 'missing') { k++; return; }
    var v = ev(n, c);
    if (isRange(v)) { v.flat().forEach(function (x) { if (x !== null && x !== undefined) k++; }); return; }
    k++;
  });
  return k;
});
def('COUNTBLANK', 1, 1, function (a, c) { return flatArg(a[0], c).filter(function (x) { return x === null || x === undefined || x === ''; }).length; });
function sampleNums(a, c, min) { var v = collectNums(a, c); if (v.length < min) throw ERR.DIV0; return v; }
def('STDEV.S', 1, 255, function (a, c) { var v = sampleNums(a, c, 2); return Math.sqrt(devsq(v) / (v.length - 1)); });
def('STDEV.P', 1, 255, function (a, c) { var v = sampleNums(a, c, 1); return Math.sqrt(devsq(v) / v.length); });
def('VAR.S', 1, 255, function (a, c) { var v = sampleNums(a, c, 2); return devsq(v) / (v.length - 1); });
def('VAR.P', 1, 255, function (a, c) { var v = sampleNums(a, c, 1); return devsq(v) / v.length; });
def('DEVSQ', 1, 255, function (a, c) { return devsq(collectNums(a, c)); });
def('GEOMEAN', 1, 255, function (a, c) { var v = collectNums(a, c); if (!v.length || v.some(function (x) { return x <= 0; })) throw ERR.NUM; return Math.exp(mean(v.map(Math.log))); });
def('SKEW', 1, 255, function (a, c) {
  var v = collectNums(a, c), n = v.length; if (n < 3) throw ERR.DIV0;
  var m = mean(v), s = Math.sqrt(devsq(v) / (n - 1)); if (s === 0) throw ERR.DIV0;
  var t = 0; v.forEach(function (x) { t += Math.pow((x - m) / s, 3); });
  return n / ((n - 1) * (n - 2)) * t;
});
def('KURT', 1, 255, function (a, c) {
  var v = collectNums(a, c), n = v.length; if (n < 4) throw ERR.DIV0;
  var m = mean(v), s = Math.sqrt(devsq(v) / (n - 1)); if (s === 0) throw ERR.DIV0;
  var t = 0; v.forEach(function (x) { t += Math.pow((x - m) / s, 4); });
  return n * (n + 1) / ((n - 1) * (n - 2) * (n - 3)) * t - 3 * (n - 1) * (n - 1) / ((n - 2) * (n - 3));
});
function pairs(a, c) {
  var x = flatArg(a[0], c), y = flatArg(a[1], c);
  if (x.length !== y.length) throw ERR.NA;
  var X = [], Y = [];
  for (var i = 0; i < x.length; i++) {
    if (isErr(x[i])) throw x[i]; if (isErr(y[i])) throw y[i];
    if (typeof x[i] === 'number' && typeof y[i] === 'number') { X.push(x[i]); Y.push(y[i]); }
  }
  return { X: X, Y: Y };
}
function covp(X, Y) { var mx = mean(X), my = mean(Y), s = 0; for (var i = 0; i < X.length; i++) s += (X[i] - mx) * (Y[i] - my); return s; }
def('CORREL', 2, 2, function (a, c) { var p = pairs(a, c); if (p.X.length < 2) throw ERR.DIV0; var d = Math.sqrt(devsq(p.X) * devsq(p.Y)); if (d === 0) throw ERR.DIV0; return covp(p.X, p.Y) / d; });
def('RSQ', 2, 2, function (a, c) { var r = FUNCS.CORREL.fn(a, c); if (isErr(r)) return r; return r * r; });
def('SLOPE', 2, 2, function (a, c) { var p = pairs(a, c); var d = devsq(p.Y); if (p.X.length < 2 || d === 0) throw ERR.DIV0; return covp(p.Y, p.X) / d; });   // SLOPE(known_y; known_x)
def('INTERCEPT', 2, 2, function (a, c) { var p = pairs(a, c); var d = devsq(p.Y); if (p.X.length < 2 || d === 0) throw ERR.DIV0; return mean(p.X) - covp(p.Y, p.X) / d * mean(p.Y); });
def('FORECAST.LINEAR', 3, 3, function (a, c) { var x = argNum(a[0], c), p = pairs([a[1], a[2]], c); var d = devsq(p.Y); if (p.X.length < 2 || d === 0) throw ERR.DIV0; var b = covp(p.Y, p.X) / d; return mean(p.X) - b * mean(p.Y) + b * x; });   // FORECAST.LINEAR(x; known_y; known_x)
def('COVARIANCE.S', 2, 2, function (a, c) { var p = pairs(a, c); if (p.X.length < 2) throw ERR.DIV0; return covp(p.X, p.Y) / (p.X.length - 1); });
def('COVARIANCE.P', 2, 2, function (a, c) { var p = pairs(a, c); if (!p.X.length) throw ERR.DIV0; return covp(p.X, p.Y) / p.X.length; });
def('LARGE', 2, 2, function (a, c) { var v = sorted(collectNums([a[0]], c)), k = Math.ceil(argNum(a[1], c)); if (k < 1 || k > v.length) throw ERR.NUM; return v[v.length - k]; });
def('SMALL', 2, 2, function (a, c) { var v = sorted(collectNums([a[0]], c)), k = Math.ceil(argNum(a[1], c)); if (k < 1 || k > v.length) throw ERR.NUM; return v[k - 1]; });
function percInc(v, p) { if (!v.length || p < 0 || p > 1) throw ERR.NUM; var h = (v.length - 1) * p, lo = Math.floor(h); return lo + 1 < v.length ? v[lo] + (h - lo) * (v[lo + 1] - v[lo]) : v[lo]; }
def('PERCENTILE.INC', 2, 2, function (a, c) { return percInc(sorted(collectNums([a[0]], c)), argNum(a[1], c)); });
def('QUARTILE.INC', 2, 2, function (a, c) { var q = Math.trunc(argNum(a[1], c)); if (q < 0 || q > 4) throw ERR.NUM; return percInc(sorted(collectNums([a[0]], c)), q / 4); });
def('RANK.EQ', 2, 3, function (a, c) {
  var x = argNum(a[0], c), v = collectNums([a[1]], c), asc = argNum(a[2], c, 0) !== 0;
  if (v.indexOf(x) < 0) throw ERR.NA;
  return 1 + v.filter(function (y) { return asc ? y < x : y > x; }).length;
});
def('T.DIST', 3, 3, function (a, c) { var x = argNum(a[0], c), df = Math.trunc(argNum(a[1], c)), cum = argBool(a[2], c, false); if (df < 1) throw ERR.NUM; return cum ? tcdf(x, df) : tpdf(x, df); });
def('T.DIST.2T', 2, 2, function (a, c) { var x = argNum(a[0], c), df = Math.trunc(argNum(a[1], c)); if (x < 0 || df < 1) throw ERR.NUM; return 2 * (1 - tcdf(x, df)); });
def('T.DIST.RT', 2, 2, function (a, c) { var x = argNum(a[0], c), df = Math.trunc(argNum(a[1], c)); if (df < 1) throw ERR.NUM; return 1 - tcdf(x, df); });
def('T.INV', 2, 2, function (a, c) { var p = argNum(a[0], c), df = Math.trunc(argNum(a[1], c)); if (df < 1) throw ERR.NUM; return tinv(p, df); });
def('T.INV.2T', 2, 2, function (a, c) { var p = argNum(a[0], c), df = Math.trunc(argNum(a[1], c)); if (p <= 0 || p > 1 || df < 1) throw ERR.NUM; return tinv(1 - p / 2, df); });
def('NORM.S.DIST', 2, 2, function (a, c) { var z = argNum(a[0], c); return argBool(a[1], c, false) ? ncdf(z) : npdf(z); });
def('NORM.S.INV', 1, 1, function (a, c) { return ninv(argNum(a[0], c)); });
def('NORM.DIST', 4, 4, function (a, c) { var x = argNum(a[0], c), m = argNum(a[1], c), s = argNum(a[2], c); if (s <= 0) throw ERR.NUM; var z = (x - m) / s; return argBool(a[3], c, false) ? ncdf(z) : npdf(z) / s; });
def('NORM.INV', 3, 3, function (a, c) { var p = argNum(a[0], c), m = argNum(a[1], c), s = argNum(a[2], c); if (s <= 0) throw ERR.NUM; return m + s * ninv(p); });

/* conditional aggregation */
def('COUNTIF', 2, 2, function (a, c) { var rg = flatArg(a[0], c), f = makeCriterion(argVal(a[1], c), c); return rg.filter(function (v) { return f(v); }).length; });
def('SUMIF', 2, 3, function (a, c) {
  var rg = rangeArg(a[0], c), f = makeCriterion(argVal(a[1], c), c);
  var sr = (a[2] && a[2].t !== 'missing') ? rangeArg(a[2], c) : rg;
  var s = 0;
  for (var i = 0; i < rg.rows; i++) for (var j = 0; j < rg.cols; j++) {
    if (!f(rg.vals[i][j])) continue;
    var v = (sr.vals[i] || [])[j]; if (isErr(v)) throw v;
    if (typeof v === 'number') s += v;
  }
  return s;
});
def('AVERAGEIF', 2, 3, function (a, c) {
  var rg = rangeArg(a[0], c), f = makeCriterion(argVal(a[1], c), c);
  var sr = (a[2] && a[2].t !== 'missing') ? rangeArg(a[2], c) : rg, s = 0, k = 0;
  for (var i = 0; i < rg.rows; i++) for (var j = 0; j < rg.cols; j++) {
    if (!f(rg.vals[i][j])) continue;
    var v = (sr.vals[i] || [])[j]; if (isErr(v)) throw v;
    if (typeof v === 'number') { s += v; k++; }
  }
  if (!k) throw ERR.DIV0; return s / k;
});
function multiCrit(a, c, start) {
  var conds = [];
  for (var i = start; i < a.length; i += 2) conds.push({ rg: rangeArg(a[i], c), f: makeCriterion(argVal(a[i + 1], c), c) });
  return conds;
}
def('COUNTIFS', 2, 254, function (a, c) {
  if (a.length % 2) throw ERR.VALUE;
  var conds = multiCrit(a, c, 0), R = conds[0].rg.rows, C = conds[0].rg.cols, k = 0;
  for (var i = 0; i < R; i++) for (var j = 0; j < C; j++) if (conds.every(function (q) { return q.f((q.rg.vals[i] || [])[j]); })) k++;
  return k;
});
def('SUMIFS', 3, 255, function (a, c) {
  if (a.length % 2 === 0) throw ERR.VALUE;
  var sr = rangeArg(a[0], c), conds = multiCrit(a, c, 1), s = 0;
  for (var i = 0; i < sr.rows; i++) for (var j = 0; j < sr.cols; j++)
    if (conds.every(function (q) { return q.f((q.rg.vals[i] || [])[j]); })) { var v = sr.vals[i][j]; if (isErr(v)) throw v; if (typeof v === 'number') s += v; }
  return s;
});

/* logical */
def('IF', 2, 3, function (a, c) {
  var t = toBool(ev(a[0], c), c); if (isErr(t)) return t;
  if (t) return a[1].t !== 'missing' ? ev(a[1], c) : 0;
  if (a.length < 3) return false;
  return a[2].t === 'missing' ? 0 : ev(a[2], c);
});
function logicalVals(a, c) {
  var out = [];
  a.forEach(function (n) {
    var v = ev(n, c);
    if (isRange(v)) {
      v.flat().forEach(function (x) { if (isErr(x)) throw x; if (typeof x === 'boolean') out.push(x); else if (typeof x === 'number') out.push(x !== 0); });
      return;
    }
    var b = toBool(v, c); if (isErr(b)) throw b; out.push(b);
  });
  if (!out.length) throw ERR.VALUE;
  return out;
}
def('AND', 1, 255, function (a, c) { return logicalVals(a, c).every(function (x) { return x; }); });
def('OR', 1, 255, function (a, c) { return logicalVals(a, c).some(function (x) { return x; }); });
def('NOT', 1, 1, function (a, c) { return !chk(toBool(ev(a[0], c), c)); });
def('TRUE', 0, 0, function () { return true; });
def('FALSE', 0, 0, function () { return false; });
def('IFERROR', 2, 2, function (a, c) { var v = ev(a[0], c); var s = scalar(v); if (isErr(s)) return a[1].t === 'missing' ? 0 : ev(a[1], c); return v; });
def('IFNA', 2, 2, function (a, c) { var v = ev(a[0], c); if (scalar(v) === ERR.NA) return a[1].t === 'missing' ? 0 : ev(a[1], c); return v; });
def('ISNUMBER', 1, 1, function (a, c) { return typeof scalar(ev(a[0], c)) === 'number'; });
def('ISTEXT', 1, 1, function (a, c) { return typeof scalar(ev(a[0], c)) === 'string'; });
def('ISBLANK', 1, 1, function (a, c) { var v = scalar(ev(a[0], c)); return v === null || v === undefined; });
def('ISERROR', 1, 1, function (a, c) { return isErr(scalar(ev(a[0], c))); });
def('NA', 0, 0, function () { return ERR.NA; });

/* lookup */
function lookupPos(v, list, type) {                    // MATCH semantics; returns 0-based index or -1
  if (type === 0) {
    var f = (typeof v === 'string') ? (function () { var re = wildcardRe(v); return function (x) { return typeof x === 'string' && re.test(x); }; })()
      : function (x) { return x !== null && x !== undefined && typeof x === typeof v && compare(x, v) === 0; };
    for (var i = 0; i < list.length; i++) if (f(list[i])) return i;
    return -1;
  }
  var best = -1;
  for (var j = 0; j < list.length; j++) {
    var x = list[j];
    if (x === null || x === undefined || typeof x !== typeof v) continue;
    var cmp = compare(x, v);
    if (type > 0) { if (cmp <= 0) best = j; else break; }
    else { if (cmp >= 0) best = j; else break; }
  }
  return best;
}
def('MATCH', 2, 3, function (a, c) {
  var v = chk(scalar(ev(a[0], c))), list = flatArg(a[1], c), t = argNum(a[2], c, 1);
  t = t > 0 ? 1 : t < 0 ? -1 : 0;
  var k = lookupPos(v, list, t); if (k < 0) throw ERR.NA; return k + 1;
});
def('VLOOKUP', 3, 4, function (a, c) {
  var v = chk(scalar(ev(a[0], c))), tb = rangeArg(a[1], c), col = Math.trunc(argNum(a[2], c));
  var approx = (a[3] && a[3].t !== 'missing') ? chk(toBool(ev(a[3], c), c)) : true;
  if (col < 1) throw ERR.VALUE; if (col > tb.cols) throw ERR.REF;
  var first = tb.vals.map(function (r) { return r[0]; });
  var k = lookupPos(v, first, approx ? 1 : 0); if (k < 0) throw ERR.NA;
  return tb.vals[k][col - 1];
});
def('HLOOKUP', 3, 4, function (a, c) {
  var v = chk(scalar(ev(a[0], c))), tb = rangeArg(a[1], c), row = Math.trunc(argNum(a[2], c));
  var approx = (a[3] && a[3].t !== 'missing') ? chk(toBool(ev(a[3], c), c)) : true;
  if (row < 1) throw ERR.VALUE; if (row > tb.rows) throw ERR.REF;
  var k = lookupPos(v, tb.vals[0], approx ? 1 : 0); if (k < 0) throw ERR.NA;
  return tb.vals[row - 1][k];
});
def('INDEX', 2, 3, function (a, c) {
  var tb = rangeArg(a[0], c), r = Math.trunc(argNum(a[1], c, 0)), col = Math.trunc(argNum(a[2], c, 0));
  if (r < 0 || col < 0) throw ERR.VALUE;
  if (tb.rows === 1 && a.length < 3) { col = r; r = 1; }
  if (tb.cols === 1 && col === 0) col = 1;
  if (r === 0 || col === 0) throw ERR.VALUE;
  if (r > tb.rows || col > tb.cols) throw ERR.REF;
  return tb.vals[r - 1][col - 1];
});
def('CHOOSE', 2, 255, function (a, c) { var k = Math.trunc(argNum(a[0], c)); if (k < 1 || k >= a.length) throw ERR.VALUE; return ev(a[k], c); });

/* text */
def('CONCATENATE', 1, 255, function (a, c) { return a.map(function (n) { return chk(toText(ev(n, c), c)); }).join(''); });
def('LEN', 1, 1, function (a, c) { return chk(toText(ev(a[0], c), c)).length; });

/* date (serial numbers of the 1900 system) */
def('DATE', 3, 3, function (a, c) {
  var y = Math.trunc(argNum(a[0], c)), m = Math.trunc(argNum(a[1], c)), d = Math.trunc(argNum(a[2], c));
  if (y < 0 || y > 9999) throw ERR.NUM;
  var s = ymdToSerial(y, m, d);
  if (s < 0 || s > MAXSERIAL) throw ERR.NUM;
  return s;
});
function datePart(k) { return function (a, c) { var s = argNum(a[0], c); if (s < 0 || s > MAXSERIAL) throw ERR.NUM; return serialToYMD(s)[k]; }; }
def('YEAR', 1, 1, datePart('y'));
def('MONTH', 1, 1, datePart('m'));
def('DAY', 1, 1, datePart('d'));

/* financial */
function finType(n, c) { return argNum(n, c, 0) !== 0 ? 1 : 0; }
def('FV', 3, 5, function (a, c) { return numRes(fvCalc(argNum(a[0], c), argNum(a[1], c), argNum(a[2], c), argNum(a[3], c, 0), finType(a[4], c))); });
def('PV', 3, 5, function (a, c) { return numRes(pvCalc(argNum(a[0], c), argNum(a[1], c), argNum(a[2], c), argNum(a[3], c, 0), finType(a[4], c))); });
def('PMT', 3, 5, function (a, c) { return numRes(pmtCalc(argNum(a[0], c), argNum(a[1], c), argNum(a[2], c), argNum(a[3], c, 0), finType(a[4], c))); });
def('NPER', 3, 5, function (a, c) { return numRes(nperCalc(argNum(a[0], c), argNum(a[1], c), argNum(a[2], c), argNum(a[3], c, 0), finType(a[4], c))); });
def('RATE', 3, 6, function (a, c) { return rateCalc(argNum(a[0], c), argNum(a[1], c), argNum(a[2], c), argNum(a[3], c, 0), finType(a[4], c), argNum(a[5], c, 0.1)); });
def('IPMT', 4, 6, function (a, c) {
  var r = argNum(a[0], c), per = argNum(a[1], c), n = argNum(a[2], c), pv = argNum(a[3], c), fv = argNum(a[4], c, 0), type = finType(a[5], c);
  if (per < 1 || per > n) throw ERR.NUM;
  var pmt = pmtCalc(r, n, pv, fv, type);
  var ip;
  if (type === 0) ip = fvCalc(r, per - 1, pmt, pv, 0) * r;
  else ip = per === 1 ? 0 : (fvCalc(r, per - 2, pmt, pv, 1) - pmt) * r;
  return numRes(ip);
});
def('PPMT', 4, 6, function (a, c) {
  var r = argNum(a[0], c), per = argNum(a[1], c), n = argNum(a[2], c), pv = argNum(a[3], c), fv = argNum(a[4], c, 0), type = finType(a[5], c);
  var pmt = pmtCalc(r, n, pv, fv, type);
  var ip = FUNCS.IPMT.fn(a, c); if (isErr(ip)) return ip;
  return numRes(pmt - ip);
});
def('NPV', 2, 255, function (a, c) { var r = argNum(a[0], c); if (r === -1) throw ERR.DIV0; return numRes(npvCalc(r, collectNums(a.slice(1), c, { skipBadText: true }))); });
def('IRR', 1, 2, function (a, c) { var v = collectNums([a[0]], c); return irrCalc(v, argNum(a[1], c, 0.1)); });
def('EFFECT', 2, 2, function (a, c) { var r = argNum(a[0], c), n = Math.trunc(argNum(a[1], c)); if (r <= 0 || n < 1) throw ERR.NUM; return numRes(Math.pow(1 + r / n, n) - 1); });
def('NOMINAL', 2, 2, function (a, c) { var r = argNum(a[0], c), n = Math.trunc(argNum(a[1], c)); if (r <= 0 || n < 1) throw ERR.NUM; return numRes(n * (Math.pow(1 + r, 1 / n) - 1)); });
def('SLN', 3, 3, function (a, c) { var cost = argNum(a[0], c), salv = argNum(a[1], c), life = argNum(a[2], c); if (life === 0) throw ERR.DIV0; return (cost - salv) / life; });
def('SYD', 4, 4, function (a, c) { var cost = argNum(a[0], c), salv = argNum(a[1], c), life = argNum(a[2], c), per = argNum(a[3], c); if (life <= 0 || per <= 0 || per > life) throw ERR.NUM; return (cost - salv) * (life - per + 1) * 2 / (life * (life + 1)); });


/* ------------------------------------------------------------------ sheet */
/* A sheet holds raw inputs (what the user typed) and computes values in dependency order. */
function Sheet(opts) {
  opts = opts || {};
  this.loc = opts.loc || 'sk';
  this.name = opts.name || '';
  this.rows = opts.rows || 30; this.cols = opts.cols || 10;
  this.cells = {};          // "r,c" -> { input, kind: 'formula'|'value'|'blank', ast, lit, value, fmt, error }
  this.ext = {};            // other sheets this one may reference: lower-case name -> Sheet (already calculated)
  this.circular = [];
}
Sheet.prototype.key = function (r, c) { return r + ',' + c; };
Sheet.prototype.cell = function (r, c) { return this.cells[this.key(r, c)] || null; };
Sheet.prototype.link = function (other) { this.ext[String(other.name).toLowerCase()] = other; return this; };
Sheet.prototype.setFormat = function (r, c, fmt) { var k = this.key(r, c); if (!this.cells[k]) this.cells[k] = { input: '', kind: 'blank' }; this.cells[k].fmt = fmt; };
Sheet.prototype.setValue = function (r, c, v, fmt) {   // programmatic literal (numbers, text, booleans)
  var k = this.key(r, c), old = this.cells[k] || {};
  var f = fmt !== undefined ? fmt : old.fmt, pf = parseFormat(f);
  var input = (typeof v === 'number') ? (isDateFmt(f) && v >= 0 && v <= MAXSERIAL ? fmtDate(v, this.loc === 'en' ? 'm/d/yyyy' : 'd. m. yyyy')     // formula bar shows a date as Excel does
    : pf.pct ? fmtGeneral(parseFloat((v * 100).toPrecision(12)), this.loc) + '%' : fmtGeneral(v, this.loc))
    : (typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v));
  this.cells[k] = { input: input, kind: v === null || v === '' ? 'blank' : 'value', lit: v, fmt: f, locked: old.locked, role: old.role };
};
/* Sets what a user typed. Returns null, or a SyntaxErr when the formula cannot be read (the cell is then unchanged). */
Sheet.prototype.setInput = function (r, c, text) {
  var k = this.key(r, c), old = this.cells[k] || {};
  text = text === undefined || text === null ? '' : String(text);
  var cell = { input: text, fmt: old.fmt, locked: old.locked, role: old.role };
  if (text === '') cell.kind = 'blank';
  else if (text[0] === '=' && text.length > 1) {
    try { cell.ast = parse(text.slice(1), this.loc); } catch (e) { if (e && e.syntax) return e; throw e; }
    cell.kind = 'formula';
  } else if (/^[+-][A-Za-z$(]/.test(text)) {                      // Excel turns +A1 / -A1 into a formula
    var body = text[0] === '+' ? text.slice(1) : text;
    try { cell.ast = parse(body, this.loc); cell.input = '=' + body; cell.kind = 'formula'; } catch (e) { if (e && e.syntax) return e; throw e; }
  } else {
    cell.kind = 'value';
    var n = textToNumber(text, this.loc), u = text.trim().toUpperCase();
    if (n !== null) {
      cell.lit = n;
      if (/%\s*$/.test(text) && !cell.fmt) cell.fmt = /[.,]\d/.test(text) ? '0.00%' : '0%';
    } else if (u === 'TRUE' || u === 'PRAVDA') cell.lit = true;
    else if (u === 'FALSE' || u === 'NEPRAVDA') cell.lit = false;
    else if (ERR_BY_CODE[u]) cell.lit = ERR_BY_CODE[u];
    else cell.lit = text[0] === "'" ? text.slice(1) : text;
  }
  this.cells[k] = cell;
  return null;
};
Sheet.prototype.input = function (r, c) { var x = this.cell(r, c); return x ? x.input : ''; };
Sheet.prototype.recalc = function () {
  var self = this, state = {}, circ = {};
  this.circular = [];
  var ctx = { loc: this.loc, get: get, has: has };
  function own(sheet) { return !sheet || (self.name && sameSheet(sheet, self.name)); }
  function has(sheet) { return own(sheet) || !!self.ext[String(sheet).toLowerCase()]; }
  function get(r, c, sheet) {
    if (!own(sheet)) { var o = self.ext[String(sheet).toLowerCase()]; return o ? o.value(r, c) : ERR.REF; }
    var k = self.key(r, c), cell = self.cells[k];
    if (!cell || cell.kind === 'blank') return null;
    if (cell.kind === 'value') return cell.lit;
    if (state[k] === 2) return cell.value;
    if (state[k] === 1) { circ[k] = true; return 0; }
    state[k] = 1;
    var v = evaluate(cell.ast, ctx);
    if (isRange(v)) v = (v.rows === 1 && v.cols === 1) ? v.vals[0][0] : ERR.VALUE;
    if (v === null || v === undefined) v = 0;
    if (typeof v === 'number' && !isFinite(v)) v = ERR.NUM;
    state[k] = 2;
    if (circ[k]) v = 0;
    cell.value = v;
    return v;
  }
  Object.keys(this.cells).forEach(function (k) { var p = k.split(','); get(+p[0], +p[1]); });
  this.circular = Object.keys(circ).map(function (k) { var p = k.split(','); return addr(+p[0], +p[1]); });
  return this;
};
Sheet.prototype.value = function (r, c) {
  var cell = this.cell(r, c);
  if (!cell || cell.kind === 'blank') return null;
  return cell.kind === 'value' ? cell.lit : cell.value;
};
Sheet.prototype.text = function (r, c) { var cell = this.cell(r, c); return display(this.value(r, c), cell && cell.fmt, this.loc); };
Sheet.prototype.clone = function () {
  var s = new Sheet({ loc: this.loc, rows: this.rows, cols: this.cols, name: this.name }), self = this;
  Object.keys(this.cells).forEach(function (k) { var c = self.cells[k]; s.cells[k] = { input: c.input, kind: c.kind, ast: c.ast, lit: c.lit, fmt: c.fmt, locked: c.locked, role: c.role, value: c.value }; });
  Object.keys(this.ext).forEach(function (k) { s.ext[k] = self.ext[k]; });
  return s;
};

/* 2.5.0 — the value a formula would have in cell (r, c) of this calculated sheet, the other cells unchanged. Used by the
   check to try many variants of one cell without recalculating the whole sheet. Returns undefined when the formula cannot
   be read or refers to (r, c) itself (the caller then falls back to a full rebuild). */
Sheet.prototype.evalAt = function (r, c, text) {
  var self = this, ast, self_ref = false;
  text = String(text || '');
  if (text[0] !== '=' || text.length < 2) return undefined;
  try { ast = parse(text.slice(1), this.loc); } catch (e) { if (e && e.syntax) return undefined; throw e; }
  function own(sheet) { return !sheet || (self.name && sameSheet(sheet, self.name)); }
  var ctx = { loc: this.loc,
    has: function (sheet) { return own(sheet) || !!self.ext[String(sheet).toLowerCase()]; },
    get: function (rr, cc, sheet) {
      if (!own(sheet)) { var o = self.ext[String(sheet).toLowerCase()]; return o ? o.value(rr, cc) : ERR.REF; }
      if (rr === r && cc === c) { self_ref = true; return 0; }
      return self.value(rr, cc);
    } };
  var v = evaluate(ast, ctx);
  if (self_ref) return undefined;
  if (isRange(v)) v = (v.rows === 1 && v.cols === 1) ? v.vals[0][0] : ERR.VALUE;
  if (v === null || v === undefined) v = 0;
  if (typeof v === 'number' && !isFinite(v)) v = ERR.NUM;
  return v;
};
/* evaluate a piece of formula text (an argument of the Function Arguments dialog) on the calculated sheet; a reference
   stays a range (the dialog shows its values). Returns {v} or {error} when the text cannot be read. 2.3.0 */
Sheet.prototype.evalText = function (text) {
  var self = this, ast;
  try { ast = parse(String(text), this.loc); } catch (e) { if (e && e.syntax) return { error: e }; throw e; }
  function own(sheet) { return !sheet || (self.name && sameSheet(sheet, self.name)); }
  var ctx = { loc: this.loc,
    has: function (sheet) { return own(sheet) || !!self.ext[String(sheet).toLowerCase()]; },
    get: function (r, c, sheet) { if (!own(sheet)) { var o = self.ext[String(sheet).toLowerCase()]; return o ? o.value(r, c) : ERR.REF; } return self.value(r, c); } };
  var v = evaluate(ast, ctx);
  if (typeof v === 'number' && !isFinite(v)) v = ERR.NUM;
  return { v: v };
};

/* ----------------------------------------------- formula text transforms */
function refText(ca, c, ra, r) { return (ca ? '$' : '') + colName(c) + (ra ? '$' : '') + r; }
/* Shift relative references by (dr, dc) as Excel does when a formula is copied. */
function shiftFormula(text, dr, dc, loc) {
  if (!text || text[0] !== '=') return text;
  var toks = tokenize(text.slice(1), loc), out = '';
  for (var i = 0; i < toks.length; i++) {
    var t = toks[i];
    if (t.t !== 'ref') { out += t.s; continue; }
    var isRangeStart = toks[i + 1] && toks[i + 1].t === 'op' && toks[i + 1].v === ':' && toks[i + 2] && toks[i + 2].t === 'ref';
    if (isRangeStart) {
      var a = shiftRef(t, dr, dc), b = shiftRef(toks[i + 2], dr, dc);
      out += (a && b) ? (t.pre || '') + a + ':' + (toks[i + 2].pre || '') + b : '#REF!';
      i += 2; continue;
    }
    var s = shiftRef(t, dr, dc);
    out += s ? (t.pre || '') + s : '#REF!';
  }
  return '=' + out;
}
function shiftRef(t, dr, dc) {
  var r = t.ra ? t.r : t.r + dr, c = t.ca ? t.c : t.c + dc;
  if (r < 1 || c < 1 || r > MAXR || c > MAXC) return null;
  return refText(t.ca, c, t.ra, r);
}
/* Convert between notations (sk ↔ en): separators and decimal marks; text in quotes is kept. */
function convertNotation(text, from, to) {
  if (!text || text[0] !== '=' || from === to) return text;
  var toks = tokenize(text.slice(1), from), out = '';
  toks.forEach(function (t) {
    if (t.t === 'sep') out += to === 'en' ? ',' : ';';
    else if (t.t === 'num') out += to === 'en' ? t.s.replace(',', '.') : t.s.replace('.', ',');
    else out += t.s;
  });
  return '=' + out;
}
/* F4: cycle the reference at (or just before) the caret: A1 → $A$1 → A$1 → $A1 → A1 */
function cycleRef(text, caret, loc) {
  if (!text || text[0] !== '=') return null;
  var toks;
  try { toks = tokenize(text.slice(1), loc); } catch (e) { return null; }
  var pos = caret - 1, hit = null;
  for (var i = 0; i < toks.length; i++) {
    var t = toks[i];
    if (t.t !== 'ref') continue;
    if (pos >= t.p && pos <= t.p + t.s.length) { hit = t; break; }
  }
  if (!hit) return null;
  var st = hit.ca && hit.ra ? 1 : (!hit.ca && hit.ra ? 2 : (hit.ca && !hit.ra ? 3 : 0));
  var nx = (st + 1) % 4;
  var ca = nx === 1 || nx === 3, ra = nx === 1 || nx === 2;
  var s = (hit.pre || '') + refText(ca, hit.c, ra, hit.r);           // the sheet name stays
  var start = hit.p + 1;
  return { text: text.slice(0, start) + s + text.slice(start + hit.s.length), caret: start + s.length };
}
function refTokens(text, loc) {
  if (!text || text[0] !== '=') return [];
  try { return tokenize(text.slice(1), loc).filter(function (t) { return t.t === 'ref'; }); } catch (e) { return []; }
}
function normFormula(text) { return String(text || '').replace(/\s+/g, '').toUpperCase(); }

/* 2.6.0 — what Excel does to an entry when it is confirmed: function names, cell addresses and TRUE/FALSE in capitals,
   missing closing parentheses added at the end (=sum(a1:a3 → =SUM(A1:A3)). Text in quotes and sheet names stay as typed.
   A formula that cannot be read is returned unchanged (setInput reports the error). */
function normalizeInput(text, loc) {
  if (!text || text[0] !== '=' || text.length < 2) return text;
  var toks;
  try { toks = tokenize(text.slice(1), loc); } catch (e) { return text; }
  var out = '', depth = 0;
  toks.forEach(function (t) {
    if (t.t === 'func') { var u = t.v; out += (FUNCS[u] || ALIASES[u]) ? u : t.s; }
    else if (t.t === 'ref') out += (t.pre || '') + refText(t.ca, t.c, t.ra, t.r);
    else if (t.t === 'bool') out += t.s.toUpperCase();
    else out += t.s;
    if (t.t === 'lp') depth++; else if (t.t === 'rp') depth = Math.max(0, depth - 1);
  });
  while (depth-- > 0) out += ')';
  return '=' + out;
}
/* Cut and paste (2.6.0): every reference to a cell inside the moved block r1..r2 × c1..c2 (on this sheet) follows the block
   by (dr, dc) — in the moved formulas and in every other formula, as in Excel. A range moves only when it lies inside the block. */
function moveRefs(text, blk, dr, dc, loc) {
  if (!text || text[0] !== '=') return text;
  var toks;
  try { toks = tokenize(text.slice(1), loc); } catch (e) { return text; }
  var inside = function (t) { return !t.sheet && t.r >= blk.r1 && t.r <= blk.r2 && t.c >= blk.c1 && t.c <= blk.c2; };
  var mv = function (t) { return (t.pre || '') + refText(t.ca, t.c + dc, t.ra, t.r + dr); };
  var out = '';
  for (var i = 0; i < toks.length; i++) {
    var t = toks[i];
    if (t.t !== 'ref') { out += t.s; continue; }
    var u = toks[i + 1] && toks[i + 1].t === 'op' && toks[i + 1].v === ':' && toks[i + 2] && toks[i + 2].t === 'ref' ? toks[i + 2] : null;
    if (u) {
      if (inside(t) && inside(u)) out += mv(t) + ':' + mv(u); else out += t.s + ':' + u.s;
      i += 2; continue;
    }
    out += inside(t) ? mv(t) : t.s;
  }
  return '=' + out;
}
/* Texts written for people (hints, explanations) quote formulas in semicolon notation: FV(C10;C11;;-C9), ROUND(x;2).
   In the English notation every call of a known function gets "," between its arguments and a decimal point. */
function locText(text, loc) {
  text = String(text === undefined || text === null ? '' : text);
  if (loc !== 'en' || text.indexOf(';') < 0 && !/\d,\d/.test(text)) return text;
  var out = '', i = 0, re = /([A-Z][A-Z0-9.]*)\s?\(/g, m;
  while ((m = re.exec(text))) {
    var name = m[1];
    if (!(FUNCS[name] || ALIASES[name])) continue;
    var open = m.index + m[0].length - 1, depth = 0, j = open, q = false;
    for (; j < text.length; j++) {
      var ch = text[j];
      if (ch === '"') q = !q;
      if (q) continue;
      if (ch === '(') depth++;
      else if (ch === ')') { depth--; if (depth === 0) break; }
    }
    if (j >= text.length) continue;                     // not closed: leave it
    var body = text.slice(open, j + 1), conv = '', qq = false;
    for (var k = 0; k < body.length; k++) {
      var c = body[k];
      if (c === '"') qq = !qq;
      if (!qq && c === ';') conv += ',';
      else if (!qq && c === ',' && /\d/.test(body[k - 1] || '') && /\d/.test(body[k + 1] || '')) conv += '.';
      else conv += c;
    }
    out += text.slice(i, open) + conv; i = j + 1; re.lastIndex = j + 1;
  }
  return out + text.slice(i);
}

/* ------------------------------------------------------------- exercises */
/* Exercise JSON (one per exercise; README.md "Exercise data", examples in build/build_demo.js):
 * { id, title, locale, range:"B72:E83", cells:{addr: "label" | {v, fmt}}, answers:{addr:{model, alt[], fmt, require[], label, explain, hints[]}},
 *   vary:{addr:{min,max,step}}, stored:{addr:value}, source:{file, sheet, cells}, solutionBy:"workbook"|"own",
 *   variants:3, goalSeek:true (shows the Goal Seek tool), free:true (a practice sheet without answers) }
 * alt (since 1.1.0): other formulas whose results are also accepted, e.g. when a textbook may round before or after a step.
 * The user's value must match the model, or one alternative, on the original inputs and on every variation.
 * Since 2.0.0 — the task's block laid out as in the workbook:
 *   cols:{B:21, C:7} column widths in em; styles:{addr: "t"|"h"|"h2"|"l"|"i"} (title, heading row, result heading, label, note);
 *   merge:["B5:F5"] merged cells (one row each); a date is a given number (Excel serial) with a date format "d\". \"m\". \"yyyy";
 *   a text answer {type:"text", model:"=\"no\"" or =IF(…,"yes","no"), accept:["no"]} (case, accents and spaces ignored);
 *   sheet:"Tasks 10 and 11" the task's own sheet; sheets:[{name, range, cells, results, cols, styles, merge}] other sheets of the
 *   workbook the formulas read ('Task 9'!C22), shown as read-only tabs; results = that sheet's yellow cells filled in ({v, fmt}).
 * Since 2.0.3 — groups:[{range:"B47:AA52", label, explain}]: answer cells filled by one formula copied over a block; every cell of
 *   the range must be an answer; Check and Solution report each group as one item (the formula of its first cell). */
var STYLE_KEYS = { t: 1, h: 1, h2: 1, l: 1, i: 1 };
function sheetName(ex) { return ex.sheet || (ex.source && ex.source.sheet) || ''; }
function normWord(v) {
  return String(v === null || v === undefined ? '' : v).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim();
}
/* the other sheets of an exercise as calculated Sheets (read-only: labels and given numbers) */
function buildOtherSheets(ex) {
  return (ex.sheets || []).map(function (o) {
    var rg = parseRangeAddr(o.range || 'A1'), s = new Sheet({ loc: exLoc(ex), rows: rg ? rg.r2 : 30, cols: rg ? rg.c2 : 10, name: o.name });
    Object.keys(o.cells || {}).forEach(function (a) {
      var p = parseAddr(a), d = o.cells[a]; if (!p) return;
      if (typeof d === 'string') { s.setValue(p.r, p.c, d); s.cell(p.r, p.c).role = 'label'; }
      else { s.setValue(p.r, p.c, d.v, d.fmt); s.cell(p.r, p.c).role = 'given'; }
      s.cell(p.r, p.c).locked = true;
    });
    Object.keys(o.results || {}).forEach(function (a) {          // the yellow cells of that sheet, filled in (its solution)
      var p = parseAddr(a), d = o.results[a]; if (!p) return;
      s.setValue(p.r, p.c, d.v, d.fmt); s.cell(p.r, p.c).role = 'result'; s.cell(p.r, p.c).locked = true;
    });
    return s.recalc();
  });
}
function mulberry32(seed) { return function () { seed |= 0; seed = seed + 0x6D2B79F5 | 0; var t = Math.imul(seed ^ seed >>> 15, 1 | seed); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }
function hashStr(s) { var h = 2166136261; for (var i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 16777619); } return h >>> 0; }
function decimalsOf(x) { var s = String(x); var m = /\.(\d+)/.exec(s); return m ? m[1].length : 0; }
function genInputs(ex, seed) {
  var rnd = mulberry32(seed), out = {};
  Object.keys(ex.vary || {}).forEach(function (a) {
    var v = ex.vary[a], steps = Math.max(0, Math.round((v.max - v.min) / v.step));
    var orig = ex.cells[a] && ex.cells[a].v, val = orig;
    for (var tries = 0; tries < 6 && val === orig; tries++) val = v.min + Math.round(rnd() * steps) * v.step;
    out[a] = parseFloat(val.toFixed(Math.max(decimalsOf(v.step), decimalsOf(v.min)) + 2));
  });
  return out;
}
function exLoc(ex) { return ex.locale || 'en'; }
function buildSheet(ex, inputs, userInputs, useModel) {
  var rg = parseRangeAddr(ex.range), loc = exLoc(ex);
  ex.answers = ex.answers || {};
  var s = new Sheet({ loc: loc, rows: rg.r2, cols: rg.c2, name: sheetName(ex) });
  buildOtherSheets(ex).forEach(function (o) { s.link(o); });
  Object.keys(ex.cells || {}).forEach(function (a) {
    var p = parseAddr(a), d = ex.cells[a];
    if (typeof d === 'string') { s.setValue(p.r, p.c, d); s.cell(p.r, p.c).role = 'label'; }
    else {
      var v = inputs && inputs[a] !== undefined ? inputs[a] : d.v;
      s.setValue(p.r, p.c, v, d.fmt); s.cell(p.r, p.c).role = 'given';
    }
    s.cell(p.r, p.c).locked = true;
  });
  Object.keys(ex.answers || {}).forEach(function (a) {
    var p = parseAddr(a), d = ex.answers[a];
    s.setFormat(p.r, p.c, d.fmt);
    var c = s.cell(p.r, p.c); c.role = 'answer';
    if (useModel) { var e = s.setInput(p.r, p.c, d.model); if (e) throw new Error(ex.id + ' ' + a + ': model formula cannot be read: ' + e.message); s.cell(p.r, p.c).role = 'answer'; }
  });
  if (userInputs) Object.keys(userInputs).forEach(function (a) {
    var p = parseAddr(a); if (!p) return;
    var c = s.cell(p.r, p.c);
    if (c && c.locked) return;
    var keepFmt = c && c.fmt, keepRole = c && c.role;
    s.setInput(p.r, p.c, userInputs[a]);
    var n = s.cell(p.r, p.c); if (n) { if (keepFmt && !n.fmt) n.fmt = keepFmt; n.role = keepRole; }
  });
  return s.recalc();
}
function tolFor(fmt, expected) {
  var f = parseFormat(fmt), d = f.general ? 6 : f.dec + (f.pct ? 2 : 0);
  return Math.max(0.5 * Math.pow(10, -d), 1e-9 * Math.abs(expected || 0));
}
function sameValue(a, b, fmt) {
  if (isErr(a) || isErr(b)) return isErr(a) && isErr(b) && a.code === b.code;
  if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= tolFor(fmt, b);
  return a === b;
}
/* Check a user's sheet (map addr → raw input) against the model. Returns {cells:{addr:{ok, reason}}, allOk}. */
function checkExercise(ex, userInputs, opts) {
  opts = opts || {};
  var loc = exLoc(ex), res = {}, allOk = true, partial = 0;
  var inputsNow = opts.inputs || null;                      // current (possibly "new numbers") inputs
  var variants = [inputsNow];
  var K = ex.vary && Object.keys(ex.vary).length ? (ex.variants || 3) : 0;
  for (var k = 1; k <= K; k++) variants.push(genInputs(ex, hashStr(ex.id) + k * 7919));
  var sheets = variants.map(function (inp) { return { user: buildSheet(ex, inp, userInputs, false), model: buildSheet(ex, inp, null, true), inp: inp }; });
  var altSheets = {};                                        // addr -> [ [sheet per variant] per alternative ]
  function altsFor(a) {
    if (altSheets[a]) return altSheets[a];
    var alts = ex.answers[a].alt || [];
    altSheets[a] = alts.map(function (f) {
      var e2 = JSON.parse(JSON.stringify(ex)); e2.answers[a].model = f;
      return variants.map(function (inp) { return buildSheet(e2, inp, null, true); });
    });
    return altSheets[a];
  }
  Object.keys(ex.answers).forEach(function (a) {
    var ans = ex.answers[a], p = parseAddr(a), raw = String(userInputs[a] || '').trim();
    var r = { ok: false };
    if (ans.type === 'text') {                                 // a word (yes/no …): compared with the model's word on these numbers
      var want = normWord(sheets[0].model.value(p.r, p.c)), got = normWord(sheets[0].user.value(p.r, p.c)), acc = (ans.accept || []).map(normWord);
      if (!raw) r.reason = 'the cell is empty';
      else if (got === want || (acc.indexOf(got) >= 0 && acc.indexOf(want) >= 0)) r.ok = true;
      else r.reason = 'wrong answer';
    }
    else if (!raw) r.reason = 'the cell is empty';
    else if (raw[0] !== '=') r.reason = 'a value is typed here, not a formula — a formula should compute the result';
    else {
      var cell = sheets[0].user.cell(p.r, p.c);
      if (!cell || cell.kind !== 'formula') r.reason = 'the formula cannot be read';
      else {
        var used = functionsUsed(cell.ast), miss = (ans.require || []).filter(function (f) { return used.indexOf(f) < 0; });
        if (miss.length) r.reason = 'the task requires the function ' + miss.join(', ');
        else {
          var ok = true, why = '';
          for (var i = 0; i < sheets.length && ok; i++) {
            var u = sheets[i].user.value(p.r, p.c), m = sheets[i].model.value(p.r, p.c);
            if (sheets[i].user.circular.indexOf(a) >= 0) { ok = false; why = 'circular reference — the formula refers to itself'; break; }
            if (!sameValue(u, m, ans.fmt)) {
              ok = false;
              if (isErr(u)) why = 'the formula returns the error ' + u.code;
              else if (i === 0) why = shiftedRefReason(ex, userInputs, a, sheets[0]) || 'wrong value';
              else why = literalReason(ex, cell.ast, sheets[0].inp) || 'the formula gives the right result only for these numbers — with other inputs it fails';
            }
          }
          if (!ok && ans.alt && ans.alt.length && !sheets.some(function (sh) { return sh.user.circular.indexOf(a) >= 0; })) {
            var alts = altsFor(a);
            for (var k = 0; k < alts.length && !ok; k++) {
              var all = true;
              for (var j = 0; j < sheets.length && all; j++) all = sameValue(sheets[j].user.value(p.r, p.c), alts[k][j].value(p.r, p.c), ans.fmt);
              if (all) ok = true;
            }
          }
          r.ok = ok; if (!ok) r.reason = why;
        }
      }
    }
    if (!r.ok && ans.type !== 'text' && raw) partly(a, ans, p, raw, r);
    if (!r.ok) allOk = false;
    if (r.part) partial++;
    res[a] = r;
  });
  /* 2.4.0 — the right number on the sheet's numbers, but not the way the task asks (typed by hand, without the required
     function, numbers written into the formula): it counts, the sheet marks it yellow and says what the task wanted. */
  function partly(a, ans, p, raw, r) {
    var sh = sheets[0], u = sh.user.value(p.r, p.c), m = sh.model.value(p.r, p.c);
    if (sh.user.circular.indexOf(a) >= 0 || isErr(u) || u === null || u === undefined || u === '') return;
    var same = sameValue(u, m, ans.fmt);
    if (!same && ans.alt && ans.alt.length) { var alts = altsFor(a); for (var k = 0; k < alts.length && !same; k++) same = sameValue(u, alts[k][0].value(p.r, p.c), ans.fmt); }
    if (!same) return;
    var req = ans.require || [], fn = req.length ? (req.length === 1 ? 'the function ' : 'the functions ') + req.join(', ') : '';
    var why;
    if (raw[0] !== '=') why = 'the number is right but typed by hand — the task wants a formula' + (fn ? ' with ' + fn : '') + '; it would not recalculate with other input numbers';
    else if (/^the task requires/.test(r.reason || '')) {
      var cell = sh.user.cell(p.r, p.c), used = cell && cell.ast ? functionsUsed(cell.ast) : [], miss = req.filter(function (f) { return used.indexOf(f) < 0; });
      why = 'the result is right, but the task wants ' + (miss.length === 1 ? 'the function ' : 'the functions ') + miss.join(', ');
    }
    else if (/^a number is typed in the formula/.test(r.reason || '')) why = 'the result is right for these numbers, but ' + r.reason.replace(/ — with other inputs it fails$/, '') + ' — with other input numbers it would fail';
    else why = 'the result is right for these numbers, but the formula fails with other input numbers' + (fn ? ' (the task wants ' + fn + ')' : '');
    r.ok = true; r.part = true; r.reason = why;
  }
  var out = { cells: res, allOk: allOk, partial: partial };
  if (!allOk && !opts.noFollowUps) followUps(ex, userInputs, opts, out);
  return out;
}
/* Follow-up errors: a formula that is right but gets a wrong number from a wrong cell it uses says so — the formula is
   tried with every other answer cell right; if it then passes, the cells it depends on that are wrong on their own are
   named, so the student fixes the first mistake instead of every cell below it. */
function followUps(ex, user, opts, res) {
  var loc = exLoc(ex), ans = ex.answers;
  var wrong = Object.keys(res.cells).filter(function (a) {
    var r = res.cells[a], raw = String(user[a] || '').trim();
    return !r.ok && ans[a].type !== 'text' && raw[0] === '=' && !/^(the task requires|circular|the formula cannot be read)/.test(r.reason || '');
  });
  if (!wrong.length) return;
  var variants = [opts && opts.inputs || null], K = ex.vary && Object.keys(ex.vary).length ? (ex.variants || 3) : 0;
  for (var k = 1; k <= K; k++) variants.push(genInputs(ex, hashStr(ex.id) + k * 7919));
  var models = variants.map(function (inp) { return buildSheet(ex, inp, null, true); });
  var base = {};
  Object.keys(user || {}).forEach(function (b) { if (!ans[b]) base[b] = user[b]; });      // the student's helper cells
  Object.keys(ans).forEach(function (b) { base[b] = ans[b].model; });
  var follow = {};
  var bases = variants.map(function (inp) { return buildSheet(ex, inp, base, false); });   // 2.5.0: built once, not per cell
  wrong.forEach(function (a) {
    var p = parseAddr(a), ok = true, f = String(user[a]).trim(), exact = false;
    for (var i = 0; i < variants.length && ok; i++) {
      var v = bases[i].evalAt(p.r, p.c, f);
      if (v === undefined) { exact = true; break; }
      ok = sameValue(v, models[i].value(p.r, p.c), ans[a].fmt);
    }
    if (exact || ok) {                                        // confirm a hit (or an unclear case) with the full rebuild
      var trial = {}; ok = true;
      Object.keys(base).forEach(function (b) { trial[b] = base[b]; });
      trial[a] = f;
      for (var j = 0; j < variants.length && ok; j++) ok = sameValue(buildSheet(ex, variants[j], trial, false).value(p.r, p.c), models[j].value(p.r, p.c), ans[a].fmt);
    }
    if (ok) follow[a] = true;
  });
  function refs(a) {
    try { return refsUsed(parse(String(user[a]).trim().slice(1), loc)).filter(function (q) { return !q.sheet || sameSheet(q.sheet, sheetName(ex)); }).map(function (q) { return addr(q.r, q.c); }); }
    catch (e) { return []; }
  }
  Object.keys(follow).forEach(function (a) {
    var roots = [], seen = {}, stack = refs(a);
    while (stack.length) {
      var b = stack.pop(); if (seen[b]) continue; seen[b] = true;
      if (res.cells[b] && !res.cells[b].ok && !follow[b]) { roots.push(b); continue; }
      if (user[b] && String(user[b]).trim()[0] === '=') stack = stack.concat(refs(b));
    }
    roots.sort(function (x, y) { var s = parseAddr(x), t = parseAddr(y); return s.r - t.r || s.c - t.c; });
    res.cells[a].follow = roots;
    res.cells[a].reason = roots.length
      ? 'the formula is right, but its result carries an error from ' + (roots.length === 1 ? 'cell ' + roots[0] : 'buniek ' + roots.slice(0, 3).join(', ') + (roots.length > 3 ? ' …' : '')) + (roots.length === 1 ? ' — fix that one first' : ' — oprav najprv tie')
      : 'the formula is right, but its result carries an error from a cell it refers to';
  });
}
function literalReason(ex, ast, inp) {
  var lits = [];
  walk(ast, function (n) { if (n.t === 'num') lits.push(n.v); });
  var hit = null;
  Object.keys(ex.vary || {}).forEach(function (g) {
    var vals = [ex.cells[g] && ex.cells[g].v]; if (inp && inp[g] !== undefined) vals.push(inp[g]);
    if (lits.some(function (x) { return vals.some(function (v) { return x === v || Math.abs(x - v * 100) < 1e-9; }); })) hit = hit || g;
  });
  return hit ? 'a number is typed in the formula instead of a reference to cell ' + hit + ' — with other inputs it fails' : null;
}
function shiftedRefReason(ex, userInputs, a, sh) {
  /* X is a copy of another formula cell Y (same formula, shifted). Find the smallest set of relative
     references in Y that, kept fixed (as if they had $), would make X right. */
  var loc = exLoc(ex), X = parseAddr(a), F = userInputs[a];
  var model = sh.model.value(X.r, X.c);
  var cands = Object.keys(userInputs).filter(function (y) { return y !== a && /^=/.test(userInputs[y] || ''); });
  var memo = {}, seenG = {};
  for (var i = 0; i < cands.length; i++) {
    var Y = parseAddr(cands[i]), G = userInputs[cands[i]], dr = X.r - Y.r, dc = X.c - Y.c, shifted;
    if (dr === 0 && dc === 0) continue;
    try { shifted = shiftFormula(G, dr, dc, loc); } catch (e) { continue; }
    if (normFormula(shifted) !== normFormula(F)) continue;
    var gk = normFormula(G) + '|' + dr + '|' + dc; if (seenG[gk]) continue; seenG[gk] = true;
    var toksG = tokenize(G.slice(1), loc), rel = [];
    toksG.forEach(function (t, j) { if (t.t === 'ref' && ((dr && !t.ra) || (dc && !t.ca))) rel.push(j); });
    if (!rel.length || rel.length > 8) continue;
    var subsets = [];
    for (var mask = 1; mask < (1 << rel.length); mask++) subsets.push(mask);
    subsets.sort(function (p, q) { return bits(p) - bits(q); });
    for (var k = 0; k < subsets.length; k++) {
      var keep = {}; rel.forEach(function (j, b) { if (subsets[k] & (1 << b)) keep[j] = true; });
      var out = '';
      toksG.forEach(function (t, j) { out += t.t !== 'ref' ? t.s : (keep[j] ? t.s : (shiftRef(t, dr, dc) || '#REF!')); });
      var f2 = '=' + out, hit;
      if (memo[f2] !== undefined) hit = memo[f2];
      else {
        var fast = sh.user.evalAt(X.r, X.c, f2);               // 2.5.0: only this cell, on the calculated sheet
        if (fast !== undefined && !sameValue(fast, model, ex.answers[a].fmt)) hit = false;
        else { var trial = Object.assign({}, userInputs); trial[a] = f2; hit = sameValue(buildSheet(ex, sh.inp, trial, false).value(X.r, X.c), model, ex.answers[a].fmt); }
        memo[f2] = hit;
      }
      if (hit) {
        var moved = [], fixed = [];
        Object.keys(keep).forEach(function (j) { var t = toksG[j]; moved.push(shiftRef(t, dr, dc) || '#REF!'); fixed.push(refText(true, t.c, true, t.r)); });
        return (moved.length === 1 ? 'the reference ' + moved[0] + ' moved' : 'the references ' + moved.join(', ') + ' moved') + ' when copied from ' + cands[i] +
          ' — in ' + cands[i] + ' a $ is missing (' + fixed.join(', ') + ')';
      }
    }
  }
  return null;
}
function bits(m) { var n = 0; while (m) { n += m & 1; m >>= 1; } return n; }
/* Validation used by check.js: data shape, model vs stored results, model passes its own check. */
function validateExercise(ex) {
  var errs = [];
  function e(m) { errs.push(ex.id + ': ' + m); }
  if (!ex || typeof ex !== 'object') return ['exercise data are not an object'];
  if (!/^[A-Za-z0-9]+(-[A-Za-z0-9]+)*-xl\d+$/.test(ex.id || '')) e('id must look like B3-xl1');
  var rg = parseRangeAddr(ex.range || '');
  if (!rg) { e('range is missing or invalid'); return errs; }
  function insideOf(g, a) { var p = parseAddr(a); return p && p.r >= g.r1 && p.r <= g.r2 && p.c >= g.c1 && p.c <= g.c2; }
  function inside(a) { return insideOf(rg, a); }
  Object.keys(ex.cells || {}).forEach(function (a) {
    if (!inside(a)) e('given cell ' + a + ' is outside ' + ex.range);
    var d = ex.cells[a];
    if (typeof d !== 'string' && !(d && typeof d === 'object' && (typeof d.v === 'number' || typeof d.v === 'string' || typeof d.v === 'boolean'))) e('given cell ' + a + ' must be a label (text) or {v, fmt}');
  });
  if (!ex.free && (!ex.answers || !Object.keys(ex.answers).length)) e('no answer cells');
  ex.answers = ex.answers || {};
  /* the layout of the workbook (2.0): column widths, cell styles, merged cells */
  function colsOk(cols, g, where) {
    if (cols === undefined) return;
    if (!cols || typeof cols !== 'object') { e(where + 'cols must be an object {B: 21, …}'); return; }
    Object.keys(cols).forEach(function (k) {
      if (!/^[A-Z]{1,3}$/.test(k) || colNum(k) < g.c1 || colNum(k) > g.c2) e(where + 'cols: column ' + k + ' is outside the range');
      if (!(typeof cols[k] === 'number' && cols[k] > 0 && cols[k] < 80)) e(where + 'cols: width of ' + k + ' must be a number of em');
    });
  }
  function stylesOk(st, g, where) {
    if (st === undefined) return;
    if (!st || typeof st !== 'object') { e(where + 'styles must be an object {B5: "h", …}'); return; }
    Object.keys(st).forEach(function (a) {
      if (!insideOf(g, a)) e(where + 'styles: ' + a + ' is outside the range');
      if (!STYLE_KEYS[st[a]]) e(where + 'styles: ' + a + ' has the unknown style "' + st[a] + '" (t, h, h2, l, i)');
    });
  }
  function mergeOk(mg, g, cells, answers, where) {
    if (mg === undefined) return;
    if (!Array.isArray(mg)) { e(where + 'merge must be a list ["B5:F5", …]'); return; }
    var taken = {};
    mg.forEach(function (m) {
      var q = parseRangeAddr(m);
      if (!q || !/:/.test(m)) { e(where + 'merge: "' + m + '" is not a range'); return; }
      if (q.r1 !== q.r2) e(where + 'merge: ' + m + ' spans several rows (only one-row merges)');
      if (!insideOf(g, addr(q.r1, q.c1)) || !insideOf(g, addr(q.r2, q.c2))) e(where + 'merge: ' + m + ' is outside the range');
      for (var c = q.c1; c <= q.c2; c++) {
        var a = addr(q.r1, c);
        if (taken[a]) e(where + 'merge: ' + a + ' is in two merged ranges');
        taken[a] = true;
        if (c > q.c1 && ((cells || {})[a] !== undefined || (answers || {})[a])) e(where + 'merge: ' + a + ' is covered by ' + m + ' but holds data');
      }
    });
  }
  colsOk(ex.cols, rg, ''); stylesOk(ex.styles, rg, ''); mergeOk(ex.merge, rg, ex.cells, ex.answers, '');
  var others = {};
  if (ex.sheets !== undefined) {
    if (!Array.isArray(ex.sheets)) e('sheets must be a list of {name, range, cells}');
    else ex.sheets.forEach(function (o, i) {
      var w = 'sheet ' + (o && o.name ? '"' + o.name + '"' : i + 1) + ': ', g = parseRangeAddr(o && o.range || '');
      if (!o || !o.name || typeof o.name !== 'string') { e(w + 'has no name'); return; }
      if (others[o.name.toLowerCase()] || sameSheet(o.name, sheetName(ex))) e(w + 'the name is used twice');
      others[o.name.toLowerCase()] = g;
      if (!g) { e(w + 'range is missing or invalid'); return; }
      Object.keys(o.cells || {}).forEach(function (a) {
        if (!insideOf(g, a)) e(w + 'cell ' + a + ' is outside ' + o.range);
        var d = o.cells[a];
        if (typeof d !== 'string' && !(d && typeof d === 'object' && d.v !== undefined)) e(w + 'cell ' + a + ' must be a label or {v, fmt}');
      });
      Object.keys(o.results || {}).forEach(function (a) {
        if (!insideOf(g, a)) e(w + 'result ' + a + ' is outside ' + o.range);
        if ((o.cells || {})[a] !== undefined) e(w + 'result ' + a + ' is also in cells');
        var d = o.results[a];
        if (!(d && typeof d === 'object' && d.v !== undefined)) e(w + 'result ' + a + ' must be {v, fmt}');
      });
      colsOk(o.cols, g, w); stylesOk(o.styles, g, w); mergeOk(o.merge, g, o.cells, null, w);
    });
  }
  if (ex.solutionBy !== undefined && ['workbook', 'own', 'claude'].indexOf(ex.solutionBy) < 0) e('solutionBy must be "workbook" or "own"');
  if (ex.groups !== undefined) {
    if (!Array.isArray(ex.groups)) e('groups must be a list of {range, label, explain}');
    else {
      var inGroup = {};
      ex.groups.forEach(function (g, i) {
        var q = parseRangeAddr(g && g.range || '');
        if (!q) { e('group ' + (i + 1) + ': range is missing or invalid'); return; }
        for (var r = q.r1; r <= q.r2; r++) for (var c = q.c1; c <= q.c2; c++) {
          var a = addr(r, c);
          if (!(ex.answers || {})[a]) e('group ' + g.range + ': ' + a + ' is not an answer cell');
          if (inGroup[a]) e('group ' + g.range + ': ' + a + ' is in two groups');
          inGroup[a] = true;
        }
      });
    }
  }
  Object.keys(ex.answers || {}).forEach(function (a) {
    if (!inside(a)) e('answer cell ' + a + ' is outside ' + ex.range);
    if (ex.cells && ex.cells[a]) e('answer cell ' + a + ' is also a given cell');
    var d = ex.answers[a];
    if (!d.model || d.model[0] !== '=') { e('answer ' + a + ' has no model formula'); return; }
    if (d.type !== undefined && d.type !== 'text') e('answer ' + a + ' has the unknown type "' + d.type + '" (only "text")');
    if (d.type === 'text' && d.accept !== undefined && !(Array.isArray(d.accept) && d.accept.length && d.accept.every(function (w) { return typeof w === 'string' && w.trim(); })))
      e('text answer ' + a + ': accept must list the accepted words');
    try {
      var ast = parse(d.model.slice(1), exLoc(ex)), used = functionsUsed(ast);
      (d.require || []).forEach(function (f) { if (used.indexOf(f) < 0) e('model for ' + a + ' does not use the required function ' + f); });
      used.forEach(function (f) { if (!FUNCS[f]) e('model for ' + a + ' uses ' + f + ', which the engine does not have'); });
      refsUsed(ast).forEach(function (q) {
        if (!q.sheet || sameSheet(q.sheet, sheetName(ex))) return;
        var g = others[String(q.sheet).toLowerCase()];
        if (g === undefined) e('model for ' + a + ' reads the sheet "' + q.sheet + '", which is not in sheets');
        else if (g && !insideOf(g, addr(q.r, q.c))) e('model for ' + a + ' reads ' + q.sheet + '!' + addr(q.r, q.c) + ', outside that sheet\'s range');
      });
    } catch (x) { e('model for ' + a + ' cannot be parsed: ' + x.message); }
    if (!d.hints || d.hints.length < 3) e('answer ' + a + ' needs 3 hint steps (function → structure → formula)');
    (d.alt || []).forEach(function (f) {
      if (!f || f[0] !== '=') { e('alternative for ' + a + ' is not a formula'); return; }
      try { functionsUsed(parse(f.slice(1), exLoc(ex))).forEach(function (g) { if (!FUNCS[g]) e('alternative for ' + a + ' uses ' + g + ', which the engine does not have'); }); }
      catch (x) { e('alternative for ' + a + ' cannot be parsed: ' + x.message); }
    });
  });
  if (errs.length) return errs;
  /* vary: only numeric given cells that the model formulas reference (directly or through other answers) */
  var referenced = {};
  (function collect() {
    var queue = Object.keys(ex.answers), seen = {};
    while (queue.length) {
      var a = queue.pop(); if (seen[a]) continue; seen[a] = true;
      var ast = parse(ex.answers[a].model.slice(1), exLoc(ex));
      refsUsed(ast).forEach(function (p) {
        if (p.sheet && !sameSheet(p.sheet, sheetName(ex))) return;              // another sheet's cell
        var k = addr(p.r, p.c); referenced[k] = true; if (ex.answers[k]) queue.push(k);
      });
    }
  })();
  Object.keys(ex.vary || {}).forEach(function (a) {
    var g = ex.cells && ex.cells[a], v = ex.vary[a];
    if (!g || typeof g !== 'object' || typeof g.v !== 'number') e('vary ' + a + ' is not a numeric given cell');
    else if (!referenced[a]) e('vary ' + a + ' is not referenced by any model formula');
    if (!(v.max > v.min) || !(v.step > 0)) e('vary ' + a + ' needs min < max and step > 0');
  });
  if (errs.length) return errs;
  if (ex.free) return errs;
  var base = buildSheet(ex, null, null, true);
  Object.keys(ex.answers).forEach(function (a) {
    var p = parseAddr(a), v = base.value(p.r, p.c), d = ex.answers[a];
    if (isErr(v)) e('model for ' + a + ' returns ' + v.code + ' on the original inputs');
    else if (d.type === 'text' && typeof v !== 'string') e('text answer ' + a + ': the model gives ' + v + ', not a word');
    else if (d.type === 'text' && d.accept && d.accept.map(normWord).indexOf(normWord(v)) < 0) e('text answer ' + a + ': the model\'s word "' + v + '" is not in accept');
    if (ex.stored && ex.stored[a] !== undefined) {
      var s = ex.stored[a];
      if (typeof s === 'number' ? !(typeof v === 'number' && Math.abs(v - s) <= 1e-11 * Math.max(1, Math.abs(s))) : v !== s)
        e('model for ' + a + ' gives ' + v + ', but Excel stored ' + s);
    }
  });
  if (base.circular.length) e('model has a circular reference: ' + base.circular.join(', '));
  var self = {}; Object.keys(ex.answers).forEach(function (a) { self[a] = ex.answers[a].model; });
  var chkr = checkExercise(ex, self);
  Object.keys(chkr.cells).forEach(function (a) { if (!chkr.cells[a].ok) e('model fails its own check in ' + a + ': ' + chkr.cells[a].reason); });
  Object.keys(ex.answers).forEach(function (a) {
    (ex.answers[a].alt || []).forEach(function (f) {
      var e2 = JSON.parse(JSON.stringify(ex)), p = parseAddr(a); e2.answers[a].model = f;
      var K2 = ex.vary && Object.keys(ex.vary).length ? (ex.variants || 3) : 0;
      for (var k = 0; k <= K2; k++) {
        var v = buildSheet(e2, k ? genInputs(ex, hashStr(ex.id) + k * 7919) : null, null, true).value(p.r, p.c);
        if (isErr(v)) { e('alternative ' + f + ' for ' + a + ' returns ' + v.code + (k ? ' on variation ' + k : ' on the original inputs')); break; }
      }
    });
  });
  var K = ex.vary && Object.keys(ex.vary).length ? (ex.variants || 3) : 0;
  for (var k = 1; k <= K; k++) {
    var s2 = buildSheet(ex, genInputs(ex, hashStr(ex.id) + k * 7919), null, true);
    Object.keys(ex.answers).forEach(function (a) { var p = parseAddr(a), v = s2.value(p.r, p.c); if (isErr(v)) e('model for ' + a + ' returns ' + v.code + ' on variation ' + k); });
  }
  return errs;
}

/* ------------------------------------------------------------- Goal Seek (Data → What-If Analysis → Goal Seek) */
/* Find x with f(x) = target. f returns a number (or an error). Secant steps from x0, then a scan for a sign change
   and bisection — like Excel, it stops after a fixed number of steps and reports failure instead of looping. */
function solve1D(f, target, x0, opts) {
  opts = opts || {};
  var maxIt = opts.maxIter || 100, scale = Math.max(1, Math.abs(target)), tol = opts.tol || 1e-9 * scale;
  function g(x) { var v; try { v = f(x); } catch (e) { return NaN; } return (typeof v === 'number' && isFinite(v)) ? v - target : NaN; }
  x0 = (typeof x0 === 'number' && isFinite(x0)) ? x0 : 0;
  var x1 = x0, y1 = g(x1);
  if (Math.abs(y1) <= tol) return { ok: true, x: x1, it: 0 };
  var x2 = x0 === 0 ? 1 : x0 * 1.001 + 1e-6, y2 = g(x2), it = 0;
  for (; it < maxIt; it++) {
    if (isNaN(y1) || isNaN(y2)) break;
    if (Math.abs(y2) <= tol) return { ok: true, x: x2, it: it + 1 };
    if (y2 === y1) break;
    var x3 = x2 - y2 * (x2 - x1) / (y2 - y1);
    if (!isFinite(x3)) break;
    x1 = x2; y1 = y2; x2 = x3; y2 = g(x2);
  }
  /* fallback: look for a sign change around x0, then bisect */
  var base = Math.abs(x0) || 1, a = null, b = null, ya, yb;
  for (var k = 0; k < 60 && a === null; k++) {
    var w = base * Math.pow(2, k / 2) * 0.01;
    var cands = [[x0 - w, x0], [x0, x0 + w], [x0 - w, x0 + w]];
    for (var c = 0; c < cands.length; c++) {
      var ga = g(cands[c][0]), gb = g(cands[c][1]);
      if (!isNaN(ga) && !isNaN(gb) && ga * gb <= 0) { a = cands[c][0]; b = cands[c][1]; ya = ga; yb = gb; break; }
    }
  }
  if (a === null) return { ok: false, x: x0 };
  for (var n = 0; n < 200; n++) {
    var m = (a + b) / 2, ym = g(m);
    if (isNaN(ym)) return { ok: false, x: x0 };
    if (Math.abs(ym) <= tol || (b - a) / 2 < 1e-12 * Math.max(1, Math.abs(m))) return { ok: true, x: m, it: maxIt + n };
    if (ya * ym <= 0) { b = m; yb = ym; } else { a = m; ya = ym; }
  }
  return { ok: false, x: x0 };
}
/* Goal Seek on an exercise sheet: make cell setA (a formula) equal value by changing the input cell changeA. */
function goalSeek(ex, inputs, userInputs, setA, value, changeA) {
  var ps = parseAddr(setA), pc = parseAddr(changeA);
  if (!ps || !pc) return { ok: false, reason: 'invalid cell address' };
  var base = buildSheet(ex, inputs, userInputs, false);
  var sc = base.cell(ps.r, ps.c), cc = base.cell(pc.r, pc.c);
  if (!sc || sc.kind !== 'formula') return { ok: false, reason: 'cell ' + setA + ' must contain a formula' };
  if (!cc || cc.kind === 'formula' || typeof base.value(pc.r, pc.c) !== 'number') return { ok: false, reason: 'only a cell with a number (not a formula) can be changed' };
  var given = ex.cells && ex.cells[changeA] && typeof ex.cells[changeA] === 'object';
  function f(x) {
    var inp = Object.assign({}, inputs || {}), ui = userInputs;
    if (given) inp[changeA] = x;
    else { ui = Object.assign({}, userInputs || {}); ui[changeA] = String(x).replace('.', exLoc(ex) === 'en' ? '.' : ','); }
    return buildSheet(ex, inp, ui, false).value(ps.r, ps.c);
  }
  var r = solve1D(f, value, base.value(pc.r, pc.c));
  if (!r.ok) return { ok: false, reason: 'no solution found' };
  return { ok: true, x: r.x, value: f(r.x), given: given };
}

/* Static HTML table of an exercise (used when the book is built; shown without scripts and in print). */
function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
/* The workbook's look (2.0): cell styles (st-t title, st-h heading row, st-h2 result heading, st-l label, st-i note), merged
   cells as one cell over their columns, a long text over empty cells to its right as one cell over them, rows without
   anything left out. Other sheets the task reads follow, each under its name. */
function oneTable(sh, rg, cells, answers, styles, merge, results) {
  var st = styles || {}, styledRows = {}, merges = {};
  Object.keys(st).forEach(function (a) { var p = parseAddr(a); if (p) styledRows[p.r] = true; });
  (merge || []).forEach(function (m) { var g = parseRangeAddr(m); if (g) merges[addr(g.r1, g.c1)] = g.c2 - g.c1 + 1; });
  var h = '<div class="tbl xl-tbl"><table><thead><tr><th></th>';
  for (var c = rg.c1; c <= rg.c2; c++) h += '<th>' + colName(c) + '</th>';
  h += '</tr></thead><tbody>';
  for (var r = rg.r1; r <= rg.r2; r++) {
    var row = '', any = false;
    for (var c2 = rg.c1; c2 <= rg.c2; c2++) {
      var a = addr(r, c2), cell = sh.cell(r, c2), cls = [], txt = '', span = 1;
      if (st[a]) cls.push('st-' + st[a]);
      if (answers[a]) { cls.push('xl-ans'); txt = '?'; any = true; }
      else if (cell && cell.kind !== 'blank') {
        txt = sh.text(r, c2); any = true;
        if (cell.role === 'given') cls.push('xl-giv', 'n'); else if (cell.role === 'result') cls.push('xl-rv', 'n');
      }
      if (merges[a]) { span = merges[a]; cls.push('xl-wide'); }
      else if (typeof cells[a] === 'string') {
        var k = c2 + 1;
        while (k <= rg.c2 && cells[addr(r, k)] === undefined && !answers[addr(r, k)] && !(results || {})[addr(r, k)]) k++;
        if (k - c2 > 1 && txt.length > 24) { span = k - c2; cls.push('xl-wide'); }
      }
      row += '<td' + (span > 1 ? ' colspan="' + span + '"' : '') + (cls.length ? ' class="' + cls.join(' ') + '"' : '') + '>' + esc(txt) + '</td>';
      c2 += span - 1;
    }
    if (any || styledRows[r]) h += '<tr><th class="n">' + r + '</th>' + row + '</tr>';
  }
  return h + '</tbody></table></div>';
}
function staticTable(ex) {
  var rg = parseRangeAddr(ex.range), s = buildSheet(ex, null, null, false), others = ex.sheets || [];
  if (!others.length) return oneTable(s, rg, ex.cells || {}, ex.answers || {}, ex.styles, ex.merge);
  var o = buildOtherSheets(ex), name = sheetName(ex);
  var out = (name ? '<p class="xl-tab-cap">Sheet “' + esc(name) + '”</p>' : '') + oneTable(s, rg, ex.cells || {}, ex.answers || {}, ex.styles, ex.merge);
  others.forEach(function (d, i) {
    out += '<p class="xl-tab-cap">Sheet “' + esc(d.name) + '” · read-only</p>' +
      oneTable(o[i], parseRangeAddr(d.range), d.cells || {}, {}, d.styles, d.merge, d.results);
  });
  return out;
}

/* ------------------------------------------- the formula around the caret (2.3.0)
   callAt: the innermost function call whose "(" is before the caret and not yet closed there —
   {name, start (of the name), open, close (index of ")" or -1), args:[{start,end,text}], arg (index at the caret)}.
   wordAt: the function name being typed at the caret — {start, prefix} — or null. Text = the whole input, "=" included. */
function scanCalls(text, loc, stopAt) {
  var sep = loc === 'en' ? ',' : ';', st = [], i = 0, n = text.length, end = stopAt === undefined ? n : stopAt;
  while (i < end) {
    var ch = text[i];
    if (ch === '"') { i++; while (i < n && !(text[i] === '"' && text[i + 1] !== '"')) { if (text[i] === '"') i++; i++; } i++; continue; }
    if (ch === "'") { i++; while (i < n && !(text[i] === "'" && text[i + 1] !== "'")) { if (text[i] === "'") i++; i++; } i++; continue; }
    if (ch === '(') {
      var m = /([A-Za-z_][A-Za-z0-9_.]*)$/.exec(text.slice(0, i));
      if (m && !/[A-Za-z0-9_.$!]/.test(text[i - m[1].length - 1] || '')) st.push({ name: m[1].toUpperCase(), start: i - m[1].length, open: i, seps: [] });
      else st.push({ paren: true, open: i, seps: [] });
      i++; continue;
    }
    if (ch === '{') { st.push({ brace: true, open: i, seps: [] }); i++; continue; }
    if (ch === ')' || ch === '}') { var f = st.pop(); if (f) f.close = i; if (f && f.done) f.done(f); i++; continue; }
    if (ch === sep && st.length && !st[st.length - 1].brace) { st[st.length - 1].seps.push(i); }
    i++;
  }
  return st;
}
function callAt(text, caret, loc) {
  text = String(text || ''); if (caret === undefined || caret === null) caret = text.length;
  var st = scanCalls(text, loc, caret), k = st.length - 1;
  while (k >= 0 && !st[k].name) k--;
  if (k < 0) return null;
  var f = st[k];
  var arg = f.seps.length;
  for (var q = k + 1; q < st.length; q++) { }            // separators inside inner parentheses are not counted (own frames)
  return completeCall(text, f, loc, arg);
}
function completeCall(text, f, loc, arg) {               // scan on from the call's "(" to its ")" and cut the arguments
  var sep = loc === 'en' ? ',' : ';', depth = 0, i = f.open + 1, n = text.length, starts = [f.open + 1], close = -1;
  while (i < n) {
    var ch = text[i];
    if (ch === '"') { i++; while (i < n && !(text[i] === '"' && text[i + 1] !== '"')) { if (text[i] === '"') i++; i++; } i++; continue; }
    if (ch === "'") { i++; while (i < n && !(text[i] === "'" && text[i + 1] !== "'")) { if (text[i] === "'") i++; i++; } i++; continue; }
    if (ch === '(' || ch === '{') depth++;
    else if (ch === ')' || ch === '}') { if (depth === 0) { close = i; break; } depth--; }
    else if (ch === sep && depth === 0) starts.push(i + 1);
    i++;
  }
  var stop = close >= 0 ? close : n, args = [];
  for (var a = 0; a < starts.length; a++) {
    var s0 = starts[a], e0 = a + 1 < starts.length ? starts[a + 1] - 1 : stop;
    args.push({ start: s0, end: e0, text: text.slice(s0, e0) });
  }
  return { name: f.name, start: f.start, open: f.open, close: close, args: args, arg: Math.min(arg, args.length - 1) };
}
/* every call in the text, outermost first (fx on a cell with a formula opens the first one) */
function callsIn(text, loc) {
  var out = [], re = /([A-Za-z_][A-Za-z0-9_.]*)\(/g, m;
  text = String(text || '');
  var st = scanCalls(text, loc);                          // only to know strings: rescan by positions
  for (var i = 0; i < text.length; i++) {
    if (text[i] !== '(') continue;
    var c = callAt(text, i + 1, loc);
    if (c && c.open === i) out.push(c);
  }
  return out;
}
function wordAt(text, caret) {
  text = String(text || ''); if (caret === undefined || caret === null) caret = text.length;
  if (text[0] !== '=') return null;
  var before = text.slice(0, caret), q = 0;
  for (var i = 0; i < before.length; i++) if (before[i] === '"') q++;
  if (q % 2) return null;                                 // inside a text in quotes
  var m = /(^|[=(;,+\-*\/^&<>:\s%])([A-Za-z_][A-Za-z0-9_.]*)$/.exec(before);
  if (!m) return null;
  if (/[A-Za-z0-9_.(!]/.test(text[caret] || '')) return null;
  if (/^[A-Za-z]{1,3}\d+$/.test(m[2])) return null;      // a cell address (A1, BC12)
  return { start: caret - m[2].length, prefix: m[2] };
}

/* ------------------------------------------------------------------ export */
var XLSIM = {
  VERSION: VERSION, ERR: ERR, XLError: XLError, XLRange: XLRange, isErr: isErr,
  colName: colName, colNum: colNum, parseAddr: parseAddr, addr: addr, parseRangeAddr: parseRangeAddr,
  tokenize: tokenize, parse: parse, evaluate: evaluate, functionsUsed: functionsUsed, refsUsed: refsUsed,
  textToNumber: textToNumber, fmtGeneral: fmtGeneral, fmtNumber: fmtNumber, display: display, parseFormat: parseFormat,
  roundHalfAway: roundHalfAway, Sheet: Sheet, FUNCS: FUNCS, ALIASES: ALIASES,
  shiftFormula: shiftFormula, convertNotation: convertNotation, cycleRef: cycleRef, refTokens: refTokens, normFormula: normFormula,
  genInputs: genInputs, buildSheet: buildSheet, buildOtherSheets: buildOtherSheets, checkExercise: checkExercise, validateExercise: validateExercise,
  solve1D: solve1D, goalSeek: goalSeek,
  serialToYMD: serialToYMD, ymdToSerial: ymdToSerial, isDateFmt: isDateFmt, fmtDate: fmtDate,
  sheetName: sheetName, sheetPrefix: sheetPrefix, sameSheet: sameSheet, normWord: normWord,
  tcdf: tcdf, tinv: tinv, ncdf: ncdf, hashStr: hashStr, staticTable: staticTable, esc: esc,
  callAt: callAt, callsIn: callsIn, wordAt: wordAt,
  normalizeInput: normalizeInput, moveRefs: moveRefs, locText: locText
};
if (typeof module !== 'undefined' && module.exports) module.exports = XLSIM;
else root.XLSIM = XLSIM;
})(typeof window !== 'undefined' ? window : this);
