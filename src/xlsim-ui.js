/* SheetLab UI (XLSIM) — the interactive spreadsheet of an exercise (needs xlsim-engine.js first).
 * Mounts on every <div class="xl-ex"> that holds <script type="application/json" class="xl-data">.
 * Without scripts the static table (.xl-static) stays visible; in print the sheet is hidden.
 * What it does: the task's block laid out with its column widths, styles and merged cells; tabs for other sheets; Check,
 * Hint, Solution, New numbers, Reset, Full screen with a task panel; function help while typing (argument tip,
 * autocomplete, an Insert Function dialog); mouse and keyboard as people expect from a spreadsheet: fill handle in four
 * directions with auto-scroll, row and column headers, resizing columns, context menu, Enter / Edit / Point modes,
 * F2, F4, Ctrl+arrows, Ctrl+Enter, Alt+= AutoSum, cut/copy/paste (also with other programs as tab-separated text),
 * undo/redo, name box and status bar (Average, Count, Sum); on Enter =sum(a1:a3 becomes =SUM(A1:A3). */
(function () {
'use strict';
var X = window.XLSIM;
if (!X || !document.querySelector) return;

var store = (function () {
  var mem = {};
  function k(id) { return 'xlsim:' + (document.title || location.pathname) + ':' + id; }
  return {
    get: function (id) { try { var s = window.localStorage.getItem(k(id)); if (s) return JSON.parse(s); } catch (e) {} return mem[id] || null; },
    set: function (id, v) { mem[id] = v; try { window.localStorage.setItem(k(id), JSON.stringify(v)); } catch (e) {} },
    pref: function (name, v) {
      var key = 'xlsim:pref:' + name;
      try { if (v === undefined) return window.localStorage.getItem(key); window.localStorage.setItem(key, v); } catch (e) {}
      return v === undefined ? mem[key] : (mem[key] = v);
    }
  };
})();

function el(tag, cls, txt) { var e = document.createElement(tag); if (cls) e.className = cls; if (txt !== undefined) e.textContent = txt; return e; }
function btn(txt, cls, title) { var b = el('button', 'xl-btn' + (cls ? ' ' + cls : ''), txt); b.type = 'button'; if (title) b.title = title; return b; }
var REF_COLORS = ['#3a6fd8', '#d64541', '#8a4fc1', '#23955a', '#c07a12', '#cc3d8a', '#138fa8'];
var MODE_TXT = { ready: 'Ready', enter: 'Enter', edit: 'Edit', point: 'Point' };
var MOVES = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

function Sim(root) {
  var self = this;
  this.root = root;
  this.ex = JSON.parse(root.querySelector('script.xl-data').textContent);
  this.ex.answers = this.ex.answers || {}; this.ex.cells = this.ex.cells || {};
  this.rg = X.parseRangeAddr(this.ex.range);
  this.loc = store.pref('notation') || 'en';       // English Excel: =IF(A1>B1,25) (2.6.0)
  var saved = store.get(this.ex.id) || {};
  this.user = {};                                  // addr -> raw input (in this.loc notation)
  var savedLoc = saved.loc || this.ex.locale || 'en';
  Object.keys(saved.inputs || {}).forEach(function (a) {
    try { self.user[a] = X.convertNotation(saved.inputs[a], savedLoc, self.loc); } catch (e) { self.user[a] = saved.inputs[a]; }
  });
  this.inputs = null;                              // a sheet always opens with the workbook's numbers ("New numbers" are forgotten)
  this.isNew = false;
  this.solved = !!saved.solved;
  this.hintStep = {};
  this.marks = {}; this.partMarks = {};
  this.undo = []; this.redo = [];
  this.act = { r: this.rg.r1, c: this.rg.c1 };    // the active cell
  this.anchor = { r: this.rg.r1, c: this.rg.c1 }; // the selection: from anchor to ext (the active cell stays where it was)
  this.ext = { r: this.rg.r1, c: this.rg.c1 };
  this.view = 0;                                   // 0 = the task's sheet; 1… = other sheets (read-only tabs)
  this.editing = false; this.pointing = null;     // pointing: {start, end, addr, view, from, to} of the reference inserted by clicking
  this.emode = 'enter'; this.editIn = 'cell';
  this.endMode = false; this.showF = false; this.tabCol = null; this.dg = null;
  var firstAns = Object.keys(this.ex.answers)[0];
  if (firstAns) { var p = X.parseAddr(firstAns); this.act = { r: p.r, c: p.c }; this.anchor = { r: p.r, c: p.c }; this.ext = { r: p.r, c: p.c }; }
  root.xlSim = this;
  this.dock = new Dock(this);
  this.build();
  this.rebuildSheet();
  this.render();
  root.classList.add('xl-on');
  var me = this; setTimeout(function () { me.renderSel(); me.markCutLabels(); }, 0);   // opens at the top-left of the task's block
}

Sim.prototype.modelFormula = function (a) { return X.convertNotation(this.ex.answers[a].model, this.ex.locale || 'en', this.loc); };
Sim.prototype.lt = function (t) { return X.locText(t, this.loc); };   // a hint or an explanation in the sheet's notation
Sim.prototype.exForLoc = function () {                 // the exercise with model formulas in the current notation
  if ((this.ex.locale || 'en') === this.loc) return this.ex;
  var e = JSON.parse(JSON.stringify(this.ex)), self = this;
  e.locale = this.loc;
  Object.keys(e.answers).forEach(function (a) {
    e.answers[a].model = self.modelFormula(a);
    if (e.answers[a].alt) e.answers[a].alt = e.answers[a].alt.map(function (f) { try { return X.convertNotation(f, self.ex.locale || 'en', self.loc); } catch (er) { return f; } });
  });
  return e;
};
Sim.prototype.rebuildSheet = function () {
  this.sheet = X.buildSheet(this.exForLoc(), this.inputs, this.user, false);
};
Sim.prototype.save = function () {
  store.set(this.ex.id, { inputs: this.user, loc: this.loc, solved: this.solved });
};
Sim.prototype.isText = function (a) { var d = this.ex.answers[a]; return !!(d && d.type === 'text'); };
Sim.prototype.sep = function () { return this.loc === 'en' ? ',' : ';'; };

/* ---------------------------------------------------------------- DOM */
Sim.prototype.build = function () {
  var self = this, ex = this.ex;
  var box = this.box = el('div', 'xl-sim');
  box.setAttribute('role', 'group'); box.setAttribute('aria-label', 'Spreadsheet — ' + (ex.title || ex.id));

  var bar = el('div', 'xl-bar');
  this.nameBox = el('input', 'xl-name'); this.nameBox.setAttribute('aria-label', 'Name Box (type an address, e.g. C5 or B5:D9, and Enter)');
  this.nameBox.setAttribute('autocomplete', 'off'); this.nameBox.setAttribute('autocapitalize', 'off'); this.nameBox.spellcheck = false;
  this.cancelB = btn('✕', 'xl-ic', 'Cancel (Esc)'); this.okB = btn('✓', 'xl-ic', 'Enter (Enter)');
  var fx = this.fxB = dbtn('fx', 'xl-fx', 'Insert Function (Shift+F3)'); fx.setAttribute('aria-label', 'Insert Function');
  this.fbar = el('input', 'xl-formula'); this.fbar.setAttribute('aria-label', 'Formula bar');
  this.fbar.setAttribute('autocomplete', 'off'); this.fbar.setAttribute('autocapitalize', 'off'); this.fbar.setAttribute('autocorrect', 'off'); this.fbar.spellcheck = false;
  bar.appendChild(this.nameBox); bar.appendChild(this.cancelB); bar.appendChild(this.okB); bar.appendChild(fx); bar.appendChild(this.fbar);

  var tools = el('div', 'xl-tools');
  this.dollarB = btn('$  F4', '', 'Toggle absolute / relative reference (F4)');
  this.cutB = btn('Cut', '', 'Ctrl+X'); this.copyB = btn('Copy', '', 'Ctrl+C'); this.pasteB = btn('Paste', '', 'Ctrl+V');
  this.downB = btn('Fill Down', '', 'Ctrl+D'); this.rightB = btn('Fill Right', '', 'Ctrl+R');
  this.undoB = btn('Undo', '', 'Ctrl+Z'); this.redoB = btn('Znova', '', 'Ctrl+Y');
  this.locB = btn('', 'xl-loc', 'Formula notation: comma (, between arguments, decimal point) or semicolon (; between arguments, decimal comma, as in many European versions)');
  this.fsB = btn('Full screen', 'xl-fs', 'Sheet in full screen (Esc returns)');
  [this.dollarB, this.cutB, this.copyB, this.pasteB, this.downB, this.rightB, this.undoB, this.redoB].forEach(function (b) { tools.appendChild(b); });
  if (ex.goalSeek) {                                  // Data → What-If Analysis → Goal Seek
    this.gsB = btn('Goal Seek', '', 'Data → What-If Analysis → Goal Seek');
    tools.appendChild(this.gsB);
    this.gsPanel = this.buildGoalSeek();
  }
  tools.appendChild(this.locB); tools.appendChild(this.fsB);

  this.newNote = el('p', 'xl-newnote'); this.newNote.hidden = true; this.newNote.setAttribute('aria-live', 'polite');

  var wrap = this.wrap = el('div', 'xl-wrap'); wrap.tabIndex = 0; wrap.setAttribute('aria-label', 'Sheet');
  this.views = [{ name: X.sheetName(ex) || 'Sheet', rg: this.rg, cells: ex.cells, answers: ex.answers, cols: ex.cols, styles: ex.styles || {}, merge: ex.merge || [], act: null }];
  (ex.sheets || []).forEach(function (o) {
    self.views.push({ name: o.name, rg: X.parseRangeAddr(o.range), cells: o.cells || {}, results: o.results || {}, answers: {}, cols: o.cols, styles: o.styles || {},
      merge: o.merge || [], other: true, act: null });
  });
  this.views.forEach(function (v, k) { self.buildTable(v, k); wrap.appendChild(v.table); v.table.hidden = k !== 0; });
  this.td = this.views[0].td;
  /* the layer over the cells: selection frame, copy marquee, fill preview, coloured references, the cell editor */
  this.ovl = el('div', 'xl-ovl'); this.ovl.setAttribute('aria-hidden', 'true');
  this.oSel = el('div', 'xl-o-sel'); this.oCopy = el('div', 'xl-o-copy'); this.oFill = el('div', 'xl-o-fill'); this.oRefs = [];
  [this.oSel, this.oCopy, this.oFill].forEach(function (n) { n.hidden = true; self.ovl.appendChild(n); });
  wrap.appendChild(this.ovl);
  this.handle = el('div', 'xl-fill'); this.handle.title = 'Fill handle — drag in any direction (double-click = fill down along the neighbouring column)'; wrap.appendChild(this.handle);
  this.ced = el('input', 'xl-ced'); this.ced.hidden = true; this.ced.setAttribute('aria-label', 'Cell editor');
  this.ced.setAttribute('autocomplete', 'off'); this.ced.setAttribute('autocapitalize', 'off'); this.ced.setAttribute('autocorrect', 'off'); this.ced.spellcheck = false;
  wrap.appendChild(this.ced);

  if (this.views.length > 1) {                        // sheet tabs, like at the bottom of an Excel window
    this.tabs = el('div', 'xl-tabs'); this.tabs.setAttribute('role', 'tablist'); this.tabs.setAttribute('aria-label', 'Workbook sheets');
    this.views.forEach(function (v, k) {
      var t = el('button', 'xl-tab', v.name); t.type = 'button'; t.setAttribute('role', 'tab');
      if (v.other) t.title = 'Sheet “' + v.name + '” — read-only; while writing a formula click its cell to insert a reference';
      v.tab = t; self.tabs.appendChild(t);
    });
  }
  /* status bar: mode on the left, Average / Count / Sum of the selection on the right */
  this.sbar = el('div', 'xl-status');
  this.sMode = el('span', 'xl-s-mode', 'Ready'); this.sStat = el('span', 'xl-s-stat');
  this.sbar.appendChild(this.sMode); this.sbar.appendChild(this.sStat);

  this.msg = el('div', 'xl-msg'); this.msg.setAttribute('aria-live', 'polite');
  var actions = this.actions = el('div', 'xl-actions');
  this.checkB = btn('Check', 'xl-primary'); this.hintB = btn('Hint'); this.solB = btn('Solution');
  this.newB = btn('New numbers', '', 'Other input numbers — your formulas recalculate'); this.resetB = btn('Reset', '', 'The original numbers and empty yellow cells');
  if (Object.keys(ex.answers).length) [this.checkB, this.hintB, this.solB].forEach(function (b) { actions.appendChild(b); });
  if (ex.vary && Object.keys(ex.vary).length) actions.appendChild(this.newB);
  actions.appendChild(this.resetB);
  this.fb = el('div', 'xl-fb'); this.fb.setAttribute('aria-live', 'polite');
  this.solPanel = el('div', 'xl-solp'); this.solPanel.hidden = true;
  this.cm = el('div', 'xl-cm'); this.cm.hidden = true; this.cm.setAttribute('role', 'menu');

  box.appendChild(bar); box.appendChild(tools); if (this.gsPanel) box.appendChild(this.gsPanel);
  box.appendChild(this.newNote); box.appendChild(wrap); if (this.tabs) box.appendChild(this.tabs); box.appendChild(this.sbar); box.appendChild(this.msg);
  box.appendChild(actions); box.appendChild(this.fb); box.appendChild(this.solPanel); box.appendChild(this.cm);
  var st = this.root.querySelector('.xl-static');
  if (st && st.nextSibling) this.root.insertBefore(box, st.nextSibling); else this.root.appendChild(box);
  this.fh = new FnHelp(this);                          // before bind(): its keys in the formula bar come first
  this.bind();
};
/* one sheet as an HTML table: column widths, styles and merged cells from the workbook */
Sim.prototype.buildTable = function (v, k) {
  var t = el('table', 'xl-grid'), rg = v.rg, widths = this.colWidths(v);
  var head = el('tr'); v.corner = el('th', 'xl-corner'); head.appendChild(v.corner);
  v.ch = {}; v.rh = {};
  for (var c = rg.c1; c <= rg.c2; c++) { var th = el('th', 'xl-ch', X.colName(c)); th.dataset.hc = c; th.style.minWidth = th.style.width = widths[c] + 'em'; head.appendChild(th); v.ch[c] = th; }
  var thead = el('thead'); thead.appendChild(head); t.appendChild(thead);
  var tb = el('tbody'); v.td = {}; v.width = widths; v.mergeAt = {}; v.coveredBy = {};
  v.merge.forEach(function (m) {
    var g = X.parseRangeAddr(m); if (!g) return;
    v.mergeAt[X.addr(g.r1, g.c1)] = g;
    for (var cc = g.c1 + 1; cc <= g.c2; cc++) v.coveredBy[X.addr(g.r1, cc)] = X.addr(g.r1, g.c1);
  });
  for (var r = rg.r1; r <= rg.r2; r++) {
    var tr = el('tr'), rh = el('th', 'xl-rh', String(r)); rh.dataset.hr = r; tr.appendChild(rh); v.rh[r] = rh;
    for (var c2 = rg.c1; c2 <= rg.c2; c2++) {
      var a = X.addr(r, c2), td = el('td', 'xl-c');
      td.dataset.r = r; td.dataset.c = c2; td.dataset.v = k;
      if (v.answers[a] || (v.results && v.results[a])) td.classList.add('xl-a');     // yellow: an answer cell (or, on another sheet, its filled-in result)
      var g = v.cells[a];
      if (g !== undefined) td.classList.add(typeof g === 'string' ? 'xl-l' : 'xl-g');
      if (v.styles[a]) td.classList.add('st-' + v.styles[a]);
      if (v.mergeAt[a]) { td.colSpan = v.mergeAt[a].c2 - v.mergeAt[a].c1 + 1; td.classList.add('xl-merge'); }
      if (v.coveredBy[a]) td.classList.add('xl-hid');
      if (v.other) td.classList.add('xl-ro');
      v.td[a] = td; tr.appendChild(td);
    }
    tb.appendChild(tr);
  }
  t.appendChild(tb);
  v.table = t;
  this.setTableWidth(v);
  if (v.other) { t.setAttribute('aria-label', 'Sheet “' + v.name + '” (read-only)'); }
};
Sim.prototype.setTableWidth = function (v) {
  var total = 0; for (var c = v.rg.c1; c <= v.rg.c2; c++) total += v.width[c];
  v.table.style.width = 'calc(' + total + 'em + 2.6rem)';       // the columns' widths, not the content's (texts run over empty cells)
};
/* Goal Seek dialog: Set cell / To value / By changing cell, then a status line with OK / Cancel */
Sim.prototype.buildGoalSeek = function () {
  var self = this, p = el('div', 'xl-gs'); p.hidden = true;
  p.appendChild(el('p', 'xl-gs-t', 'Goal Seek'));
  function field(lbl, cls) { var l = el('label', 'xl-gs-f'); l.appendChild(el('span', '', lbl)); var i = el('input', cls); i.setAttribute('autocomplete', 'off'); i.setAttribute('autocapitalize', 'off'); i.spellcheck = false; l.appendChild(i); p.appendChild(l); return i; }
  this.gsSet = field('Set cell:', 'xl-gs-set'); this.gsTo = field('To value:', 'xl-gs-to'); this.gsCh = field('By changing cell:', 'xl-gs-ch');
  var row = el('div', 'xl-gs-b'); this.gsOk = btn('OK', 'xl-primary'); this.gsCancel = btn('Cancel'); row.appendChild(this.gsOk); row.appendChild(this.gsCancel); p.appendChild(row);
  this.gsMsg = el('p', 'xl-gs-m'); this.gsMsg.setAttribute('aria-live', 'polite'); p.appendChild(this.gsMsg);
  [this.gsSet, this.gsTo, this.gsCh].forEach(function (i) {
    i.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') { ev.preventDefault(); self.goalSeekRun(); } else if (ev.key === 'Escape') { ev.preventDefault(); self.goalSeekClose(false); } });
  });
  this.gsOk.addEventListener('click', function () { if (self.gsPending) self.goalSeekClose(true); else self.goalSeekRun(); });
  this.gsCancel.addEventListener('click', function () { self.goalSeekClose(false); });
  return p;
};
Sim.prototype.goalSeekOpen = function () {
  if (this.editing && !this.commit(0, 0)) return;
  if (!this.gsPanel.hidden) { this.goalSeekClose(false); return; }
  this.showView(0);
  this.gsPanel.hidden = false; this.gsPending = null; this.gsMsg.textContent = '';
  this.gsOk.textContent = 'OK'; this.gsCancel.textContent = 'Cancel';
  this.gsSet.value = X.addr(this.act.r, this.act.c);
  this.gsSet.focus();
};
Sim.prototype.goalSeekRun = function () {
  var clean = function (t) { return String(t || '').replace(/\$/g, '').trim().toUpperCase(); };
  var set = clean(this.gsSet.value), ch = clean(this.gsCh.value), to = X.textToNumber(String(this.gsTo.value || ''), this.loc);
  var ps = X.parseAddr(set), pc = X.parseAddr(ch);
  if (!ps || !this.inRange(ps.r, ps.c)) { this.gsMsg.textContent = 'Set cell: enter the address of a cell with a formula, e.g. D24.'; return; }
  if (to === null) { this.gsMsg.textContent = 'To value: enter a number' + (this.loc === 'en' ? ' (decimal point, e.g. 0.5).' : ' (decimal comma, e.g. 0,5).'); return; }
  if (!pc || !this.inRange(pc.r, pc.c)) { this.gsMsg.textContent = 'By changing cell: enter the address of a cell with a number to change.'; return; }
  var r = X.goalSeek(this.exForLoc(), this.inputs, this.user, set, to, ch);
  if (!r.ok) { this.gsMsg.textContent = 'Goal Seek with cell ' + set + ': ' + r.reason + '.'; return; }
  this.gsPending = { inputs: this.inputs, user: JSON.parse(JSON.stringify(this.user)) };
  this.pushUndo();
  if (r.given) { var inp = Object.assign({}, this.inputs || {}); inp[ch] = r.x; this.inputs = inp; }
  else this.user[ch] = X.fmtGeneral(r.x, this.loc);
  this.marks = {}; this.rebuildSheet(); this.save(); this.render();
  this.gsMsg.textContent = 'Goal Seek with cell ' + set + ' found a solution. Target value: ' + X.fmtGeneral(to, this.loc) +
    ', current value: ' + this.sheet.text(ps.r, ps.c) + '; ' + ch + ' = ' + this.sheet.text(pc.r, pc.c) + '.';
  this.gsOk.textContent = 'Keep'; this.gsCancel.textContent = 'Restore';
};
Sim.prototype.goalSeekClose = function (keep) {
  if (this.gsPending && !keep) {
    this.inputs = this.gsPending.inputs; this.user = this.gsPending.user;
    this.marks = {}; this.rebuildSheet(); this.save(); this.render();
  }
  this.gsPending = null; this.gsPanel.hidden = true;
  try { this.wrap.focus(); } catch (e) { /* ignore */ }
};
Sim.prototype.colWidths = function (v) {
  var w = {}, rg = v.rg;
  for (var c = rg.c1; c <= rg.c2; c++) w[c] = 6.5;
  if (v.cols) {                                       // the workbook's widths (em)
    for (var c2 = rg.c1; c2 <= rg.c2; c2++) { var x = v.cols[X.colName(c2)]; if (x) w[c2] = x; }
    return w;
  }
  Object.keys(v.cells).forEach(function (a) {
    var p = X.parseAddr(a), g = v.cells[a];
    if (v.coveredBy && v.coveredBy[a]) return;
    var len = typeof g === 'string' ? g.length * 0.55 + 1 : 7.5;
    w[p.c] = Math.max(w[p.c], Math.min(len, 17));
  });
  Object.keys(v.answers).forEach(function (a) { var p = X.parseAddr(a); w[p.c] = Math.max(w[p.c], 8.5); });
  return w;
};

/* ------------------------------------------------------------- geometry
   Positions in the sheet's own coordinates (inside .xl-wrap, scroll included), from the column and row headers:
   a column header is sticky only to the top and a row header only to the left, so their other offset is the real one. */
Sim.prototype.colBox = function (v, c) { var th = v.ch[c]; return th ? { x0: th.offsetLeft, x1: th.offsetLeft + th.offsetWidth } : null; };
Sim.prototype.rowBox = function (v, r) { var th = v.rh[r]; return th ? { y0: th.offsetTop, y1: th.offsetTop + th.offsetHeight } : null; };
Sim.prototype.rectOf = function (v, r1, c1, r2, c2) {          // the frame of a block of cells, or null
  var a = this.colBox(v, Math.min(c1, c2)), b = this.colBox(v, Math.max(c1, c2)), p = this.rowBox(v, Math.min(r1, r2)), q = this.rowBox(v, Math.max(r1, r2));
  if (!a || !b || !p || !q) return null;
  return { x: a.x0, y: p.y0, w: b.x1 - a.x0, h: q.y1 - p.y0 };
};
Sim.prototype.cellRect = function (v, r, c) {                   // a cell, a merged cell as a whole
  var g = v.mergeAt[X.addr(r, c)];
  return g ? this.rectOf(v, g.r1, g.c1, g.r2, g.c2) : this.rectOf(v, r, c, r, c);
};
Sim.prototype.heads = function (v) { return { w: v.corner.offsetWidth, h: v.corner.offsetHeight }; };
/* the visible part of the cells (without the sticky headers), in the window's coordinates */
Sim.prototype.dataBox = function () {
  var w = this.wrap, b = w.getBoundingClientRect(), h = this.heads(this.views[this.view]);
  var L = b.left + w.clientLeft, T = b.top + w.clientTop;
  return { l: L + h.w, t: T + h.h, r: L + w.clientWidth, b: T + w.clientHeight, L: L, T: T };
};
/* the cell under a point of the window; clamp: a point outside the visible cells counts as the nearest visible cell */
Sim.prototype.cellAtXY = function (x, y, view, clamp) {
  var v = this.views[view === undefined ? this.view : view], db = this.dataBox(), w = this.wrap;
  if (clamp) { x = Math.max(db.l + 1, Math.min(db.r - 2, x)); y = Math.max(db.t + 1, Math.min(db.b - 2, y)); }
  var cx = x - db.L + w.scrollLeft, cy = y - db.T + w.scrollTop, rg = v.rg, c, r, bx;
  for (c = rg.c1; c <= rg.c2; c++) { bx = this.colBox(v, c); if (cx < bx.x1) break; }
  if (c > rg.c2) { if (!clamp) return null; c = rg.c2; }
  if (!clamp && cx < this.colBox(v, rg.c1).x0) return null;
  for (r = rg.r1; r <= rg.r2; r++) { bx = this.rowBox(v, r); if (cy < bx.y1) break; }
  if (r > rg.r2) { if (!clamp) return null; r = rg.r2; }
  if (!clamp && cy < this.rowBox(v, rg.r1).y0) return null;
  return { r: r, c: c, v: view === undefined ? this.view : view };
};
Sim.prototype.place = function (n, rc) {
  if (!rc) { n.hidden = true; return; }
  n.hidden = false; n.style.left = rc.x + 'px'; n.style.top = rc.y + 'px'; n.style.width = rc.w + 'px'; n.style.height = rc.h + 'px';
};

/* ------------------------------------------------------------- render */
/* a text runs over the empty cells to its right, like in Excel, up to the first cell with something in it */
Sim.prototype.paintCell = function (v, sheet, a, td, txt, isStr) {
  var p = X.parseAddr(a), room = 0;
  if (isStr && txt && !v.mergeAt[a] && !(this.editing && v === this.views[0] && p.r === this.act.r && p.c === this.act.c)) {
    room = v.width[p.c];
    for (var c = p.c + 1; c <= v.rg.c2; c++) {
      var b = X.addr(p.r, c), cell = sheet.cell(p.r, c);
      if (v.answers[b] || v.coveredBy[b] || (cell && cell.kind !== 'blank') || (v === this.views[0] && this.user[b] !== undefined)) break;
      room += v.width[c];
    }
  }
  td.classList.toggle('xl-ovf', room > v.width[p.c]);
  if (room > v.width[p.c]) {
    var sp = td.firstChild && td.firstChild.className === 'xl-ovt' ? td.firstChild : null;
    if (!sp) { td.textContent = ''; sp = el('span', 'xl-ovt'); td.appendChild(sp); }
    sp.textContent = txt; sp.style.maxWidth = (room - 0.8) + 'em';
  } else td.textContent = txt;
};
Sim.prototype.render = function () {
  var s = this.sheet, self = this, v0 = this.views[0];
  Object.keys(this.td).forEach(function (a) {
    var td = self.td[a], r = +td.dataset.r, c = +td.dataset.c;
    var val = s.value(r, c), here = self.editing && r === self.act.r && c === self.act.c;
    var cell = s.cell(r, c), asF = self.showF && cell && cell.kind === 'formula';
    var txt = here ? self.fbar.value : asF ? s.input(r, c) : s.text(r, c);
    self.paintCell(v0, s, a, td, txt, typeof val === 'string' || asF);
    td.classList.toggle('n', typeof val === 'number' && !here && !asF);
    td.classList.toggle('xl-err', X.isErr(val) && !asF);
    td.classList.toggle('xl-ok', self.marks[a] === true && !self.partMarks[a]);
    td.classList.toggle('xl-part', self.marks[a] === true && !!self.partMarks[a]);
    td.classList.toggle('xl-bad', self.marks[a] === false);
    td.classList.toggle('xl-txt', typeof val === 'string' && !!self.ex.answers[a]);
    td.classList.toggle('xl-new', self.isNew && !!(self.ex.vary || {})[a]);
  });
  this.views.forEach(function (v) {                    // other sheets: values in the current notation
    if (!v.other) return;
    var o = s.ext[String(v.name).toLowerCase()]; if (!o) return;
    Object.keys(v.td).forEach(function (a) {
      var td = v.td[a], r = +td.dataset.r, c = +td.dataset.c, val = o.value(r, c);
      self.paintCell(v, o, a, td, o.text(r, c), typeof val === 'string');
      td.classList.toggle('n', typeof val === 'number');
    });
  });
  this.renderSel();
  this.locB.textContent = 'Notation: ' + (this.loc === 'en' ? ',  .' : ';  ,');
  this.renderBar();
  this.okB.disabled = this.cancelB.disabled = !this.editing;
  this.redoB.disabled = !this.redo.length;
  var circ = s.circular;
  if (circ.length) this.say('Circular reference: ' + circ.join(', ') + ' — the formula refers to itself (perhaps indirectly). A spreadsheet shows 0 here.', 'warn');
  this.showNew();
  this.progress();
  if (this.fh) this.fh.update();
};
Sim.prototype.renderBar = function () {
  var v = this.views[this.view];
  if (this.view === 0) {
    if (!this.editing) { this.fbar.value = this.sheet.input(this.act.r, this.act.c); this.fbar.readOnly = this.isLocked(this.act.r, this.act.c); }
    if (document.activeElement !== this.nameBox && !(this.dg && this.dg.size)) this.nameBox.value = X.addr(this.act.r, this.act.c);
  } else {
    var a = v.act || { r: v.rg.r1, c: v.rg.c1 }, o = this.sheet.ext[String(v.name).toLowerCase()];
    if (!this.editing) { this.fbar.value = o ? o.input(a.r, a.c) : ''; this.fbar.readOnly = true; }
    if (document.activeElement !== this.nameBox) this.nameBox.value = X.addr(a.r, a.c);
  }
  this.renderStatus();
};
/* the references of the formula being written: [{r1,c1,r2,c2,k}] on the sheet shown, k = colour (one per distinct text) */
Sim.prototype.formulaRefs = function () {
  var out = [], self = this, vname = this.views[this.view].name, seen = {}, n = 0;
  if (!this.editing || this.fbar.value[0] !== '=') return out;
  var toks = []; try { toks = X.tokenize(this.fbar.value.slice(1), this.loc); } catch (e) { toks = []; }
  var mine = function (t) { return self.view === 0 ? (!t.sheet || X.sameSheet(t.sheet, vname)) : (t.sheet && X.sameSheet(t.sheet, vname)); };
  for (var i = 0; i < toks.length; i++) {
    var t = toks[i]; if (t.t !== 'ref') continue;
    var u = toks[i + 1] && toks[i + 1].t === 'op' && toks[i + 1].v === ':' && toks[i + 2] && toks[i + 2].t === 'ref' ? toks[i + 2] : null;
    var key = (t.s + (u ? ':' + u.s : '')).replace(/\$/g, '').toUpperCase();
    if (!(key in seen)) seen[key] = n++;
    if (mine(t)) out.push({ r1: Math.min(t.r, u ? u.r : t.r), c1: Math.min(t.c, u ? u.c : t.c), r2: Math.max(t.r, u ? u.r : t.r), c2: Math.max(t.c, u ? u.c : t.c), k: seen[key] % REF_COLORS.length });
    if (u) i += 2;
  }
  return out;
};
Sim.prototype.renderSel = function () {
  var self = this, v = this.views[this.view];
  var fr = this.formulaRefs(), refs = {};
  fr.forEach(function (q) { for (var rr = q.r1; rr <= q.r2; rr++) for (var cc = q.c1; cc <= q.c2; cc++) refs[X.addr(rr, cc)] = true; });
  var hs = {}, vs = {};
  if (this.view === 0) {
    var r1 = Math.min(this.anchor.r, this.ext.r), r2 = Math.max(this.anchor.r, this.ext.r);
    var c1 = Math.min(this.anchor.c, this.ext.c), c2 = Math.max(this.anchor.c, this.ext.c);
    this.sel = { r1: r1, r2: r2, c1: c1, c2: c2 };
    Object.keys(this.td).forEach(function (a) {
      var td = self.td[a], r = +td.dataset.r, c = +td.dataset.c;
      var inSel = r >= r1 && r <= r2 && c >= c1 && c <= c2;
      td.classList.toggle('xl-act', r === self.act.r && c === self.act.c);
      td.classList.toggle('xl-sel', inSel && !(r1 === r2 && c1 === c2) && !(r === self.act.r && c === self.act.c));
      td.classList.toggle('xl-ref', !!refs[a]);
      td.setAttribute('aria-selected', inSel ? 'true' : 'false');
    });
    for (var rr = r1; rr <= r2; rr++) hs[rr] = true;
    for (var cc = c1; cc <= c2; cc++) vs[cc] = true;
    this.place(this.oSel, this.rectOf(v, r1, c1, r2, c2));
    this.oSel.classList.toggle('xl-o-one', r1 === r2 && c1 === c2);
    if (this.oSel.classList.contains('xl-o-one')) this.place(this.oSel, this.cellRect(v, r1, c1));
    var sr = this.oSel.hidden ? null : { x: parseFloat(this.oSel.style.left), y: parseFloat(this.oSel.style.top), w: parseFloat(this.oSel.style.width), h: parseFloat(this.oSel.style.height) };
    if (sr && !this.editing) {
      this.handle.style.display = 'block';
      this.handle.style.left = (sr.x + sr.w - 4) + 'px';
      this.handle.style.top = (sr.y + sr.h - 4) + 'px';
    } else this.handle.style.display = 'none';
  } else {
    var act = v.act;
    Object.keys(v.td).forEach(function (a) {
      var td = v.td[a], r = +td.dataset.r, c = +td.dataset.c;
      td.classList.toggle('xl-act', !!act && r === act.r && c === act.c);
      td.classList.toggle('xl-ref', !!refs[a]);
    });
    if (act) { hs[act.r] = true; vs[act.c] = true; }
    this.place(this.oSel, act ? this.cellRect(v, act.r, act.c) : null); this.oSel.classList.add('xl-o-one');
    this.handle.style.display = 'none';
  }
  Object.keys(v.rh).forEach(function (r) { v.rh[r].classList.toggle('xl-hs', !!hs[r]); });
  Object.keys(v.ch).forEach(function (c) { v.ch[c].classList.toggle('xl-hs', !!vs[c]); });
  /* coloured frames of the formula's references, as Excel draws them */
  while (this.oRefs.length < fr.length) { var d = el('div', 'xl-o-ref'); this.ovl.appendChild(d); this.oRefs.push(d); }
  this.oRefs.forEach(function (d, i) {
    var q = fr[i];
    if (!q) { d.hidden = true; return; }
    self.place(d, q.r1 === q.r2 && q.c1 === q.c2 ? self.cellRect(v, q.r1, q.c1) : self.rectOf(v, q.r1, q.c1, q.r2, q.c2));
    d.style.borderColor = REF_COLORS[q.k]; d.style.background = REF_COLORS[q.k] + '14';
  });
  /* the copy marquee */
  var cl = Sim.clip;
  if (cl && cl.owner === this && cl.marquee && this.view === 0) { this.place(this.oCopy, this.rectOf(v, cl.r, cl.c, cl.r + cl.cells.length - 1, cl.c + cl.cells[0].length - 1)); }
  else this.oCopy.hidden = true;
  this.syncEd();
  this.renderStatus();
};
/* status bar: Ready / Enter / Edit / Point / End Mode; Average, Count, Sum of a selection of more than one cell */
Sim.prototype.renderStatus = function () {
  if (!this.sMode) return;
  var m = !this.editing ? (this.endMode ? 'End Mode' : 'Ready') : (this.pointing ? 'Point' : MODE_TXT[this.emode] || 'Enter');
  if (this.editing && this.fh && (this.fh.A || this.fh.I)) m = MODE_TXT.edit;
  this.sMode.textContent = m;
  var s = this.sel, txt = '';
  if (this.view === 0 && s && !(s.r1 === s.r2 && s.c1 === s.c2)) {
    var n = 0, k = 0, sum = 0, fmt = null;
    for (var r = s.r1; r <= s.r2; r++) for (var c = s.c1; c <= s.c2; c++) {
      if (this.views[0].coveredBy[X.addr(r, c)]) continue;
      var cell = this.sheet.cell(r, c), val = this.sheet.value(r, c);
      if (!cell || cell.kind === 'blank' || val === '' || val === null || val === undefined) continue;
      n++;
      if (typeof val === 'number') { k++; sum += val; if (fmt === null) fmt = cell.fmt || ''; }
    }
    if (n > 1 || k) {
      var f = function (x) { return X.display(x, fmt && !X.isDateFmt(fmt) ? fmt : '', this.loc); }.bind(this);
      txt = (k ? 'Average: ' + f(sum / k) + '    ' : '') + 'Count: ' + n + (k ? '    Sum: ' + f(sum) : '');
    }
  }
  this.sStat.textContent = txt;
};
/* a label cut off at its column edge shows its whole text on hover */
Sim.prototype.markCutLabels = function () {
  var self = this;
  this.views.forEach(function (v) {
    Object.keys(v.cells).forEach(function (a) {
      var td = v.td[a]; if (!td || typeof v.cells[a] !== 'string' || v.mergeAt[a]) return;
      var inner = td.firstChild && td.firstChild.className === 'xl-ovt' ? td.firstChild : td;
      if (inner.scrollWidth > inner.clientWidth + 1) td.title = v.cells[a]; else td.removeAttribute('title');
    });
  });
};
/* "New numbers": the changed inputs are marked and listed with their labels */
Sim.prototype.labelOf = function (a) {
  var ex = this.ex, cells = ex.cells, rg = this.rg, p = X.parseAddr(a), texts = [], lab;
  for (var c = rg.c1; c < p.c; c++) { var t = cells[X.addr(p.r, c)]; if (typeof t === 'string' && t !== '–') texts.push(t); }
  if (!texts.length) lab = a;
  else if (texts.length === 1) lab = texts[0];
  else {
    var ab = texts[texts.length - 1];
    lab = texts[0].toLowerCase().indexOf(ab.toLowerCase()) >= 0 ? texts[0] : texts[0] + (/\(/.test(texts[0]) ? ', ' + ab : ' (' + ab + ')');
  }
  for (var r = p.r - 1; r >= Math.max(rg.r1, p.r - 6); r--) {      // the column's heading right above (a table), if any
    var h = cells[X.addr(r, p.c)];
    if (h === undefined && !ex.answers[X.addr(r, p.c)]) continue;
    if (typeof h === 'string' && (ex.styles || {})[X.addr(r, p.c)] === 'h2' && h !== 'Value') lab += ' – ' + h.toLowerCase();
    break;
  }
  return lab;
};
Sim.prototype.showNew = function () {
  var self = this, varied = Object.keys(this.ex.vary || {});
  if (!this.isNew || !varied.length) { this.newNote.hidden = true; return; }
  this.newNote.innerHTML = '';
  this.newNote.appendChild(el('b', '', 'New numbers: '));
  this.newNote.appendChild(document.createTextNode(varied.map(function (a) { var p = X.parseAddr(a); return self.labelOf(a) + ' = ' + self.sheet.text(p.r, p.c); }).join(' · ') +
    '. The task above the sheet applies with these numbers; Reset restores the original ones.'));
  this.newNote.hidden = false;
};
Sim.prototype.say = function (txt, kind) { this.msg.textContent = txt || ''; this.msg.className = 'xl-msg' + (kind ? ' xl-' + kind : ''); };
Sim.prototype.isLocked = function (r, c) { var cell = this.sheet.cell(r, c); return !!(cell && cell.locked); };
Sim.prototype.inRange = function (r, c) { return r >= this.rg.r1 && r <= this.rg.r2 && c >= this.rg.c1 && c <= this.rg.c2; };
Sim.prototype.scrollTo = function (r, c, view) {
  var v = this.views[view === undefined ? this.view : view], rc = this.cellRect(v, r, c); if (!rc) return;
  var w = this.wrap, h = this.heads(v);
  if (rc.x - h.w < w.scrollLeft) w.scrollLeft = Math.max(0, rc.x - h.w);
  else if (rc.x + rc.w > w.scrollLeft + w.clientWidth) w.scrollLeft = Math.min(rc.x - h.w, rc.x + rc.w - w.clientWidth + 2);
  if (rc.y - h.h < w.scrollTop) w.scrollTop = Math.max(0, rc.y - h.h);
  else if (rc.y + rc.h > w.scrollTop + w.clientHeight) w.scrollTop = rc.y + rc.h - w.clientHeight + 2;
};
/* show one sheet (tab); the other sheets are read-only */
Sim.prototype.showView = function (k) {
  if (k === this.view) return;
  var self = this;
  this.view = k;
  this.views.forEach(function (v, j) {
    v.table.hidden = j !== k;
    if (v.tab) { v.tab.classList.toggle('xl-tab-on', j === k); v.tab.setAttribute('aria-selected', j === k ? 'true' : 'false'); }
  });
  if (k && !this.views[k].act) this.views[k].act = { r: this.views[k].rg.r1, c: this.views[k].rg.c1 };
  this.wrap.scrollLeft = 0; this.wrap.scrollTop = 0;
  this.renderSel(); this.renderBar();
  if (k) this.say('Sheet “' + this.views[k].name + '” is read-only' + (this.editing ? ' — click a cell to insert it into the formula, Enter confirms the formula.' : '; write formulas on the sheet “' + this.views[0].name + '”.'), '');
  else if (!this.editing) this.say('');
  else this.scrollTo(this.act.r, this.act.c, 0);
  setTimeout(function () { self.markCutLabels(); }, 0);
};

/* ------------------------------------------------------------ selection */
Sim.prototype.anchorOf = function (r, c) {             // a covered cell of a merged range → its first cell
  var a = this.views[0].coveredBy[X.addr(r, c)]; if (!a) return { r: r, c: c };
  var p = X.parseAddr(a); return { r: p.r, c: p.c };
};
Sim.prototype.clampR = function (r) { return Math.max(this.rg.r1, Math.min(this.rg.r2, r)); };
Sim.prototype.clampC = function (c) { return Math.max(this.rg.c1, Math.min(this.rg.c2, c)); };
/* select a cell (extend: only the other corner of the selection moves, the active cell stays — Shift+click, Shift+arrow) */
Sim.prototype.select = function (r, c, extend, noScroll) {
  r = this.clampR(r); c = this.clampC(c);
  var q = this.anchorOf(r, c); r = q.r; c = q.c;
  if (extend) this.ext = { r: r, c: c };
  else { this.act = { r: r, c: c }; this.anchor = { r: r, c: c }; this.ext = { r: r, c: c }; this.tabCol = null; }
  this.render(); if (!noScroll) this.scrollTo(r, c, 0);
};
Sim.prototype.selectBlock = function (r1, c1, r2, c2, act) {   // anchor (r1,c1) … ext (r2,c2); act defaults to the anchor
  this.anchor = { r: this.clampR(r1), c: this.clampC(c1) }; this.ext = { r: this.clampR(r2), c: this.clampC(c2) };
  this.act = act || { r: this.anchor.r, c: this.anchor.c }; this.tabCol = null;
  this.render();
};
Sim.prototype.move = function (dr, dc, extend) {        // arrow keys: over a merged range in one step
  var base = extend ? this.ext : this.act;
  var g = this.views[0].mergeAt[X.addr(base.r, base.c)];
  var c = base.c + dc;
  if (dc > 0 && g) c = g.c2 + 1;
  if (c > this.rg.c2) c = base.c;
  this.select(base.r + dr, c, extend);
};
Sim.prototype.filled = function (r, c) {                 // something in the cell (Ctrl+arrow, AutoFill, AutoSum)
  if (!this.inRange(r, c)) return false;
  var cell = this.sheet.cell(r, c);
  return !!(cell && cell.kind !== 'blank') || this.user[X.addr(r, c)] !== undefined;
};
/* Ctrl+arrow: to the edge of the block of filled cells, or to the next filled cell, or to the edge of the sheet */
Sim.prototype.jump = function (from, mv, view) {
  var v = this.views[view || 0], rg = v.rg, self = this, r = from.r, c = from.c;
  var has = view ? function (rr, cc) { var o = self.sheet.ext[String(v.name).toLowerCase()], x = o && o.cell(rr, cc); return !!(x && x.kind !== 'blank'); }
    : function (rr, cc) { return self.filled(rr, cc); };
  var inR = function (rr, cc) { return rr >= rg.r1 && rr <= rg.r2 && cc >= rg.c1 && cc <= rg.c2; };
  var nr = r + mv[0], nc = c + mv[1];
  if (!inR(nr, nc)) return { r: r, c: c };
  if (has(r, c) && has(nr, nc)) {
    while (inR(nr + mv[0], nc + mv[1]) && has(nr + mv[0], nc + mv[1])) { nr += mv[0]; nc += mv[1]; }
    return { r: nr, c: nc };
  }
  while (inR(nr, nc) && !has(nr, nc)) { nr += mv[0]; nc += mv[1]; }
  if (!inR(nr, nc)) { nr -= mv[0]; nc -= mv[1]; }
  return { r: nr, c: nc };
};
Sim.prototype.lastUsed = function () {                 // Ctrl+End
  var r2 = this.rg.r1, c2 = this.rg.c1;
  for (var r = this.rg.r1; r <= this.rg.r2; r++) for (var c = this.rg.c1; c <= this.rg.c2; c++) if (this.filled(r, c)) { r2 = Math.max(r2, r); c2 = Math.max(c2, c); }
  return { r: r2, c: c2 };
};
Sim.prototype.pageRows = function () {
  var v = this.views[this.view], h = this.rowBox(v, v.rg.r1); var rowH = h ? h.y1 - h.y0 : 28;
  return Math.max(1, Math.floor((this.wrap.clientHeight - this.heads(v).h) / rowH) - 1);
};
Sim.prototype.pageCols = function () {
  var v = this.views[this.view], c = this.colBox(v, v.rg.c1); var colW = c ? c.x1 - c.x0 : 80;
  return Math.max(1, Math.floor((this.wrap.clientWidth - this.heads(v).w) / colW) - 1);
};
/* Enter / Tab inside a selection of more cells: the active cell walks through it (rows for Tab, columns for Enter) */
Sim.prototype.stepIn = function (dr, dc) {
  var s = this.sel, r = this.act.r, c = this.act.c;
  if (dc) {
    c += dc;
    if (c > s.c2) { c = s.c1; r++; if (r > s.r2) r = s.r1; } else if (c < s.c1) { c = s.c2; r--; if (r < s.r1) r = s.r2; }
  } else {
    r += dr;
    if (r > s.r2) { r = s.r1; c++; if (c > s.c2) c = s.c1; } else if (r < s.r1) { r = s.r2; c--; if (c < s.c1) c = s.c2; }
  }
  this.act = { r: r, c: c }; this.renderSel(); this.renderBar(); this.scrollTo(r, c, 0);
};
Sim.prototype.multi = function () { var s = this.sel; return !!s && !(s.r1 === s.r2 && s.c1 === s.c2); };
/* Enter (dr = ±1) and Tab (dc = ±1) after an entry or on the sheet, as Excel moves */
Sim.prototype.advance = function (dr, dc) {
  if (this.multi()) { this.stepIn(dr, dc); return; }
  if (dc) { if (this.tabCol === null) this.tabCol = this.act.c; var tc = this.tabCol; this.move(0, dc); this.tabCol = tc; return; }
  if (dr > 0 && this.tabCol !== null) { var col = this.tabCol; this.select(this.act.r + 1, col); return; }   // Tab, Tab, Enter: back under the first column
  this.move(dr, 0);
};

/* ------------------------------------------------------------ editing */
/* how: {in: 'cell' | 'bar', mode: 'enter' | 'edit'}. Typing starts Enter mode in the cell; F2 and a double click Edit mode;
   on a touch screen the entry is written in the formula bar (the keyboard of the iPad covers the sheet otherwise). */
Sim.prototype.startEdit = function (text, keepFocus, how) {
  how = how || {};
  if (this.view !== 0) { this.say('Sheet “' + this.views[this.view].name + '” is read-only — write the formula on the sheet “' + this.views[0].name + '”.', 'warn'); return false; }
  if (this.isLocked(this.act.r, this.act.c)) { this.say('Cell ' + X.addr(this.act.r, this.act.c) + ' holds given data — it is locked. Write into yellow or empty cells.', 'warn'); return false; }
  this.hideMenu();
  this.editing = true; this.pointing = null; this.endMode = false;
  this.editIn = how.in || (this.lastPT === 'touch' ? 'bar' : 'cell');
  this.emode = how.mode || 'enter';
  if (text !== '' && Sim.clip && Sim.clip.owner === this) Sim.clip.marquee = false;      // Excel drops the marquee when you type
  this.fbar.readOnly = false;
  this.fbar.value = text;
  this.say('');
  try { this.fbar.setSelectionRange(text.length, text.length); } catch (e) {}
  this.render();
  if (!keepFocus) { this.fbar.focus(); try { this.edEl().setSelectionRange(text.length, text.length); } catch (e) {} }
  return true;
};
Sim.prototype.edEl = function () { return this.editing && this.editIn === 'cell' && this.view === 0 && !this.ced.hidden ? this.ced : this.fbar; };
/* the cell editor follows the formula bar (value, caret, size); the formula bar is the one all the logic reads */
Sim.prototype.syncEd = function () {
  var e = this.ced;
  if (!e) return;
  var on = this.editing && this.editIn === 'cell' && this.view === 0;
  if (!on) { if (!e.hidden) { var had = document.activeElement === e; e.hidden = true; if (had && this.editing) this.realFocus(); } return; }
  var v = this.views[0], rc = this.cellRect(v, this.act.r, this.act.c); if (!rc) return;
  e.hidden = false;
  if (e.value !== this.fbar.value) e.value = this.fbar.value;
  e.readOnly = this.fbar.readOnly;
  var fs = this.fbar.selectionStart, fe = this.fbar.selectionEnd;
  if (fs != null && (e.selectionStart !== fs || e.selectionEnd !== fe)) { try { e.setSelectionRange(fs, fe); } catch (er) {} }
  if (!this.cv) this.cv = document.createElement('canvas');
  var g = this.cv.getContext('2d'), cs = window.getComputedStyle(e);
  g.font = cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
  var need = g.measureText(e.value).width + 16, maxW = this.wrap.scrollLeft + this.wrap.clientWidth - rc.x - 2;
  e.style.left = rc.x + 'px'; e.style.top = rc.y + 'px'; e.style.height = rc.h + 'px';
  e.style.width = Math.max(rc.w, Math.min(need, Math.max(rc.w, maxW))) + 'px';
  var td = this.td[X.addr(this.act.r, this.act.c)];
  if (td) { var cst = window.getComputedStyle(td); e.style.textAlign = 'left'; e.style.backgroundColor = cst.backgroundColor === 'rgba(0, 0, 0, 0)' ? '' : cst.backgroundColor; }
};
Sim.prototype.barFromEd = function () {                 // what was typed in the cell → the formula bar
  var e = this.ced, b = this.fbar;
  if (b.value !== e.value) b.value = e.value;
  try { b.setSelectionRange(e.selectionStart, e.selectionEnd, e.selectionDirection || 'none'); } catch (er) {}
};
Sim.prototype.commit = function (dr, dc, opts) {
  opts = opts || {};
  if (this.fh && (this.fh.A || this.fh.I)) this.fh.closeAll();
  if (!this.editing) return true;
  var a = X.addr(this.act.r, this.act.c), text = X.normalizeInput(this.fbar.value, this.loc);
  var probe = X.buildSheet(this.exForLoc(), this.inputs, {}, false);
  var err = probe.setInput(this.act.r, this.act.c, text);
  if (err) {
    this.say('There is a problem with this formula: ' + err.message + '.', 'err');
    this.fbar.focus();
    return false;
  }
  this.pushUndo();
  if (opts.all && this.multi()) {                        // Ctrl+Enter: the same entry in every cell of the selection (references shift)
    var s = this.sel, skipped = 0;
    for (var r = s.r1; r <= s.r2; r++) for (var c = s.c1; c <= s.c2; c++) {
      var b = X.addr(r, c);
      if (this.isLocked(r, c) || this.views[0].coveredBy[b]) { if (r !== this.act.r || c !== this.act.c) skipped++; continue; }
      var t = text && text[0] === '=' ? X.shiftFormula(text, r - this.act.r, c - this.act.c, this.loc) : text;
      if (t === '') delete this.user[b]; else this.user[b] = t;
      delete this.marks[b];
    }
    if (skipped) this.say('Nothing was pasted into ' + skipped + ' locked cell(s) with given data.', 'warn');
  } else {
    if (text === '') delete this.user[a]; else this.user[a] = text;
    delete this.marks[a];
  }
  this.editing = false; this.pointing = null;
  this.showView(0);
  this.rebuildSheet(); this.save();
  if (!opts.all) this.say('');
  if (opts.adv) this.advance(dr, dc);
  else if (dr || dc) this.move(dr || 0, dc || 0); else this.render();
  this.wrap.focus({ preventScroll: true });
  return true;
};
Sim.prototype.cancel = function () {
  if (this.fh && (this.fh.A || this.fh.I)) this.fh.closeAll();
  if (!this.editing) return;
  this.editing = false; this.pointing = null; this.showView(0); this.say(''); this.render(); this.wrap.focus({ preventScroll: true });
};
/* can a click or an arrow put a reference at the caret? After =, (, the separator and operators — as Excel's Point mode */
Sim.prototype.canPoint = function () {
  var v = this.fbar.value; if (v[0] !== '=') return false;
  if (this.pointing) return true;
  var pos = this.fbar.selectionStart == null ? v.length : this.fbar.selectionStart;
  var before = v.slice(0, pos).replace(/\s+$/, '');
  var ch = before[before.length - 1];
  if (!ch) return false;
  var q = 0; for (var i = 0; i < before.length; i++) if (before[i] === '"') q++;
  if (q % 2) return false;                               // inside a text in quotes
  return '=(+-*/^&<>:'.indexOf(ch) >= 0 || ch === this.sep();
};
/* insert a reference at the caret (or replace the one just inserted); a cell of another sheet gets its name: 'Task 9'!C22 */
Sim.prototype.insertRef = function (a1, a2, view, from, to) {
  view = view || 0;
  var v = this.fbar.value, start, end;
  if (this.pointing) { start = this.pointing.start; end = this.pointing.end; }
  else { start = end = (this.fbar.selectionStart == null ? v.length : this.fbar.selectionStart); }
  var txt = (view ? X.sheetPrefix(this.views[view].name) : '') + a1 + (a2 && a2 !== a1 ? ':' + a2 : '');
  this.fbar.value = v.slice(0, start) + txt + v.slice(end);
  var p1 = X.parseAddr(a1), p2 = X.parseAddr(a2 || a1);
  this.pointing = { start: start, end: start + txt.length, addr: a1, view: view, from: from || p1, to: to || p2 };
  try { this.fbar.setSelectionRange(start + txt.length, start + txt.length); } catch (e) {}
  if (view) { this.views[view].act = { r: (to || p2).r, c: (to || p2).c }; }
  this.render();
  var t = to || p2; this.scrollTo(t.r, t.c, view);
};
Sim.prototype.pointRange = function (from, to, view) {
  this.insertRef(X.addr(Math.min(from.r, to.r), Math.min(from.c, to.c)), X.addr(Math.max(from.r, to.r), Math.max(from.c, to.c)), view, from, to);
};
/* an arrow key in Point mode: moves the pointed cell; Shift extends the range; Ctrl jumps over the data */
Sim.prototype.pointKey = function (mv, shift, ctrl) {
  var vw = this.pointing ? this.pointing.view : this.view, v = this.views[vw];
  var base = this.pointing ? this.pointing.to : (vw ? (v.act || { r: v.rg.r1, c: v.rg.c1 }) : { r: this.act.r, c: this.act.c });
  var t = ctrl ? this.jump(base, mv, vw) : { r: base.r + mv[0], c: base.c + mv[1] };
  t = { r: Math.max(v.rg.r1, Math.min(v.rg.r2, t.r)), c: Math.max(v.rg.c1, Math.min(v.rg.c2, t.c)) };
  if (!vw) t = this.anchorOf(t.r, t.c);
  if (shift && this.pointing) this.pointRange(this.pointing.from, t, vw);
  else this.pointRange(t, t, vw);
};
Sim.prototype.f4 = function () {
  if (!this.editing) {
    if (this.view !== 0) this.showView(0);
    var cur = this.sheet.input(this.act.r, this.act.c);
    if (cur[0] !== '=' || !this.startEdit(cur, false, { mode: 'edit' })) { this.say('F4 toggles $ in a formula — first start a formula (=) or edit a cell with a formula.', 'warn'); return; }
  }
  var pos = this.fbar.selectionStart == null ? this.fbar.value.length : this.fbar.selectionStart;
  var r = X.cycleRef(this.fbar.value, pos, this.loc);
  if (!r) { this.say('The cursor is not at a cell reference (e.g. C9).', 'warn'); return; }
  var pt = this.pointing;
  this.fbar.value = r.text;
  if (pt && r.caret >= pt.start) this.pointing = { start: pt.start, end: r.caret, addr: pt.addr, view: pt.view, from: pt.from, to: pt.to };   // still Point mode
  else this.pointing = null;
  this.fbar.focus();
  try { this.fbar.setSelectionRange(r.caret, r.caret); } catch (e) {}
  this.render();
};
/* Alt+=: AutoSum — the numbers right above the cell (or left of it) */
Sim.prototype.autoSum = function () {
  if (this.view !== 0) return;
  var r = this.act.r, c = this.act.c, self = this;
  var num = function (rr, cc) { return self.inRange(rr, cc) && typeof self.sheet.value(rr, cc) === 'number' && self.filled(rr, cc); };
  var r0 = r - 1; while (num(r0, c)) r0--;
  var c0 = c - 1; while (num(r, c0)) c0--;
  var from, to;
  if (r0 < r - 1) { from = { r: r0 + 1, c: c }; to = { r: r - 1, c: c }; }
  else if (c0 < c - 1) { from = { r: r, c: c0 + 1 }; to = { r: r, c: c - 1 }; }
  if (!this.editing && !this.startEdit('=SUM()')) return;
  if (this.editing && this.fbar.value !== '=SUM()') { this.fbar.value = '=SUM()'; }
  try { this.fbar.setSelectionRange(5, 5); } catch (e) {}
  this.pointing = null;
  if (from) this.pointRange(from, to, 0); else this.render();
  this.emode = 'enter';
};

/* --------------------------------------------------- copy, paste, fill */
Sim.prototype.pushUndo = function () { this.undo.push(JSON.stringify(this.user)); if (this.undo.length > 100) this.undo.shift(); this.redo = []; };
Sim.prototype.doUndo = function () {
  if (this.editing) { this.cancel(); return; }
  var u = this.undo.pop(); if (!u) { this.say('Nothing to undo.', ''); return; }
  this.redo.push(JSON.stringify(this.user));
  this.user = JSON.parse(u); this.marks = {}; this.rebuildSheet(); this.save(); this.render(); this.say('Undone (Ctrl+Y redoes).', '');
};
Sim.prototype.doRedo = function () {
  if (this.editing) return;
  var u = this.redo.pop(); if (!u) { this.say('Nothing to redo.', ''); return; }
  this.undo.push(JSON.stringify(this.user));
  this.user = JSON.parse(u); this.marks = {}; this.rebuildSheet(); this.save(); this.render(); this.say('Redone.', '');
};
Sim.prototype.tsv = function (cells) { return cells.map(function (r) { return r.join('\t'); }).join('\r\n') + '\r\n'; };
Sim.prototype.copy = function (cut) {
  if (this.view !== 0) { this.say('You can copy on the sheet “' + this.views[0].name + '”.', 'warn'); return false; }
  var s = this.sel, cells = [], shown = [];
  if (cut) {
    for (var rr = s.r1; rr <= s.r2; rr++) for (var cc = s.c1; cc <= s.c2; cc++) if (this.isLocked(rr, cc)) {
      this.say('The selection contains given data (' + X.addr(rr, cc) + ') — it cannot be moved. Cut only your own cells, or use Copy.', 'warn'); return false;
    }
  }
  for (var r = s.r1; r <= s.r2; r++) {
    var row = [], txt = [];
    for (var c = s.c1; c <= s.c2; c++) { row.push(this.sheet.input(r, c)); txt.push(this.sheet.text(r, c)); }
    cells.push(row); shown.push(txt);
  }
  Sim.clip = { r: s.r1, c: s.c1, cells: cells, loc: this.loc, owner: this, cut: !!cut, marquee: true, text: this.tsv(shown) };
  var rng = X.addr(s.r1, s.c1) + (s.r1 !== s.r2 || s.c1 !== s.c2 ? ':' + X.addr(s.r2, s.c2) : '');
  this.say((cut ? 'Cut ' : 'Copied ') + rng + ' — select the destination and paste (Ctrl+V' + (cut ? '' : ' or Enter') + '); Esc cancels.', '');
  this.renderSel();
  return true;
};
Sim.prototype.pasteFrom = function (clip, tr, tc, rows, cols, opts) {
  opts = opts || {};
  var skipped = 0, R = clip.cells.length, C = clip.cells[0].length;
  rows = rows || R; cols = cols || C;
  if (!opts.noUndo) this.pushUndo();
  for (var i = 0; i < rows; i++) for (var j = 0; j < cols; j++) {
    var r = tr + i, c = tc + j; if (!this.inRange(r, c)) continue;
    if (this.isLocked(r, c) || this.views[0].coveredBy[X.addr(r, c)]) { skipped++; continue; }
    var ii = ((i % R) + R) % R, jj = ((j % C) + C) % C;
    var src = clip.cells[ii][jj], sr = clip.r + ii, sc = clip.c + jj, a = X.addr(r, c);
    var text = src;
    if (opts.values && clip.vals) text = clip.vals[ii][jj];
    else {
      if (clip.loc !== this.loc) { try { text = X.convertNotation(text, clip.loc, this.loc); } catch (e) { /* keep */ } }
      if (text && text[0] === '=' && !clip.raw) { try { text = X.shiftFormula(text, r - sr, c - sc, this.loc); } catch (e) { /* keep */ } }
    }
    if (text === '' || text === undefined) delete this.user[a]; else this.user[a] = text;
    delete this.marks[a];
  }
  this.rebuildSheet(); this.save(); this.render();
  if (skipped) this.say('Nothing was pasted into ' + skipped + ' locked cell(s) with given data.', 'warn');
  return skipped;
};
/* cut + paste: the cells move, formulas keep pointing where they pointed, references to the moved cells follow them */
Sim.prototype.movePaste = function (clip, tr, tc) {
  var R = clip.cells.length, C = clip.cells[0].length, dr = tr - clip.r, dc = tc - clip.c, self = this;
  if (!this.inRange(tr, tc) || !this.inRange(tr + R - 1, tc + C - 1)) { this.say('The destination must lie on the sheet.', 'warn'); return; }
  for (var r = tr; r < tr + R; r++) for (var c = tc; c < tc + C; c++) if (this.isLocked(r, c)) { this.say(X.addr(r, c) + ' holds given data — nothing can be moved there.', 'warn'); return; }
  this.pushUndo();
  var blk = { r1: clip.r, c1: clip.c, r2: clip.r + R - 1, c2: clip.c + C - 1 }, moved = {};
  for (var i = 0; i < R; i++) for (var j = 0; j < C; j++) { var a = X.addr(clip.r + i, clip.c + j); if (this.user[a] !== undefined) { moved[X.addr(tr + i, tc + j)] = this.user[a]; delete this.user[a]; } }
  Object.keys(this.user).forEach(function (a) { self.user[a] = X.moveRefs(self.user[a], blk, dr, dc, self.loc); });
  Object.keys(moved).forEach(function (a) { self.user[a] = X.moveRefs(moved[a], blk, dr, dc, self.loc); });
  for (var r2 = tr; r2 < tr + R; r2++) for (var c2 = tc; c2 < tc + C; c2++) { var b = X.addr(r2, c2); if (moved[b] === undefined) delete this.user[b]; delete this.marks[b]; }
  Sim.clip = null;
  this.rebuildSheet(); this.save();
  this.selectBlock(tr, tc, tr + R - 1, tc + C - 1);
  this.say('Moved — references to the moved cells moved with them.', '');
};
Sim.prototype.paste = function (opts) {
  opts = opts || {};
  if (this.view !== 0) { this.say('You can paste on the sheet “' + this.views[0].name + '”.', 'warn'); return; }
  if (!Sim.clip) { this.say('Copy something first (Ctrl+C or the Copy button).', 'warn'); return; }
  var s = this.sel, clip = Sim.clip, R = clip.cells.length, C = clip.cells[0].length;
  if (clip.cut && clip.owner === this && !opts.values) { this.movePaste(clip, s.r1, s.c1); return; }
  if (opts.values && clip.owner === this && !clip.vals) {        // Paste Values: the numbers and texts Excel shows, no formulas
    var self = this;
    clip.vals = clip.cells.map(function (row, i) { return row.map(function (x, j) { var v = self.sheet.value(clip.r + i, clip.c + j); return typeof v === 'number' ? X.fmtGeneral(v, self.loc) : v === null || v === undefined ? '' : X.isErr(v) ? v.code : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v); }); });
  }
  var rows = s.r2 - s.r1 + 1, cols = s.c2 - s.c1 + 1;
  if (rows % R || cols % C) { rows = R; cols = C; }
  this.pasteFrom(clip, s.r1, s.c1, rows, cols, { values: !!opts.values });
  this.selectBlock(s.r1, s.c1, s.r1 + rows - 1, s.c1 + cols - 1);
  if (!this.msg.textContent) this.say(opts.values ? 'Values pasted (without formulas).' : clip.raw ? 'Pasted from another program.' : 'Pasted — relative references moved, references with $ stayed. Esc removes the copy marquee.', '');
};
/* text from the clipboard of the computer (another Excel, a table): tab-separated rows */
Sim.prototype.pasteText = function (text) {
  var rows = String(text).replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map(function (l) { return l.split('\t'); });
  if (!rows.length) return;
  var w = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  rows = rows.map(function (r) { while (r.length < w) r.push(''); return r; });
  this.pasteFrom({ r: this.sel.r1, c: this.sel.c1, cells: rows, loc: this.loc, raw: true }, this.sel.r1, this.sel.c1);
  this.selectBlock(this.sel.r1, this.sel.c1, this.sel.r1 + rows.length - 1, this.sel.c1 + w - 1);
  this.say('Pasted from another program (' + rows.length + ' × ' + w + ').', '');
};
Sim.prototype.fill = function (dir) {
  if (this.view !== 0) return;
  var s = this.sel, clip;
  if (dir === 'down') {
    if (s.r1 === s.r2) { if (s.r1 - 1 < this.rg.r1) return; clip = this.clipOf(s.r1 - 1, s.c1, s.r1 - 1, s.c2); this.pasteFrom(clip, s.r1, s.c1, 1, s.c2 - s.c1 + 1); }
    else { clip = this.clipOf(s.r1, s.c1, s.r1, s.c2); this.pasteFrom(clip, s.r1 + 1, s.c1, s.r2 - s.r1, s.c2 - s.c1 + 1); }
  } else {
    if (s.c1 === s.c2) { if (s.c1 - 1 < this.rg.c1) return; clip = this.clipOf(s.r1, s.c1 - 1, s.r2, s.c1 - 1); this.pasteFrom(clip, s.r1, s.c1, s.r2 - s.r1 + 1, 1); }
    else { clip = this.clipOf(s.r1, s.c1, s.r2, s.c1); this.pasteFrom(clip, s.r1, s.c1 + 1, s.r2 - s.r1 + 1, s.c2 - s.c1); }
  }
  if (!this.msg.textContent) this.say(dir === 'down' ? 'Filled down.' : 'Filled right.', '');
};
Sim.prototype.clipOf = function (r1, c1, r2, c2) {
  var cells = [];
  for (var r = r1; r <= r2; r++) { var row = []; for (var c = c1; c <= c2; c++) row.push(this.sheet.input(r, c)); cells.push(row); }
  return { r: r1, c: c1, cells: cells, loc: this.loc };
};
/* The fill handle (AutoFill): the block s is extended by n rows / columns in a direction. Each line along the direction is
   filled on its own, as in Excel: formulas are copied (relative references shift); numbers make a series when there are two
   or more (best straight line: 1, 2 → 3, 4; 10, 20 → 30), one number is copied; a text ending in a number counts on
   ("Rok 1" → "Rok 2"); ctrl swaps copying and counting. */
Sim.prototype.autoFill = function (s, dir, n, ctrl) {
  var self = this, vert = dir === 'down' || dir === 'up', fwd = dir === 'down' || dir === 'right';
  var lines = vert ? s.c2 - s.c1 + 1 : s.r2 - s.r1 + 1, len = vert ? s.r2 - s.r1 + 1 : s.c2 - s.c1 + 1, skipped = 0;
  var cellOf = function (line, k) { return vert ? { r: s.r1 + k, c: s.c1 + line } : { r: s.r1 + line, c: s.c1 + k }; };
  this.pushUndo();
  for (var L = 0; L < lines; L++) {
    var src = [];
    for (var k = 0; k < len; k++) { var p = cellOf(L, k); src.push({ p: p, input: this.sheet.input(p.r, p.c), cell: this.sheet.cell(p.r, p.c) }); }
    var nums = src.every(function (x) { return x.cell && x.cell.kind === 'value' && typeof x.cell.lit === 'number'; });
    var tn = src.map(function (x) { return x.cell && x.cell.kind === 'value' && typeof x.cell.lit === 'string' ? /^(.*?)(\d+)(\D*)$/.exec(x.cell.lit) : null; });
    var texts = tn.every(function (m, i) { return m && m[1] === tn[0][1] && m[3] === tn[0][3]; });
    var series = nums ? (len > 1 ? !ctrl : ctrl) : texts ? !ctrl : false;
    var fit = null;
    if (series) {
      var ys = src.map(function (x, i) { return nums ? x.cell.lit : parseInt(tn[i][2], 10); });
      if (ys.length === 1) fit = { a: ys[0], b: fwd ? 1 : -1, one: true };
      else {
        var mx = (len - 1) / 2, my = ys.reduce(function (a, b) { return a + b; }, 0) / len, sxy = 0, sxx = 0;
        ys.forEach(function (y, i) { sxy += (i - mx) * (y - my); sxx += (i - mx) * (i - mx); });
        var b = sxx ? sxy / sxx : 0; fit = { a: my - b * mx, b: b };
      }
    }
    for (var j = 1; j <= n; j++) {
      var kk = fwd ? len - 1 + j : -j;                    // position along the line, 0 = first source cell
      var q = cellOf(L, kk), a = X.addr(q.r, q.c);
      if (!this.inRange(q.r, q.c)) continue;
      if (this.isLocked(q.r, q.c) || this.views[0].coveredBy[a]) { skipped++; continue; }
      var si = ((kk % len) + len) % len, from = src[si], text;
      if (fit) {
        var y = fit.one ? fit.a + (fwd ? j : -j) : fit.a + fit.b * kk;
        y = parseFloat(y.toPrecision(12));
        if (nums) text = X.fmtGeneral(y, this.loc);
        else { var m0 = tn[0]; var iv = Math.round(y); if (iv < 0) iv = Math.abs(iv); var digits = m0[2].length > 1 && m0[2][0] === '0' ? String(iv).padStart(m0[2].length, '0') : String(iv); text = m0[1] + digits + m0[3]; }
      } else {
        text = from.input;
        if (text && text[0] === '=') { try { text = X.shiftFormula(text, q.r - from.p.r, q.c - from.p.c, this.loc); } catch (e) { /* keep */ } }
      }
      if (text === '') delete this.user[a]; else this.user[a] = text;
      delete this.marks[a];
    }
  }
  this.rebuildSheet(); this.save();
  var r1 = s.r1, c1 = s.c1, r2 = s.r2, c2 = s.c2;
  if (dir === 'down') r2 = this.clampR(s.r2 + n); else if (dir === 'up') r1 = this.clampR(s.r1 - n); else if (dir === 'right') c2 = this.clampC(s.c2 + n); else c1 = this.clampC(s.c1 - n);
  this.anchor = { r: r1, c: c1 }; this.ext = { r: r2, c: c2 }; this.act = { r: r1, c: c1 };
  this.render();
  this.say(skipped ? 'Filled; into ' + skipped + ' nothing was pasted into locked cells with given data.' : 'Filled with the fill handle — relative references moved' + (ctrl ? ' (Ctrl: copy / series the other way).' : '.'), skipped ? 'warn' : '');
};
/* double click on the fill handle: down as far as the column next to the block has data */
Sim.prototype.autoFillDown = function () {
  var s = this.sel, self = this, n = 0;
  var side = function (c) { var k = 0; while (self.filled(s.r2 + k + 1, c)) k++; return k; };
  if (s.c1 - 1 >= this.rg.c1) n = side(s.c1 - 1);
  if (!n && s.c2 + 1 <= this.rg.c2) n = side(s.c2 + 1);
  if (!n) { this.say('A double-click on the handle fills down as far as the data in the neighbouring column reach — there are none here.', ''); return; }
  this.autoFill(s, 'down', n, false);
};
Sim.prototype.clear = function () {
  if (this.view !== 0) return;
  var s = this.sel, any = false, locked = 0;
  this.pushUndo();
  for (var r = s.r1; r <= s.r2; r++) for (var c = s.c1; c <= s.c2; c++) {
    if (this.isLocked(r, c)) { locked++; continue; }
    var a = X.addr(r, c); if (this.user[a] !== undefined) { delete this.user[a]; delete this.marks[a]; any = true; }
  }
  if (any) { this.rebuildSheet(); this.save(); this.render(); } else this.undo.pop();
  if (locked && s.r1 === s.r2 && s.c1 === s.c2) this.say('Cell ' + X.addr(s.r1, s.c1) + ' holds given data — it cannot be cleared.', 'warn');
};
Sim.prototype.toggleLoc = function () {
  var from = this.loc, to = from === 'sk' ? 'en' : 'sk', self = this;
  if (this.editing) this.cancel();
  Object.keys(this.user).forEach(function (a) { try { self.user[a] = X.convertNotation(self.user[a], from, to); } catch (e) { /* keep */ } });
  this.loc = to; store.pref('notation', to);
  if (Sim.clip && Sim.clip.owner === this) Sim.clip = null;
  this.rebuildSheet(); this.save(); this.render();
  if (!this.solPanel.hidden) this.showSolution();
  this.say(to === 'en' ? 'English notation: a comma separates arguments =IF(A1>B1,25), decimal point 1.5.' : 'Semicolon notation: a semicolon separates arguments =IF(A1>B1;25), decimal comma 1,5.', '');
};
/* --------------------------------------------------- check, hint, solution */
Sim.prototype.check = function () {
  if (this.editing && !this.commit(0, 0)) return;
  var res = X.checkExercise(this.exForLoc(), this.user, { inputs: this.inputs });
  var self = this, ul = el('ul', 'xl-res'), good = 0, total = 0;
  this.marks = {}; this.partMarks = {};
  var groupOf = this.groupOf(), done = {};
  Object.keys(this.ex.answers).forEach(function (a) {
    var r = res.cells[a]; total++; if (r.ok) good++;
    self.marks[a] = r.ok; if (r.part) self.partMarks[a] = true;
    var g = groupOf[a];
    if (g) {                                                  // a whole block filled by one formula: one line for the block
      if (done[g.range]) return; done[g.range] = true;
      var bad = g.cells.filter(function (b) { return !res.cells[b].ok; }), yel = g.cells.filter(function (b) { return res.cells[b].part; });
      var gli = el('li', bad.length ? 'xl-r-bad' : yel.length ? 'xl-r-part' : 'xl-r-ok'), glab = g.label ? ' (' + g.label + ')' : '';
      gli.textContent = bad.length
        ? '✗ ' + g.range + glab + ' — ' + (g.cells.length - bad.length) + ' of ' + g.cells.length + ' correct; e.g. ' +
          bad.slice(0, 3).map(function (b) { return b + ': ' + self.lt(res.cells[b].reason); }).join('; ')
        : '✓ ' + g.range + glab + ' — all ' + g.cells.length + ' cells' +
          (yel.length ? '; ' + yel.length + ' yellow, e.g. ' + yel[0] + ': ' + self.lt(res.cells[yel[0]].reason) : '');
      ul.appendChild(gli);
      return;
    }
    var li = el('li', r.part ? 'xl-r-part' : r.ok ? 'xl-r-ok' : 'xl-r-bad');
    var lab = self.ex.answers[a].label ? ' (' + self.ex.answers[a].label + ')' : '';
    li.textContent = (r.ok ? '✓ ' : '✗ ') + a + lab + (r.ok && !r.part ? '' : ' — ' + self.lt(r.reason));
    ul.appendChild(li);
  });
  this.fb.innerHTML = '';
  var head = el('p', 'xl-sum', res.allOk
    ? (res.partial ? 'All correct ✓ — the yellow cells have the right number, but not the way the task wants (see below); the task counts.' : 'All correct ✓ — the formulas also work with other input numbers.')
    : good + ' of ' + total + ' correct' + (res.partial ? ' (' + res.partial + ' yellow — right number, another way).' : '.'));
  this.fb.appendChild(head); this.fb.appendChild(ul);
  if (res.allOk && !this.solved) { this.solved = true; this.save(); }
  this.showView(0);
  this.render();
};
Sim.prototype.hint = function () {
  var keys = Object.keys(this.ex.answers), a = X.addr(this.act.r, this.act.c);
  if (this.view !== 0) this.showView(0);
  if (!this.ex.answers[a]) {
    var self = this;
    a = keys.filter(function (k) { return self.marks[k] !== true; })[0] || keys[0];
    var p = X.parseAddr(a); this.select(p.r, p.c);
  }
  var hs = this.ex.answers[a].hints || [], k = this.hintStep[a] || 0;
  if (!hs.length) { this.say('There is no hint for this cell.', ''); return; }
  var txt = hs[Math.min(k, hs.length - 1)];
  if (txt[0] === '=') { try { txt = X.convertNotation(txt, this.ex.locale || 'en', this.loc); } catch (e) { txt = this.lt(txt); } } else txt = this.lt(txt);
  this.hintStep[a] = Math.min(k + 1, hs.length - 1);
  this.say('Hint for ' + a + ' (' + (Math.min(k, hs.length - 1) + 1) + '/' + hs.length + '): ' + txt, 'hint');
};
Sim.prototype.groupOf = function () {                // answer cell -> its group {range, label, explain, cells[]} (2.0.3)
  var out = {};
  (this.ex.groups || []).forEach(function (g) {
    var q = X.parseRangeAddr(g.range); if (!q) return;
    var gg = { range: g.range, label: g.label, explain: g.explain, cells: [] };
    for (var r = q.r1; r <= q.r2; r++) for (var c = q.c1; c <= q.c2; c++) { var a = X.addr(r, c); gg.cells.push(a); out[a] = gg; }
  });
  return out;
};
Sim.prototype.showSolution = function () {
  var self = this, p = this.solPanel, model = X.buildSheet(this.exForLoc(), this.inputs, null, true);
  p.innerHTML = '';
  p.appendChild(el('p', 'xl-solh', 'Solution'));
  var dl = el('dl', 'xl-sol');
  var groupOf = this.groupOf(), shown = {};
  Object.keys(this.ex.answers).forEach(function (a) {
    var d = self.ex.answers[a], q = X.parseAddr(a), g = groupOf[a];
    if (g) {                                                  // the block: the formula of its first cell, copied over the block
      if (shown[g.range]) return; shown[g.range] = true;
      var f = g.cells[0], fq = X.parseAddr(f), l = g.cells[g.cells.length - 1], lq = X.parseAddr(l);
      var gdt = el('dt'); gdt.appendChild(el('b', '', g.range + (g.label ? ' · ' + g.label : '') + ': '));
      gdt.appendChild(el('code', '', self.modelFormula(f)));
      gdt.appendChild(document.createTextNode(' = ' + model.text(fq.r, fq.c) + ' v ' + f + ', copied over the whole range (' + l + ': '));
      gdt.appendChild(el('code', '', self.modelFormula(l)));
      gdt.appendChild(document.createTextNode(' = ' + model.text(lq.r, lq.c) + ')'));
      dl.appendChild(gdt);
      if (g.explain || d.explain) dl.appendChild(el('dd', '', self.lt(g.explain || d.explain)));
      return;
    }
    var dt = el('dt'); dt.appendChild(el('b', '', a + (d.label ? ' · ' + d.label : '') + ': '));
    if (self.isText(a)) dt.appendChild(el('code', '', model.text(q.r, q.c)));          // a word: just the word
    else {
      dt.appendChild(el('code', '', self.modelFormula(a)));
      dt.appendChild(document.createTextNode(' = ' + model.text(q.r, q.c)));
    }
    dl.appendChild(dt);
    if (d.explain) dl.appendChild(el('dd', '', self.lt(d.explain)));
  });
  p.appendChild(dl);
  var ins = btn('Put the solution into the sheet'); p.appendChild(ins);
  ins.addEventListener('click', function () {
    self.pushUndo();
    var m = X.buildSheet(self.exForLoc(), self.inputs, null, true);
    Object.keys(self.ex.answers).forEach(function (a) { var q = X.parseAddr(a); self.user[a] = self.isText(a) ? String(m.value(q.r, q.c)) : self.modelFormula(a); });
    self.marks = {}; self.rebuildSheet(); self.save(); self.render();
  });
  p.hidden = false;
};
Sim.prototype.newNumbers = function () {
  if (this.editing) this.cancel();
  this.inputs = X.genInputs(this.ex, (Math.random() * 4294967296) >>> 0);
  this.isNew = true;
  this.marks = {}; this.fb.innerHTML = '';
  this.rebuildSheet(); this.render();
  if (!this.solPanel.hidden) this.showSolution();
  this.say('The new input numbers are highlighted — your formulas recalculated. Check whether they still give the right result.', '');
};
Sim.prototype.reset = function () {
  if (this.editing) this.cancel();
  this.pushUndo();
  this.user = {}; this.inputs = null; this.isNew = false; this.marks = {}; this.hintStep = {};
  this.fb.innerHTML = ''; this.solPanel.hidden = true;
  this.showView(0);
  this.rebuildSheet(); this.save(); this.render();
  this.say('The sheet has its original numbers and empty yellow cells (Undo brings your formulas back).', '');
};
Sim.prototype.progress = function () {
  var sec = this.root.closest ? this.root.closest('section') : null; if (!sec) return;
  var all = sec.querySelectorAll('.xl-ex'), n = 0, done = 0;
  for (var i = 0; i < all.length; i++) {
    var dj = all[i].querySelector('script.xl-data'), fr = false;            // a free practice sheet is never "solved" — not counted
    try { fr = !!(dj && JSON.parse(dj.textContent).free); } catch (e) { fr = false; }
    if (fr) continue;
    n++; var id = all[i].id || ''; var sv = store.get(id); if (sv && sv.solved) done++;
  }
  var spans = sec.querySelectorAll('.xl-progress');
  for (var j = 0; j < spans.length; j++) spans[j].textContent = 'Sheet tasks: ' + done + '/' + n;
  if (this.dock) this.dock.update();
};
Sim.prototype.fullScreen = function (on) {
  var was = this.root.classList.contains('xl-full');
  on = on === undefined ? !was : !!on;
  if (on === was) return;
  this.root.classList.toggle('xl-full', on);
  this.fsB.textContent = on ? 'Exit full screen' : 'Full screen';
  document.documentElement.classList.toggle('xl-noscroll', on);
  this.dock.full(on);
  if (on) this.dock.layout();
  this.renderSel();
};
/* Esc in full screen: the open panel closes first, then full screen ends */
Sim.prototype.escFull = function () { if (!this.dock.esc()) this.fullScreen(false); };


/* ------------------------------------------------------------- events */
Sim.prototype.cellAt = function (ev) {
  var t = this.hitEl(ev);
  while (t && t !== this.wrap) { if (t.dataset && t.dataset.r) return { r: +t.dataset.r, c: +t.dataset.c, v: +(t.dataset.v || 0) }; t = t.parentNode; }
  return null;
};
Sim.prototype.cellFromPoint = function (x, y) {
  var t = document.elementFromPoint(x, y);
  while (t && t !== document.body) {
    if (t.dataset && t.dataset.r) { var v = +(t.dataset.v || 0), view = this.views[v]; if (view && view.td[X.addr(+t.dataset.r, +t.dataset.c)] === t) return { r: +t.dataset.r, c: +t.dataset.c, v: v }; }
    t = t.parentNode;
  }
  return null;
};

/* ---- one drag at a time: the pointer is captured, the sheet scrolls when it goes past the edge (Excel's auto-scroll) */
Sim.prototype.dragStart = function (ev, d) {
  var self = this;
  if (this.dg) this.dragEnd(true);
  d.x = ev.clientX; d.y = ev.clientY; d.id = ev.pointerId; d.pt = ev.pointerType; d.ctrl = ev.ctrlKey || ev.metaKey;
  this.dg = d;
  /* the moves are followed on the whole page; once the pointer leaves the cells it is captured, so the drag goes on even
     outside the window (a plain click is never captured: its click and double click reach the cell) */
  d.onMove = function (e) { if (e.pointerId === d.id) self.dragMove(e); };
  d.onUp = function (e) { if (e.pointerId === d.id) self.dragEnd(e.type === 'pointercancel'); };
  document.addEventListener('pointermove', d.onMove, true);
  document.addEventListener('pointerup', d.onUp, true);
  document.addEventListener('pointercancel', d.onUp, true);
  this.box.classList.add('xl-dragging');
};
Sim.prototype.dragMove = function (ev) {
  var d = this.dg; if (!d) return;
  d.x = ev.clientX; d.y = ev.clientY; d.ctrl = ev.ctrlKey || ev.metaKey;
  if (ev.pointerType === 'mouse' && !ev.buttons) { this.dragEnd(false); return; }   // the button was released outside the window
  var db = this.dataBox(), out = d.x < db.l || d.x > db.r || d.y < db.t || d.y > db.b;
  if (out && !d.cap) { d.cap = true; try { this.wrap.setPointerCapture(d.id); } catch (e) { /* ignore */ } }
  if (d.pt !== 'mouse' && ev.cancelable) ev.preventDefault();
  this.dragUpdate();
  if (out && !d.raf && d.mode !== 'colw') this.dragTick();
};
Sim.prototype.dragTick = function () {
  var self = this, d = this.dg; if (!d) return;
  var db = this.dataBox(), w = this.wrap;
  var sp = function (o) { var a = Math.abs(o); return (o < 0 ? -1 : 1) * Math.min(80, 3 + a * 0.45 + a * a * 0.004); };
  var dx = d.x < db.l ? sp(d.x - db.l) : d.x > db.r ? sp(d.x - db.r) : 0;
  var dy = d.y < db.t ? sp(d.y - db.t) : d.y > db.b ? sp(d.y - db.b) : 0;
  if (d.mode === 'cols') dy = 0; if (d.mode === 'rows') dx = 0;
  if (!dx && !dy) { d.raf = 0; return; }
  var l0 = w.scrollLeft, t0 = w.scrollTop;
  w.scrollLeft += dx; w.scrollTop += dy;
  if (w.scrollLeft !== l0 || w.scrollTop !== t0) this.dragUpdate();
  d.raf = (window.requestAnimationFrame || function (f) { return setTimeout(f, 16); })(function () { if (self.dg === d) { d.raf = 0; self.dragTick(); } });
};
Sim.prototype.dragUpdate = function () {
  var d = this.dg; if (!d) return;
  var q = this.cellAtXY(d.x, d.y, d.v, true); if (!q) return;
  if (d.mode === 'select') {
    if (q.r === this.ext.r && q.c === this.ext.c) return;
    var a = this.anchorOf(q.r, q.c); this.ext = { r: a.r, c: a.c };
    this.renderSel(); this.sizeTip();
  } else if (d.mode === 'rows' || d.mode === 'cols') {
    var e = d.mode === 'rows' ? { r: q.r, c: this.rg.c2 } : { r: this.rg.r2, c: q.c };
    if (e.r === this.ext.r && e.c === this.ext.c) return;
    this.ext = e; this.renderSel(); this.sizeTip();
  } else if (d.mode === 'point') {
    if (d.last && d.last.r === q.r && d.last.c === q.c) return;
    d.last = { r: q.r, c: q.c };
    if (q.r === d.from.r && q.c === d.from.c && !d.ranged) return;
    d.ranged = true; this.pointRange(d.from, { r: q.r, c: q.c }, d.v);
  } else if (d.mode === 'fh') {
    if (d.last && d.last.r === q.r && d.last.c === q.c) return;
    d.last = { r: q.r, c: q.c };
    if (q.r === d.from.r && q.c === d.from.c && !d.ranged) return;
    d.ranged = true;
    this.fh.pointRef(X.addr(Math.min(d.from.r, q.r), Math.min(d.from.c, q.c)), X.addr(Math.max(d.from.r, q.r), Math.max(d.from.c, q.c)), d.v);
  } else if (d.mode === 'fill') {
    var s = d.sel, down = q.r - s.r2, up = s.r1 - q.r, right = q.c - s.c2, left = s.c1 - q.c, best = Math.max(down, up, right, left), t = null;
    if (best > 0) t = best === down ? { dir: 'down', n: down } : best === up ? { dir: 'up', n: up } : best === right ? { dir: 'right', n: right } : { dir: 'left', n: left };
    d.to = t;
    var v = this.views[0];
    if (!t) { this.oFill.hidden = true; this.nameBox.value = X.addr(this.act.r, this.act.c); return; }
    var r1 = s.r1, c1 = s.c1, r2 = s.r2, c2 = s.c2;
    if (t.dir === 'down') r2 += t.n; else if (t.dir === 'up') r1 -= t.n; else if (t.dir === 'right') c2 += t.n; else c1 -= t.n;
    this.place(this.oFill, this.rectOf(v, r1, c1, r2, c2));
    var far = t.dir === 'down' ? r2 : t.dir === 'up' ? r1 : t.dir === 'right' ? c2 : c1;
    this.nameBox.value = t.dir === 'down' || t.dir === 'up' ? (t.dir === 'down' ? '↓ ' : '↑ ') + far : (t.dir === 'right' ? '→ ' : '← ') + X.colName(far);
  } else if (d.mode === 'colw') {
    var v2 = this.views[d.v], em = d.em, nw = Math.max(0.6, d.w0 + (d.x - d.x0) / em);
    this.setColWidth(v2, d.c, nw);
  }
};
Sim.prototype.dragEnd = function (cancelled) {
  var d = this.dg; if (!d) return;
  this.dg = null;
  if (d.raf) { (window.cancelAnimationFrame || clearTimeout)(d.raf); }
  document.removeEventListener('pointermove', d.onMove, true);
  document.removeEventListener('pointerup', d.onUp, true);
  document.removeEventListener('pointercancel', d.onUp, true);
  if (d.cap) { try { this.wrap.releasePointerCapture(d.id); } catch (e) { /* ignore */ } }
  this.box.classList.remove('xl-dragging');
  this.oFill.hidden = true;
  if (d.mode === 'fill' && d.to && !cancelled) this.autoFill(d.sel, d.to.dir, d.to.n, d.ctrl);
  if (d.mode === 'fh') this.fh.drag = null;
  if (d.mode === 'colw') this.markCutLabels();
  if (d.size) { d.size = false; }
  this.renderBar();
  if (d.mode === 'point' || d.mode === 'fh') { var self = this; setTimeout(function () { self.justPointed = false; }, 400); }
};
Sim.prototype.sizeTip = function () {                    // the name box while dragging a selection: "3R x 2C"
  var s = this.sel; if (!s || !this.dg) return;
  this.dg.size = true;
  this.nameBox.value = (s.r2 - s.r1 + 1) + 'R x ' + (s.c2 - s.c1 + 1) + 'C';
  this.renderStatus();
};
/* column width (em) */
Sim.prototype.setColWidth = function (v, c, w) {
  v.width[c] = Math.round(w * 100) / 100;
  v.ch[c].style.width = v.ch[c].style.minWidth = v.width[c] + 'em';
  this.setTableWidth(v);
  this.render();
};
Sim.prototype.autoFitCol = function (v, c) {               // double click on a column's edge: as wide as its longest text
  if (!this.cv) this.cv = document.createElement('canvas');
  var g = this.cv.getContext('2d'), best = 0, em = parseFloat(window.getComputedStyle(v.table).fontSize) || 14;
  for (var r = v.rg.r1; r <= v.rg.r2; r++) {
    var a = X.addr(r, c), td = v.td[a]; if (!td || v.mergeAt[a] || v.coveredBy[a]) continue;
    var cs = window.getComputedStyle(td); g.font = cs.fontStyle + ' ' + cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
    best = Math.max(best, g.measureText(td.textContent.replace(/ [✓✗]$/, '')).width + parseFloat(cs.paddingLeft) + parseFloat(cs.paddingRight) + 6);
  }
  if (best) { this.setColWidth(v, c, Math.max(2, best / em)); this.markCutLabels(); }
};
/* where a header is: its edge (resize) or its body (select) */
Sim.prototype.hitEl = function (ev) {                    // the element under the pointer (the target can be the captured wrap)
  var t = ev.target;
  if ((!t || t === this.wrap) && ev.clientX !== undefined) t = document.elementFromPoint(ev.clientX, ev.clientY);
  return t;
};
Sim.prototype.headAt = function (ev) {
  var t0 = this.hitEl(ev), t = t0 && t0.closest ? t0.closest('th') : null; if (!t || !this.wrap.contains(t)) return null;
  var v = this.views[this.view];
  if (t === v.corner) return { kind: 'all' };
  if (t.dataset.hc) {
    var c = +t.dataset.hc, b = t.getBoundingClientRect(), x = ev.clientX, edge = ev.pointerType === 'touch' ? 10 : 5;
    if (b.right - x <= edge) return { kind: 'colw', c: c };
    if (x - b.left <= edge && c > v.rg.c1) return { kind: 'colw', c: c - 1 };
    return { kind: 'col', c: c };
  }
  if (t.dataset.hr) return { kind: 'row', r: +t.dataset.hr };
  return null;
};

/* ---- context menu (right click), the items of Excel's cell menu that the sheet has */
Sim.prototype.showMenu = function (x, y) {
  var self = this, m = this.cm, clip = Sim.clip;
  m.innerHTML = '';
  var item = function (txt, key, fn, off) {
    var b = el('button', 'xl-cm-i'); b.type = 'button'; b.setAttribute('role', 'menuitem');
    b.appendChild(el('span', '', txt)); if (key) b.appendChild(el('kbd', '', key));
    b.disabled = !!off;
    b.addEventListener('click', function () { self.hideMenu(); fn(); self.wrap.focus({ preventScroll: true }); });
    m.appendChild(b);
  };
  item('Cut', 'Ctrl+X', function () { self.copy(true); });
  item('Copy', 'Ctrl+C', function () { self.copy(); });
  item('Paste', 'Ctrl+V', function () { self.paste(); }, !clip);
  item('Paste Values', '', function () { self.paste({ values: true }); }, !clip || clip.owner !== this);
  m.appendChild(el('hr'));
  item('Insert Function…', 'Shift+F3', function () { self.fh.fx(); });
  item('Clear Contents', 'Delete', function () { self.clear(); });
  m.hidden = false;
  var bb = this.box.getBoundingClientRect();
  var l = Math.max(4, Math.min(bb.width - m.offsetWidth - 4, x - bb.left)), t = y - bb.top;
  if (t + m.offsetHeight > bb.height - 4) t = Math.max(4, t - m.offsetHeight);
  m.style.left = l + 'px'; m.style.top = t + 'px';
  var first = m.querySelector('button:not(:disabled)'); if (first) first.focus({ preventScroll: true });
};
Sim.prototype.hideMenu = function () { if (this.cm && !this.cm.hidden) this.cm.hidden = true; };

/* ---- the name box: an address or a range and Enter selects it */
Sim.prototype.goName = function () {
  var t = String(this.nameBox.value || '').replace(/\$/g, '').replace(/\s+/g, '').toUpperCase();
  var g = X.parseRangeAddr(t), v = this.views[0];
  if (!g || !/^[A-Z]{1,3}\d+(:[A-Z]{1,3}\d+)?$/.test(t)) { this.say('Type a cell address (C5) or a range (B5:D9) into the Name Box.', 'warn'); this.renderBar(); return; }
  if (!this.inRange(g.r1, g.c1) || !this.inRange(g.r2, g.c2)) { this.say('The task sheet has cells ' + X.addr(v.rg.r1, v.rg.c1) + ':' + X.addr(v.rg.r2, v.rg.c2) + '.', 'warn'); this.renderBar(); return; }
  this.showView(0);
  this.selectBlock(g.r1, g.c1, g.r2, g.c2);
  this.scrollTo(g.r1, g.c1, 0);
  this.wrap.focus({ preventScroll: true });
};

Sim.prototype.bind = function () {
  var self = this, wrap = this.wrap, fbar = this.fbar, ced = this.ced;

  /* the formula bar's focus() goes to the cell editor while the entry is written in the cell */
  var realFocus = fbar.focus;
  this.realFocus = function (o) { try { realFocus.call(fbar, o); } catch (e) { /* ignore */ } };
  fbar.focus = function (o) {
    if (self.editing && self.editIn === 'cell' && self.view === 0 && !(self.fh && (self.fh.A || self.fh.I))) { self.syncEd(); try { ced.focus(o || { preventScroll: true }); } catch (e) { /* ignore */ } }
    else self.realFocus(o);
  };

  /* Mouse: select on pointerdown and drag (the pointer is captured, the sheet scrolls past its edges). Touch/pen: a tap is
     handled in 'click' (a user gesture, so iOS opens the keyboard), a swipe scrolls the sheet. While writing a formula, a tap
     or click on a cell inserts its reference and keeps the caret in the entry — also on another sheet's tab. */
  wrap.addEventListener('pointerdown', function (ev) {
    if (ev.target === self.handle || ev.target === ced) return;
    self.lastPT = ev.pointerType;
    self.hideMenu();
    if (ev.button > 0) {                                   // right button: the menu (on 'contextmenu'); the cell is selected first
      var pr = self.cellAt(ev);
      if (ev.button === 2 && pr && !pr.v && !self.editing) {
        var s = self.sel, inside = s && pr.r >= s.r1 && pr.r <= s.r2 && pr.c >= s.c1 && pr.c <= s.c2;
        if (!inside) { var qq = self.anchorOf(pr.r, pr.c); self.select(qq.r, qq.c, false, true); }
      }
      return;
    }
    var h = self.headAt(ev);
    if (h) {
      ev.preventDefault();
      var v = self.views[self.view];
      if (h.kind === 'colw') {
        var em = parseFloat(window.getComputedStyle(v.table).fontSize) || 14;
        self.dragStart(ev, { mode: 'colw', v: self.view, c: h.c, w0: v.width[h.c], x0: ev.clientX, em: em });
        return;
      }
      if (self.view !== 0) return;
      if (self.editing && !self.commit(0, 0)) return;
      if (h.kind === 'all') { self.selectBlock(self.rg.r1, self.rg.c1, self.rg.r2, self.rg.c2); wrap.focus({ preventScroll: true }); return; }
      if (h.kind === 'col') {
        var from = ev.shiftKey ? self.anchor.c : h.c;
        self.anchor = { r: self.rg.r1, c: from }; self.ext = { r: self.rg.r2, c: h.c };
        if (!ev.shiftKey) self.act = { r: self.rg.r1, c: h.c };
        self.render();
        if (ev.pointerType === 'mouse') self.dragStart(ev, { mode: 'cols', v: 0 });
      } else {
        var fr = ev.shiftKey ? self.anchor.r : h.r;
        self.anchor = { r: fr, c: self.rg.c1 }; self.ext = { r: h.r, c: self.rg.c2 };
        if (!ev.shiftKey) self.act = { r: h.r, c: self.rg.c1 };
        self.render();
        if (ev.pointerType === 'mouse') self.dragStart(ev, { mode: 'rows', v: 0 });
      }
      wrap.focus({ preventScroll: true });
      return;
    }
    var p = self.cellAt(ev); if (!p) return;
    if (self.fh.capture(ev, p)) {                         // Function Arguments open: the reference goes into its field
      if (self.fh.drag && self.fh.drag.mouse) self.dragStart(ev, { mode: 'fh', v: p.v, from: self.fh.drag.from });
      return;
    }
    if (self.editing && self.fbar.value[0] === '=' && self.canPoint()) {
      ev.preventDefault();
      var q = p.v ? p : self.anchorOf(p.r, p.c);
      if (ev.shiftKey && self.pointing && self.pointing.view === p.v) self.pointRange(self.pointing.from, q, p.v);
      else self.pointRange(q, q, p.v);
      self.justPointed = true;
      if (ev.pointerType === 'mouse') self.dragStart(ev, { mode: 'point', from: self.pointing.from, v: p.v });
      return;
    }
    if (ev.pointerType === 'mouse') {
      if (self.editing && !self.commit(0, 0)) { ev.preventDefault(); return; }
      if (p.v) { self.views[p.v].act = { r: p.r, c: p.c }; self.renderSel(); self.renderBar(); }
      else {
        if (ev.shiftKey) self.select(p.r, p.c, true, true);
        else { var a0 = self.anchorOf(p.r, p.c); self.select(a0.r, a0.c, false, true); }
        self.dragStart(ev, { mode: 'select', v: 0 });
      }
      ev.preventDefault(); wrap.focus({ preventScroll: true });
    }
  });
  wrap.addEventListener('touchstart', function (ev) { if (self.justPointed) ev.preventDefault(); }, { passive: false });
  wrap.addEventListener('pointermove', function (ev) {
    if (self.dg) return;
    if (ev.pointerType === 'mouse' && !ev.buttons) {        // the column edge shows the resize cursor
      var h = ev.target && ev.target.tagName === 'TH' ? self.headAt(ev) : null;
      wrap.classList.toggle('xl-colw', !!(h && h.kind === 'colw'));
    }
  });
  wrap.addEventListener('scroll', function () { if (self.dg) self.dragUpdate(); if (self.editing) self.syncEd(); self.hideMenu(); }, { passive: true });
  wrap.addEventListener('click', function (ev) {
    if (self.lastPT === 'mouse' || ev.target === self.handle || ev.target === ced) return;
    if (self.justPointed) { self.justPointed = false; return; }
    var ht = self.hitEl(ev); if (ht && ht.closest && ht.closest('th')) return;
    var p = self.cellAt(ev); if (!p) return;
    if (p.v) { if (self.editing && !self.commit(0, 0)) return; self.views[p.v].act = { r: p.r, c: p.c }; self.renderSel(); self.renderBar(); return; }
    var q = self.anchorOf(p.r, p.c);
    var again = !self.editing && q.r === self.act.r && q.c === self.act.c && !self.multi();
    if (self.editing && !self.commit(0, 0)) return;
    if (again) self.startEdit(self.sheet.input(q.r, q.c), false, { in: 'bar', mode: 'edit' }); else self.select(q.r, q.c);
  });
  wrap.addEventListener('dblclick', function (ev) {
    var h = self.headAt(ev);
    if (h && h.kind === 'colw') { self.autoFitCol(self.views[self.view], h.c); return; }
    var p = self.cellAt(ev); if (!p || p.v || self.editing || self.lastPT !== 'mouse') return;
    var q = self.anchorOf(p.r, p.c); self.select(q.r, q.c); self.startEdit(self.sheet.input(q.r, q.c), false, { in: 'cell', mode: 'edit' });
  });
  wrap.addEventListener('contextmenu', function (ev) {
    var p = self.cellAt(ev); if (!p || p.v || self.editing) return;
    ev.preventDefault(); self.showMenu(ev.clientX, ev.clientY);
  });
  document.addEventListener('pointerdown', function (ev) { if (!self.cm.hidden && !self.cm.contains(ev.target)) self.hideMenu(); }, true);
  this.cm.addEventListener('keydown', function (ev) {
    var items = [].slice.call(self.cm.querySelectorAll('button:not(:disabled)')), i = items.indexOf(document.activeElement);
    if (ev.key === 'Escape') { ev.preventDefault(); ev.stopPropagation(); self.hideMenu(); wrap.focus({ preventScroll: true }); }
    else if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') { ev.preventDefault(); var n = items.length; if (n) items[((i + (ev.key === 'ArrowDown' ? 1 : -1)) % n + n) % n].focus(); }
  });

  /* sheet tabs: a click shows the sheet; while writing a formula the entry keeps the caret */
  this.views.forEach(function (v, k) {
    if (!v.tab) return;
    v.tab.addEventListener('pointerdown', function (ev) { if (self.editing) ev.preventDefault(); });
    v.tab.addEventListener('click', function () { self.showView(k); if (!self.editing) self.wrap.focus({ preventScroll: true }); else if (self.fh.A) self.fh.focusField(); else self.fbar.focus(); });
  });
  if (this.views.length > 1) { this.views[0].tab.classList.add('xl-tab-on'); this.views[0].tab.setAttribute('aria-selected', 'true'); this.views.forEach(function (v, k) { if (k) v.tab.setAttribute('aria-selected', 'false'); }); }

  /* fill handle: drag in any direction (auto-scroll), double click fills down */
  this.handle.addEventListener('pointerdown', function (ev) {
    ev.preventDefault(); ev.stopPropagation();
    if (ev.button > 0) return;
    self.lastPT = ev.pointerType;
    self.dragStart(ev, { mode: 'fill', v: 0, sel: { r1: self.sel.r1, r2: self.sel.r2, c1: self.sel.c1, c2: self.sel.c2 }, to: null });
  });
  this.handle.addEventListener('dblclick', function (ev) { ev.preventDefault(); ev.stopPropagation(); self.dragEnd(true); self.autoFillDown(); });

  /* the cell editor: its keys go first through the formula bar's handlers (one logic for both) */
  ced.addEventListener('keydown', function (ev) {
    if (ev.isComposing) return;
    self.barFromEd();
    var fake;
    try { fake = new KeyboardEvent('keydown', { key: ev.key, code: ev.code, shiftKey: ev.shiftKey, ctrlKey: ev.ctrlKey, altKey: ev.altKey, metaKey: ev.metaKey, bubbles: false, cancelable: true }); }
    catch (e) { return; }
    fbar.dispatchEvent(fake);
    if (fake.defaultPrevented) { ev.preventDefault(); ev.stopPropagation(); if (self.editing) self.syncEd(); }
  });
  ced.addEventListener('input', function () { self.barFromEd(); fbar.dispatchEvent(new Event('input')); });
  ['keyup', 'click', 'select'].forEach(function (e) { ced.addEventListener(e, function () { if (!self.editing) return; self.barFromEd(); if (e !== 'select') self.renderStatus(); self.fh.update(); }); });
  ced.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); if (self.editing && self.emode === 'enter' && !self.pointing) { self.emode = 'edit'; self.renderStatus(); } });
  ced.addEventListener('blur', function () { setTimeout(function () { var a = document.activeElement; if (a !== ced && a !== fbar && !self.fh.A && !self.fh.I) self.fh.hideTips(); }, 150); });

  /* keyboard on the sheet */
  wrap.addEventListener('keydown', function (ev) {
    if (self.editing || ev.target !== wrap) return;
    var k = ev.key, ctrl = ev.ctrlKey || ev.metaKey, sh = ev.shiftKey, alt = ev.altKey;
    var mv = MOVES[k];
    if (self.view !== 0) {                              // another sheet: look around, nothing to write
      var v = self.views[self.view];
      if (mv) {
        ev.preventDefault(); var a = v.act || { r: v.rg.r1, c: v.rg.c1 };
        var t = ctrl ? self.jump(a, mv, self.view) : { r: a.r + mv[0], c: a.c + mv[1] };
        v.act = { r: Math.max(v.rg.r1, Math.min(v.rg.r2, t.r)), c: Math.max(v.rg.c1, Math.min(v.rg.c2, t.c)) };
        self.renderSel(); self.renderBar(); self.scrollTo(v.act.r, v.act.c, self.view); return;
      }
      if (k === 'Escape') { ev.preventDefault(); if (self.root.classList.contains('xl-full')) self.escFull(); else self.showView(0); return; }
      if (ctrl && (k === 'PageUp' || k === 'PageDown')) { ev.preventDefault(); self.showView(Math.max(0, Math.min(self.views.length - 1, self.view + (k === 'PageDown' ? 1 : -1)))); return; }
      if (k.length === 1 && !ctrl && !alt) { ev.preventDefault(); self.showView(0); self.startEdit(k); }
      return;
    }
    if (mv) {
      ev.preventDefault();
      var useJump = ctrl || self.endMode; self.endMode = false;
      if (useJump) { var tj = self.jump(sh ? self.ext : self.act, mv); self.select(tj.r, tj.c, sh); }
      else if (sh) self.move(mv[0], mv[1], true);
      else self.move(mv[0], mv[1]);
      return;
    }
    if (k === 'End' && !ctrl) { ev.preventDefault(); self.endMode = !self.endMode; self.renderStatus(); return; }
    self.endMode = false;
    if (k === 'Home') { ev.preventDefault(); if (ctrl) self.select(self.rg.r1, self.rg.c1, sh); else self.select(sh ? self.ext.r : self.act.r, self.rg.c1, sh); return; }
    if (k === 'End' && ctrl) { ev.preventDefault(); var lu = self.lastUsed(); self.select(lu.r, lu.c, sh); return; }
    if (k === 'PageDown' || k === 'PageUp') {
      ev.preventDefault();
      var dn = k === 'PageDown' ? 1 : -1;
      if (ctrl) { self.showView(Math.max(0, Math.min(self.views.length - 1, self.view + dn))); return; }
      var base = sh ? self.ext : self.act;
      if (alt) self.select(base.r, base.c + dn * self.pageCols(), sh); else self.select(base.r + dn * self.pageRows(), base.c, sh);
      return;
    }
    if (k === 'Enter') {
      ev.preventDefault();
      if (Sim.clip && Sim.clip.owner === self && Sim.clip.marquee && !Sim.clip.cut && !sh) { self.paste(); Sim.clip = null; self.renderSel(); return; }   // Enter pastes the copy, as in Excel
      self.advance(sh ? -1 : 1, 0); return;
    }
    if (k === 'Tab') { ev.preventDefault(); self.advance(0, sh ? -1 : 1); return; }
    if (k === 'F2') { ev.preventDefault(); self.startEdit(self.sheet.input(self.act.r, self.act.c), false, { in: 'cell', mode: 'edit' }); return; }
    if (k === 'F4') { ev.preventDefault(); self.f4(); return; }
    if (k === 'Delete') { ev.preventDefault(); self.clear(); return; }
    if (k === 'Backspace') {                             // Excel: empties the active cell and starts writing in it
      ev.preventDefault();
      if (self.isLocked(self.act.r, self.act.c)) { self.clear(); return; }
      self.startEdit('');
      return;
    }
    if (ctrl && !alt) {
      var kl = k.length === 1 ? k.toLowerCase() : k;
      if (kl === 'c') { self.copy(); self.kbClip = Date.now(); return; }                  // no preventDefault: the 'copy' event fills the clipboard
      if (kl === 'x') { self.copy(true); self.kbClip = Date.now(); return; }
      if (kl === 'v') {                                    // the 'paste' event decides (text from another program); fallback below
        self.pasteWait = true;
        setTimeout(function () { if (self.pasteWait) { self.pasteWait = false; self.paste({ values: sh }); } }, 60);
        return;
      }
      if (kl === 'd') { ev.preventDefault(); self.fill('down'); return; }
      if (kl === 'r') { ev.preventDefault(); self.fill('right'); return; }
      if (kl === 'z') { ev.preventDefault(); self.doUndo(); return; }
      if (kl === 'y') { ev.preventDefault(); self.doRedo(); return; }
      if (kl === 'a') { ev.preventDefault(); self.selectBlock(self.rg.r1, self.rg.c1, self.rg.r2, self.rg.c2, self.act); return; }
      if (kl === ' ' ) { ev.preventDefault(); self.selectBlock(self.rg.r1, self.act.c, self.rg.r2, self.act.c, self.act); return; }
      if (kl === '`' || ev.code === 'Backquote') { ev.preventDefault(); self.showF = !self.showF; self.render(); self.say(self.showF ? 'Formulas shown (Ctrl+` hides them).' : '', ''); return; }
      if (kl === 'enter') return;
      return;
    }
    if (sh && k === ' ') { ev.preventDefault(); self.selectBlock(self.act.r, self.rg.c1, self.act.r, self.rg.c2, self.act); return; }
    if (alt && (k === '=' || ev.code === 'Equal')) { ev.preventDefault(); self.autoSum(); return; }
    if (k === 'Escape') {
      if (Sim.clip && Sim.clip.owner === self && Sim.clip.marquee) { ev.preventDefault(); Sim.clip.marquee = false; if (Sim.clip.cut) Sim.clip = null; self.renderSel(); self.say(''); return; }
      if (self.root.classList.contains('xl-full')) { ev.preventDefault(); self.escFull(); } else self.say('');
      return;
    }
    if (k === 'Dead' || k === 'Process' || k === 'Unidentified') { if (!self.isLocked(self.act.r, self.act.c)) self.startEdit(''); return; }   // a composed letter (ˇ + c) goes into the cell
    if (k.length === 1 && !alt) { ev.preventDefault(); self.startEdit(k); }
  });

  /* the clipboard of the computer: copy as tab-separated text (what Excel shows), paste text from another program */
  var mine = function () { var a = document.activeElement; return a === wrap; };
  document.addEventListener('copy', function (ev) {
    if (!mine() || !Sim.clip || Sim.clip.owner !== self || !ev.clipboardData) return;
    if (Date.now() - (self.kbClip || 0) > 1000) self.copy();          // copy from the browser's menu
    ev.clipboardData.setData('text/plain', Sim.clip.text); ev.preventDefault();
  });
  document.addEventListener('cut', function (ev) {
    if (!mine() || !ev.clipboardData) return;
    if (Date.now() - (self.kbClip || 0) > 1000 && !self.copy(true)) return;
    if (Sim.clip && Sim.clip.owner === self) { ev.clipboardData.setData('text/plain', Sim.clip.text); ev.preventDefault(); }
  });
  document.addEventListener('paste', function (ev) {
    if (!mine()) return;
    var t = ev.clipboardData ? ev.clipboardData.getData('text/plain') : '';
    ev.preventDefault();
    var wasKb = self.pasteWait; self.pasteWait = false;
    var norm = function (x) { return String(x || '').replace(/\r\n?/g, '\n').replace(/\n+$/, ''); };
    if (Sim.clip && (!t || norm(t) === norm(Sim.clip.text))) { self.paste(); return; }
    if (t) { self.pasteText(t); return; }
    if (wasKb) self.paste();
  });

  /* keyboard while writing an entry (formula bar or, through it, the cell editor) */
  fbar.addEventListener('focus', function () {
    if (!self.editing && self.view === 0 && !self.isLocked(self.act.r, self.act.c)) { self.editing = true; self.editIn = 'bar'; self.emode = 'edit'; self.pointing = null; self.fbar.readOnly = false; self.render(); }
  });
  fbar.addEventListener('pointerdown', function () { if (self.editing) { self.editIn = 'bar'; self.emode = 'edit'; self.pointing = null; self.syncEd(); self.renderStatus(); } });
  fbar.addEventListener('input', function () { self.pointing = null; self.render(); });
  fbar.addEventListener('keydown', function (ev) {
    var k = ev.key;
    if (!self.editing) return;
    var ctrl = ev.ctrlKey || ev.metaKey;
    if (k === 'Enter') { ev.preventDefault(); if (ctrl) self.commit(0, 0, { all: true }); else if (!ev.altKey) self.commit(ev.shiftKey ? -1 : 1, 0, { adv: true }); return; }
    if (k === 'Tab') { ev.preventDefault(); self.commit(0, ev.shiftKey ? -1 : 1, { adv: true }); return; }
    if (k === 'Escape') { ev.preventDefault(); self.cancel(); return; }
    if (k === 'F4') { ev.preventDefault(); self.f4(); return; }
    if (k === 'F2') { ev.preventDefault(); self.emode = self.emode === 'edit' ? 'enter' : 'edit'; self.pointing = null; self.renderStatus(); return; }
    if (k === '=' && ev.altKey) { ev.preventDefault(); return; }
    var mv = MOVES[k];
    if (!mv) return;
    if (self.fbar.value[0] === '=' && (self.pointing || (self.emode === 'enter' && self.canPoint()))) {     // Point mode: arrows point at cells
      ev.preventDefault(); self.pointKey(mv, ev.shiftKey, ctrl); return;
    }
    if (self.emode === 'enter') { ev.preventDefault(); self.commit(mv[0], mv[1]); }     // Enter mode: the arrow confirms and moves
  });

  /* the name box */
  this.nameBox.addEventListener('focus', function () { try { self.nameBox.select(); } catch (e) { /* ignore */ } });
  this.nameBox.addEventListener('keydown', function (ev) {
    if (ev.key === 'Enter') { ev.preventDefault(); if (self.editing && !self.commit(0, 0)) return; self.goName(); }
    else if (ev.key === 'Escape') { ev.preventDefault(); self.renderBar(); wrap.focus({ preventScroll: true }); }
  });
  this.nameBox.addEventListener('blur', function () { setTimeout(function () { if (document.activeElement !== self.nameBox) self.renderBar(); }, 0); });

  function keepFocusBtn(b, fn) {                      // acts on pointerup so the entry keeps focus (iOS cancels click after a prevented touchstart)
    var t = 0;
    b.addEventListener('pointerdown', function (ev) { ev.preventDefault(); });
    b.addEventListener('touchstart', function (ev) { ev.preventDefault(); }, { passive: false });
    b.addEventListener('pointerup', function () { if (b.disabled) return; t = Date.now(); fn(); });
    b.addEventListener('click', function () { if (Date.now() - t > 700) fn(); });
  }
  keepFocusBtn(this.okB, function () { self.commit(1, 0, { adv: true }); });
  keepFocusBtn(this.cancelB, function () { self.cancel(); });
  keepFocusBtn(this.dollarB, function () { self.f4(); });
  keepFocusBtn(this.fxB, function () { self.fh.fx(); });
  this.cutB.addEventListener('click', function () { if (self.editing && !self.commit(0, 0)) return; self.copy(true); });
  this.copyB.addEventListener('click', function () { if (self.editing && !self.commit(0, 0)) return; self.copy(); });
  this.pasteB.addEventListener('click', function () { if (self.editing && !self.commit(0, 0)) return; self.paste(); });
  this.downB.addEventListener('click', function () { if (self.editing && !self.commit(0, 0)) return; self.fill('down'); });
  this.rightB.addEventListener('click', function () { if (self.editing && !self.commit(0, 0)) return; self.fill('right'); });
  this.undoB.addEventListener('click', function () { self.doUndo(); });
  this.redoB.addEventListener('click', function () { self.doRedo(); });
  this.locB.addEventListener('click', function () { self.toggleLoc(); });
  this.fsB.addEventListener('click', function () { self.fullScreen(); });
  this.checkB.addEventListener('click', function () { self.check(); });
  this.hintB.addEventListener('click', function () { self.hint(); });
  this.solB.addEventListener('click', function () { if (self.solPanel.hidden) self.showSolution(); else self.solPanel.hidden = true; });
  this.newB.addEventListener('click', function () { self.newNumbers(); });
  if (this.gsB) this.gsB.addEventListener('click', function () { self.goalSeekOpen(); });
  this.resetB.addEventListener('click', function () { self.reset(); });
  window.addEventListener('resize', function () { self.renderSel(); });
};
/* ------------------------------------------------------------------ task panel in full screen (2.1.0)
   2.1.0: the same as the STSIM task panel — work in full screen without leaving it to read a task or answer.
   In full screen the task's own parts (the wording, Theory needed, the worked solution with its Interpretation) and the
   sheet's Check / Hint / Solution / New numbers / Reset with their feedback are MOVED into a panel and moved
   back when full screen ends, so nothing is built twice and every state stays.
   - a round button with a progress ring (Excel tasks solved in this part) and the task's number; drag it anywhere
     (tap = open or close), its place is remembered; F6 opens and closes the panel (Excel: F6 = next pane), Esc closes it;
   - wide window: pinned as a column on the right (the sheet makes room, nothing is covered) or a floating card (move by its
     header, size by its edges and corners);
   - narrow window (phone, iPad in portrait): a strip between the toolbar and the sheet, its height set by the bar under it;
   - ‹ › go to the previous / next Excel task of the part without leaving full screen;
   - a "Theory needed" link opens the definition, formula or section inside the panel (Back to the task / Show in the page). */
var DK_ICON = '<svg viewBox="0 0 24 24" width="22" height="22" aria-hidden="true"><path d="M9 3h6a1 1 0 0 1 1 1v1h2a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h2V4a1 1 0 0 1 1-1Zm0 2v1h6V5H9Z" fill="currentColor" opacity=".95"/><path d="m8.2 13.2 2.4 2.4 5.2-5.2" fill="none" stroke="var(--xl-solid)" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg>';
var DK_X = '<svg viewBox="0 0 24 24" width="20" height="20" aria-hidden="true"><path d="M6 6l12 12M18 6 6 18" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"/></svg>';
var DK_SIDE = '<svg viewBox="0 0 16 16" width="15" height="15" aria-hidden="true"><rect x="1.5" y="2.5" width="13" height="11" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.3"/><rect x="9.5" y="3" width="4.5" height="10" fill="currentColor"/></svg>';
var DK_FLOAT = '<svg viewBox="0 0 16 16" width="15" height="15" aria-hidden="true"><rect x="1.5" y="2.5" width="13" height="11" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.3"/><rect x="7" y="5" width="6" height="6" rx="1" fill="currentColor"/></svg>';
function dbtn(txt, cls, title) { var b = el('button', cls, txt); b.type = 'button'; if (title) b.title = title; return b; }   /* not .xl-btn: book.css styles that class */
function prefJ(name, v) {
  if (v === undefined) { var s = store.pref(name); if (s === null || s === undefined) return null; try { return JSON.parse(s); } catch (e) { return null; } }
  store.pref(name, JSON.stringify(v)); return v;
}
function Dock(sim) {
  this.sim = sim; this.root = sim.root;
  this.open = false; this.built = false; this.moved = [];
  this.g = prefJ('tdock') || {};            /* {x, y, w, h} floating card, {sw} side width, {nh} narrow height, mode */
  this.f = prefJ('tfab');                   /* {fx, fy} centre of the button as a share of the window */
}
Dock.prototype.build = function () {
  if (this.built) return;
  this.built = true;
  var self = this;
  var fab = this.fab = dbtn('', 'xl-fab', 'Task, check and solution (F6) – drag to move');
  fab.setAttribute('aria-label', 'Task'); fab.setAttribute('aria-expanded', 'false');
  fab.innerHTML = '<svg class="xl-fring" viewBox="0 0 56 56" aria-hidden="true"><circle cx="28" cy="28" r="25" class="xl-fr0"/><circle cx="28" cy="28" r="25" class="xl-fr1"/></svg>' +
    '<span class="xl-fico xl-fico-o">' + DK_ICON + '</span><span class="xl-fico xl-fico-x">' + DK_X + '</span><span class="xl-fstep" aria-hidden="true"></span>';
  this.fStep = fab.querySelector('.xl-fstep'); this.fRing = fab.querySelector('.xl-fr1');
  this.dragFab();
  var p = this.pan = el('section', 'xl-tdock'); p.setAttribute('role', 'dialog'); p.setAttribute('aria-label', 'Task');
  var h = this.head = el('div', 'xl-tdh');
  h.appendChild(el('span', 'xl-tdgrip')).setAttribute('aria-hidden', 'true');
  var tt = el('div', 'xl-tdtt');
  this.tNum = tt.appendChild(el('span', 'xl-tdnum'));
  this.tTit = tt.appendChild(el('span', 'xl-tdtit'));
  h.appendChild(tt);
  this.tProg = h.appendChild(el('span', 'xl-tdprog'));
  var bPrev = this.bPrev = dbtn('‹', 'xl-tdb', 'Previous spreadsheet task'), bNext = this.bNext = dbtn('›', 'xl-tdb', 'Next spreadsheet task');
  var bMode = this.bMode = dbtn('', 'xl-tdb xl-tdmode');
  var bX = dbtn('', 'xl-tdb xl-tdx', 'Hide (F6 or Esc)'); bX.innerHTML = DK_X; bX.setAttribute('aria-label', 'Hide the task panel');
  [bPrev, bNext, bMode, bX].forEach(function (b) { h.appendChild(b); });
  bPrev.addEventListener('click', function () { self.go(-1); });
  bNext.addEventListener('click', function () { self.go(1); });
  bMode.addEventListener('click', function () { self.setMode(self.mode() === 'side' ? 'float' : 'side'); });
  bX.addEventListener('click', function () { self.toggle(false); self.focusSheet(); });
  p.appendChild(h);
  this.body = p.appendChild(el('div', 'xl-tdbody'));
  this.main = this.body.appendChild(el('div', 'xl-tdmain'));
  this.qBox = this.main.appendChild(el('div', 'xl-tdq'));
  this.rBox = this.main.appendChild(el('div', 'xl-tdr'));
  this.sBox = this.main.appendChild(el('div', 'xl-tds'));
  this.peek = this.body.appendChild(el('div', 'xl-tdpeek')); this.peek.hidden = true;
  this.foot = p.appendChild(el('div', 'xl-tdfoot'));
  ['n', 'e', 's', 'w', 'ne', 'nw', 'se', 'sw'].forEach(function (d) {
    var g = el('div', 'xl-tdrz xl-tdrz-' + d); p.appendChild(g); self.resizer(g, d);
  });
  var nb = this.nbar = el('div', 'xl-tdnbar'); nb.title = 'Drag to change the panel height';
  nb.setAttribute('role', 'separator'); nb.setAttribute('aria-label', 'Task panel height'); p.appendChild(nb); this.resizer(nb, 's');
  this.dragHead();
  /* a theory link opens its target inside the panel; a link to another book opens in a new tab */
  this.body.addEventListener('click', function (ev) {
    var a = ev.target.closest ? ev.target.closest('a[href]') : null; if (!a || !self.body.contains(a)) return;
    var href = a.getAttribute('href') || '';
    if (href.charAt(0) === '#') { var id = ''; try { id = decodeURIComponent(href.slice(1)); } catch (e) { id = href.slice(1); } if (document.getElementById(id)) { ev.preventDefault(); self.showPeek(id, true); } return; }
    if (/^[a-z]+:/i.test(href) && !/^file:/i.test(href)) return;
    ev.preventDefault(); try { window.open(a.href, '_blank'); } catch (e) { location.href = a.href; }
  });
  p.addEventListener('keydown', function (ev) {
    if (ev.key === 'Escape') { ev.preventDefault(); ev.stopPropagation(); if (!self.peek.hidden) self.closePeek(); else { self.toggle(false); self.focusSheet(); } }
  });
  document.addEventListener('keydown', function (ev) {
    if (ev.key === 'F6' && !ev.ctrlKey && !ev.altKey && !ev.metaKey && self.root.classList.contains('xl-full') && self.root.classList.contains('xl-hastd')) {
      ev.preventDefault(); var was = self.open; self.toggle(); if (was) self.focusSheet(); else { try { self.pan.focus({ preventScroll: true }); } catch (e) {} }
    }
  });
  p.tabIndex = -1;
  window.addEventListener('resize', function () { if (self.root.classList.contains('xl-full')) self.layout(); });
};
Dock.prototype.focusSheet = function () { var s = this.sim; try { (s.editing ? s.fbar : s.wrap).focus({ preventScroll: true }); } catch (e) {} };
/* -------- full screen on / off: move the task's parts in and out (a comment keeps each one's place) */
Dock.prototype.take = function (node, into) {
  var ph = document.createComment('xl-dock'); node.parentNode.insertBefore(ph, node);
  this.moved.push([node, ph]); into.appendChild(node);
};
Dock.prototype.full = function (on) {
  var s = this.sim, self = this;
  if (on) {
    this.build();
    this.root.appendChild(this.pan); this.root.appendChild(this.fab);
    var t = this.task = this.root.closest ? this.root.closest('.task') : null, after = false;
    if (t) Array.prototype.slice.call(t.children).forEach(function (c) {
      if (c === self.root) { after = true; return; }
      if (c.classList.contains('task-h')) return;
      self.take(c, after ? self.sBox : self.qBox);
    });
    var sol = s.root.getAttribute('data-solution') && document.getElementById(s.root.getAttribute('data-solution'));
    if (sol && !this.pan.contains(sol)) this.take(sol, this.sBox);
    this.sumTxt = [];
    Array.prototype.forEach.call(this.sBox.querySelectorAll('details > summary'), function (sm) {
      if (sm.parentNode.parentNode !== self.sBox) return;
      self.sumTxt.push([sm, sm.textContent]); sm.textContent = 'Full solution and interpretation';
    });
    this.qBox.hidden = !this.qBox.firstChild;
    this.take(s.actions, this.foot);
    this.take(s.fb, this.rBox); this.take(s.solPanel, this.rBox);
    this.root.classList.add('xl-hastd');
    this.closePeek(true);
    this.update(true);
    var was = prefJ('tdock-open');
    this.toggle(was === null ? true : !!was, true);
    if (!prefJ('tdock-seen')) { prefJ('tdock-seen', 1); this.fab.classList.add('xl-fpulse'); var f = this.fab; setTimeout(function () { f.classList.remove('xl-fpulse'); }, 4200); }
  } else if (this.built) {
    this.sumTxt.forEach(function (x) { x[0].textContent = x[1]; }); this.sumTxt = [];
    for (var i = this.moved.length - 1; i >= 0; i--) { var m = this.moved[i]; if (m[1].parentNode) m[1].parentNode.replaceChild(m[0], m[1]); }
    this.moved = [];
    if (this.pan.parentNode) this.pan.parentNode.removeChild(this.pan);
    if (this.fab.parentNode) this.fab.parentNode.removeChild(this.fab);
    this.root.classList.remove('xl-hastd', 'xl-tdside', 'xl-tdopen');
    this.root.style.removeProperty('--xl-tdw');
    this.open = false;
  }
};
Dock.prototype.narrow = function () { return (this.root.clientWidth || 1000) < 900; };
Dock.prototype.sideW = function () { var W = this.root.clientWidth || 1000; return Math.round(Math.max(300, Math.min(this.g.sw || 400, W * 0.45))); };
Dock.prototype.sideFits = function () { return (this.root.clientWidth || 1000) - this.sideW() >= 560; };
Dock.prototype.mode = function () {
  if (this.narrow()) return 'narrow';
  var m = this.g.mode || 'side';                      /* pinned by default: a spreadsheet needs its columns, nothing gets covered */
  return m === 'side' && this.sideFits() ? 'side' : 'float';
};
Dock.prototype.setMode = function (m) { this.g.mode = m; prefJ('tdock', this.g); this.layout(); };
Dock.prototype.toggle = function (on, quiet) {
  on = on === undefined ? !this.open : !!on;
  this.open = on;
  this.pan.hidden = !on;
  this.root.classList.toggle('xl-tdopen', on);
  this.fab.setAttribute('aria-expanded', on ? 'true' : 'false');
  this.fab.title = on ? 'Hide the task (F6) – drag to move' : 'Task, check and solution (F6) – drag to move';
  if (!quiet) prefJ('tdock-open', on);
  this.layout();
};
/* the top of the area the floating card may use: under the formula bar and the toolbar */
Dock.prototype.top = function () { var t = this.sim.box.querySelector('.xl-tools'); return t ? t.getBoundingClientRect().bottom - this.root.getBoundingClientRect().top : 90; };
Dock.prototype.layout = function () {
  if (!this.built || !this.root.classList.contains('xl-full')) return;
  var p = this.pan, W = this.root.clientWidth, H = this.root.clientHeight, m = this.mode(), s = this.sim;
  p.classList.toggle('xl-tdm-float', m === 'float'); p.classList.toggle('xl-tdm-side', m === 'side'); p.classList.toggle('xl-tdm-narrow', m === 'narrow');
  /* narrow: the panel sits in the sheet's column, between the toolbar and the sheet; otherwise over the window */
  if (m === 'narrow') { var anchor = s.gsPanel || s.newNote; if (p.parentNode !== s.box || p.nextSibling !== anchor) s.box.insertBefore(p, anchor); }
  else if (p.parentNode !== this.root) this.root.insertBefore(p, this.fab);
  var side = this.open && m === 'side';
  this.root.classList.toggle('xl-tdside', side);
  if (side) this.root.style.setProperty('--xl-tdw', this.sideW() + 'px'); else this.root.style.removeProperty('--xl-tdw');
  this.bMode.hidden = m === 'narrow';
  this.bMode.disabled = m === 'float' && !this.sideFits();
  this.bMode.innerHTML = m === 'side' ? DK_FLOAT : DK_SIDE;
  this.bMode.title = m === 'side' ? 'Floating window' : (this.bMode.disabled ? 'Pin to the right (the window is too narrow)' : 'Pin to the right – the sheet moves aside and nothing is covered');
  this.bMode.setAttribute('aria-label', m === 'side' ? 'Floating window' : 'Pin to the right');
  p.style.left = p.style.top = p.style.width = p.style.height = p.style.right = p.style.bottom = '';
  if (m === 'float') {
    var top = this.top(), g = this.g, pw = Math.round(Math.max(300, Math.min(g.w || Math.min(400, W * 0.36), W - 16)));
    var ph = Math.round(Math.max(220, Math.min(g.h || H - top - 104, H - top - 8)));   /* the button stays free below it */
    var x = g.x === undefined ? W - pw - 14 : g.x, y = g.y === undefined ? top + 10 : g.y;
    x = Math.max(4, Math.min(W - pw - 4, x)); y = Math.max(top, Math.min(H - ph - 4, y));
    p.style.left = x + 'px'; p.style.top = y + 'px'; p.style.width = pw + 'px'; p.style.height = ph + 'px';
  } else if (m === 'side') {
    p.style.top = '0px'; p.style.right = '0px'; p.style.bottom = '0px'; p.style.width = this.sideW() + 'px';
  } else {
    var nh = Math.round(Math.max(130, Math.min(this.g.nh || H * 0.38, H - 230)));
    p.style.height = nh + 'px';
  }
  this.placeFab();
  s.renderSel();
};
/* -------- the round button: tap opens or closes, a drag moves it (remembered as a share of the window) */
Dock.prototype.placeFab = function () {
  var b = this.fab, W = this.root.clientWidth, H = this.root.clientHeight, sz = b.offsetWidth || 56, rw = W - (this.root.classList.contains('xl-tdside') ? this.sideW() : 0);
  var f = this.f || { fx: 1 - (sz / 2 + 18) / W, fy: 1 - (sz / 2 + 64) / H };
  var cx = Math.max(sz / 2 + 4, Math.min(rw - sz / 2 - 4, f.fx * W)), cy = Math.max(sz / 2 + 4, Math.min(H - sz / 2 - 4, f.fy * H));
  b.style.left = Math.round(cx - sz / 2) + 'px'; b.style.top = Math.round(cy - sz / 2) + 'px';
};
Dock.prototype.dragFab = function () {
  var self = this, b = this.fab;
  b.addEventListener('pointerdown', function (ev) {
    if (ev.button !== 0) return;
    var x0 = ev.clientX, y0 = ev.clientY, r = b.getBoundingClientRect(), wr = self.root.getBoundingClientRect(), moved = false;
    var ox = x0 - r.left, oy = y0 - r.top;
    try { b.setPointerCapture(ev.pointerId); } catch (e) {}
    function mv(e) {
      if (!moved && Math.abs(e.clientX - x0) + Math.abs(e.clientY - y0) < 7) return;
      if (!moved) { moved = true; b.classList.add('xl-fdrag'); }
      var sz = b.offsetWidth;
      b.style.left = Math.max(4, Math.min(wr.width - sz - 4, e.clientX - wr.left - ox)) + 'px';
      b.style.top = Math.max(4, Math.min(wr.height - sz - 4, e.clientY - wr.top - oy)) + 'px';
    }
    function up() {
      b.removeEventListener('pointermove', mv); b.removeEventListener('pointerup', up); b.removeEventListener('pointercancel', up);
      if (moved) {
        b.classList.remove('xl-fdrag'); b.dataset.moved = '1';
        var sz = b.offsetWidth; self.f = { fx: (b.offsetLeft + sz / 2) / self.root.clientWidth, fy: (b.offsetTop + sz / 2) / self.root.clientHeight }; prefJ('tfab', self.f);
        setTimeout(function () { delete b.dataset.moved; }, 0);
      }
    }
    b.addEventListener('pointermove', mv); b.addEventListener('pointerup', up); b.addEventListener('pointercancel', up);
  });
  b.addEventListener('click', function (ev) { ev.stopPropagation(); if (b.dataset.moved) return; var was = self.open; self.toggle(); if (was) self.focusSheet(); });
  b.addEventListener('dblclick', function (ev) { ev.preventDefault(); });
};
/* -------- moving the floating card by its header, sizes by its edges */
Dock.prototype.dragHead = function () {
  var self = this, h = this.head;
  h.addEventListener('pointerdown', function (ev) {
    if (ev.button !== 0 || ev.target.closest('button') || self.mode() !== 'float') return;
    ev.preventDefault();
    var p = self.pan, x0 = ev.clientX, y0 = ev.clientY, l0 = p.offsetLeft, t0 = p.offsetTop;
    try { h.setPointerCapture(ev.pointerId); } catch (e) {}
    p.classList.add('xl-tdmove');
    function mv(e) {
      var W = self.root.clientWidth, H = self.root.clientHeight, top = self.top();
      p.style.left = Math.max(84 - p.offsetWidth, Math.min(W - 80, l0 + e.clientX - x0)) + 'px';
      p.style.top = Math.max(top, Math.min(H - 40, t0 + e.clientY - y0)) + 'px';
    }
    function up() {
      h.removeEventListener('pointermove', mv); h.removeEventListener('pointerup', up); h.removeEventListener('pointercancel', up);
      p.classList.remove('xl-tdmove');
      self.g.x = p.offsetLeft; self.g.y = p.offsetTop; prefJ('tdock', self.g); self.layout();
    }
    h.addEventListener('pointermove', mv); h.addEventListener('pointerup', up); h.addEventListener('pointercancel', up);
  });
  h.addEventListener('dblclick', function (ev) {
    if (ev.target.closest('button') || self.narrow()) return;
    self.setMode(self.mode() === 'side' ? 'float' : (self.sideFits() ? 'side' : 'float'));
  });
};
Dock.prototype.resizer = function (g, d) {
  var self = this;
  g.addEventListener('pointerdown', function (ev) {
    if (ev.button !== 0) return;
    var m = self.mode();
    if (m === 'side' && d !== 'w') return;
    if (m === 'narrow' && g !== self.nbar) return;
    if (m === 'float' && g === self.nbar) return;
    ev.preventDefault(); ev.stopPropagation();
    var p = self.pan, x0 = ev.clientX, y0 = ev.clientY, L = p.offsetLeft, T = p.offsetTop, Wd = p.offsetWidth, Ht = p.offsetHeight;
    try { g.setPointerCapture(ev.pointerId); } catch (e) {}
    p.classList.add('xl-tdmove');
    function mv(e) {
      var dx = e.clientX - x0, dy = e.clientY - y0, W = self.root.clientWidth, H = self.root.clientHeight, top = self.top();
      if (m === 'side') { var sw = Math.max(300, Math.min(W * 0.45, Wd - dx)); p.style.width = sw + 'px'; self.root.style.setProperty('--xl-tdw', Math.round(sw) + 'px'); self.g.sw = Math.round(sw); return; }
      if (m === 'narrow') { var nh = Math.max(130, Math.min(H - 230, Ht + dy)); p.style.height = nh + 'px'; self.g.nh = Math.round(nh); return; }
      var l = L, t = T, wd = Wd, ht = Ht;
      if (d.indexOf('e') >= 0) wd = Wd + dx;
      if (d.indexOf('s') >= 0) ht = Ht + dy;
      if (d.indexOf('w') >= 0) { wd = Wd - dx; l = L + dx; }
      if (d.indexOf('n') >= 0) { ht = Ht - dy; t = T + dy; }
      if (wd < 300) { if (d.indexOf('w') >= 0) l -= 300 - wd; wd = 300; }
      if (ht < 220) { if (d.indexOf('n') >= 0) t -= 220 - ht; ht = 220; }
      if (t < top) { ht -= top - t; t = top; }
      wd = Math.min(wd, W - 8); ht = Math.min(ht, H - top - 4);
      p.style.left = l + 'px'; p.style.top = t + 'px'; p.style.width = wd + 'px'; p.style.height = ht + 'px';
    }
    function up() {
      g.removeEventListener('pointermove', mv); g.removeEventListener('pointerup', up); g.removeEventListener('pointercancel', up);
      p.classList.remove('xl-tdmove');
      if (m === 'float') { self.g.x = p.offsetLeft; self.g.y = p.offsetTop; self.g.w = p.offsetWidth; self.g.h = p.offsetHeight; }
      prefJ('tdock', self.g); self.layout();
    }
    g.addEventListener('pointermove', mv); g.addEventListener('pointerup', up); g.addEventListener('pointercancel', up);
  });
  g.addEventListener('dblclick', function () {
    var m = self.mode();
    if (m === 'side') delete self.g.sw; else if (m === 'narrow') delete self.g.nh; else { delete self.g.w; delete self.g.h; }
    prefJ('tdock', self.g); self.layout();
  });
};
/* -------- the Excel tasks of this part: ‹ › and the progress ring */
Dock.prototype.list = function () {
  var sec = this.root.closest ? this.root.closest('section') : null;
  var all = (sec || document).querySelectorAll('.xl-ex.xl-on'), out = [];
  for (var i = 0; i < all.length; i++) if (all[i].xlSim) out.push(all[i]);
  return out;
};
Dock.prototype.go = function (d) {
  var L = this.list(), k = L.indexOf(this.root), o = L[k + d];
  if (!o) return;
  var s = this.sim, other = o.xlSim;
  if (s.editing && !s.commit(0, 0)) return;
  s.fullScreen(false);
  try { o.scrollIntoView({ block: 'center' }); } catch (e) { o.scrollIntoView(); }
  other.fullScreen(true);
  if (other.dock.open) { try { other.dock.pan.focus({ preventScroll: true }); } catch (e) {} } else other.dock.focusSheet();
};
Dock.prototype.update = function (reset) {
  if (!this.built) return;
  var L = this.list(), k = L.indexOf(this.root), n = 0, d = 0;
  L.forEach(function (r) { if (r.xlSim.ex.free) return; n++; if (r.xlSim.solved) d++; });
  var t = this.task, tn = t && t.querySelector('.task-h .tn'), tt = t && t.querySelector('.task-h .tt');
  var num = tn ? tn.textContent.trim() : 'Sheet', tit = tt ? tt.textContent.trim() : (this.sim.ex.title || '');
  this.tNum.textContent = num + (this.sim.solved ? ' ✓' : '');
  this.tTit.textContent = tit; this.tTit.hidden = !tit;
  this.tProg.textContent = 'Tasks ' + d + '/' + n; this.tProg.title = 'Spreadsheet tasks solved in this part: ' + d + ' of ' + n;
  this.tProg.hidden = !n;
  this.bPrev.disabled = k <= 0; this.bNext.disabled = k < 0 || k >= L.length - 1;
  var short = (/(\d+[a-z]?)\s*$/i.exec(num) || [])[1] || (k >= 0 ? String(k + 1) : '');
  this.fStep.textContent = short;
  var C = 2 * Math.PI * 25; this.fRing.style.strokeDasharray = (n ? C * d / n : 0).toFixed(1) + ' ' + C.toFixed(1);
  this.fab.classList.toggle('xl-fall', n > 0 && d === n);
  this.fab.setAttribute('aria-label', 'Task ' + num + (n ? ', spreadsheet tasks solved ' + d + ' of ' + n : ''));
  if (reset) this.body.scrollTop = 0;
};
Dock.prototype.esc = function () {
  if (this.built && this.open && this.root.classList.contains('xl-full')) { if (!this.peek.hidden) this.closePeek(); else this.toggle(false); return true; }
  return false;
};
/* -------- a theory link inside the panel: the definition, formula or section it points to, copied without ids */
Dock.prototype.peekNodes = function (t) {
  var tag = t.tagName.toLowerCase(), H = /^h([2-6])$/.exec(tag), out = [], hit = null;
  if (H) {
    var lv = +H[1]; out.push(t);
    for (var n = t.nextElementSibling, k = 0; n && k < 30; n = n.nextElementSibling, k++) {
      var h2 = /^h([2-6])$/.exec(n.tagName.toLowerCase());
      if ((h2 && +h2[1] <= lv) || n.tagName === 'HEADER' || (n.classList && n.classList.contains('navline'))) break;
      out.push(n);
    }
    return { nodes: out, hit: null };
  }
  if (tag === 'tr') { var tb = t.closest('table'); return { nodes: [tb], hit: t, row: t }; }
  if (tag === 'section') { out.push(t.firstElementChild); return { nodes: out, hit: null }; }
  if (t.classList.contains('formula')) {               /* a formula with its symbols ("kde …", the list of symbols, its variants) */
    out.push(t);
    for (var f = t.nextElementSibling, j = 0; f && j < 4; f = f.nextElementSibling, j++) {
      if ((f.classList && (f.classList.contains('sym') || f.classList.contains('f-fr') || f.classList.contains('formula'))) || (f.tagName === 'P' && /^\s*kde\b/i.test(f.textContent))) out.push(f); else break;
    }
    return { nodes: out, hit: null };
  }
  var blk = (t.closest('.box') || (/^(div|p|li|dd|dt|table|figure|pre|blockquote)$/.test(tag) ? t : null) || t.closest('td') && t.closest('tr') || t.closest('p,li,dd,dt,div'));
  if (blk && blk.tagName === 'TR') return { nodes: [blk.closest('table')], hit: t, row: blk };
  if (blk && blk.tagName === 'LI') { var ul = blk.parentNode; return { nodes: [blk], hit: t, list: ul.tagName }; }
  return { nodes: [blk || t], hit: t === blk ? null : t };
};
Dock.prototype.showPeek = function (id, push) {
  var t = document.getElementById(id); if (!t) return;
  var self = this, pk = this.peek, r = this.peekNodes(t);
  if (push) { this.stack = this.stack || []; if (pk.hidden) this.mainTop = this.body.scrollTop; this.stack.push(id); }
  pk.innerHTML = '';
  var bar = pk.appendChild(el('div', 'xl-pkbar'));
  var back = btn('‹ ' + (this.stack && this.stack.length > 1 ? 'Undo' : 'Back to the task'), 'xl-pkback');
  var inBook = btn('Show in the page', 'xl-pkbook', 'Leaves full screen and shows this place in the page');
  bar.appendChild(back); bar.appendChild(inBook);
  back.addEventListener('click', function () { self.stack.pop(); if (self.stack.length) self.showPeek(self.stack[self.stack.length - 1], false); else self.closePeek(); });
  inBook.addEventListener('click', function () {
    var s = self.sim; if (s.editing && !s.commit(0, 0)) return;
    s.fullScreen(false); try { t.scrollIntoView({ block: 'start' }); } catch (e) { t.scrollIntoView(); }
    try { history.replaceState(null, '', '#' + encodeURIComponent(id)); } catch (e) {}
    t.classList.add('xl-pkflash'); setTimeout(function () { t.classList.remove('xl-pkflash'); }, 2200);
  });
  var cap = this.headingOf(r.nodes[0]);
  if (cap && cap !== r.nodes[0]) pk.appendChild(el('p', 'xl-pkcap', cap.textContent.replace(/\s+/g, ' ').trim()));
  var box = pk.appendChild(el('div', 'xl-pkc'));
  r.nodes.forEach(function (n) {
    if (!n) return;
    var c;
    if (r.row && n.tagName === 'TABLE') {                     /* a row of a table: the table's head and that row */
      c = n.cloneNode(false);
      var th = n.querySelector('thead'); if (th) c.appendChild(th.cloneNode(true));
      var tb = document.createElement('tbody'), rc = r.row.cloneNode(true); rc.classList.add('xl-pkhit'); tb.appendChild(rc); c.appendChild(tb);
      var wrap = document.createElement('div'); wrap.className = 'tbl'; wrap.appendChild(c); c = wrap;
    } else if (r.list) { c = document.createElement(r.list); c.appendChild(n.cloneNode(true)); }
    else c = n.cloneNode(true);
    if (r.hit && !r.row && n !== r.hit) {                     /* mark the term itself in its paragraph or box */
      var path = [], x = r.hit; while (x && x !== n) { path.unshift(Array.prototype.indexOf.call(x.parentNode.children, x)); x = x.parentNode; }
      var y = r.list ? c.firstChild : c; path.forEach(function (i) { y = y && y.children[i]; }); if (y) y.classList.add('xl-pkhit');
    }
    Array.prototype.forEach.call(c.querySelectorAll('.xl-ex,.st-ex,script,.navline,.cx'), function (z) { z.parentNode.removeChild(z); });
    if (c.removeAttribute) c.removeAttribute('id');
    Array.prototype.forEach.call(c.querySelectorAll('[id]'), function (z) { z.removeAttribute('id'); });
    Array.prototype.forEach.call(c.querySelectorAll('details'), function (z) { z.open = true; });
    box.appendChild(c);
  });
  this.main.hidden = true; pk.hidden = false;
  this.body.scrollTop = 0;
  if (!this.open) this.toggle(true);
  try { back.focus({ preventScroll: true }); } catch (e) {}
};
/* the heading of the part of the book a peeked element is in (shown above it) */
Dock.prototype.headingOf = function (n) {
  for (var k = 0; n && k < 200; k++) {
    if (/^H[2-5]$/.test(n.tagName)) return n;
    if (n.previousElementSibling) { n = n.previousElementSibling; var hs = n.querySelectorAll ? n.querySelectorAll('h2,h3,h4,h5') : []; if (/^H[2-5]$/.test(n.tagName)) return n; if (hs.length && !n.classList.contains('task')) return hs[hs.length - 1]; }
    else n = n.parentElement;
    if (!n || n.tagName === 'BODY') return null;
  }
  return null;
};
Dock.prototype.closePeek = function (quiet) {
  if (!this.built) return;
  this.stack = []; this.peek.hidden = true; this.peek.innerHTML = ''; this.main.hidden = false;
  if (!quiet) this.body.scrollTop = this.mainTop || 0;
};

/* ------------------------------------------------------------------ Excel's help while writing a function (2.3.0)
   2.3.0: as in real Excel for every function — the ScreenTip
   under the cell or the formula bar while typing =ROUNDUP( … (the argument at the caret in bold) and the Function Arguments
   dialog (fx, Shift+F3, or Ctrl+A after the name). With them come Formula AutoComplete (the list of functions while typing a
   name; Tab or a tap inserts NAME( ) and Insert Function (fx on a cell without a function). Texts: xlsim-fninfo.js.
   - ScreenTip: a click on an argument's name selects that argument in the formula; the function's name opens its help.
   - Function Arguments: one field per argument (a repeating one grows: Number1, Number2, Number3 …), "= value" of each
     field, "= result" of the function, its description, the description of the field with the caret, "Formula result =",
     Help on this function, OK, Cancel. While it is open a click (tap) on a cell or a drag over a range writes the reference
     into the field with the caret — also on another sheet's tab; F4 cycles $ in the field; the arrow button folds the dialog
     to its field so the sheet can be seen. Typing in a field rewrites the formula bar at once, as in Excel.
   - Insert Function: Search for a function + Go, Or select a category (Most Recently Used, All, Excel's categories that
     have functions here), Select a function, its syntax and description; OK inserts NAME() and opens Function Arguments. */
var FI = X.FNINFO;
var ICON_COLLAPSE = '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><rect x="1.5" y="3.5" width="13" height="9" rx="1" fill="none" stroke="currentColor"/><path d="M8 11V6M5.6 8.2 8 5.8l2.4 2.4" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
var ICON_EXPAND = '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><rect x="1.5" y="3.5" width="13" height="9" rx="1" fill="none" stroke="currentColor"/><path d="M8 5.8v5M5.6 8.6 8 11l2.4-2.4" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/></svg>';
var PLACE_SEARCH = 'Describe what you want to do, then click Go';
var MRU_DEFAULT = ['SUM', 'AVERAGE', 'IF', 'COUNT', 'MAX', 'SUMIF', 'PMT', 'STDEV'];

function fnNames() { return Object.keys(FI.INFO).sort(); }
function helpHref(name) {
  var id = (X.HELP || {})[name];
  if (id) return document.getElementById(id) ? '#' + id : (X.HELP_BOOK ? X.HELP_BOOK + '#' + id : 'https://support.microsoft.com/search/results?query=' + encodeURIComponent(name + ' function'));
  return 'https://support.microsoft.com/search/results?query=' + encodeURIComponent(name + ' function');
}
function openHelp(name) {
  var a = el('a'); a.href = helpHref(name); a.target = '_blank'; a.rel = 'noopener';
  document.body.appendChild(a); a.click(); a.remove();
}
/* a value as Excel's dialog shows it after "=": 72.1, "text", TRUE, #N/A, {1,2,3;4,5,6} */
function dlgValue(v, loc) {
  if (X.isErr(v)) return v.code;
  if (v === null || v === undefined) return '0';
  if (v instanceof X.XLRange) {
    if (v.rows === 1 && v.cols === 1) return dlgValue(v.vals[0][0], loc);
    var cs = loc === 'en' ? ',' : '\\', rs = ';', out = '{';
    for (var r = 0; r < v.rows; r++) {
      if (r) out += rs;
      for (var c = 0; c < v.cols; c++) { if (c) out += cs; out += dlgValue(v.vals[r][c], loc); if (out.length > 120) return out + '...'; }
    }
    return out + '}';
  }
  if (typeof v === 'number') return X.fmtGeneral(v, loc);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return '"' + v + '"';
}

function FnHelp(sim) {
  var self = this;
  this.sim = sim; this.A = null; this.I = null; this.acNo = null; this.acSel = 0; this.acList = [];
  this.tip = el('div', 'xl-stip'); this.tip.hidden = true; this.tip.setAttribute('role', 'tooltip');
  this.ac = el('div', 'xl-ac'); this.ac.hidden = true;
  this.acUl = el('ul', 'xl-ac-l'); this.acUl.setAttribute('role', 'listbox'); this.acUl.setAttribute('aria-label', 'Funkcie');
  this.acD = el('div', 'xl-ac-d');
  this.ac.appendChild(this.acUl); this.ac.appendChild(this.acD);
  sim.box.appendChild(this.tip); sim.box.appendChild(this.ac);
  [this.tip, this.ac].forEach(function (n) {
    n.addEventListener('pointerdown', function (ev) { ev.preventDefault(); });          // the formula bar keeps the caret
    n.addEventListener('touchstart', function (ev) { if (ev.cancelable) ev.preventDefault(); }, { passive: false });
  });

  /* keys in the formula bar: before the sheet's own handler (registered first) */
  sim.fbar.addEventListener('keydown', function (ev) {
    var k = ev.key;
    if (self.A || self.I) {                               // a dialog is open: the formula bar is only shown
      if (k === 'Enter') { ev.preventDefault(); ev.stopImmediatePropagation(); if (self.A) self.argsOk(); else self.insOk(); }
      else if (k === 'Escape') { ev.preventDefault(); ev.stopImmediatePropagation(); if (self.A) self.argsCancel(); else self.insCancel(); }
      else if (k !== 'Tab') { ev.preventDefault(); ev.stopImmediatePropagation(); }
      return;
    }
    if (!sim.editing) return;
    if (!self.ac.hidden) {
      if (k === 'ArrowDown' || k === 'ArrowUp' || k === 'PageDown' || k === 'PageUp') {
        ev.preventDefault(); ev.stopImmediatePropagation();
        var step = k === 'ArrowDown' ? 1 : k === 'ArrowUp' ? -1 : k === 'PageDown' ? 8 : -8;
        self.acPick(Math.max(0, Math.min(self.acList.length - 1, self.acSel + step))); return;
      }
      if (k === 'Tab') { ev.preventDefault(); ev.stopImmediatePropagation(); self.acAccept(self.acSel); return; }
      if (k === 'Escape') { ev.preventDefault(); ev.stopImmediatePropagation(); self.acNo = self.acKey(); self.hideAc(); return; }
    }
    if (k === 'F3' && ev.shiftKey) { ev.preventDefault(); ev.stopImmediatePropagation(); self.fx(); return; }
    if ((k === 'a' || k === 'A') && (ev.ctrlKey || ev.metaKey) && !ev.shiftKey && !ev.altKey) {
      var t = sim.fbar.value, pos = self.caret(), m = /([A-Za-z_][A-Za-z0-9_.]*)(\(?)$/.exec(t.slice(0, pos));
      if (t[0] === '=' && m && FI.INFO[m[1].toUpperCase()]) {
        ev.preventDefault(); ev.stopImmediatePropagation();
        if (!m[2]) { sim.fbar.value = t.slice(0, pos) + '(' + t.slice(pos); pos++; self.setCaret(pos); }
        var c = X.callAt(sim.fbar.value, pos, sim.loc); if (c) { self.startedEdit = false; self.openArgs(c); }
      }
    }
  });
  ['keyup', 'click'].forEach(function (e) { sim.fbar.addEventListener(e, function () { if (sim.editing) self.update(); }); });
  sim.fbar.addEventListener('pointerdown', function () { if (sim.editing) sim.editIn = 'bar'; });
  sim.fbar.addEventListener('blur', function () { setTimeout(function () { if (document.activeElement !== sim.fbar && document.activeElement !== sim.ced && !self.A && !self.I) self.hideTips(); }, 150); });
  sim.wrap.addEventListener('keydown', function (ev) {
    if (ev.key === 'F3' && ev.shiftKey && !sim.editing) { ev.preventDefault(); self.fx(); }
  });
  sim.wrap.addEventListener('scroll', function () { if (sim.editing) self.update(); }, { passive: true });
  window.addEventListener('resize', function () { if (self.A || self.I) self.place(self.A ? self.A.root : self.I.root, true); });
}
FnHelp.prototype.caret = function () { var f = this.sim.fbar; return f.selectionStart == null ? f.value.length : f.selectionStart; };
FnHelp.prototype.setCaret = function (a, b) { try { this.sim.fbar.setSelectionRange(a, b === undefined ? a : b); } catch (e) {} this.sim.syncEd(); };
FnHelp.prototype.hideTips = function () { this.tip.hidden = true; this.hideAc(); };
FnHelp.prototype.hideAc = function () { this.ac.hidden = true; this.acList = []; };
FnHelp.prototype.acKey = function () { var w = X.wordAt(this.sim.fbar.value, this.caret()); return w ? w.start + ':' + this.sim.fbar.value.slice(0, w.start) : null; };

/* where to show a tip: under the cell being edited, or under the formula bar at the given character */
FnHelp.prototype.anchor = function (charIdx) {
  var s = this.sim, box = s.box.getBoundingClientRect(), r;
  if (s.editIn !== 'bar' && s.view === 0) {
    var td = s.td[X.addr(s.act.r, s.act.c)];
    if (td) {
      r = td.getBoundingClientRect(); var w = s.wrap.getBoundingClientRect();
      if (r.bottom > w.top && r.top < w.bottom) return { x: Math.max(r.left, w.left) - box.left, y: r.bottom - box.top + 2 };
    }
  }
  var f = s.fbar, fr = f.getBoundingClientRect(), cs = window.getComputedStyle(f);
  if (!this.cv) this.cv = document.createElement('canvas');
  var g = this.cv.getContext('2d'); g.font = cs.fontStyle + ' ' + cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
  var x = fr.left + parseFloat(cs.paddingLeft || 0) + parseFloat(cs.borderLeftWidth || 0) + g.measureText(f.value.slice(0, charIdx)).width - f.scrollLeft;
  x = Math.max(fr.left, Math.min(fr.right - 40, x));
  return { x: x - box.left, y: fr.bottom - box.top + 3 };
};
FnHelp.prototype.put = function (node, p) {
  var W = this.sim.box.clientWidth;
  node.style.left = '0px'; node.style.top = p.y + 'px'; node.style.maxWidth = Math.max(160, W - 8) + 'px';
  var w = node.offsetWidth;
  node.style.left = Math.max(4, Math.min(W - w - 4, p.x)) + 'px';
};

/* after every change of the formula or the caret */
FnHelp.prototype.update = function () {
  var s = this.sim;
  if (!s.editing || this.A || this.I || s.fbar.value[0] !== '=') { this.hideTips(); return; }
  var t = s.fbar.value, pos = this.caret();
  var w = X.wordAt(t, pos), key = this.acKey();
  if (this.acNo && this.acNo !== key) this.acNo = null;
  var list = [];
  if (w && !this.acNo) { var up = w.prefix.toUpperCase(); list = fnNames().filter(function (n) { return n.indexOf(up) === 0; }); }
  if (list.length) {
    this.tip.hidden = true;
    if (list.join() !== this.acList.join()) { this.acList = list; this.acSel = 0; this.acRender(); }
    this.ac.hidden = false; this.acW = w;
    this.put(this.ac, this.anchor(w.start));
    this.acPick(this.acSel);
    return;
  }
  this.hideAc();
  var c = X.callAt(t, pos, s.loc), info = c && FI.INFO[c.name];
  if (!info) { this.tip.hidden = true; return; }
  this.tipRender(c);
  this.tip.hidden = false;
  this.put(this.tip, this.anchor(c.start));
};
FnHelp.prototype.tipRender = function (c) {
  var self = this, s = this.sim, parts = FI.tipParts(c.name, s.loc, c.arg);
  this.tip.innerHTML = '';
  parts.forEach(function (p, i) {
    var sp;
    if (i === 0) {
      sp = el('span', 'xl-stip-fn', c.name); sp.title = 'Help on function ' + c.name;
      sp.addEventListener('click', function () { openHelp(c.name); });
      self.tip.appendChild(sp); self.tip.appendChild(document.createTextNode('('));
      return;
    }
    if (p.arg === undefined) { self.tip.appendChild(document.createTextNode(p.t)); return; }
    sp = el('span', 'xl-stip-a' + (p.arg === c.arg ? ' xl-stip-on' : ''), p.t);
    if (c.args[p.arg]) {
      sp.classList.add('xl-stip-go');
      sp.addEventListener('click', function () { var a = c.args[p.arg]; s.fbar.focus(); self.setCaret(a.start, a.end); self.update(); });
    }
    self.tip.appendChild(sp);
  });
};
FnHelp.prototype.acRender = function () {
  var self = this;
  this.acUl.innerHTML = '';
  this.acList.forEach(function (n, i) {
    var li = el('li', 'xl-ac-i'); li.setAttribute('role', 'option');
    li.appendChild(el('span', 'xl-ac-ic', 'fx')); li.appendChild(el('span', '', n));
    li.addEventListener('mouseenter', function () { self.acPick(i); });
    li.addEventListener('click', function () { self.acAccept(i); });
    li.addEventListener('dblclick', function (ev) { ev.preventDefault(); });
    self.acUl.appendChild(li);
  });
};
FnHelp.prototype.acPick = function (i) {
  this.acSel = i;
  var items = this.acUl.children;
  for (var k = 0; k < items.length; k++) { items[k].classList.toggle('xl-ac-on', k === i); items[k].setAttribute('aria-selected', k === i ? 'true' : 'false'); }
  var li = items[i]; if (li) { var t = li.offsetTop, b = t + li.offsetHeight; if (t < this.acUl.scrollTop) this.acUl.scrollTop = t; else if (b > this.acUl.scrollTop + this.acUl.clientHeight) this.acUl.scrollTop = b - this.acUl.clientHeight; }
  var info = FI.INFO[this.acList[i]];
  this.acD.textContent = info ? info.desc : '';
  this.acD.hidden = !info;
};
FnHelp.prototype.acAccept = function (i) {
  var s = this.sim, name = this.acList[i], w = this.acW; if (!name || !w) return;
  var t = s.fbar.value, pos = this.caret();
  s.fbar.value = t.slice(0, w.start) + name + '(' + t.slice(pos);
  s.pointing = null;
  this.hideAc();
  s.fbar.focus(); this.setCaret(w.start + name.length + 1);
  s.render();
};

/* ---------- fx */
FnHelp.prototype.fx = function () {
  var s = this.sim;
  if (this.A || this.I) return;
  if (s.view !== 0) s.showView(0);
  this.startedEdit = false;
  if (!s.editing) {
    var cur = s.sheet.input(s.act.r, s.act.c);
    if (cur[0] === '=') {
      if (!s.startEdit(cur)) return;
      this.startedEdit = true;
      var calls = X.callsIn(cur, s.loc).filter(function (c) { return FI.INFO[c.name]; });
      if (calls.length) { this.openArgs(calls[0]); return; }
      this.openInsert(); return;
    }
    if (!s.startEdit('=')) return;
    this.startedEdit = true; this.openInsert(); return;
  }
  var t = s.fbar.value, pos = this.caret();
  if (t[0] !== '=') { s.fbar.value = '='; this.setCaret(1); s.render(); this.openInsert(); return; }
  var c = X.callAt(t, pos, s.loc);
  if (c && FI.INFO[c.name]) this.openArgs(c); else this.openInsert();
};

/* ---------- a dialog window of the sheet: title bar (drag), ?, × */
FnHelp.prototype.dialog = function (title, cls, onHelp, onClose) {
  var self = this, root = el('div', 'xl-dlg ' + cls); root.setAttribute('role', 'dialog'); root.setAttribute('aria-label', title);
  var tb = el('div', 'xl-dlg-tb'), tt = el('span', 'xl-dlg-tt', title);
  var hb = dbtn('?', 'xl-dlg-x', 'Help'), xb = dbtn('', 'xl-dlg-x', 'Close'); xb.innerHTML = DK_X;
  hb.addEventListener('click', onHelp); xb.addEventListener('click', onClose);
  tb.appendChild(tt); tb.appendChild(hb); tb.appendChild(xb); root.appendChild(tb);
  var drag = null;
  tb.addEventListener('pointerdown', function (ev) {
    if (ev.target.closest('button')) return;
    drag = { x: ev.clientX, y: ev.clientY, l: root.offsetLeft, t: root.offsetTop };
    try { tb.setPointerCapture(ev.pointerId); } catch (e) {}
    ev.preventDefault();
  });
  tb.addEventListener('pointermove', function (ev) {
    if (!drag) return;
    root.style.left = (drag.l + ev.clientX - drag.x) + 'px'; root.style.top = (drag.t + ev.clientY - drag.y) + 'px';
    self.moved = true; self.place(root, true);
  });
  tb.addEventListener('pointerup', function () { drag = null; });
  root.addEventListener('keydown', function (ev) { ev.stopPropagation(); });
  this.sim.box.appendChild(root);
  return root;
};
/* keep a dialog inside the sheet's frame; first time: under the formula bar */
FnHelp.prototype.place = function (root, keep) {
  var box = this.sim.box, W = box.clientWidth, H = box.clientHeight;
  root.style.maxWidth = (W - 8) + 'px';
  var l = keep ? root.offsetLeft : Math.max(4, Math.min(W - root.offsetWidth - 4, this.sim.fbar.offsetLeft - 40));
  var t = keep ? root.offsetTop : this.sim.fbar.offsetTop + this.sim.fbar.offsetHeight + 8;
  l = Math.max(4, Math.min(W - root.offsetWidth - 4, l)); t = Math.max(4, Math.min(Math.max(4, H - root.offsetHeight - 4), t));
  root.style.left = l + 'px'; root.style.top = t + 'px';
};
FnHelp.prototype.closeAll = function () {
  if (this.A) { this.A.root.remove(); this.A = null; }
  if (this.I) { this.I.root.remove(); this.I = null; }
  this.sim.box.classList.remove('xl-dlg-open');
  this.sim.fbar.readOnly = !this.sim.editing && this.sim.isLocked(this.sim.act.r, this.sim.act.c);
  this.hideTips();
};

/* ---------- Insert Function */
FnHelp.prototype.mru = function () {
  var v = store.pref('fnmru'), a = null; try { a = JSON.parse(v); } catch (e) {}
  return (a && a.length ? a : MRU_DEFAULT).filter(function (n) { return FI.INFO[n]; });
};
FnHelp.prototype.openInsert = function () {
  var self = this, s = this.sim;
  this.hideTips();
  var I = this.I = { pos: this.caret(), orig: s.fbar.value, sel: null, list: [] };
  s.fbar.readOnly = true; s.box.classList.add('xl-dlg-open');
  var root = I.root = this.dialog('Insert Function', 'xl-ins', function () { if (I.sel) openHelp(I.sel); }, function () { self.insCancel(); });
  var main = el('div', 'xl-dlg-main');
  var l1 = el('label', 'xl-dlg-lbl', 'Search for a function:'); l1.htmlFor = '';
  var r1 = el('div', 'xl-ins-search'), q = I.q = el('input', 'xl-dlg-in'); q.type = 'text'; q.placeholder = PLACE_SEARCH;
  q.setAttribute('autocomplete', 'off'); q.setAttribute('autocapitalize', 'off'); q.spellcheck = false;
  var go = dbtn('Go', 'xl-dlg-b'); r1.appendChild(q); r1.appendChild(go);
  var r2 = el('div', 'xl-ins-cat'), l2 = el('label', 'xl-dlg-lbl', 'Or pick a category:'), cat = I.cat = el('select', 'xl-dlg-sel');
  var cats = ['Most Recently Used', 'All'].concat(FI.CATEGORIES.filter(function (c) { return fnNames().some(function (n) { return FI.INFO[n].cat === c; }); }));
  cats.forEach(function (c) { var o = el('option', '', c); o.value = c; cat.appendChild(o); });
  r2.appendChild(l2); r2.appendChild(cat);
  var l3 = el('div', 'xl-dlg-lbl', 'Select a function:');
  var lb = I.lb = el('div', 'xl-ins-list'); lb.setAttribute('role', 'listbox'); lb.tabIndex = 0; lb.setAttribute('aria-label', 'Select a function');
  var sig = I.sig = el('p', 'xl-ins-sig'), desc = I.desc = el('p', 'xl-ins-desc');
  main.appendChild(l1); main.appendChild(r1); main.appendChild(r2); main.appendChild(l3); main.appendChild(lb); main.appendChild(sig); main.appendChild(desc);
  root.appendChild(main);
  var foot = el('div', 'xl-dlg-foot'), help = el('a', 'xl-dlg-help', 'Help on this function'); help.href = '#';
  help.addEventListener('click', function (ev) { ev.preventDefault(); if (I.sel) openHelp(I.sel); });
  var ok = dbtn('OK', 'xl-dlg-b xl-dlg-ok'), cancel = dbtn('Cancel', 'xl-dlg-b');
  foot.appendChild(help); foot.appendChild(ok); foot.appendChild(cancel); root.appendChild(foot);

  function fill(names) {
    I.list = names; lb.innerHTML = '';
    names.forEach(function (n, i) {
      var it = el('div', 'xl-ins-it', n); it.setAttribute('role', 'option');
      it.addEventListener('click', function () { pick(i); });
      it.addEventListener('dblclick', function () { pick(i); self.insOk(); });
      lb.appendChild(it);
    });
    pick(names.length ? 0 : -1);
  }
  function pick(i) {
    var items = lb.children;
    for (var k = 0; k < items.length; k++) { items[k].classList.toggle('xl-ins-on', k === i); items[k].setAttribute('aria-selected', k === i ? 'true' : 'false'); }
    I.sel = i >= 0 ? I.list[i] : null; I.idx = i;
    if (items[i]) { var t = items[i].offsetTop, b = t + items[i].offsetHeight; if (t < lb.scrollTop) lb.scrollTop = t; else if (b > lb.scrollTop + lb.clientHeight) lb.scrollTop = b - lb.clientHeight; }
    sig.textContent = I.sel ? FI.signature(I.sel, s.loc) : '';
    desc.textContent = I.sel ? FI.INFO[I.sel].desc : (I.searched ? 'No functions match your search. Try a different description.' : '');
  }
  function byCat() {
    var c = cat.value;
    if (c === 'Recommended') return;
    I.searched = false;
    fill(c === 'Most Recently Used' ? self.mru() : fnNames().filter(function (n) { return c === 'All' || FI.INFO[n].cat === c; }));
  }
  function search() {
    var words = q.value.toLowerCase().split(/[^a-z0-9.]+/).filter(function (w) { return w.length > 1; });
    if (!words.length) return;
    var scored = fnNames().map(function (n) {
      var info = FI.INFO[n], txt = (info.desc + ' ' + info.args.map(function (a) { return a.n + ' ' + a.d; }).join(' ')).toLowerCase(), sc = 0;
      words.forEach(function (w) { if (n.toLowerCase() === w) sc += 10; else if (n.toLowerCase().indexOf(w) >= 0) sc += 4; if (info.desc.toLowerCase().indexOf(w) >= 0) sc += 2; else if (txt.indexOf(w) >= 0) sc += 1; });
      return { n: n, sc: sc };
    }).filter(function (o) { return o.sc > 0; }).sort(function (a, b) { return b.sc - a.sc || (a.n < b.n ? -1 : 1); }).slice(0, 30).map(function (o) { return o.n; });
    if (!cat.querySelector('option[value="Recommended"]')) { var o = el('option', '', 'Recommended'); o.value = 'Recommended'; cat.insertBefore(o, cat.firstChild); }
    cat.value = 'Recommended'; I.searched = true; fill(scored);
  }
  cat.addEventListener('change', byCat);
  go.addEventListener('click', search);
  q.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') { ev.preventDefault(); search(); } else if (ev.key === 'Escape') { ev.preventDefault(); self.insCancel(); } });
  lb.addEventListener('keydown', function (ev) {
    var k = ev.key;
    if (k === 'ArrowDown' || k === 'ArrowUp') { ev.preventDefault(); pick(Math.max(0, Math.min(I.list.length - 1, I.idx + (k === 'ArrowDown' ? 1 : -1)))); }
    else if (k === 'Enter') { ev.preventDefault(); self.insOk(); }
    else if (k === 'Escape') { ev.preventDefault(); self.insCancel(); }
    else if (k.length === 1 && /[a-z]/i.test(k)) { var j = I.list.findIndex(function (n) { return n[0] === k.toUpperCase(); }); if (j >= 0) pick(j); }
  });
  root.addEventListener('keydown', function (ev) { if (ev.key === 'Escape') { ev.preventDefault(); self.insCancel(); } });
  ok.addEventListener('click', function () { self.insOk(); });
  cancel.addEventListener('click', function () { self.insCancel(); });
  byCat();
  this.place(root, false);
  try { lb.focus({ preventScroll: true }); } catch (e) {}
};
FnHelp.prototype.insOk = function () {
  var s = this.sim, I = this.I; if (!I || !I.sel) return;
  var name = I.sel, m = this.mru().filter(function (n) { return n !== name; }); m.unshift(name); store.pref('fnmru', JSON.stringify(m.slice(0, 10)));
  I.root.remove(); this.I = null; this.I0 = I.orig;
  var t = I.orig, pos = I.pos;
  s.fbar.value = t.slice(0, pos) + name + '()' + t.slice(pos);
  s.pointing = null; s.render();
  var c = X.callAt(s.fbar.value, pos + name.length + 1, s.loc);
  if (c) this.openArgs(c, true); else this.closeAll();
};
FnHelp.prototype.insCancel = function () {
  var s = this.sim, I = this.I; if (!I) return;
  this.closeAll();
  s.cancel();                                            // Excel: Cancel ends the entry, the cell keeps what it had
};

/* ---------- Function Arguments */
FnHelp.prototype.openArgs = function (c, fromInsert) {
  var self = this, s = this.sim, t = s.fbar.value, info = FI.INFO[c.name];
  this.hideTips();
  if (this.I) { this.I.root.remove(); this.I = null; }
  var vals = c.args.map(function (a) { return a.text; });
  if (vals.length === 1 && vals[0] === '' ) vals = [];
  var A = this.A = { name: c.name, info: info, before: t.slice(0, c.start), after: c.close >= 0 ? t.slice(c.close + 1) : '',
    vals: vals, orig: fromInsert && this.I0 != null ? this.I0 : t, active: 0, rows: [], ptr: null, fold: false };
  s.fbar.readOnly = true; s.box.classList.add('xl-dlg-open');
  var root = A.root = this.dialog('Function Arguments', 'xl-args', function () { openHelp(A.name); }, function () { self.argsCancel(); });
  var main = A.main = el('div', 'xl-dlg-main');
  var fs = el('fieldset', 'xl-args-fs'), lg = el('legend', '', A.name);
  A.rowsBox = el('div', 'xl-args-rows');
  A.res = el('div', 'xl-args-res');
  fs.appendChild(lg); fs.appendChild(A.rowsBox); fs.appendChild(A.res);
  A.desc = el('p', 'xl-args-desc', info.desc);
  A.adesc = el('p', 'xl-args-ad');
  A.fres = el('div', 'xl-args-fres');
  main.appendChild(fs); main.appendChild(A.desc); main.appendChild(A.adesc); main.appendChild(A.fres);
  root.appendChild(main);
  var foot = el('div', 'xl-dlg-foot'), help = el('a', 'xl-dlg-help', 'Help on this function'); help.href = helpHref(A.name); help.target = '_blank'; help.rel = 'noopener';
  var ok = dbtn('OK', 'xl-dlg-b xl-dlg-ok'), cancel = dbtn('Cancel', 'xl-dlg-b');
  ok.addEventListener('click', function () { self.argsOk(); }); cancel.addEventListener('click', function () { self.argsCancel(); });
  foot.appendChild(help); foot.appendChild(ok); foot.appendChild(cancel); root.appendChild(foot);
  root.addEventListener('keydown', function (ev) {
    if (ev.key === 'Escape') { ev.preventDefault(); self.argsCancel(); }
    else if (ev.key === 'Enter' && !ev.target.closest('a,button')) { ev.preventDefault(); self.argsOk(); }
  });
  this.I0 = null;
  this.argRows();
  this.argWrite();
  this.place(root, false);
  this.focusField(0);
};
FnHelp.prototype.argCount = function () {
  var A = this.A, info = A.info, last = -1;
  A.vals.forEach(function (v, i) { if (String(v).trim() !== '') last = i; });
  if (!info.rep) return Math.max(info.args.length, A.vals.length);
  var n;
  if (info.pairs) { n = Math.max(info.opt, last + 2); var fx = info.args.length - 4; if (n > fx && (n - fx) % 2) n++; }
  else n = Math.max(info.args.length, last + 2);
  return Math.min(info.max, Math.max(n, A.vals.length));
};
FnHelp.prototype.argRows = function () {
  var self = this, A = this.A, s = this.sim, n = this.argCount(), list = FI.argList(A.info, n);
  A.rowsBox.innerHTML = ''; A.rows = [];
  if (!A.info.args.length) { A.rowsBox.appendChild(el('p', 'xl-args-none', 'This function takes no arguments.')); return; }
  list.forEach(function (a, i) {
    var row = el('div', 'xl-args-row'), lab = el('label', 'xl-args-lab' + (i < A.info.opt ? ' xl-args-req' : ''), FI.cap(a.n));
    var inp = el('input', 'xl-args-in'); inp.type = 'text'; inp.value = A.vals[i] || '';
    inp.setAttribute('autocomplete', 'off'); inp.setAttribute('autocapitalize', 'off'); inp.setAttribute('autocorrect', 'off'); inp.spellcheck = false;
    inp.setAttribute('aria-label', FI.cap(a.n));
    var id = 'xlfa-' + s.ex.id + '-' + i; inp.id = id; lab.htmlFor = id;
    var cb = dbtn('', 'xl-args-col', 'Collapse Dialog'); cb.innerHTML = ICON_COLLAPSE;
    var val = el('span', 'xl-args-v');
    row.appendChild(lab); row.appendChild(inp); row.appendChild(cb); row.appendChild(val);
    A.rowsBox.appendChild(row);
    A.rows.push({ inp: inp, val: val, a: a });
    inp.addEventListener('focus', function () { A.active = i; A.ptr = null; self.argDesc(); });
    inp.addEventListener('input', function () { A.ptr = null; self.argInput(i); });
    inp.addEventListener('keydown', function (ev) {
      if (ev.key === 'F4') {
        ev.preventDefault();
        var r = X.cycleRef('=' + inp.value, (inp.selectionStart == null ? inp.value.length : inp.selectionStart) + 1, s.loc);
        if (r) { inp.value = r.text.slice(1); try { inp.setSelectionRange(r.caret - 1, r.caret - 1); } catch (e) {} self.argInput(i); }
      }
    });
    cb.addEventListener('pointerdown', function (ev) { ev.preventDefault(); });
    cb.addEventListener('click', function () { A.active = i; self.fold(!A.fold); });
  });
};
FnHelp.prototype.focusField = function (i) {
  var A = this.A; if (!A || !A.rows.length) return;
  var r = A.rows[Math.max(0, Math.min(A.rows.length - 1, i === undefined ? A.active : i))];
  try { r.inp.focus({ preventScroll: true }); } catch (e) { r.inp.focus(); }
};
FnHelp.prototype.fold = function (on) {
  var A = this.A; A.fold = on;
  A.root.classList.toggle('xl-dlg-fold', on);
  A.rows.forEach(function (r, k) { r.inp.parentNode.classList.toggle('xl-args-only', k === A.active); r.inp.parentNode.querySelector('.xl-args-col').innerHTML = on ? ICON_EXPAND : ICON_COLLAPSE; });
  this.place(A.root, true); this.focusField();
};
FnHelp.prototype.argInput = function (i) {
  var A = this.A, n0 = A.rows.length;
  A.vals[i] = A.rows[i].inp.value;
  if (this.argCount() !== n0) {
    var caret = A.rows[i].inp.selectionStart;
    this.argRows();
    if (A.fold) this.fold(true);
    var r = A.rows[i]; if (r) { r.inp.focus(); try { r.inp.setSelectionRange(caret, caret); } catch (e) {} }
  }
  this.argWrite();
};
FnHelp.prototype.argText = function () {
  var A = this.A, sep = this.sim.loc === 'en' ? ',' : ';', v = A.vals.slice(0, A.rows.length || A.vals.length), last = -1;
  v.forEach(function (x, i) { if (String(x).trim() !== '') last = i; });
  return A.name + '(' + v.slice(0, last + 1).join(sep) + ')';
};
/* the formula bar follows the dialog; the previews are recalculated */
FnHelp.prototype.argWrite = function () {
  var self = this, A = this.A, s = this.sim, fn = this.argText();
  s.fbar.value = A.before + fn + A.after;
  s.pointing = null;
  s.render();
  var sh = s.sheet, loc = s.loc, missing = false;
  A.rows.forEach(function (r, i) {
    var v = String(A.vals[i] || '');
    r.val.classList.toggle('xl-args-ph', v.trim() === '');
    if (v.trim() === '') { r.val.textContent = '= ' + r.a.t; if (i < A.info.opt) missing = true; return; }
    var e = sh.evalText(v);
    r.val.textContent = e.error ? '=' : '= ' + dlgValue(e.v, loc);
    r.val.title = r.val.textContent;
  });
  var er = missing ? null : sh.evalText(fn);
  A.res.textContent = er && !er.error ? '= ' + dlgValue(er.v, loc) : '=';
  var full = s.fbar.value, fr = full.length > 1 ? sh.evalText(full.slice(1)) : null, out = '';
  if (fr && !fr.error && !missing) {
    var v = fr.v; if (v instanceof X.XLRange) v = v.rows === 1 && v.cols === 1 ? v.vals[0][0] : X.ERR.VALUE;
    var cell = sh.cell(s.act.r, s.act.c);
    out = X.display(v === null ? 0 : v, cell && cell.fmt, loc);
  }
  A.fres.innerHTML = ''; A.fres.appendChild(document.createTextNode('Formula result = ')); A.fres.appendChild(el('span', 'xl-args-fv', out));
  this.argDesc();
};
FnHelp.prototype.argDesc = function () {
  var A = this.A; if (!A) return;
  A.adesc.innerHTML = '';
  if (!A.rows.length) return;
  var r = A.rows[A.active] || A.rows[0];
  A.adesc.appendChild(el('b', '', FI.cap(r.a.n) + (A.info.colon ? ':' : '')));
  A.adesc.appendChild(document.createTextNode('  ' + r.a.d));
};
/* a click or tap on a cell while the dialog is open: its reference goes into the field with the caret */
FnHelp.prototype.capture = function (ev, p) {
  if (this.I) { ev.preventDefault(); return true; }        // Insert Function is modal, as in Excel
  if (!this.A) return false;
  var s = this.sim, q = p.v ? p : s.anchorOf(p.r, p.c);
  ev.preventDefault();
  this.pointRef(X.addr(q.r, q.c), null, p.v);
  s.justPointed = true;
  this.drag = { from: { r: q.r, c: q.c }, v: p.v, mouse: ev.pointerType === 'mouse' };
  return true;
};
FnHelp.prototype.dragTo = function (ev) {
  if (!this.drag || !this.drag.mouse || !ev.buttons) return;
  var q = this.sim.cellFromPoint(ev.clientX, ev.clientY), d = this.drag;
  if (!q || q.v !== d.v || (q.r === d.from.r && q.c === d.from.c && !d.ranged)) return;
  d.ranged = true;
  this.pointRef(X.addr(Math.min(d.from.r, q.r), Math.min(d.from.c, q.c)), X.addr(Math.max(d.from.r, q.r), Math.max(d.from.c, q.c)), d.v);
};
FnHelp.prototype.pointRef = function (a1, a2, v) {
  var A = this.A, s = this.sim; if (!A.rows.length) return;
  var i = A.active, inp = A.rows[i].inp, val = inp.value, st, en;
  if (A.ptr && A.ptr.i === i) { st = A.ptr.start; en = A.ptr.end; }
  else { st = inp.selectionStart == null ? val.length : inp.selectionStart; en = inp.selectionEnd == null ? st : inp.selectionEnd; }
  var txt = (v ? X.sheetPrefix(s.views[v].name) : '') + a1 + (a2 ? ':' + a2 : '');
  inp.value = val.slice(0, st) + txt + val.slice(en);
  this.argInput(i);
  inp = A.rows[i].inp;
  A.ptr = { i: i, start: st, end: st + txt.length };
  try { inp.focus({ preventScroll: true }); inp.setSelectionRange(st + txt.length, st + txt.length); } catch (e) {}
};
FnHelp.prototype.argsOk = function () {
  var s = this.sim; if (!this.A) return;
  this.argWrite();
  this.closeAll();
  s.fbar.readOnly = false;
  s.commit(0, 0);
};
FnHelp.prototype.argsCancel = function () {
  var s = this.sim, A = this.A; if (!A) return;
  this.closeAll();
  s.fbar.readOnly = false;
  s.cancel();                                            // as in Excel: the cell keeps what it had before the entry
};

function mountAll() {
  var list = document.querySelectorAll('.xl-ex');
  for (var i = 0; i < list.length; i++) {
    try { new Sim(list[i]); }
    catch (e) { list[i].classList.remove('xl-on'); if (window.console) console.error('xlsim', list[i].id, e); }
  }
}
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mountAll); else mountAll();
window.XLSIM_UI = { Sim: Sim, Dock: Dock, mountAll: mountAll };
})();
