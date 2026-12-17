/* Code exercises (Stata, R, …): <div class="cx"> with <script type="application/json" class="cx-data">.
 * type "input": {"accept":["…"], "ci":false, "num":null|{"value":…, "tol":…}}; type "choice": {"correct":index} over <ol class="cx-opts">.
 * The answer is always also in <details class="cx-ans"> — this script only adds checking. A number may be typed with "-", "−" or "–". */
(function () {
'use strict';
if (!document.querySelector) return;
function norm(s, ci) {
  s = String(s).replace(/[‘’‚‛]/g, "'").replace(/[“”„‟]/g, '"').replace(/'/g, '"');
  s = s.replace(/\s+/g, ' ').trim().replace(/\s*([(),=<>!+*\/\-:;\[\]{}|&^])\s*/g, '$1');
  return ci ? s.toLowerCase() : s;
}
function numOf(s) { var t = String(s).trim().replace(/\s/g, '').replace(/[\u2212\u2013]/g, '-').replace(',', '.'); return /^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(t) ? parseFloat(t) : null; }
function el(tag, cls, txt) { var e = document.createElement(tag); if (cls) e.className = cls; if (txt !== undefined) e.textContent = txt; return e; }
function mount(box) {
  var d = JSON.parse(box.querySelector('script.cx-data').textContent);
  var ui = el('div', 'cx-ui'), res = el('span', 'cx-res'), b = el('button', 'xl-btn cx-btn', 'Check'), tries = 0;
  b.type = 'button'; res.setAttribute('aria-live', 'polite');
  var get;
  if (d.type === 'choice') {
    var ol = box.querySelector('.cx-opts'), items = ol ? ol.querySelectorAll('li') : [], name = 'cx-' + box.id;
    var list = el('div', 'cx-choices');
    for (var i = 0; i < items.length; i++) {
      var lab = el('label', 'cx-choice'), r = el('input'); r.type = 'radio'; r.name = name; r.value = i;
      lab.appendChild(r); var sp = el('span'); sp.innerHTML = '<b>' + String.fromCharCode(65 + i) + '</b>\u2002' + items[i].innerHTML; lab.appendChild(sp); list.appendChild(lab);
    }
    ui.appendChild(list);
    if (ol) ol.classList.add('cx-hide');
    get = function () { var c = box.querySelector('input[name="' + name + '"]:checked'); return c ? +c.value : null; };
  } else {
    var inp = el('input', 'cx-in'); inp.type = 'text'; inp.setAttribute('autocomplete', 'off'); inp.setAttribute('autocapitalize', 'off'); inp.spellcheck = false;
    inp.setAttribute('aria-label', 'Your answer'); if (d.placeholder) inp.placeholder = d.placeholder;
    inp.addEventListener('keydown', function (ev) { if (ev.key === 'Enter') { ev.preventDefault(); b.click(); } });
    ui.appendChild(inp);
    get = function () { return inp.value; };
  }
  ui.appendChild(b); ui.appendChild(res);
  var ans = box.querySelector('details.cx-ans');
  box.insertBefore(ui, ans);
  b.addEventListener('click', function () {
    var v = get(), ok = false;
    if (d.type === 'choice') { if (v === null) { res.textContent = 'Choose one option.'; res.className = 'cx-res'; return; } ok = v === d.correct; }
    else if (d.num) { var n = numOf(v); ok = n !== null && Math.abs(n - d.num.value) <= (d.num.tol || 0); }
    else { var nv = norm(v, d.ci); ok = (d.accept || []).some(function (a) { return norm(a, d.ci) === nv; }); }
    tries++;
    res.textContent = ok ? '✓ correct' : (tries >= 2 ? '✗ not yet — see the answer below' : '✗ try again');
    res.className = 'cx-res ' + (ok ? 'cx-ok' : 'cx-bad');
    box.classList.toggle('cx-done', ok);
  });
  box.classList.add('cx-on');
}
function mountAll() { var l = document.querySelectorAll('.cx'); for (var i = 0; i < l.length; i++) { try { mount(l[i]); } catch (e) { if (window.console) console.error('codex', l[i].id, e); } } }
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mountAll); else mountAll();
})();
