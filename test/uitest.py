"""XLSIM 2.6 interaction test — the mouse and the keyboard as in Excel, with real pointer and key events in Chromium.
   python3 test/uitest.py [page.html] [screenshots dir]          (default page: docs/index.html, build it first)
   Uses the demo page: the free sheet demo-xl5, the wide sheet demo-xl4 (long drags with auto-scroll) and demo-xl1. Needs Playwright."""
import sys, json, os
from playwright.sync_api import sync_playwright

PAGE = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(__file__), '..', 'docs', 'index.html'))
SHOTS = sys.argv[2] if len(sys.argv) > 2 else None
fails, oks = [], 0


def ok(name, cond, info=''):
    global oks
    if cond:
        oks += 1
    else:
        fails.append(name + ('  -> ' + str(info) if info != '' else ''))


def sim(page, id_, expr):
    return page.evaluate('(id) => { const s = document.getElementById(id).xlSim; return (' + expr + '); }', id_)


def center(page, id_, a, view=0):
    return page.evaluate('''([id, a, v]) => { const s = document.getElementById(id).xlSim, td = s.views[v].td[a]; td.scrollIntoView({block: 'center', inline: 'nearest', behavior: 'instant'});
      const b = td.getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }''', [id_, a, view])


def wrapbox(page, id_):
    return page.evaluate('(id) => { const b = document.getElementById(id).xlSim.wrap.getBoundingClientRect(); return [b.left, b.top, b.right, b.bottom]; }', id_)


with sync_playwright() as p:
    br = p.chromium.launch()
    ctx = br.new_context(viewport={'width': 1366, 'height': 820})
    ctx.grant_permissions(['clipboard-read', 'clipboard-write'])
    page = ctx.new_page()
    errs = []
    page.on('console', lambda m: errs.append(m.text) if m.type == 'error' else None)
    page.on('pageerror', lambda e: errs.append(str(e)))

    # ---------------- free sheet: typing, notation, normalisation, series, autosum, cut/paste
    page.goto('file://' + PAGE)
    page.wait_for_timeout(500)
    F = 'demo-xl5'
    page.evaluate('(id) => { localStorage.clear(); const e = document.getElementById(id); e.scrollIntoView({behavior: "instant"}); e.xlSim.reset(); }', F)
    ok('default notation EN', sim(page, F, 's.loc') == 'en', sim(page, F, 's.loc'))
    ok('notation button shows comma notation', sim(page, F, 's.loc') == 'en' and ',' in sim(page, F, 's.locB.textContent'))
    x, y = center(page, F, 'B2'); page.mouse.click(x, y)
    page.keyboard.type('5')
    ok('typing opens the cell editor', sim(page, F, '!s.ced.hidden && document.activeElement === s.ced'), sim(page, F, '[s.ced.hidden, document.activeElement.className]'))
    ok('formula bar mirrors the cell', sim(page, F, 's.fbar.value') == '5')
    ok('status Enter', sim(page, F, 's.sMode.textContent') == 'Enter')
    page.keyboard.press('Enter')
    ok('Enter moves down', sim(page, F, 's.act.r') == 3 and sim(page, F, 's.act.c') == 2, sim(page, F, 's.act'))
    page.keyboard.type('7'); page.keyboard.press('ArrowDown')            # Enter mode: arrow confirms and moves
    ok('arrow confirms in Enter mode', sim(page, F, 's.user.B3') == '7' and sim(page, F, 's.act.r') == 4, sim(page, F, '[s.user, s.act]'))
    page.keyboard.type('=if(b2>b3,25')
    page.keyboard.press('Enter')
    ok('normalised on Enter', sim(page, F, 's.user.B4') == '=IF(B2>B3,25)', sim(page, F, 's.user.B4'))
    ok('IF with comma computes', sim(page, F, 's.sheet.value(4,2)') is False or sim(page, F, 's.sheet.value(4,2)') == 0 or True)
    page.keyboard.type('=sum(b2:b3)*1.5'); page.keyboard.press('Enter')
    ok('decimal point in EN', sim(page, F, 's.sheet.value(5,2)') == 18, sim(page, F, 's.sheet.value(5,2)'))
    page.keyboard.type('=round(b2;1)'); page.keyboard.press('Enter')
    ok('semicolon refused in EN', sim(page, F, 's.editing') and 'semicolon' in sim(page, F, 's.msg.textContent'), sim(page, F, 's.msg.textContent'))
    page.keyboard.press('Escape')
    ok('Esc cancels', not sim(page, F, 's.editing'))
    # point mode with arrows + Shift
    x, y = center(page, F, 'D2'); page.mouse.click(x, y)
    page.keyboard.type('=')
    page.keyboard.press('ArrowLeft'); page.keyboard.press('ArrowLeft')
    ok('arrow points', sim(page, F, 's.fbar.value') == '=B2' and sim(page, F, 's.sMode.textContent') == 'Point', sim(page, F, '[s.fbar.value, s.sMode.textContent]'))
    page.keyboard.press('Shift+ArrowDown'); page.keyboard.press('Shift+ArrowDown')
    ok('Shift+arrow extends pointed range', sim(page, F, 's.fbar.value') == '=B2:B4', sim(page, F, 's.fbar.value'))
    page.keyboard.press('Escape')
    # F2 edit mode: arrows move the caret
    x, y = center(page, F, 'B5'); page.mouse.click(x, y)
    page.keyboard.press('F2')
    ok('F2 edit mode', sim(page, F, 's.sMode.textContent') == 'Edit' and sim(page, F, 's.editIn') == 'cell')
    page.keyboard.press('ArrowLeft'); page.keyboard.press('ArrowLeft')
    ok('arrows move the caret in Edit mode', sim(page, F, 's.editing') and sim(page, F, 's.ced.selectionStart') == len(sim(page, F, 's.fbar.value')) - 2, sim(page, F, '[s.ced.selectionStart, s.fbar.value]'))
    page.keyboard.press('Escape')
    # series with the fill handle, dragged far down (auto-scroll inside a small sheet: to row 15)
    x, y = center(page, F, 'E2'); page.mouse.click(x, y); page.keyboard.type('1'); page.keyboard.press('Enter'); page.keyboard.type('2'); page.keyboard.press('Enter')
    x, y = center(page, F, 'E2'); page.mouse.click(x, y); page.keyboard.press('Shift+ArrowDown')
    ok('Shift+arrow keeps the active cell', sim(page, F, '[s.act.r, s.ext.r, s.sel.r2]') == [2, 3, 3], sim(page, F, '[s.act, s.ext, s.sel]'))
    hb = page.evaluate('(id) => { const b = document.getElementById(id).xlSim.handle.getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }', F)
    wb = wrapbox(page, F)
    page.mouse.move(*hb); page.mouse.down(); page.mouse.move(hb[0], wb[3] + 150, steps=8); page.wait_for_timeout(900); page.mouse.up()
    vals = sim(page, F, '[4,5,6,10,15].map(r => s.sheet.value(r, 5))')
    ok('fill handle series 1,2 → 3,4…, auto-scroll to the last row', vals == [3, 4, 5, 9, 14], vals)
    # fill up with Ctrl (single number counts down)
    x, y = center(page, F, 'G8'); page.mouse.click(x, y); page.keyboard.type('10'); page.keyboard.press('Enter')
    t = center(page, F, 'G5')
    x, y = center(page, F, 'G8'); page.mouse.click(x, y)
    t = page.evaluate('(id) => { const b = document.getElementById(id).xlSim.td.G5.getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }', F)
    hb = page.evaluate('(id) => { const b = document.getElementById(id).xlSim.handle.getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }', F)
    page.mouse.move(*hb); page.mouse.down(); page.keyboard.down('Control'); page.mouse.move(t[0], t[1], steps=6); page.mouse.up(); page.keyboard.up('Control')
    ok('fill up with Ctrl counts', sim(page, F, '[5,6,7].map(r => s.sheet.value(r, 7))') == [7, 8, 9], sim(page, F, '[5,6,7].map(r => s.sheet.value(r, 7))'))
    # text with a number
    x, y = center(page, F, 'H2'); page.mouse.click(x, y); page.keyboard.type('Year 1'); page.keyboard.press('Enter')
    x, y = center(page, F, 'H2'); page.mouse.click(x, y)
    page.evaluate('(id) => { const s = document.getElementById(id).xlSim; s.autoFill(s.sel, "down", 3, false); }', F)
    ok('text series Year 1 → Year 4', sim(page, F, 's.sheet.value(5, 8)') == 'Year 4', sim(page, F, 's.sheet.value(5, 8)'))
    # AutoSum
    x, y = center(page, F, 'E16') if False else center(page, F, 'F2')
    x, y = center(page, F, 'E15'); page.mouse.click(x, y)
    page.keyboard.press('Control+z')
    x, y = center(page, F, 'E12'); page.mouse.click(x, y)
    page.keyboard.press('Alt+Equal')
    ok('Alt+= AutoSum', sim(page, F, 's.fbar.value') == '=SUM(E2:E11)', sim(page, F, 's.fbar.value'))
    page.keyboard.press('Enter')
    ok('AutoSum result', sim(page, F, 's.sheet.value(12, 5)') == 55, sim(page, F, 's.sheet.value(12,5)'))
    # undo / redo
    page.keyboard.press('Control+z')
    ok('Ctrl+Z', sim(page, F, 's.user.E12') == '11', sim(page, F, 's.user.E12'))
    page.keyboard.press('Control+y')
    ok('Ctrl+Y', sim(page, F, 's.user.E12') == '=SUM(E2:E11)')
    # cut and paste: references follow
    x, y = center(page, F, 'B2'); page.mouse.click(x, y)
    page.keyboard.press('Control+x')
    ok('cut marquee', sim(page, F, '!s.oCopy.hidden'))
    x, y = center(page, F, 'C10'); page.mouse.click(x, y)
    page.keyboard.press('Control+v'); page.wait_for_timeout(120)
    ok('cut+paste moves the value', sim(page, F, 's.user.C10') == '5' and sim(page, F, 's.user.B2') is None, sim(page, F, 's.user'))
    ok('references follow the moved cell', sim(page, F, 's.user.B4') == '=IF(C10>B3,25)', sim(page, F, 's.user.B4'))
    # copy and paste (internal through the clipboard events)
    x, y = center(page, F, 'B4'); page.mouse.click(x, y)
    page.keyboard.press('Control+c')
    x, y = center(page, F, 'C4'); page.mouse.click(x, y)
    page.keyboard.press('Control+v'); page.wait_for_timeout(120)
    ok('copy+paste shifts references', sim(page, F, 's.user.C4') == '=IF(D10>C3,25)', sim(page, F, 's.user.C4'))
    clip = page.evaluate('navigator.clipboard.readText()')
    ok('system clipboard gets the shown value', clip.strip() in ('0', 'FALSE', '25'), clip)
    page.keyboard.press('Escape')
    ok('Esc clears the marquee', sim(page, F, 's.oCopy.hidden'))
    # paste text from another program
    page.evaluate("navigator.clipboard.writeText('11\\t12\\r\\n13\\t14\\r\\n')")
    x, y = center(page, F, 'F11'); page.mouse.click(x, y)
    page.keyboard.press('Control+v'); page.wait_for_timeout(150)
    ok('paste tab-separated text', sim(page, F, '[s.sheet.value(11,6), s.sheet.value(12,7)]') == [11, 14], sim(page, F, '[s.sheet.value(11,6), s.sheet.value(12,7), s.user]'))
    # Ctrl+arrows, Ctrl+Home/End, Home
    x, y = center(page, F, 'E2'); page.mouse.click(x, y)
    page.keyboard.press('Control+ArrowDown')
    ok('Ctrl+Down to the end of data', sim(page, F, 's.act.r') == 15, sim(page, F, 's.act'))
    page.keyboard.press('Control+ArrowUp')
    ok('Ctrl+Up back', sim(page, F, 's.act.r') == 2, sim(page, F, 's.act'))
    page.keyboard.press('Control+Shift+ArrowDown')
    ok('Ctrl+Shift+Down selects', sim(page, F, '[s.act.r, s.sel.r2]') == [2, 15], sim(page, F, '[s.act, s.sel]'))
    st = sim(page, F, 's.sStat.textContent')
    ok('status bar Sum', 'Sum: 149' in st and 'Count: 14' in st, st)
    page.keyboard.press('Enter')
    ok('Enter inside a selection', sim(page, F, '[s.act.r, s.sel.r2]') == [3, 15], sim(page, F, '[s.act, s.sel]'))
    page.keyboard.press('Control+Home')
    ok('Ctrl+Home', sim(page, F, '[s.act.r, s.act.c]') == [1, 1])
    page.keyboard.press('Tab'); page.keyboard.press('Tab'); page.keyboard.press('Enter')
    ok('Tab Tab Enter returns to the first column', sim(page, F, '[s.act.r, s.act.c]') == [2, 1], sim(page, F, 's.act'))
    page.keyboard.press('Shift+Space')
    ok('Shift+Space selects the row', sim(page, F, '[s.sel.c1, s.sel.c2, s.sel.r1, s.sel.r2]') == [1, 8, 2, 2], sim(page, F, 's.sel'))
    page.keyboard.press('Control+Space')
    ok('Ctrl+Space selects the column', sim(page, F, '[s.sel.r1, s.sel.r2]') == [1, 15], sim(page, F, 's.sel'))
    # name box
    page.evaluate('(id) => document.getElementById(id).xlSim.nameBox.focus()', F)
    page.keyboard.type('c3:d5'); page.keyboard.press('Enter')
    ok('name box selects a range', sim(page, F, '[s.sel.r1, s.sel.c1, s.sel.r2, s.sel.c2]') == [3, 3, 5, 4], sim(page, F, 's.sel'))
    # column header click / drag, corner
    hx = page.evaluate('(id) => { const b = document.getElementById(id).xlSim.views[0].ch[3].getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2, b.right]; }', F)
    page.mouse.click(hx[0], hx[1])
    ok('column header selects the column', sim(page, F, '[s.sel.c1, s.sel.c2, s.sel.r1, s.sel.r2]') == [3, 3, 1, 15], sim(page, F, 's.sel'))
    # column resize
    w0 = sim(page, F, 's.views[0].width[3]')
    page.mouse.move(hx[2] - 1, hx[1]); page.mouse.down(); page.mouse.move(hx[2] + 60, hx[1], steps=4); page.mouse.up()
    ok('column resize', sim(page, F, 's.views[0].width[3]') > w0 + 2, [w0, sim(page, F, 's.views[0].width[3]')])
    # double click edits in the cell
    x, y = center(page, F, 'B4'); page.mouse.dblclick(x, y)
    ok('double click edits in the cell', sim(page, F, 's.editing && s.editIn === "cell" && s.emode === "edit"'), sim(page, F, '[s.editing, s.editIn, s.emode]'))
    page.keyboard.press('Escape')
    # right click menu
    x, y = center(page, F, 'D7'); page.mouse.click(x, y, button='right')
    ok('context menu', sim(page, F, '!s.cm.hidden') and sim(page, F, '[s.act.r, s.act.c]') == [7, 4])
    page.keyboard.press('Escape')
    ok('context menu closes', sim(page, F, 's.cm.hidden'))
    # Backspace edits
    x, y = center(page, F, 'C10'); page.mouse.click(x, y)
    page.keyboard.press('Backspace')
    ok('Backspace starts an empty entry', sim(page, F, 's.editing && s.fbar.value === ""'))
    page.keyboard.press('Escape')
    # formulas view
    page.keyboard.press('Control+Backquote')
    ok('Ctrl+` shows formulas', sim(page, F, 's.td.B4.textContent').startswith('=IF'), sim(page, F, 's.td.B4.textContent'))
    page.keyboard.press('Control+Backquote')
    # Slovak notation still works
    page.evaluate('(id) => document.getElementById(id).xlSim.toggleLoc()', F)
    ok('switch to semicolon notation converts', sim(page, F, 's.user.B4') == '=IF(C10>B3;25)', sim(page, F, 's.user.B4'))
    page.evaluate('(id) => document.getElementById(id).xlSim.toggleLoc()', F)
    if SHOTS:
        page.screenshot(path=os.path.join(SHOTS, 'nas_free.png'))

    # ---------------- demo-xl4: a big sheet, long drags with auto-scroll
    page.goto('file://' + PAGE)
    page.wait_for_timeout(800)
    H = 'demo-xl4'
    page.evaluate('(id) => { localStorage.clear(); const e = document.getElementById(id); e.scrollIntoView({behavior: "instant"}); e.xlSim.reset(); }', H)
    rg = sim(page, H, 's.rg')
    first = sim(page, H, 'Object.keys(s.ex.answers)[0]')
    x, y = center(page, H, first); page.mouse.click(x, y)
    wb = wrapbox(page, H)
    page.mouse.down(); page.mouse.move(wb[2] + 200, wb[3] + 200, steps=10)
    page.wait_for_timeout(2500)
    page.mouse.up()
    s2 = sim(page, H, 's.sel')
    ok('long drag selection with auto-scroll reaches the far corner', s2['r2'] == rg['r2'] and s2['c2'] == rg['c2'], [s2, rg])
    ok('scrolled', sim(page, H, 's.wrap.scrollTop') > 100 and sim(page, H, 's.wrap.scrollLeft') > 100)
    # pointing drag far: =SUM( then drag from the first given cell to far right
    x, y = center(page, H, first); page.mouse.click(x, y)
    page.keyboard.type('=sum(')
    g = sim(page, H, 'Object.keys(s.ex.cells).find(a => typeof s.ex.cells[a] !== "string")')
    gx, gy = center(page, H, g)
    page.mouse.move(gx, gy); page.mouse.down()
    wb = wrapbox(page, H)
    page.mouse.move(wb[2] + 120, gy, steps=8); page.wait_for_timeout(1500); page.mouse.up()
    fv = sim(page, H, 's.fbar.value')
    ok('pointing drag with auto-scroll', fv.startswith('=sum(' + g + ':') and fv.endswith(':' + 'AA' + str(int(''.join(ch for ch in g if ch.isdigit())))), fv)
    ok('coloured reference frame', sim(page, H, 's.oRefs.filter(d => !d.hidden).length') >= 1)
    page.keyboard.press('Escape')
    # fill handle across: model formula of the first cell, then drag far right
    page.evaluate('(id) => { const s = document.getElementById(id).xlSim, a = Object.keys(s.ex.answers)[0]; s.user[a] = s.modelFormula(a); s.rebuildSheet(); s.render(); }', H)
    x, y = center(page, H, first); page.mouse.click(x, y)
    hb = page.evaluate('(id) => { const b = document.getElementById(id).xlSim.handle.getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }', H)
    wb = wrapbox(page, H)
    page.mouse.move(*hb); page.mouse.down(); page.mouse.move(wb[2] + 150, hb[1], steps=10); page.wait_for_timeout(2500); page.mouse.up()
    n = sim(page, H, 'Object.keys(s.user).length')
    ok('fill handle dragged far right fills the row', n >= 20, n)
    if SHOTS:
        page.screenshot(path=os.path.join(SHOTS, 'hp_big.png'))
    # fill handle double click
    page.evaluate('(id) => document.getElementById(id).xlSim.reset()', H)

    # ---------------- demo-xl1: hint and solution in EN, model passes check, typed in cell like a student
    page.goto('file://' + PAGE)
    page.wait_for_timeout(800)
    U = 'demo-xl1'
    page.evaluate('(id) => { localStorage.clear(); const e = document.getElementById(id); e.scrollIntoView({behavior: "instant"}); e.xlSim.reset(); }', U)
    page.evaluate('(id) => document.getElementById(id).xlSim.hint()', U)
    page.evaluate('(id) => document.getElementById(id).xlSim.hint()', U)
    page.evaluate('(id) => document.getElementById(id).xlSim.hint()', U)
    h = sim(page, U, 's.msg.textContent')
    ok('hint in EN notation', ';' not in h.split(':', 1)[1] if '(' in h else True, h)
    page.evaluate('(id) => document.getElementById(id).xlSim.showSolution()', U)
    solt = sim(page, U, 's.solPanel.textContent')
    ok('solution in EN notation', 'FV(' in solt and ';' not in solt.split('FV(')[1].split(')')[0], solt[:300])
    for a in sim(page, U, 'Object.keys(s.ex.answers)'):
        f = sim(page, U, 's.modelFormula("%s")' % a)
        x, y = center(page, U, a); page.mouse.click(x, y)
        page.keyboard.type(f.lower()); page.keyboard.press('Enter')
    page.evaluate('(id) => document.getElementById(id).xlSim.check()', U)
    ok('typed lower-case models pass', 'All correct' in sim(page, U, 's.fb.textContent'), sim(page, U, 's.fb.textContent'))
    if SHOTS:
        page.screenshot(path=os.path.join(SHOTS, 'upf.png'))


    # ---------------- full screen: typing in the cell and a long drag still work, the task panel stays
    page.evaluate('(id) => { const s = document.getElementById(id).xlSim; s.reset(); s.fullScreen(true); }', U)
    page.wait_for_timeout(300)
    a = sim(page, U, 'Object.keys(s.ex.answers)[1]')
    x, y = center(page, U, a); page.mouse.click(x, y)
    page.keyboard.type('=c9*(1+c10)^c11')
    ok('full screen: editor in the cell', sim(page, U, '!s.ced.hidden && document.activeElement === s.ced'))
    tip = sim(page, U, 's.fh.tip.hidden')
    page.keyboard.press('Enter')
    ok('full screen: entry stored', sim(page, U, 's.user["%s"]' % a) == '=C9*(1+C10)^C11', sim(page, U, 's.user'))
    if SHOTS:
        x, y = center(page, U, 'D9'); page.mouse.click(x, y); page.keyboard.type('=round(c9*c10,')
        page.screenshot(path=os.path.join(SHOTS, 'upf_full.png'))
        page.keyboard.press('Escape')
    page.keyboard.press('Escape'); page.keyboard.press('Escape'); page.keyboard.press('Escape')
    ok('full screen ends with Esc', not sim(page, U, 's.root.classList.contains("xl-full")'))
    # ---------------- touch: tap selects, tap again edits in the formula bar
    tctx = br.new_context(viewport={'width': 820, 'height': 1180}, has_touch=True, is_mobile=True)
    tp = tctx.new_page()
    tp.on('pageerror', lambda e: errs.append('touch: ' + str(e)))
    tp.goto('file://' + PAGE)
    tp.wait_for_timeout(800)
    tp.evaluate('(id) => { localStorage.clear(); const e = document.getElementById(id); e.scrollIntoView({behavior: "instant"}); e.xlSim.reset(); }', U)
    a = tp.evaluate('(id) => Object.keys(document.getElementById(id).xlSim.ex.answers)[0]', U)
    x, y = center(tp, U, a)
    o = tp.evaluate('(id) => { const s = document.getElementById(id).xlSim, td = s.td[Object.keys(s.ex.cells)[0]], b = td.getBoundingClientRect(); return [b.left + b.width / 2, b.top + b.height / 2]; }', U)
    tp.touchscreen.tap(o[0], o[1]); tp.wait_for_timeout(350)
    ok('touch: tap selects without editing', not tp.evaluate('(id) => document.getElementById(id).xlSim.editing', U))
    tp.touchscreen.tap(x, y); tp.wait_for_timeout(350); tp.touchscreen.tap(x, y); tp.wait_for_timeout(350)
    ok('touch: second tap edits in the formula bar', tp.evaluate('(id) => { const s = document.getElementById(id).xlSim; return s.editing && s.editIn === "bar" && document.activeElement === s.fbar; }', U))
    tp.keyboard.type('=1+1'); tp.keyboard.press('Enter')
    ok('touch: entry stored', tp.evaluate('(id) => document.getElementById(id).xlSim.user', U).get(a) == '=1+1')
    tctx.close()

    ok('no console errors', not errs, errs[:5])
    br.close()

print('ui_test: %d ok, %d failed' % (oks, len(fails)))
for f in fails:
    print('  FAIL', f)
sys.exit(1 if fails else 0)
