#!/usr/bin/env python3
"""Extract every sheet's values, formulas and the results Excel stored for them from your own workbooks into
test/fixtures/workbooks.json, so that test/test.js checks that the engine reproduces what Excel computed.
    python3 tools/make_fixtures.py workbook1.xlsx [workbook2.xlsx ...]      (needs openpyxl)
The workbooks must have been saved by Excel (so the stored results exist). Do not commit fixtures made from
workbooks you may not share: test/fixtures/ is in .gitignore."""
import json, os, sys, unicodedata, datetime
import openpyxl

WORKBOOKS = sys.argv[1:]
if not WORKBOOKS:
    sys.exit(__doc__)
ROOT = os.getcwd()

def plain(v):
    if isinstance(v, (datetime.date, datetime.datetime)):
        return v.isoformat()
    return v

out = []
for rel in WORKBOOKS:
    path = os.path.join(ROOT, rel)
    if not os.path.exists(path):
        print('missing', rel, file=sys.stderr); continue
    wf = openpyxl.load_workbook(path)                    # formulas
    wv = openpyxl.load_workbook(path, data_only=True)    # values Excel stored
    book = {'file': unicodedata.normalize('NFC', rel), 'sheets': {}}
    for ws in wf.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                stored = wv[ws.title][c.coordinate].value
                d = {'fmt': c.number_format}
                if isinstance(c.value, str) and c.value.startswith('=') and stored is not None and not isinstance(stored, str):
                    d['f'] = c.value          # formula as stored in the file (English notation)
                    d['stored'] = plain(stored)
                elif isinstance(c.value, str) and c.value.startswith('='):
                    d['v'] = c.value          # text that only looks like a formula (e.g. "=FV(sadzba; …) – …")
                else:
                    d['v'] = plain(c.value)
                cells[c.coordinate] = d
        book['sheets'][ws.title] = cells
    out.append(book)

os.makedirs(os.path.join(os.path.dirname(__file__), 'fixtures'), exist_ok=True)
with open((os.makedirs(os.path.join(os.path.dirname(__file__), '..', 'test', 'fixtures'), exist_ok=True) or os.path.join(os.path.dirname(__file__), '..', 'test', 'fixtures', 'workbooks.json')), 'w', encoding='utf-8') as f:
    json.dump(out, f, ensure_ascii=False, indent=1)
print('formulas with stored results:', sum(1 for b in out for s in b['sheets'].values() for c in s.values() if 'f' in c))
