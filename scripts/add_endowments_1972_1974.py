"""Add the National Endowment for the Arts and the National Endowment for the Humanities, 1972-1974 (user decision,
2026-12-02). Run after fill1974.py.

Each has its own bold heading and description under the National Foundation on the Arts and the Humanities from the
1972-73 Manual on (1972 pp. 472-473, 1973 p. 507, 1974 p. 523; all seen on the images). In 1966-1971 they are only
described in plain paragraphs of the Foundation's text (checked on the images, 1966 p. 475 to 1971 p. 472), so they
start in 1972. Parent: the Foundation ("The Foundation consists of a National Endowment for the Arts, a National
Endowment for the Humanities, and a Federal Council"; 1973 chart p. 506). Only the 1935-1974 sheet and the 1972-1974
evidence files are changed.
"""
import openpyxl
S = 'data/Spreadsheet 1935-1974.xlsx'
PARENT = 'National Foundation on the Arts and the Humanities'
NEW = {'National Endowment for the Arts': {1972: 472, 1973: 507, 1974: 523},
       'National Endowment for the Humanities': {1972: 473, 1973: 507, 1974: 523}}
wb = openpyxl.load_workbook(S)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
last = max(r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value)
names = {str(ws.cell(r, 1).value).strip() for r in range(3, last + 1)}
rows = {}
for k, (name, pages) in enumerate(NEW.items()):
    assert name not in names
    r = rows[name] = last + 1 + k
    ws.cell(r, 1).value, ws.cell(r, 2).value = name, 'Executive'
    for h, c in hdr.items():
        if h.endswith('_cabinet_agency'):
            y = int(h[:4])
            for i, v in enumerate(['No', 'Yes', 'None', PARENT, 'No'] if y in pages else ['No', 'No', 'None', 'None', 'No']):
                ws.cell(r, c + i).value = v
wb.save(S)
for y in (1972, 1973, 1974):
    ev = openpyxl.load_workbook(f'data/Evidence {y}.xlsx')
    es = ev.worksheets[0]
    for name, pages in NEW.items():
        d = {'Row': rows[name], 'Agency (row name)': name, 'Coding': PARENT, 'Printed page': pages[y],
             'Checked on page image': 'Yes'}
        es.append([d.get(c.value) for c in es[1]])
    ev.save(f'data/Evidence {y}.xlsx')
print(rows)
