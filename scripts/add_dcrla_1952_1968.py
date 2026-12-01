"""Add the District of Columbia Redevelopment Land Agency (user decision, 2026-12-01). Run after fill1968.py.

Own Independent Agencies section with a description 1952-1961; in the Guide 1962-1968, where existing rows stay live
(user decision, 2026-11-17). All pages below seen on the images. Independent, like the National Capital Housing
Authority. Only the 1935-1968 sheet is changed.
"""
import openpyxl
S = 'data/Spreadsheet 1935-1968.xlsx'
NAME = 'District of Columbia Redevelopment Land Agency'
PAGE = {1952: 333, 1953: 348, 1954: 338, 1955: 349, 1956: 360, 1957: 353, 1958: 366, 1959: 371, 1960: 378, 1961: 382,
        1962: 534, 1963: 545, 1964: 538, 1965: 548, 1966: 558, 1967: 574, 1968: 584}
wb = openpyxl.load_workbook(S)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
last = max(r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value)
assert NAME not in {str(ws.cell(r, 1).value).strip() for r in range(3, last + 1)}
r = last + 1
ws.cell(r, 1).value, ws.cell(r, 2).value = NAME, 'Executive'
for k, c in hdr.items():
    if k.endswith('_cabinet_agency'):
        y = int(k[:4])
        for i, v in enumerate(['No', 'No', 'None', 'None', 'Yes' if y in PAGE else 'No']):
            ws.cell(r, c + i).value = v
wb.save(S)
for f, ys in [('Evidence 1951-1956', range(1952, 1957)), ('Evidence 1957-1958', (1957, 1958))] + \
             [(f'Evidence {y}', (y,)) for y in range(1959, 1969)]:
    ev = openpyxl.load_workbook(f'data/{f}.xlsx')
    es = ev.worksheets[0]
    head = [c.value for c in es[1]]
    for y in ys:
        d = {'Year': y, 'Row': r, 'Agency (row name)': NAME, 'Coding': 'Other', 'Printed page': PAGE[y],
             'Evidence': 'Bold/centered heading + description', 'Checked on page image': 'Yes'}
        es.append([d.get(h) for h in head])
    ev.save(f'data/{f}.xlsx')
print('row', r)
