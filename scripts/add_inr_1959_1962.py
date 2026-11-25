"""Add State's Bureau of Intelligence and Research for 1959-1962 (missed when those years were filled; found
2026-11-25 while checking 1963). Run after add_nlm_1957_1962.py.

The Bureau has its own bold heading followed by a description in every edition from 1959 on (1959 p. 85, 1960 p. 86,
1961 p. 86, 1962 p. 75, 1963 p. 77), like the other State bureaus that are rows (e.g. the Bureau of Public Affairs).
Appended at the bottom; later fill scripts carry it forward.
"""
import openpyxl

PATH = 'data/Spreadsheet 1935-1962.xlsx'
NAME, PARENT, FROM = 'Bureau of Intelligence and Research', 'Department of State', 1959

wb = openpyxl.load_workbook(PATH)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
if any(ws.cell(r, 1).value == NAME for r in range(3, ws.max_row + 1)):
    raise SystemExit('already present')
r = max(x for x in range(3, ws.max_row + 1) if ws.cell(x, 1).value) + 1
ws.cell(r, 1).value = NAME
ws.cell(r, 2).value = 'Executive'
for y in sorted(int(h[:4]) for h in hdr if h.endswith('_cabinet_agency')):
    C = hdr[f'{y}_cabinet_agency']
    vals = ['No', 'Yes', PARENT, 'None', 'No'] if y >= FROM else ['No', 'No', 'None', 'None', 'No']
    for i, v in enumerate(vals):
        ws.cell(r, C + i).value = v
wb.save(PATH)
print('added row', r)
