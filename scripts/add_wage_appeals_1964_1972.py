"""Add the Wage Appeals Board (Labor), 1964-1972 (user decision, 2026-12-01). Run after fill1972.py.

Run-in with a description in the Office of the Secretary of Labor every year, all seen on the page images. It acts "on
behalf of the Secretary of Labor". Only the 1935-1972 sheet and the evidence files are changed.
"""
import openpyxl
S = 'data/Spreadsheet 1935-1972.xlsx'
NAME, LAB = 'Wage Appeals Board', 'Department of Labor'
PAGE = {1964: 312, 1965: 317, 1966: 327, 1967: 323, 1968: 324, 1969: 299, 1970: 300, 1971: 292, 1972: 299}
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
        for i, v in enumerate(['No', 'Yes', LAB, 'None', 'No'] if y in PAGE else ['No', 'No', 'None', 'None', 'No']):
            ws.cell(r, c + i).value = v
wb.save(S)
for y in PAGE:
    ev = openpyxl.load_workbook(f'data/Evidence {y}.xlsx')
    es = ev.worksheets[0]
    d = {'Row': r, 'Agency (row name)': NAME, 'Coding': LAB, 'Printed page': PAGE[y], 'Checked on page image': 'Yes'}
    es.append([d.get(c.value) for c in es[1]])
    ev.save(f'data/Evidence {y}.xlsx')
print('row', r)
