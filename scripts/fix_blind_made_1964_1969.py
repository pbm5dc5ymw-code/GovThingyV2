"""Restore the Committee on Purchases of Blind-Made Products (row 1001), 1964-1969. Run after fill1969.py.

It was ended in 1964 as "not in the Guide" but the Guide prints it every year (bold heading with a description; pages
below seen on the images). Existing rows found in the Guide stay live (user decision, 2026-11-17). Independent, as
before. Only the 1935-1969 sheet is changed (fill1970.py carries it on).
"""
import openpyxl
S, ROW = 'data/Spreadsheet 1935-1969.xlsx', 1001
NAME = 'Committee on Purchases of Blind-Made Products'
PAGE = {1964: 536, 1965: 547, 1966: 557, 1967: 573, 1968: 583, 1969: 538}
wb = openpyxl.load_workbook(S)
ws = wb.worksheets[0]
assert ws.cell(ROW, 1).value.strip() == NAME
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
for y in PAGE:
    for i, v in enumerate(['No', 'No', 'None', 'None', 'Yes']):
        ws.cell(ROW, hdr[f'{y}_cabinet_agency'] + i).value = v
ws.row_dimensions[ROW].hidden = False
wb.save(S)
for y, p in PAGE.items():
    f = f'data/Evidence {y}.xlsx'
    ev = openpyxl.load_workbook(f)
    es = ev.worksheets[0]
    for x in range(es.max_row, 1, -1):
        if es.cell(x, 1).value == ROW:
            es.delete_rows(x)                           # the 1964 "not in the Guide" note
    es.append([ROW, NAME, 'Other', p, 'Yes'])
    ev.save(f)
print('restored', ROW)
