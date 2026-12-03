"""The Interdepartmental Savings Bond Committee (row 977, Treasury) was ended in 1976 because its old name was no longer
in the Guide, but the Guide lists it under new names (found while filling 1977). Renames get new rows
(user rule, 2026-11-28):
  1976  "Interdepartmental Committee for the Voluntary Payroll Savings Plan for the Purchase of United States Savings
        Bonds" (Guide p. 660)
  1977  "Interagency Committee for the Purchase of United States Savings Bonds" (Guide p. 672)
Both seen on the page images. Run after fill1977.py; changes the 1935-1977 sheet and data/Evidence 1976.xlsx.
"""
import openpyxl
S = 'data/Spreadsheet 1935-1977.xlsx'
TRE = 'Department of the Treasury'
NEW = {'Interdepartmental Committee for the Voluntary Payroll Savings Plan for the Purchase of United States Savings Bonds': {1976: 660},
       'Interagency Committee for the Purchase of United States Savings Bonds': {1977: 672}}
wb = openpyxl.load_workbook(S)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
last = max(r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value)
rows = {}
for k, (name, pages) in enumerate(NEW.items()):
    r = rows[name] = last + 1 + k
    ws.cell(r, 1).value, ws.cell(r, 2).value = name, 'Executive'
    for h, c in hdr.items():
        if h.endswith('_cabinet_agency'):
            y = int(h[:4])
            v = ['No', 'Yes', TRE, 'None', 'No'] if y in pages else (['Dead'] * 5 if y > max(pages) else ['No', 'No', 'None', 'None', 'No'])
            for i, x in enumerate(v):
                ws.cell(r, c + i).value = x
    ws.row_dimensions[r].hidden = 1977 not in pages
wb.save(S)
for name, pages in NEW.items():
    for y, p in pages.items():
        if y == 1977:
            continue                                    # data/Evidence 1977.xlsx is built later from the sheet
        ev = openpyxl.load_workbook(f'data/Evidence {y}.xlsx')
        es = ev.worksheets[0]
        for x in range(es.max_row, 1, -1):                # rerun-safe: drop an earlier entry for this name
            if es.cell(x, 2).value == name:
                es.delete_rows(x)
        d = {'Row': rows[name], 'Agency (row name)': name, 'Coding': TRE, 'Printed page': p, 'Checked on page image': 'Yes'}
        es.append([d.get(c.value) for c in es[1]])
        ev.save(f'data/Evidence {y}.xlsx')
print(rows)
