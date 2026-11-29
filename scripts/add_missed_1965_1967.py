"""Two independent agencies missed earlier, found while filling 1968. Run after finish_checks_1957_1967.py.

  Appalachian Regional Commission: own Independent Agencies section already in 1965 (p. 376), not only from 1966.
  Equal Employment Opportunity Commission: own Independent Agencies section in 1967 (p. 427; Guide only in 1966).
Both seen on the page images.
"""
import openpyxl
S = 'data/Spreadsheet 1935-1967.xlsx'
wb = openpyxl.load_workbook(S)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
row = {str(ws.cell(r, 1).value).strip(): r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value}
EEOC = 'Equal Employment Opportunity Commission'
assert EEOC not in row
last = max(row.values())
row[EEOC] = last + 1
ws.cell(last + 1, 1).value, ws.cell(last + 1, 2).value = EEOC, 'Executive'
OTHER, NOTYET = ['No', 'No', 'None', 'None', 'Yes'], ['No', 'No', 'None', 'None', 'No']
for k, c in hdr.items():
    if k.endswith('_cabinet_agency'):
        for i, v in enumerate(OTHER if k.startswith('1967') else NOTYET):
            ws.cell(last + 1, c + i).value = v
arc = row['Appalachian Regional Commission']
for i, v in enumerate(OTHER):
    ws.cell(arc, hdr['1965_cabinet_agency'] + i).value = v
wb.save(S)
for y, r, n, p in ((1965, arc, 'Appalachian Regional Commission', 376), (1967, last + 1, EEOC, 427)):
    f = f'data/Evidence {y}.xlsx'
    ev = openpyxl.load_workbook(f)
    ev.worksheets[0].append([r, n, 'Other', p, 'Yes'])
    ev.save(f)
print('EEOC row', last + 1)
