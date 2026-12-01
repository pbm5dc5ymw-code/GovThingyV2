"""Add the Bureau of International Scientific and Technological Affairs (State), 1970-1971. Run after fill1971.py.

Missed: its run-in reads "INTERNATIONAL SCIENTIFIC AND TECHNOLOGICAL AFFAIRS.—" without "Bureau of", but the text under
it describes the Bureau (1970 p. 87, 1971 p. 91; both seen on the images). Until 1969 it was the Office of International
Scientific (and Technological) Affairs, a Secretary's office. Found while filling 1972, when every State run-in drops
"Bureau of". Only the 1935-1971 sheet and the 1970 and 1971 evidence files are changed.
"""
import openpyxl
S = 'data/Spreadsheet 1935-1971.xlsx'
NAME, ST = 'Bureau of International Scientific and Technological Affairs', 'Department of State'
PAGE = {1970: 87, 1971: 91}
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
        for i, v in enumerate(['No', 'Yes', ST, 'None', 'No'] if y in PAGE else ['No', 'No', 'None', 'None', 'No']):
            ws.cell(r, c + i).value = v
wb.save(S)
for y in PAGE:
    ev = openpyxl.load_workbook(f'data/Evidence {y}.xlsx')
    es = ev.worksheets[0]
    d = {'Row': r, 'Agency (row name)': NAME, 'Coding': ST, 'Printed page': PAGE[y], 'Checked on page image': 'Yes'}
    es.append([d.get(c.value) for c in es[1]])
    ev.save(f'data/Evidence {y}.xlsx')
print('row', r)
