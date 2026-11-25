"""Add the National Library of Medicine for 1957-1962 (decision 2026-11-25). Run after fill1962.py.

The Library was established in the Public Health Service by the act of August 3, 1956 (formerly the Armed Forces
Medical Library). Every edition from 1957 on prints it under its own bold heading followed by a description (1957
p. 324, 1958 p. 334, 1959 p. 339, 1960 p. 346, 1961 p. 350, 1962 p. 338), so it meets all three requirements. It is a
statutory institution of the Public Health Service like the National Institutes of Health (row 845), not one of the
Service's administrative bureaus removed as organizational units, so it is coded as a child of the Public Health
Service. Appended at the bottom so earlier rows keep their numbers; later fill scripts carry it forward.

Not added under the same review: the National Agricultural Library (1962 p. 271), printed inside Agriculture's
Departmental Administration (an organizational unit).
"""
import openpyxl

PATH = 'data/Spreadsheet 1935-1962.xlsx'
NAME, PARENT, FROM = 'National Library of Medicine', 'Public Health Service', 1957

wb = openpyxl.load_workbook(PATH)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
if any(ws.cell(r, 1).value == NAME for r in range(3, ws.max_row + 1)):
    raise SystemExit('already present')
r = max(x for x in range(3, ws.max_row + 1) if ws.cell(x, 1).value) + 1
ws.cell(r, 1).value = NAME
ws.cell(r, 2).value = 'Executive'
years = sorted(int(h[:4]) for h in hdr if h.endswith('_cabinet_agency'))
for y in years:
    C = hdr[f'{y}_cabinet_agency']
    vals = ['No', 'Yes', 'None', PARENT, 'No'] if y >= FROM else ['No', 'No', 'None', 'None', 'No']
    for i, v in enumerate(vals):
        ws.cell(r, C + i).value = v
wb.save(PATH)
print('added row', r)
