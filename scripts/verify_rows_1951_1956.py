"""Page-image verification of every live row, 1951-1956 (user request, 2026-11-17). Run after
remove_org_units_1944_1956.py and before fill1957.py.

Every row live in each year was located in that edition and checked on the page image for the three requirements
(an agency, not a position; set off by its formatting; followed by a description). 1944-1950 were already reviewed
row by row when they were filled (evidence.py, format_review_1944_1948.py, agency_not_position_1944_1950.py).
The rows below had no qualifying evidence; they are set to Dead in those years. Nothing else changes.

  1951-1952  Contract Settlement Appeal Board (936): only a members list (1951 p. 389) and sentences in the GSA
             text (1952 pp. 403, 405).
  1952       Bureau of Community Facilities (652): named only in sentences ("Division of Community Facilities and
             Special Operations", p. 417); the 1951 run-in (p. 406) is gone.
  1956       The Alaska Railroad (211) and Alaska Road Commission (173): named only in the Office of Territories'
             list of duties (p. 228); their 1955 run-ins (pp. 219-220) are gone.
Not changed: row 311 ("Federal Committee on Apprenticeship") holds the Apprentice-Training Service / Bureau of
Apprenticeship (and Training) since 1946, which has its own heading every year (1956 p. 293 list, heading in the Labor
chapter; 1957 p. 299; 1958 p. 308).
"""
import openpyxl

PATH = 'data/Spreadsheet 1935-1956.xlsx'
DEAD = {936: (1951, 1952), 652: (1952,), 211: (1956,), 173: (1956,)}

wb = openpyxl.load_workbook(PATH)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
for r, years in DEAD.items():
    for y in years:
        C = hdr[f'{y}_cabinet_agency']
        for i in range(5):
            ws.cell(r, C + i).value = 'Dead'
LAST = hdr['1956_cabinet_agency']
for x in range(3, ws.max_row + 1):
    if ws.cell(x, 1).value:
        kind = (ws.cell(x, 2).value or '').strip()
        ws.row_dimensions[x].hidden = kind in ('Legislative', 'Judicial') or str(ws.cell(x, LAST).value).strip() == 'Dead'
wb.save(PATH)
print('set Dead:', {r: y for r, y in DEAD.items()})
