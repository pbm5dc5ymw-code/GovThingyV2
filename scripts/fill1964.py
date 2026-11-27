"""Fill the 1964 columns from the United States Government Organization Manual 1964-65 (revised as of June 1, 1964;
the only edition). Run after fill1963.py. Page numbers are printed pages: PDF = printed + 9 throughout.

Rules as for 1957-63 (agency, set off, described; no organizational units; no new rows from the Guide). Every live
row was checked on the page image (manual_kit.py rows; record in data/Evidence 1964.xlsx).

1964 changes that matter:
  - Labor: the Labor-Management Services Administration (Secretary's Order 24-63, August 8, 1963, p. 319) takes over
    the Bureau of Labor-Management Reports and the Office of Welfare and Pension Plans, which are no longer printed.
  - New: Armed Services Board of Contract Appeals (Defense, p. 206; a departmental appeals board with its own heading,
    like Justice's Board of Immigration Appeals), Oil Import Appeals Board (Interior, p. 240), International
    Agricultural Development Service (Agriculture, p. 273), United States Travel Service (Commerce, p. 306), Delaware
    River Basin Commission (independent, p. 377).
  - Not added: Army Security Agency (an Army command), HEW's Bureau of Higher Education Facilities (inside the Office of
    Education), the John F. Kennedy Center for the Performing Arts (a Smithsonian bureau, which replaced the National
    Cultural Center).
  - Page-image check of every live row: the Committee on Purchases of Blind-Made Products is no longer in the Guide.
Renames keep the same row: Bureau of Veterans' Reemployment Rights -> Office of Veterans' Reemployment Rights (843,
now inside the Labor-Management Services Administration, p. 321); Bureau of Transportation -> Bureau of Transportation and International Services (944,
p. 227); Bureau of Finance -> Bureau of Finance and Administration (943, p. 228).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1963.xlsx'
DST = 'data/Spreadsheet 1935-1964.xlsx'
YEAR, PREV_YEAR = 1964, 1963

AG, COM, JUS, LAB, ST = ('Department of Agriculture', 'Department of Commerce', 'Department of Justice',
                         'Department of Labor', 'Department of State')
INT, TRE, PO = 'Department of the Interior', 'Department of the Treasury', 'Post Office Department'
NME = 'National Military Establishment'
HEW = 'Department of Health, Education, and Welfare'
CABINET = {AG, COM, JUS, LAB, ST, INT, TRE, PO, NME, HEW}
DEAD, NOTYET, OTHER, CAB = 'DEAD', 'NOTYET', 'OTHER', 'CAB'
EOP, FWS = 'Executive Office of the President', 'Fish and Wildlife Service'
NASA = 'National Aeronautics and Space Administration'


def vals(c):
    """Five-column coding: cabinet, child, cabinet parent, other parent, other agency."""
    if c == DEAD: return ['Dead'] * 5
    if c == NOTYET: return ['No', 'No', 'None', 'None', 'No']
    if c == OTHER: return ['No', 'No', 'None', 'None', 'Yes']
    if c == CAB: return ['Yes', 'No', 'None', 'None', 'No']
    if c in CABINET: return ['No', 'Yes', c, 'None', 'No']
    return ['No', 'Yes', 'None', c, 'No']


O = {}
def rows(code, *row_numbers):
    O.update({r: code for r in row_numbers})

rows(DEAD, 1140, 1158)                          # into the Labor-Management Services Administration (p. 319)
rows('Labor-Management Services Administration', 843)  # Office of Veterans' Reemployment Rights: run-in inside
                                                # the LMSA (p. 321)
rows(DEAD, 1001)                                # Committee on Purchases of Blind-Made Products: not in the Guide

NEW = [
    ('Armed Services Board of Contract Appeals', NME),                                 # p. 206
    ('Oil Import Appeals Board', INT),                                                 # p. 240
    ('International Agricultural Development Service', AG),                            # p. 273
    ('United States Travel Service', COM),                                             # p. 306
    ('Labor-Management Services Administration', LAB),                                 # p. 319
    ('Delaware River Basin Commission', OTHER),                                        # p. 377
]

shutil.copy(SRC, DST)
wb = openpyxl.load_workbook(DST)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
PREV = hdr[f'{PREV_YEAR}_cabinet_agency']
COL = PREV + 5
for i, s in enumerate(['cabinet_agency', 'child_agency', 'cabinet_parent_agency', 'other_parent_agency', 'other_agency']):
    ws.cell(2, COL + i).value = f'{YEAR}_{s}'
    ws.column_dimensions[openpyxl.utils.get_column_letter(COL + i)].width = \
        ws.column_dimensions[openpyxl.utils.get_column_letter(PREV + i)].width

last = max(r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value)
for r in range(3, last + 1):
    if not ws.cell(r, 1).value:
        continue
    prev = [ws.cell(r, PREV + i).value for i in range(5)]
    if r in O:
        new = vals(O[r])
    elif all(v in (None, '') for v in prev):
        continue
    else:
        new = prev
    for i, v in enumerate(new):
        ws.cell(r, COL + i).value = v

r = last + 1
for name, c in NEW:
    ws.cell(r, 1).value = name
    ws.cell(r, 2).value = 'Executive'
    for col in range(3, COL):
        ws.cell(r, col).value = vals(NOTYET)[(col - 3) % 5]
    for i, v in enumerate(vals(c)):
        ws.cell(r, COL + i).value = v
    r += 1

# FAQ: hide (never delete) dead rows and legislative/judicial rows
for x in range(3, ws.max_row + 1):
    if ws.cell(x, 1).value:
        kind = (ws.cell(x, 2).value or '').strip()
        ws.row_dimensions[x].hidden = kind in ('Legislative', 'Judicial') or str(ws.cell(x, COL).value).strip() == 'Dead'

wb.save(DST)
print('saved', DST, 'new rows', last + 1, '-', r - 1)
