"""Fill the 1963 columns from the United States Government Organization Manual 1963-64 (revised as of June 1, 1963;
the only edition). Run after fill1962.py, add_nlm_1957_1962.py and add_inr_1959_1962.py. Page numbers are printed pages: PDF = printed + 8.

Rules as for 1957-62 (agency, set off, described; no organizational units; no new rows from the Guide). Every live
row was checked on the page image (manual_kit.py rows; record in data/Evidence 1963.xlsx).

1963 changes that matter:
  - Executive Office: new Office of the Special Representative for Trade Negotiations (p. 62).
  - Commerce: the Bureau of International Commerce (February 1, 1963, p. 294) merges the Bureaus of International
    Programs and of International Business Operations; the merged rows end and the new Bureau gets its own row. The
    Defense Air Transportation Administration is no longer printed. Not added: the Office of Foreign Commercial
    Services and the Office of Field Services (Department offices; organizational units).
  - Labor: new Manpower Administration (p. 313), over the Office of Manpower, Automation, and Training (heading,
    p. 313; it administers the Manpower Development and Training Act) and the bureaus "described in the following
    paragraphs" - the Bureau of Employment Security and the Bureau of Apprenticeship and Training now have the
    Manpower Administration as their parent.
  - HEW: new Welfare Administration (Secretary's reorganization of January 28, 1963, p. 354), to which the Bureau of
    Family Services and the Children's Bureau moved from the Social Security Administration. Not added: its Office of
    Aging and Office of Juvenile Delinquency and Youth Development (offices inside the Administration).
  - State: new Bureau of Educational and Cultural Affairs (p. 78). Not added: Office of International Scientific
    Affairs (an office, p. 77).
  - Page-image check of every live row: the Bureau of Old-Age and Survivors Insurance was abolished as a bureau
    (p. 350); the National Inventors Council and Advisory Committee on Export Policy are only mentioned inside other
    units' text (pp. 283, 294); the Committee for Reciprocity Information is no longer in the Guide.
Renames keep the same row: Office of Vocational Rehabilitation -> Vocational Rehabilitation Administration (561,
p. 359).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1962.xlsx'
DST = 'data/Spreadsheet 1935-1963.xlsx'
YEAR, PREV_YEAR = 1963, 1962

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

MA, WA = 'Manpower Administration', 'Welfare Administration'
rows(DEAD, 1156, 1157)                          # merged into the Bureau of International Commerce (p. 294)
rows(DEAD, 1100)                                # Defense Air Transportation Administration: not printed
rows(MA, 484, 311)                              # Bureaus of Employment Security, Apprenticeship and Training (p. 313)
rows(WA, 485, 99)                               # Bureau of Family Services, Children's Bureau (p. 354)
# Page-image check of every live row
rows(DEAD, 644)                                 # Bureau of Old-Age and Survivors Insurance: "abolished as a bureau" (p. 350)
rows(DEAD, 71)                                  # National Inventors Council: only a sentence in a run-in (p. 283)
rows(DEAD, 1102)                                # Advisory Committee on Export Policy: named in a list only (p. 294)
rows(DEAD, 22)                                  # Committee for Reciprocity Information: no longer in the Guide

NEW = [
    ('Office of the Special Representative for Trade Negotiations', EOP),             # p. 62
    ('Bureau of International Commerce', COM),                                         # p. 294
    ('Bureau of Educational and Cultural Affairs', ST),                                # p. 78
    (MA, LAB),                                                                         # p. 313
    ('Office of Manpower, Automation, and Training', MA),                              # p. 313
    (WA, HEW),                                                                         # p. 354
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
