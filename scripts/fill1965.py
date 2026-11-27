"""Fill the 1965 columns from the United States Government Organization Manual 1965-66 (revised as of June 1, 1965;
the only edition). Run after fill1964.py and fix_1964_rows.py. Page numbers are printed pages: PDF = printed + 11 throughout.

Rules as for 1957-64 (agency, set off, described; no organizational units; no new rows from the Guide; program run-ins
are not units). Every live row was checked on the page image (manual_kit.py rows; record in data/Evidence 1965.xlsx).

1965 changes that matter:
  - Executive Office: new Office of Economic Opportunity (Economic Opportunity Act of 1964, p. 60), with its Economic
    Opportunity Council and National Advisory Council (run-ins with descriptions, pp. 61-62, like the advisory
    councils and committees added in earlier years). Not added: the Job Corps and other OEO programs (program run-ins
    under "YOUTH PROGRAMS"; the OEO's own units are Assistant Directors, i.e. positions).
  - Agriculture: new Rural Community Development Service (p. 269).
  - Commerce: new Community Relations Service (Civil Rights Act of 1964, p. 301).
  - Labor: new Neighborhood Youth Corps (p. 324), part of the Manpower Administration.
  - Defense: new Defense Contract Audit Agency (bold heading with a description, p. 204).
  - Treasury: the Office of Defense Lending is now the Division of Defense Lending inside the Bureau of Accounts
    (p. 110), an organizational unit, so row 1091 ends.
  - Verification pass: the Franklin D. Roosevelt and Harry S. Truman Libraries (only listed in the "OFFICE OF
    PRESIDENTIAL LIBRARIES.—" sentence, p. 438) and the National Shipping Authority (only named in a sentence of the
    Maritime Administration text, p. 306) fail the formatting requirement; the same was already true in 1964, so
    fix_1964_rows.py ends them there and they carry forward as Dead.
  - Not added: Army Intelligence Corps Command and Military Traffic Management and Terminal Service (Army commands);
    HEW's National Center for Educational Statistics and Bureau of Higher Education (inside the Office of Education).
Renames keep the same row: Agricultural Marketing Service -> Consumer and Marketing Service (29, p. 277).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1964.xlsx'
DST = 'data/Spreadsheet 1935-1965.xlsx'
YEAR, PREV_YEAR = 1965, 1964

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

OEO, MA = 'Office of Economic Opportunity', 'Manpower Administration'

rows(DEAD, 1091)                                # Office of Defense Lending: Division of Defense Lending in the
                                                # Bureau of Accounts (p. 110)
rows(DEAD, 345, 1125, 1020)                     # already Dead in 1964 (fix_1964_rows.py)

NEW = [
    (OEO, EOP),                                                                        # p. 60
    ('Economic Opportunity Council', OEO),                                             # p. 61
    ('National Advisory Council (OEO)', OEO),                                          # p. 62
    ('Rural Community Development Service', AG),                                       # p. 269
    ('Community Relations Service', COM),                                              # p. 301
    ('Neighborhood Youth Corps', MA),                                                  # p. 324
    ('Defense Contract Audit Agency', NME),                                            # p. 204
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
