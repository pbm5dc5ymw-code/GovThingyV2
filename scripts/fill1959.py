"""Fill the 1959 columns from the United States Government Organization Manual 1959-60 (revised as of June 1, 1959;
the only edition). Run after fill1958.py. Page numbers are printed pages: PDF = printed + 8 throughout.

Rules as for 1957-58: agency (not a position), set off by formatting, followed by a description; no organizational
units; Guide rows already in the sheet stay, no new rows from the Guide. Every live row was checked on the page image
(skills/gov-manual-agency-entry/scripts/manual_kit.py rows; record in data/Evidence 1959.xlsx).

1959 changes that matter:
  - Executive Office: the Office of Defense Mobilization and the Federal Civil Defense Administration were merged
    into the Office of Civil and Defense Mobilization (Reorganization Plan 1 of 1958, p. 68); new National
    Aeronautics and Space Council (p. 66). The Civil and Defense Mobilization Board and Civil Defense Advisory Council
    are members lists only, so the FCDA's two boards end too.
  - State: new Bureau of African Affairs (p. 90). The Brussels Exhibition commissioner's office is gone.
  - Defense: new Defense Atomic Support Agency (the former Armed Forces Special Weapons Project, p. 200).
  - Interior: Office of Minerals Exploration replaces the Defense Minerals Exploration Administration (same row);
    new Oil Import Administration (March 1959, p. 235); the Fish and Wildlife Service's Bureaus of Commercial
    Fisheries and of Sport Fisheries and Wildlife now have their own headings (pp. 240-242).
  - Independent agencies: new Federal Aviation Agency (Federal Aviation Act of 1958, p. 378), which absorbed the Civil
    Aeronautics Administration and the Airways Modernization Board; new National Aeronautics and Space Administration
    (p. 444), which replaced the National Advisory Committee for Aeronautics, with its Civilian-Military Liaison
    Committee (run-in with description, p. 446); the Development Loan Fund is now a separate corporation (p. 367).
  - Page-image check of every live row: the Reserve Forces Policy Board lost its run-in (only officials lists and
    sentences) and the Interdepartmental Committee on Scientific Research and Development is no longer printed.
Renames keep the same row: Defense Minerals Exploration Administration -> Office of Minerals Exploration (959);
Bureau of Near Eastern, South Asian, and African Affairs -> Bureau of Near Eastern and South Asian Affairs (902).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1958.xlsx'
DST = 'data/Spreadsheet 1935-1959.xlsx'
YEAR, PREV_YEAR = 1959, 1958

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

rows(DEAD, 956, 1009, 1107, 1116)               # ODM and FCDA merged into OCDM (p. 68); FCDA boards: members lists
rows(DEAD, 1122)                                # Brussels Exhibition commissioner: not printed
rows(DEAD, 18, 1126)                            # Civil Aeronautics Administration, Airways Modernization Board: now in
                                                # the Federal Aviation Agency (p. 379)
rows(DEAD, 359)                                 # National Advisory Committee for Aeronautics: replaced by NASA (p. 444)
rows(DEAD, 856)                                 # Reserve Forces Policy Board: officials lists and sentences only
rows(DEAD, 1057)                                # Interdepartmental Committee on Scientific Research and Development:
                                                # not printed (not in the Guide)

NEW = [
    ('Office of Civil and Defense Mobilization', EOP),                                 # p. 66
    ('National Aeronautics and Space Council', EOP),                                   # p. 66
    ('Bureau of African Affairs', ST),                                                 # p. 90
    ('Defense Atomic Support Agency', NME),                                            # p. 200
    ('Oil Import Administration', INT),                                                # p. 235
    ('Bureau of Commercial Fisheries', FWS),                                           # p. 240
    ('Bureau of Sport Fisheries and Wildlife', FWS),                                   # p. 242
    ('Development Loan Fund', OTHER),                                                  # p. 367
    ('Federal Aviation Agency', OTHER),                                                # p. 378
    (NASA, OTHER),                                                                     # p. 444
    ('Civilian-Military Liaison Committee', NASA),                                     # p. 446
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
