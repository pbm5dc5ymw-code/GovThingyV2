"""Fill the 1960 columns from the United States Government Organization Manual 1960-61 (revised as of June 1, 1960;
the only edition). Run after fill1959.py. Page numbers are printed pages: PDF = printed + 8 throughout.

Rules as for 1957-59: agency (not a position), set off by formatting, followed by a description; no organizational
units; Guide rows already in the sheet stay, no new rows from the Guide. Every live row was checked on the page image
(manual_kit.py rows; record in data/Evidence 1960.xlsx).

1960 changes that matter:
  - Navy: the Bureaus of Aeronautics and of Ordnance were abolished and merged into the new Bureau of Naval Weapons
    (act of August 18, 1959, p. 166; heading p. 176).
  - Labor: new Bureau of Labor-Management Reports (September 24, 1959, p. 319) and Bureau of International Labor
    Affairs (December 31, 1959, p. 315). The Bureau replaces the Office of International Labor Affairs, which was
    removed as an organizational unit; it is listed with the Department's other bureaus (p. 314), so it gets its own
    new row (the old Office row is not revived).
  - Not added: the National Cultural Center (a bureau of the Smithsonian Institution, p. 499; the Smithsonian's
    bureaus are not rows) and the AEC's Advisory Committee on Reactor Safeguards (members list and a sentence only).
  - Page-image check of every live row: the Civilian-Military Liaison Committee (NASA) is no longer printed; the
    Alaska Railroad has its own heading again (p. 246) and comes back on its row.
Renames keep the same row: Government Contract Committee -> President's Committee on Government Contracts (1083,
Guide p. 557, same Executive Order 10479).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1959.xlsx'
DST = 'data/Spreadsheet 1935-1960.xlsx'
YEAR, PREV_YEAR = 1960, 1959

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

rows(DEAD, 218, 223)                            # Bureaus of Aeronautics and Ordnance: abolished (p. 166)
rows(DEAD, 1137)                                # Civilian-Military Liaison Committee: not printed
rows(INT, 211)                                  # The Alaska Railroad: bold heading with Creation and Authority again
                                                # (p. 246); same row, Dead 1956-59

NAVY = 'Department of the Navy'
NEW = [
    ('Bureau of Naval Weapons', NAVY),                                                 # p. 176
    ('Bureau of International Labor Affairs', LAB),                                    # p. 315
    ('Bureau of Labor-Management Reports', LAB),                                       # p. 319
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
