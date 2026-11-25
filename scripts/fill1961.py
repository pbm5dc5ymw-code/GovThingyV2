"""Fill the 1961 columns from the United States Government Organization Manual 1961-62 (revised as of June 1, 1961;
the only edition). Run after fill1960.py. Page numbers are printed pages: PDF = printed + 8 throughout.

Rules as for 1957-60: agency (not a position), set off by formatting, followed by a description; no organizational
units; Guide rows already in the sheet stay, no new rows from the Guide. Every live row was checked on the page image
(manual_kit.py rows; record in data/Evidence 1961.xlsx).

1961 changes that matter:
  - Executive Office: the Operations Coordinating Board (abolished February 1961) and the President's Advisory
    Committee on Government Organization are no longer printed.
  - State: new Peace Corps (Executive Order 10924 of March 1, 1961, an agency within State, p. 98) and United States
    Disarmament Administration (p. 85). Not added: the Policy Planning Council (described under the Counselor, a
    position).
  - Defense: new Armed Forces Supply Support Center (p. 205) and Defense Communications Agency (p. 206). Not added:
    Office of Naval Material and Air Force Systems Command (headquarters office and command; organizational units).
  - Interior: new Office of Coal Research (act of July 7, 1960, p. 243).
  - Agriculture: new Economic Research Service (p. 278) and Statistical Reporting Service (p. 280), April 1961.
  - Commerce: new Area Redevelopment Administration (p. 291) and Great Lakes Pilotage Administration (run-in, p. 290).
  - Independent: new National Capital Transportation Agency (act of July 14, 1960, p. 463). Not added: HEW's National
    Center for Health Statistics (a Public Health Service unit).
  - Page-image check of every live row: the Office of Alien Property has lost its heading (sentences only, p. 211); the
    Agricultural Conservation Program Service is not printed; five Guide rows are no longer in the Guide, among them
    the two President's committees that the new President's Committee on Equal Employment Opportunity replaced
    (Guide only, so not added under the Guide rule).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1960.xlsx'
DST = 'data/Spreadsheet 1935-1961.xlsx'
YEAR, PREV_YEAR = 1961, 1960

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

rows(DEAD, 1059, 1058)                          # Operations Coordinating Board, President's Advisory Committee on
                                                # Government Organization: not printed
# Page-image check of every live row
rows(DEAD, 774)                                 # Office of Alien Property: only in sentences (p. 211); no heading
rows(DEAD, 1068)                                # Agricultural Conservation Program Service: not printed
rows(DEAD, 8, 888, 1056, 1083, 1112)            # no longer in the Guide: Arlington Memorial Amphitheater Commission,
                                                # Air Coordinating Committee, Government Patents Board, President's
                                                # Committees on Government Contracts and on Government Employment Policy

NEW = [
    ('United States Disarmament Administration', ST),                                  # p. 85
    ('Peace Corps', ST),                                                               # p. 98
    ('Armed Forces Supply Support Center', NME),                                       # p. 205
    ('Defense Communications Agency', NME),                                            # p. 206
    ('Office of Coal Research', INT),                                                  # p. 243
    ('Economic Research Service', AG),                                                 # p. 278
    ('Statistical Reporting Service', AG),                                             # p. 280
    ('Great Lakes Pilotage Administration', COM),                                      # p. 290
    ('Area Redevelopment Administration', COM),                                        # p. 291
    ('National Capital Transportation Agency', OTHER),                                 # p. 463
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
