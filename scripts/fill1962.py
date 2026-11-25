"""Fill the 1962 columns from the United States Government Organization Manual 1962-63 (revised as of June 1, 1962;
the only edition). Run after fill1961.py. Page numbers are printed pages: PDF = printed + 8 throughout.

Rules as for 1957-61: agency (not a position), set off by formatting, followed by a description; no organizational
units; Guide rows already in the sheet stay, no new rows from the Guide. Every live row was checked on the page image
(manual_kit.py rows; record in data/Evidence 1962.xlsx).

1962 changes that matter:
  - Executive Office: new Office of Science and Technology (Reorganization Plan 2 of 1962, p. 61).
  - State: the Agency for International Development (Foreign Assistance Act of 1961, p. 85) replaces the
    International Cooperation Administration and the Development Loan Fund. The United States Disarmament
    Administration is succeeded by the independent United States Arms Control and Disarmament Agency (p. 491).
  - Defense: new Defense Intelligence Agency and Defense Supply Agency (p. 197); the Armed Forces Supply Support Center
    is merged into the Defense Supply Agency.
  - Interior: new Bureau of Outdoor Recreation (April 2, 1962, p. 237); the Defense Electric Power Administration has
    its own heading again (p. 231) and comes back on its row.
  - Commerce: the Bureau of Foreign Commerce was abolished; new Bureau of International Programs (p. 289) and Bureau
    of International Business Operations (p. 288). The Federal Maritime Board was abolished (Reorganization Plan 7 of
    1961): its regulatory work went to the new independent Federal Maritime Commission (p. 388) and its subsidy work to
    the Maritime Subsidy Board, a run-in inside the Maritime Administration (p. 291; an organizational unit, not added).
    The Business Advisory Council is no longer printed.
  - Not added: the National Agricultural Library (p. 271), like the National Library of Medicine (question to the
    user), and the Office of Statistical Standards (inside the Bureau of the Budget).
Renames keep the same row: Office of Civil and Defense Mobilization -> Office of Emergency Planning (1127, "redesignated
... by law", p. 59); Commodity Stabilization Service -> Agricultural Stabilization and Conservation Service (1070,
Secretary's Memorandum 1458 of June 14, 1961, p. 260); Bureau of Public Assistance -> Bureau of Family Services (485,
p. 345); Transportation and Public Utilities Service -> Transportation and Communications Service (1117, p. 417);
Office of Experiment Stations -> Cooperative State Experiment Station Service (51, p. 251); Office of the President's
Committee on Employment of the Physically Handicapped -> President's Committee on Employment of the Handicapped (1075,
Guide p. 540); U.S. Advisory Commission on Educational Exchange -> U.S. Advisory Commission on International
Educational and Cultural Affairs (1118, its successor under the act of September 21, 1961, Guide p. 541).
Page-image check of every live row: all pass. The National Capital Housing Authority, National Capital Planning
Commission and National Capital Transportation Agency moved into the Guide and stay. New Labor Office of Welfare and
Pension Plans (Secretary's Order of April 24, 1962, p. 310) administers the Welfare and Pension Plans Disclosure Act, like
the Bureau of Labor-Management Reports; Agriculture's Office of Rural Areas Development (p. 264) coordinates other
agencies' work and is not added.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1961.xlsx'
DST = 'data/Spreadsheet 1935-1962.xlsx'
YEAR, PREV_YEAR = 1962, 1961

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

GSA = 'General Services Administration'
rows(DEAD, 1113, 1134)                          # ICA, Development Loan Fund: replaced by AID (p. 85)
rows(DEAD, 1141)                                # U.S. Disarmament Administration: succeeded by ACDA (p. 491)
rows(DEAD, 1143)                                # Armed Forces Supply Support Center: merged into Defense Supply Agency
rows(DEAD, 1074, 964)                           # Bureau of Foreign Commerce: abolished (p. 287); Business Advisory
                                                # Council: not printed
rows(DEAD, 930)                                 # Federal Maritime Board: abolished (p. 291)
rows(INT, 957)                                  # Defense Electric Power Administration: heading again (p. 231)
rows(AG, 51)                                    # Experiment Stations -> Cooperative State Experiment Station Service,
                                                # now a Department service of its own (run-in, p. 251)

NEW = [
    ('Office of Science and Technology', EOP),                                         # p. 61
    ('Agency for International Development', ST),                                      # p. 85
    ('Defense Intelligence Agency', NME),                                              # p. 197
    ('Defense Supply Agency', NME),                                                    # p. 197
    ('Bureau of Outdoor Recreation', INT),                                             # p. 237
    ('Bureau of International Business Operations', COM),                              # p. 288
    ('Bureau of International Programs', COM),                                         # p. 289
    ('Office of Welfare and Pension Plans', LAB),                                     # p. 310
    ('Federal Maritime Commission', OTHER),                                            # p. 388
    ('Utilization and Disposal Service', GSA),                                         # p. 409
    ('United States Arms Control and Disarmament Agency', OTHER),                      # p. 491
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
