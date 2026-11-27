"""Fill the 1966 columns from the United States Government Organization Manual 1966-67 (revised as of June 1, 1966;
the only edition). Run after fill1965.py. Page numbers are printed pages: PDF = printed + 9 throughout.

Rules as for 1957-65 (agency, set off, described; no organizational units; no new rows from the Guide; program run-ins
are not units). Every live row was checked on the page image (manual_kit.py rows; record in data/Evidence 1966.xlsx).

1966 changes that matter:
  - New cabinet department: Department of Housing and Urban Development (act of September 9, 1965, p. 387). The
    Housing and Home Finance Agency and its Public Housing, Urban Renewal and Community Facilities Administrations
    were abolished and their functions given to the Secretary (p. 388), so those rows end. The Federal Housing
    Administration (p. 389) and the Federal National Mortgage Association (p. 390) keep their bold headings and move
    under HUD. HUD's program administrations have bold headings with descriptions and are added: Renewal Projects
    (p. 390), Housing Assistance (p. 391), Land and Facilities Development (p. 391), Urban Transportation (p. 392)
    and Demonstration Programs (p. 393). Not added: the "Office of ..." units under the Assistant Secretaries and the
    Defense Planning Staff (organizational units).
  - Commerce: new Environmental Science Services Administration (July 13, 1965, p. 308); the Weather Bureau and the
    Coast and Geodetic Survey are now its run-ins (pp. 309-310) and move under it. Its new Environmental Data
    Service, Institutes for Environmental Research and National Environmental Satellite Center (run-ins describing
    ESSA's own components) are not added. New Economic Development Administration (Public Works and Economic
    Development Act of 1965, p. 310); the Area Redevelopment Administration is no longer printed. New Office of State
    Technical Services (State Technical Services Act of 1965, p. 321). Not added: the Office of Regional Economic
    Development (assists the Secretary, p. 321).
  - Interior: new Federal Water Pollution Control Administration (transferred from HEW May 10, 1966, p. 263). Not
    added: the Offices of Saline Water, Oil and Gas, Program Analysis, Science Adviser and for Equal Opportunity
    (departmental offices; Saline Water and Oil and Gas were removed as organizational units in 1944-56).
  - HEW: new Administration on Aging (Older Americans Act of 1965, p. 383).
  - Navy: the Bureaus of Naval Weapons, Ships, Yards and Docks, and Supplies and Accounts were replaced by the
    Naval Material Command's systems commands (pp. 174-178; commands are not added), so those rows end. The Bureaus
    of Medicine and Surgery (p. 179) and Naval Personnel (p. 180) continue.
  - State: the regional bureaus (African, Inter-American, European, Far Eastern, Near Eastern and South Asian
    Affairs) no longer have their own headings; one "REGIONAL BUREAUS" heading describes them together and they are
    only listed in a sentence (p. 88), so their rows end. The Bureau of International Organization Affairs (row 903)
    and the Bureau of Economic Affairs keep bold headings (p. 88).
  - Justice: the Community Relations Service was transferred from Commerce by Reorganization Plan 1 of 1966 and is
    printed under Justice (p. 219).
  - HEW: the Bureau of Federal Credit Unions is described only in plain paragraphs of the Social Security
    Administration text, with no heading or run-in (p. 370), so it fails the formatting requirement.
  - Interior: the Office of Minerals Exploration (row 959) is no longer printed.
  - Labor: the Office of Manpower, Automation, and Training is now the Office of Manpower Policy, Evaluation, and
    Research (bold heading, p. 328; same row 1168).
  - Independent agencies: new National Foundation on the Arts and the Humanities (p. 474; its two Endowments and
    Federal Council are only described in its text) and Appalachian Regional Commission (federal-state commission
    like the Delaware River Basin Commission, p. 398). Guide-only, so not added: Equal Employment Opportunity
    Commission (p. 558), Water Resources Council (p. 570).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1965.xlsx'
DST = 'data/Spreadsheet 1935-1966.xlsx'
YEAR, PREV_YEAR = 1966, 1965

AG, COM, JUS, LAB, ST = ('Department of Agriculture', 'Department of Commerce', 'Department of Justice',
                         'Department of Labor', 'Department of State')
INT, TRE, PO = 'Department of the Interior', 'Department of the Treasury', 'Post Office Department'
NME = 'National Military Establishment'
HEW = 'Department of Health, Education, and Welfare'
HUD = 'Department of Housing and Urban Development'
CABINET = {AG, COM, JUS, LAB, ST, INT, TRE, PO, NME, HEW, HUD}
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

ESSA = 'Environmental Science Services Administration'

# Housing and Urban Development
rows(DEAD, 819, 821, 1111, 1110)                # HHFA, Public Housing, Urban Renewal, Community Facilities Admins:
                                                # abolished, functions to the Secretary (p. 388)
rows(HUD, 324, 329)                             # Federal Housing Administration (p. 389), FNMA (p. 390)
# Commerce
rows(ESSA, 52, 67)                              # Weather Bureau, Coast and Geodetic Survey: ESSA run-ins (pp. 309-310)
rows(DEAD, 1149)                                # Area Redevelopment Administration: not printed
rows(JUS, 1180)                                 # Community Relations Service: now in Justice (p. 219)
# State
rows(DEAD, 899, 900, 901, 902, 1129)            # regional bureaus: only listed under "REGIONAL BUREAUS" (p. 88)
# HEW and Interior
rows(DEAD, 859)                                 # Bureau of Federal Credit Unions: no heading (p. 370)
rows(DEAD, 959)                                 # Office of Minerals Exploration: not printed
# Navy
rows(DEAD, 1138, 226, 225, 224)                 # Bureaus of Naval Weapons, Ships, Yards and Docks, Supplies and
                                                # Accounts: replaced by systems commands (pp. 174-178)

NEW = [
    (HUD, CAB),                                                                        # p. 387
    ('Renewal Projects Administration', HUD),                                          # p. 390
    ('Housing Assistance Administration', HUD),                                        # p. 391
    ('Land and Facilities Development Administration', HUD),                           # p. 391
    ('Urban Transportation Administration', HUD),                                      # p. 392
    ('Demonstration Programs Administration', HUD),                                    # p. 393
    (ESSA, COM),                                                                       # p. 308
    ('Economic Development Administration', COM),                                      # p. 310
    ('Office of State Technical Services', COM),                                       # p. 321
    ('Federal Water Pollution Control Administration', INT),                           # p. 263
    ('Administration on Aging', HEW),                                                  # p. 383
    ('National Foundation on the Arts and the Humanities', OTHER),                     # p. 474
    ('Appalachian Regional Commission', OTHER),                                        # p. 398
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
