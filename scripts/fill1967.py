"""Fill the 1967 columns from the United States Government Organization Manual 1967-68 (revised as of June 1, 1967;
the only edition). Run after fill1966.py and fix_parents_1950_1966.py. Page numbers are printed pages: PDF = printed
+ 9 throughout.

Rules as for 1957-66 (agency, set off, described; no organizational units; no new rows from the Guide; program run-ins
are not agencies). Every live row was checked on the page image (manual_kit.py rows; record in data/Evidence
1967.xlsx) and parents were checked with parent_check.py and organization charts (see the last item).

1967 changes that matter:
  - New cabinet department: Department of Transportation (act of October 15, 1966, in operation April 1, 1967; p. 398;
    chart p. 636). Moved under it (solid lines on the chart): the United States Coast Guard (from Treasury, p. 401),
    the Federal Aviation Agency, now the Federal Aviation Administration (p. 404), and the Saint Lawrence Seaway
    Development Corporation (from Commerce, p. 412). New: Federal Highway Administration (p. 407) and Federal Railroad
    Administration (p. 408). The Alaska Railroad (from Interior) was "assigned to the Federal Railroad Administration
    by the Secretary" (p. 409) and is printed in its section (p. 411); the Interior chart (p. 630) still draws it
    under Interior, but the text says the transfer took effect April 1, 1967, before this edition's June 1 date. New National Transportation Safety Board
    (p. 400): "an entity within the Department ... but with its own statutory responsibilities and executive
    authority", joined to the Secretary by a dash-dot line on the chart, so it is coded independent.
    Ended: Bureau of Public Roads (only named in the Federal Highway Administration's text, p. 407); Great Lakes
    Pilotage Administration (now the Coast Guard's "GREAT LAKES PILOTAGE STAFF.—", an organizational unit, p. 403).
    Not added: Bureau of Railroad Safety and Office of High Speed Ground Transportation (units of the Federal Railroad
    Administration, pp. 409-411), Transportation Policy Council, Board of Contract Appeals.
  - Commerce: the Weather Bureau and the Coast and Geodetic Survey are no longer run-ins; they are only named in the
    ESSA text (p. 309), so their rows end.
  - HUD: new Model Cities Administration (Demonstration Cities and Metropolitan Development Act of 1966, p. 391); the
    Demonstration Programs Administration is no longer printed. The Renewal Projects Administration is now the Renewal
    Assistance Administration (p. 389; same row 1184).
  - Labor: new Bureau of Work Programs (p. 331) under the Manpower Administration; the Neighborhood Youth Corps is now
    only a program run-in inside it, so its row ends.
  - GSA: new Property Management and Disposal Service (July 29, 1966, p. 471), formed from the Defense Materials Service
    and the Utilization and Disposal Service, whose rows end.
  - Post Office: new Bureau of Research and Engineering (p. 235).
  - Interior: the Virgin Islands Corporation is no longer printed.
  - Renames (given new rows by renames_new_rows_1944_1967.py): National Archives -> "OFFICE OF THE NATIONAL ARCHIVES.—" run-in (360, p. 475); National
    Advisory Council on International Monetary and Financial Problems -> ... Policies (890, Guide p. 581).
  - Parent check: parent_check.py flags only blank running heads and the documented exceptions. Charts
    read: State, Treasury, Defense, Post Office, Interior, Agriculture, Commerce, Labor, HEW, HUD, Transportation and
    GSA; Executive Office, Army, Navy, Air Force and Justice were read later (finish_checks_1957_1967.py).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1966.xlsx'
DST = 'data/Spreadsheet 1935-1967.xlsx'
YEAR, PREV_YEAR = 1967, 1966

AG, COM, JUS, LAB, ST = ('Department of Agriculture', 'Department of Commerce', 'Department of Justice',
                         'Department of Labor', 'Department of State')
INT, TRE, PO = 'Department of the Interior', 'Department of the Treasury', 'Post Office Department'
NME = 'National Military Establishment'
HEW = 'Department of Health, Education, and Welfare'
HUD = 'Department of Housing and Urban Development'
DOT = 'Department of Transportation'
CABINET = {AG, COM, JUS, LAB, ST, INT, TRE, PO, NME, HEW, HUD, DOT}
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

FRA, MA, GSA = 'Federal Railroad Administration', 'Manpower Administration', 'General Services Administration'

# Transportation
rows(DOT, 267, 1135, 1085)                      # Coast Guard (p. 401), Federal Aviation Administration (p. 404),
                                                # Saint Lawrence Seaway Development Corporation (p. 412)
rows(FRA, 211)                                  # The Alaska Railroad: assigned to FRA (p. 409), printed p. 411
rows(DEAD, 43)                                  # Bureau of Public Roads: only named in FHWA's text (p. 407)
rows(DEAD, 1148)                                # Great Lakes Pilotage: now a Coast Guard staff run-in (p. 403)
# Commerce
rows(DEAD, 52, 67)                              # Weather Bureau, Coast and Geodetic Survey: only named (p. 309)
# HUD
rows(DEAD, 1188)                                # Demonstration Programs Administration: not printed
# Labor
rows(DEAD, 1181)                                # Neighborhood Youth Corps: program run-in in the BWP (p. 331)
# GSA
rows(DEAD, 1011, 1160)                          # Defense Materials, Utilization and Disposal Services: merged (p. 471)
# Interior
rows(DEAD, 858)                                 # Virgin Islands Corporation: not printed

NEW = [
    (DOT, CAB),                                                                        # p. 398
    ('Federal Highway Administration', DOT),                                           # p. 407
    (FRA, DOT),                                                                        # p. 408
    ('National Transportation Safety Board', OTHER),                                   # p. 400
    ('Model Cities Administration', HUD),                                              # p. 391
    ('Bureau of Work Programs', MA),                                                   # p. 331
    ('Property Management and Disposal Service', GSA),                                 # p. 471
    ('Bureau of Research and Engineering (Post Office)', PO),                          # p. 235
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
