"""Fill the 1970 columns from the United States Government Organization Manual 1970-71 (revised as of July 1, 1970; the
only edition). Run after fix_blind_made_1964_1969.py. Page numbers are printed pages. The scan lacks printed pp. 128-129, 158-159 and
336-337 and repeats pp. 450-451 and 464-465. Rules as before. Evidence in data/Evidence 1970.xlsx.

1970 changes that matter:
  - Executive Office: Bureau of the Budget renamed Office of Management and Budget (p. 58); new Domestic Council (p. 61),
    Council on Environmental Quality (p. 74), Office of Telecommunications Policy (p. 75). Council for Urban Affairs not
    printed; National Advisory Council on Economic Opportunity only in a sentence (p. 63).
  - Interior: Federal Water Pollution Control Administration renamed Federal Water Quality Administration (p. 242).
  - Agriculture: new Food and Nutrition Service (p. 261) and Foreign Economic Development Service (p. 264); Federal
    Extension Service renamed Extension Service (p. 267, existing row 626); Rural Community Development Service gone.
  - Commerce: new Office of Minority Business Enterprise (major heading, p. 293); Office of State Technical Services
    gone. Not added: National Industrial Pollution Control Council Staff.
  - Labor: Job Corps is now a bold heading with its own Director in the Manpower Administration (p. 315), and the
    Office of Federal Contract Compliance (Executive Order 11246; own CFR chapter) a bold heading beside the Women's
    Bureau (p. 323; a run-in in 1969), so both are added. Not added: District of Columbia Manpower Administration
    (also a District government agency, p. 407).
    Employees' Compensation Appeals Board is drawn under the Under Secretary (chart p. 613) and printed there (p. 300),
    so it is a child of the Department.
  - State: new Bureau of Politico-Military Affairs (run-in like the other functional bureaus, p. 87; an official in
    1969). The U.S. National Commission for UNESCO is in the Guide (p. 555), so its row comes back.
  - HEW: Food and Drug Administration back directly under the Public Health Service (p. 341). Consumer Protection and
    Environmental Health Service and its other administrations are gone; its successor, the Environmental Health
    Service, is only in the officials list, without a description (p. 333), so not added. New Community Services
    Administration in the Social and Rehabilitation Service (p. 353); Children's Bureau gone.
  - HUD: Renewal Assistance, Housing Assistance, Community Resources Development, Urban Management Assistance and
    Model Cities Administrations gone. Not added: the "Office of ..." units under Assistant Secretaries (pp. 365-368).
  - Transportation: National Highway Safety Bureau separated from the Federal Highway Administration on March 22, 1970
    (p. 390), so it is a child of the Department.
  - Independent: new National Credit Union Administration (p. 466). Gone: Tax Court of the United States, Federal Coal
    Mine Safety Board of Review. Guide only, not added: Interim Compliance Panel.
  - Charts read: pp. 599, 602-616, 627. HEW chart has a Facilities Engineering and Construction Agency with no text.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1969.xlsx'
DST = 'data/Spreadsheet 1935-1970.xlsx'
YEAR, PREV_YEAR = 1970, 1969

AG, COM, JUS, LAB, ST = ('Department of Agriculture', 'Department of Commerce', 'Department of Justice',
                         'Department of Labor', 'Department of State')
INT, TRE, PO = 'Department of the Interior', 'Department of the Treasury', 'Post Office Department'
DOD = 'Department of Defense'
HEW = 'Department of Health, Education, and Welfare'
HUD = 'Department of Housing and Urban Development'
DOT = 'Department of Transportation'
CABINET = {AG, COM, JUS, LAB, ST, INT, TRE, PO, DOD, HEW, HUD, DOT}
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
def rows(code, *names):
    """Rows are given by name; the name must be unique among the sheet's rows."""
    O.update({n: code for n in names})

MA, PHS, SRS = 'Manpower Administration', 'Public Health Service', 'Social and Rehabilitation Service'
WLSA = 'Wage and Labor Standards Administration'

rows(DEAD, 'Bureau of the Budget', 'Council for Urban Affairs', 'National Advisory Council on Economic Opportunity',
     'Federal Water Pollution Control Administration', 'Federal Extension Service', 'Rural Community Development Service',
     'Office of State Technical Services', 'Consumer Protection and Environmental Health Service',
     'Environmental Control Administration', 'National Air Pollution Control Administration', "Children's Bureau",
     'Renewal Assistance Administration', 'Housing Assistance Administration',
     'Community Resources Development Administration', 'Urban Management Assistance Administration',
     'Model Cities Administration', 'Tax Court of the United States', 'Federal Coal Mine Safety Board of Review')
rows(DOT, 'National Highway Safety Bureau')                      # p. 390
rows(LAB, "Employees' Compensation Appeals Board")              # p. 300, chart p. 613
rows(ST, 'United States National Commission for UNESCO')         # Guide p. 555
BYROW = {46: PHS, 478: PHS, 626: AG}                             # both Food and Drug Administration rows; Extension Service

NEW = [
    ('Office of Management and Budget', EOP),                                          # p. 58
    ('Domestic Council', EOP),                                                         # p. 61
    ('Council on Environmental Quality', EOP),                                         # p. 74
    ('Office of Telecommunications Policy', EOP),                                      # p. 75
    ('Bureau of Politico-Military Affairs', ST),                                       # p. 87
    ('Federal Water Quality Administration', INT),                                     # p. 242
    ('Food and Nutrition Service', AG),                                                # p. 261
    ('Foreign Economic Development Service', AG),                                      # p. 264
    ('Office of Minority Business Enterprise', COM),                                   # p. 293
    ('Job Corps', MA),                                                                 # p. 315
    ('Office of Federal Contract Compliance', WLSA),                                   # p. 323
    ('Community Services Administration', SRS),                                        # p. 353
    ('National Credit Union Administration', OTHER),                                   # p. 466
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
byname = {}
for r in range(3, last + 1):
    if ws.cell(r, 1).value:
        byname.setdefault(ws.cell(r, 1).value.strip(), []).append(r)
for n in O:
    assert len(byname.get(n, [])) == 1, (n, byname.get(n))
for n, _ in NEW:
    assert n not in byname, n
O = {byname[n][0]: c for n, c in O.items()}
O.update(BYROW)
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
