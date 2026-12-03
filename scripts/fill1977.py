"""Fill the 1977 columns from the United States Government Manual 1977-78 (the only edition). Run after fill1976.py. Page
numbers are printed pages (PDF = printed + 9). Rules as before. Evidence in data/Evidence 1977.xlsx.

1977 changes that matter:
  - Agriculture: new Food Safety and Quality Service (p. 122) and Federal Grain Inspection Service (p. 118, established
    November 20, 1976; found on the chart p. 110).
  - Defense: new Defense Audit Service (p. 219); Defense Supply Agency -> Defense Logistics Agency (p. 227); Defense
    Systems Management School -> Defense Systems Management College (p. 239).
  - HEW: the Social and Rehabilitation Service was abolished. New Health Care Financing Administration (p. 269), which
    took over the Medical Services Administration; new Office of Child Support Enforcement (own heading, p. 272); new
    Public Services Administration (run-in under the Office of Human Development, p. 255). The Assistance Payments
    Administration is only a Commissioner in the SSA officials list (p. 249) and HEW's Community Services
    Administration is not printed, so both end.
  - HUD: Government National Mortgage Association has its own heading and description again (p. 293; row 1309). In
    1972-1976 it only heads a field-office list.
  - Independent: new Pennsylvania Avenue Development Corporation (p. 604).
  - Interior: Defense Electric Power Administration not printed.
  - American Revolution Bicentennial Administration gone (the Bicentennial is over).
  - Guide (pp. 670-674), still a bare list: the Regional Action Planning Commissions (New England, Ozarks), National
    Forest Reservation Commission, Foreign-Trade Zones Board and Board on Geographic Names are no longer listed (the last
    two only named in sentences, pp. 147, 305), so they end.
  - Charts read: pp. 90, 110, 144, 170, 182, 207, 286, 303, 332, 361, 388, 389, 409.
  - Not added: Office of Minerals Policy and Research Analysis and Interior's other departmental offices; Office of
    Revenue Sharing; Associate Attorney General's office; Watergate Special Prosecution Force.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1976.xlsx'
DST = 'data/Spreadsheet 1935-1977.xlsx'
YEAR, PREV_YEAR = 1977, 1976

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

OHD = 'Office of Human Development'

rows(DEAD, 'Defense Supply Agency', 'Defense Systems Management School', 'Social and Rehabilitation Service',
     'Assistance Payments Administration', 'Medical Services Administration', 'Community Services Administration',
     'Defense Electric Power Administration', 'American Revolution Bicentennial Administration',
     'National Forest Reservation Commission', 'New England Regional Commission', 'Ozarks Regional Commission',
     'Foreign Trade Zones Board', 'Board on Geographic Names')
rows(HUD, 'Government National Mortgage Association')
BYROW = {}

NEW = [
    ('Food Safety and Quality Service', AG),                                           # p. 122
    ('Defense Audit Service', DOD),                                                    # p. 219
    ('Defense Logistics Agency', DOD),                                                 # p. 227
    ('Defense Systems Management College', DOD),                                       # p. 239
    ('Public Services Administration', OHD),                                           # p. 255
    ('Health Care Financing Administration', HEW),                                     # p. 269
    ('Office of Child Support Enforcement', HEW),                                      # p. 272
    ('Pennsylvania Avenue Development Corporation', OTHER),                            # p. 604
    ('Federal Grain Inspection Service', AG),                                          # p. 118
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
