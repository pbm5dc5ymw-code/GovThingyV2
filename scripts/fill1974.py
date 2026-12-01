"""Fill the 1974 columns from the United States Government Manual 1974-75 (the only edition). Run after fill1973.py. Page
numbers are printed pages (PDF = printed + 15). Rules as before; headings named for a subject as in 1972. Evidence in
data/Evidence 1974.xlsx.

1974 changes that matter:
  - Executive Office: new Council on Wage and Price Stability (p. 93). Energy Policy Office gone.
  - The Cost of Living Council and its committees are gone.
  - Agriculture: Export Marketing Service gone (its work is in the Foreign Agricultural Service, p. 113). The Rural
    Telephone Bank is now a run-in (p. 102); the chart line from the REA is still dashed, so it stays under Agriculture.
  - Commerce: Bureau of Competitive Assessment and Business Policy replaced by the Bureau of Domestic Commerce (row
    1329, p. 132). Office of Foreign Direct Investments gone. Not added: International Economic Policy and Research, a
    staff (p. 130); Office of Product Standards, a constituent operating unit (p. 143).
  - Defense: new Central Security Service, headed together with the National Security Agency (p. 212); new Defense
    Systems Management School (p. 215), under a council chaired by the Director of Defense Research and Engineering.
  - HEW: new Alcohol, Drug Abuse, and Mental Health Administration (p. 231), in the Public Health Service.
  - Interior: the Bureau of Sport Fisheries and Wildlife was succeeded by the Fish and Wildlife Service, July 1, 1974
    (p. 277).
  - Justice: Community Relations Service and U.S. Marshals Service are run-ins (p. 301).
  - Labor: Offices of Workmen's Compensation Programs and of Federal Employees' Compensation joined in the Office of
    Workers' Compensation Programs (p. 335).
  - Treasury: Bureau of Customs -> U.S. Customs Service (p. 392). Bureau of Accounts and Office of the Treasurer ->
    Bureau of Government Financial Operations (p. 394). The Treasurer's office has no section.
  - Independent: new American Revolution Bicentennial Administration (p. 417) and Federal Energy Administration (p. 462).
    Delaware and Susquehanna River Basin Commissions are now in the Guide (pp. 608, 617), so they stay.
  - District of Columbia Redevelopment Land Agency and National Capital Housing Authority were transferred to the D.C.
    Government on July 1, 1974 (p. 439) and left the Guide, so both end.
  - Charts read: pp. 80, 97, 128, 151, 163, 173, 188, 226, 254, 270, 299, 322, 347, 348, 365, 388, 409, 498.
  - Not added: Watergate Special Prosecution Force (p. 304, its text describes the Special Prosecutor); Community
    Development Corporation and New Communities Administration (under the program heading "New Communities", p. 256);
    Offices for Civil Rights and of Consumer Affairs (HEW Secretary's offices, p. 227); service academies; Savings Bonds
    Division; Department of Agriculture Graduate School; Office of the Vice President.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1973.xlsx'
DST = 'data/Spreadsheet 1935-1974.xlsx'
YEAR, PREV_YEAR = 1974, 1973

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

DIBA, ESA, PHS, FIS = ('Domestic and International Business Administration', 'Employment Standards Administration',
                       'Public Health Service', 'Fiscal Service')

rows(DEAD, 'Energy Policy Office', 'Cost of Living Council', 'Committee on Interest and Dividends',
     'Construction Industry Stabilization Committee', 'Labor-Management Advisory Committee',
     'Cost of Living Council Committee on Health', 'Health Industry Advisory Committee',
     'Cost of Living Council Committee on Food', 'Food Industry Advisory Committee', 'Export Marketing Service',
     'Bureau of Competitive Assessment and Business Policy', 'Office of Foreign Direct Investments',
     'Bureau of Sport Fisheries and Wildlife', "Office of Workmen's Compensation Programs",
     "Office of Federal Employees' Compensation", 'Bureau of Customs', 'Office of the Treasurer of the United States',
     'District of Columbia Redevelopment Land Agency', 'National Capital Housing Authority')
rows(DIBA, 'Bureau of Domestic Commerce')
BYROW = {235: DEAD}                                              # Bureau of Accounts (Treasury)

NEW = [
    ('Council on Wage and Price Stability', EOP),                                      # p. 93
    ('Central Security Service', DOD),                                                 # p. 212
    ('Defense Systems Management School', DOD),                                        # p. 215
    ('Alcohol, Drug Abuse, and Mental Health Administration', PHS),                    # p. 231
    ("Office of Workers' Compensation Programs", ESA),                                 # p. 335
    ('U.S. Customs Service', TRE),                                                     # p. 392
    ('Bureau of Government Financial Operations', FIS),                                # p. 394
    ('American Revolution Bicentennial Administration', OTHER),                        # p. 417
    ('Federal Energy Administration', OTHER),                                          # p. 462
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
