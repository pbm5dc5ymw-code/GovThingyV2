"""Fill the 1972 columns from the United States Government Manual 1972-73 (revised as of July 1, 1972; the only
edition). Run after add_ista_1970_1971.py. Page numbers are printed pages (PDF = printed + 9). Rules as before. Evidence
in data/Evidence 1972.xlsx.

Headings named for a subject. The Labor, State and HUD chapters drop "Bureau of", "Office of" or "Administration" from
many headings ("Labor Statistics", "SECURITY AND CONSULAR AFFAIRS.-", "Federal Insurance", "Wage Earning Women"). A row
stays live when the section under such a heading is about that agency and calls it by its full name. It ends when it is
only mentioned under a heading for something else (Government National Mortgage Association inside "MORTGAGE CREDIT",
p. 240; veterans' reemployment rights under the Labor-Management Services Administration, p. 306).

1972 changes that matter:
  - Economic Stabilization Agencies (pp. 395-403, chart p. 580): Cost of Living Council, under it the Committee on
    Interest and Dividends, Pay Board, Price Commission, Rent Advisory Board, Committee on the Health Services Industry
    and Committee on State and Local Government Cooperation; under the Pay Board the Construction Industry Stabilization
    Committee. The Internal Revenue Service's stabilization office (p. 402) is a unit and is not added.
  - Agriculture: Consumer and Marketing Service -> Agricultural Marketing Service (row 29, p. 103) and the new Animal and
    Plant Health Inspection Service (p. 106). Foreign Economic Development Service not printed.
  - Commerce: Social and Economic Statistics Administration (p. 137) joins the Census and Business Economics, which
    have no heading of their own.
  - Defense: Advanced Research Projects Agency -> Defense Advanced Research Projects Agency (p. 190); Defense Atomic
    Support Agency -> Defense Nuclear Agency (p. 195); new Defense Civil Preparedness Agency (p. 190), Defense
    Investigative Service (p. 194), Defense Mapping Agency (p. 195), Defense Security Assistance Agency (p. 197). The
    Nuclear and Mapping Agencies are under the Joint Chiefs of Staff (p. 151).
  - Labor: U.S. Training and Employment Service -> United States Employment Service (row 105, p. 302). Wage and Hour
    Division and Bureau of Employees' Compensation -> Office of Wage and Compensation Programs (p. 308). Not added:
    program headings of the Manpower Administration ("National Projects", "Employment Development Programs", "Public
    Employment Program").
  - HUD: FHA and GNMA have no heading. Interior: Oil Import Administration and Oil Import Appeals Board gone.
  - HEW: National Library of Medicine is a run-in again (p. 220).
  - Treasury: new Bureau of Alcohol, Tobacco and Firearms (p. 368).
  - Peace Corps moves from State to ACTION (run-in "THE PEACE CORPS.-", p. 373).
  - GSA: new Automated Data and Telecommunications Service (p. 453); Transportation and Communications Service not
    printed; the Office of the National Archives has no run-in (p. 459).
  - Inter-American Social Development Institute -> Inter-American Foundation (p. 462). Guide: Committee on Purchases of
    Blind-Made Products -> Committee for Purchase of Products and Services of the Blind and Other Severely Handicapped
    (p. 541). The New England and Ozarks commissions lost their own headings to "Regional Action Planning Commissions"
    (p. 549), which only lists the regions, so both rows end.
  - Charts read: pp. 68, 90, 123, 143, 154, 163, 177, 205, 233, 248, 274, 296, 313, 330, 351, 576, 580, 588. The Foreign
    Economic Development Service is on the Agriculture chart only.
  - Not added: Office of the Vice President (p. 89), a description of the Vice President's position.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1971.xlsx'
DST = 'data/Spreadsheet 1935-1972.xlsx'
YEAR, PREV_YEAR = 1972, 1971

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

CLC, MAN, ESA = 'Cost of Living Council', 'Manpower Administration', 'Employment Standards Administration'
GSA, JCS, NIH = 'General Services Administration', 'Joint Chiefs of Staff', 'National Institutes of Health'

rows(DEAD, 'Consumer and Marketing Service', 'Foreign Economic Development Service', 'Bureau of the Census',
     'Office of Business Economics', 'Advanced Research Projects Agency', 'Defense Atomic Support Agency',
     'Federal Housing Administration', 'Government National Mortgage Association', 'Oil Import Administration',
     'Oil Import Appeals Board', "Bureau of Employees' Compensation", "Office of Veterans' Reemployment Rights",
     'U.S. Training and Employment Service', 'Transportation and Communications Service',
     'Office of the National Archives', 'Inter-American Social Development Institute',
     'Committee on Purchases of Blind-Made Products', 'New England Regional Commission', 'Ozarks Regional Commission')
rows('ACTION', 'Peace Corps')
rows(AG, 'Agricultural Marketing Service')
rows(NIH, 'National Library of Medicine')
BYROW = {107: DEAD, 105: MAN}          # Wage and Hour Division; United States Employment Service (existing row)

NEW = [
    ('Animal and Plant Health Inspection Service', AG),                                # p. 106
    ('Social and Economic Statistics Administration', COM),                            # p. 137
    ('Defense Advanced Research Projects Agency', DOD),                                # p. 190
    ('Defense Civil Preparedness Agency', DOD),                                        # p. 190
    ('Defense Investigative Service', DOD),                                            # p. 194
    ('Defense Mapping Agency', JCS),                                                   # p. 195
    ('Defense Nuclear Agency', JCS),                                                   # p. 195
    ('Defense Security Assistance Agency', DOD),                                       # p. 197
    ('Office of Wage and Compensation Programs', ESA),                                 # p. 308
    ('Bureau of Alcohol, Tobacco and Firearms', TRE),                                  # p. 368
    (CLC, OTHER),                                                                      # p. 395
    ('Committee on Interest and Dividends', CLC),                                      # p. 396
    ('Pay Board', CLC),                                                                # p. 397
    ('Construction Industry Stabilization Committee', 'Pay Board'),                    # p. 398
    ('Price Commission', CLC),                                                         # p. 399
    ('Rent Advisory Board', CLC),                                                      # p. 400
    ('Committee on the Health Services Industry', CLC),                                # p. 401
    ('Committee on State and Local Government Cooperation', CLC),                      # p. 402
    ('Automated Data and Telecommunications Service', GSA),                            # p. 453
    ('Inter-American Foundation', OTHER),                                              # p. 462
    ('Committee for Purchase of Products and Services of the Blind and Other Severely Handicapped', OTHER),  # p. 541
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
