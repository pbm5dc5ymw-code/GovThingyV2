"""Fill the 1969 columns from the United States Government Organization Manual 1969-70 (revised as of June 1, 1969;
the only edition). Run after add_dcrla_1952_1968.py. Page numbers are printed pages (PDF = printed + 9). The text layer
uses soft hyphens; strip them before searching. Rules as before. Evidence in data/Evidence 1969.xlsx.

1969 changes that matter:
  - Executive Office: new Council for Urban Affairs (p. 75) and Office of Intergovernmental Relations (p. 76); Office of
    Emergency Planning renamed Office of Emergency Preparedness (October 21, 1968, p. 69). The Economic Opportunity
    Council is not printed.
  - Justice: new Law Enforcement Assistance Administration (p. 194).
  - Post Office: new Bureau of Planning and Marketing (p. 214); Bureau of Transportation not printed.
  - Agriculture: new Export Marketing Service (p. 259); International Agricultural Development Service not printed.
  - Labor: new U.S. Training and Employment Service (p. 302) and Unemployment Insurance Service (p. 309), replacing the
    Bureau of Employment Security and the Bureau of Work-Training Programs. The Wage and Hour and Public Contracts
    Divisions move under the Wage and Labor Standards Administration (p. 315, chart p. 605). Not added: Office of
    Federal Contract Compliance (an office run-in, p. 317). Not added: Manpower Training and Employment Services Administration for the District of
    Columbia (p. 301; also listed as a District government agency, p. 409).
  - HEW: Public Health Service reorganized into the new Consumer Protection and Environmental Health Service (p. 339;
    Food and Drug Administration, new Environmental Control Administration and National Air Pollution Control
    Administration), new Health Services and Mental Health Administration (p. 342), and National Institutes of Health.
    Not added: the run-in components of HSMHA and NIH (Public Health Service units).
  - HUD: new Federal Insurance Administration (p. 362), Office of Interstate Land Sales Registration (p. 365, a statutory
    program office with its own CFR chapter), Government National Mortgage Association (p. 365), Community Resources
    Development (p. 366) and Urban Management Assistance (p. 367) Administrations. Not printed: Federal National Mortgage
    Association, Land and Facilities Development Administration, Urban Transportation Administration (its work moved to
    the new Urban Mass Transportation Administration in Transportation, p. 388).
  - State: the National Commission for UNESCO is only named in a sentence (p. 90). The Foreign Service Institute's only
    run-in is about getting its publications (p. 89) and its description is in a sentence (p. 88), so it ends.
  - Not added: United States Savings Bonds Division (p. 104; predecessor row 249 removed as an organizational unit).
  - Charts read: pp. 591, 594-608, 619. None changes a parent except Wage and Hour.
  - Guide only now, kept live as existing rows: New England (p. 548) and Ozarks (p. 549) Regional Commissions. Coastal
    Plains, Four Corners and Upper Great Lakes are Guide only, so not added.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1968.xlsx'
DST = 'data/Spreadsheet 1935-1969.xlsx'
YEAR, PREV_YEAR = 1969, 1968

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

MA, PHS, CPE = 'Manpower Administration', 'Public Health Service', 'Consumer Protection and Environmental Health Service'

rows(DEAD, 'Economic Opportunity Council', 'Office of Emergency Planning', 'Bureau of Transportation (Post Office)',
     'International Agricultural Development Service', 'Bureau of Employment Security', 'Bureau of Work-Training Programs',
     'Federal National Mortgage Association', 'Land and Facilities Development Administration',
     'Urban Transportation Administration', 'United States National Commission for UNESCO',
     'Foreign Service Institute')
rows('Wage and Labor Standards Administration', 'Wage and Hour and Public Contracts Divisions')
BYROW = {46: CPE, 478: CPE}                                      # both Food and Drug Administration rows

NEW = [
    ('Council for Urban Affairs', EOP),                                                # p. 75
    ('Office of Intergovernmental Relations', EOP),                                    # p. 76
    ('Office of Emergency Preparedness', EOP),                                         # p. 69
    ('Law Enforcement Assistance Administration', JUS),                                # p. 194
    ('Bureau of Planning and Marketing (Post Office)', PO),                            # p. 214
    ('Export Marketing Service', AG),                                                  # p. 259
    ('U.S. Training and Employment Service', MA),                                      # p. 302
    ('Unemployment Insurance Service', MA),                                            # p. 309
    (CPE, PHS),                                                                        # p. 339
    ('Environmental Control Administration', CPE),                                     # p. 340
    ('National Air Pollution Control Administration', CPE),                            # p. 342
    ('Health Services and Mental Health Administration', PHS),                         # p. 342
    ('Federal Insurance Administration', HUD),                                         # p. 362
    ('Office of Interstate Land Sales Registration', HUD),                             # p. 365
    ('Government National Mortgage Association', HUD),                                 # p. 365
    ('Community Resources Development Administration', HUD),                           # p. 366
    ('Urban Management Assistance Administration', HUD),                               # p. 367
    ('Urban Mass Transportation Administration', DOT),                                 # p. 388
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
