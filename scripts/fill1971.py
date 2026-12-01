"""Fill the 1971 columns from the United States Government Organization Manual 1971-72 (revised as of July 1, 1971; the
only edition). Run after fill1970.py. Page numbers are printed pages (PDF = printed + 11). Rules as before. Evidence in
data/Evidence 1971.xlsx.

1971 changes that matter:
  - Post Office Department and its bureaus replaced on July 1, 1971 by the independent United States Postal Service
    (p. 524); new Postal Rate Commission (p. 483).
  - Executive Office: new Council on International Economic Policy (p. 77), Office of Consumer Affairs (p. 78), Special
    Action Office for Drug Abuse Prevention (p. 79). National Council on Marine Resources not printed.
  - Independent: new ACTION (p. 385), Environmental Protection Agency (p. 405), Inter-American Social Development
    Institute (p. 460), Occupational Safety and Health Review Commission (p. 480), Overseas Private Investment
    Corporation (p. 482). The Peace Corps is to go to ACTION, but is still printed in full under State (p. 96; ACTION
    footnote p. 385: not yet officially transferred), so it stays under State.
  - Interior: Bureau of Commercial Fisheries and Federal Water Quality Administration gone (to NOAA and EPA).
    Office of Territories ended July 1, 1971 (responsibilities reassigned to a Deputy Assistant Secretary, p. 214).
  - Defense: Armed Forces Policy Council is only in the officials list (p. 119), without a description, so it ends.
  - Commerce: Environmental Science Services Administration replaced by the National Oceanic and Atmospheric
    Administration (p. 284); new National Technical Information Service (p. 286) and Office of Telecommunications
    (p. 287), primary operating units on the chart (p. 623); Business and Defense Services Administration by the Bureau of Domestic Commerce (p. 276).
    Not added: "Constituent Operating Units" (Office of Import Programs, Office of Textiles, ...).
  - Labor: Wage and Labor Standards Administration replaced by the Employment Standards Administration (p. 311) with the
    Wage and Hour Division (existing row 107), Bureau of Employees' Compensation, Office of Federal Contract Compliance
    and Women's Bureau; new Occupational Safety and Health Administration (p. 314) replaces the Bureau of Labor Standards.
  - HEW: new Youth Development and Delinquency Prevention Administration (p. 345). National
    Library of Medicine is only a plain paragraph of the NIH text (p. 337), so it ends. Environmental Health Service is
    on the chart (p. 625) but still has no description. FHA, GNMA and Interstate Land Sales are run-ins (pp. 353-354).
  - Transportation: National Highway Safety Bureau renamed National Highway Traffic Safety Administration (p. 379);
    Bureau of Public Roads not printed.
  - Defense Atomic Support Agency is still printed under that name (footnote p. 181: renamed July 1, 1971).
  - Charts read: pp. 611, 614-627, 639, 653. HUD chart has a New Communities Development Corporation with no text.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1970.xlsx'
DST = 'data/Spreadsheet 1935-1971.xlsx'
YEAR, PREV_YEAR = 1971, 1970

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

ESA, SRS = 'Employment Standards Administration', 'Social and Rehabilitation Service'

rows(DEAD, 'Post Office Department', 'Bureau of Facilities (Post Office)', 'Bureau of Personnel (Post Office)',
     'Bureau of Research and Engineering (Post Office)', 'Bureau of the Chief Postal Inspector',
     'Bureau of Operations (Post Office)', 'Bureau of Finance and Administration (Post Office)',
     'Bureau of Planning and Marketing (Post Office)', 'Postal Savings System',
     'National Council on Marine Resources and Engineering Development', 'Bureau of Commercial Fisheries',
     'Federal Water Quality Administration', 'Environmental Science Services Administration',
     'Business and Defense Services Administration', 'Wage and Labor Standards Administration',
     'Wage and Hour and Public Contracts Divisions', 'Bureau of Labor Standards', 'National Highway Safety Bureau',
     'Bureau of Public Roads', 'Office of Territories', 'Armed Forces Policy Council', 'National Library of Medicine')
rows(ESA, "Women's Bureau", "Bureau of Employees' Compensation", 'Office of Federal Contract Compliance')
BYROW = {107: ESA}                                               # Wage and Hour Division (existing row)

NEW = [
    ('Council on International Economic Policy', EOP),                                 # p. 77
    ('Office of Consumer Affairs', EOP),                                               # p. 78
    ('Special Action Office for Drug Abuse Prevention', EOP),                          # p. 79
    ('Bureau of Domestic Commerce', COM),                                              # p. 276
    ('National Oceanic and Atmospheric Administration', COM),                          # p. 284
    (ESA, LAB),                                                                        # p. 311
    ('Occupational Safety and Health Administration', LAB),                            # p. 314
    ('Youth Development and Delinquency Prevention Administration', SRS),              # p. 345
    ('National Highway Traffic Safety Administration', DOT),                           # p. 379
    ('ACTION', OTHER),                                                                 # p. 385
    ('Environmental Protection Agency', OTHER),                                        # p. 405
    ('Inter-American Social Development Institute', OTHER),                            # p. 460
    ('Occupational Safety and Health Review Commission', OTHER),                       # p. 480
    ('Overseas Private Investment Corporation', OTHER),                                # p. 482
    ('Postal Rate Commission', OTHER),                                                 # p. 483
    ('National Technical Information Service', COM),                                   # p. 286
    ('Office of Telecommunications', COM),                                             # p. 287
    ('United States Postal Service', OTHER),                                           # p. 524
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
