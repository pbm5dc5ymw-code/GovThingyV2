"""Fill the 1968 columns from the United States Government Organization Manual 1968-69 (revised as of June 1, 1968;
the only edition). Run after add_missed_1965_1967.py. Page numbers are printed pages.

Rules as before (agency, set off, described; no organizational units; no new rows from the Guide; program run-ins are
not agencies; renamed or merged agencies get a new row). Evidence in data/Evidence 1968.xlsx.

1968 changes that matter:
  - Executive Office: new National Council on Marine Resources and Engineering Development (p. 70).
  - Treasury/Justice: Bureau of Narcotics merged with HEW's Bureau of Drug Abuse Control into the Bureau of Narcotics
    and Dangerous Drugs, Justice (Reorganization Plan 1 of 1968, April 8; p. 228).
  - Interior: new Alaska Power Administration (p. 267). Agriculture: new Packers and Stockyards Administration (p. 290).
  - Commerce: new Office of Foreign Direct Investments (Executive Order 11387, p. 312).
  - Labor: new Wage and Labor Standards Administration (p. 342), which takes in the Women's Bureau, Bureau of Labor
    Standards, Bureau of Employees' Compensation and Employees' Compensation Appeals Board. Bureau of Work Programs
    is now the Bureau of Work-Training Programs (p. 331). Office of Manpower Policy, Evaluation, and Research is no
    longer printed (the Office of the Associate Manpower Administrator, p. 325, is an official's office).
  - HEW: new Social and Rehabilitation Service (August 15, 1967, p. 374), replacing the Welfare Administration and the
    Vocational Rehabilitation Administration; its parts are the Administration on Aging, Children's Bureau, Assistance
    Payments Administration (was the Bureau of Family Services), Medical Services Administration and Rehabilitation
    Services Administration (pp. 377-381).
    Chart (p. 644) draws the Food and Drug Administration under the Public Health Service and lists the National
    Library of Medicine inside the National Institutes of Health; charts decide parents, so both move. (The older text,
    p. 361, still has the Library reporting to the Surgeon General; it does not place FDA.) Saint Elizabeths Hospital
    is only a paragraph of the National Institute of Mental Health text (p. 365), so it ends. Not added: National
    Institute of Mental Health and National Center for Health Statistics (Public Health Service bureaus).
  - Executive Office: the OEO council is now printed NATIONAL ADVISORY COUNCIL ON ECONOMIC OPPORTUNITY (p. 62).
  - Kept, in liquidation: Postal Savings System (own heading, p. 238).
  - Charts read: pp. 629, 632-646, 657. The Post Office chart (p. 639) still has Transportation and International
    Services, but the heading and officials list print Bureau of Transportation. The Justice chart omits BNDD.
  - Transportation: Bureau of Public Roads has a bold heading with a description again (p. 410, row 43 comes back under
    the Federal Highway Administration); new National Highway Safety Bureau (p. 411). Not added: Bureau of Motor
    Carrier Safety and Bureau of Railroad Safety (internal bureaus, as in 1967).
  - Post Office: Bureau of Transportation is the printed name again (p. 235, row 944 comes back).
  - Independent: new Administrative Conference of the United States (p. 418, Guide only before), New England (p. 506)
    and Ozarks (p. 508) Regional Commissions; Export-Import Bank of Washington renamed Export-Import Bank of the United
    States (March 13, 1968, p. 435).
  - Ended: National Capital Transportation Agency (succeeded by an interstate Authority, Guide p. 595) and National
    Park Trust Fund Board (replaced by the National Park Foundation, a new Guide-only name, p. 591).
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1967.xlsx'
DST = 'data/Spreadsheet 1935-1968.xlsx'
YEAR, PREV_YEAR = 1968, 1967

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

WLSA, SRS, FHWA = 'Wage and Labor Standards Administration', 'Social and Rehabilitation Service', 'Federal Highway Administration'
MA = 'Manpower Administration'

rows(DEAD, 'Bureau of Narcotics')                                # merged into BNDD, Justice (p. 228)
rows(DEAD, 'Bureau of Work Programs', 'Office of Manpower Policy, Evaluation, and Research')
rows(WLSA, "Women's Bureau", 'Bureau of Labor Standards', "Bureau of Employees' Compensation",
     "Employees' Compensation Appeals Board")                    # p. 342
rows(DEAD, 'Welfare Administration', 'Vocational Rehabilitation Administration', 'Bureau of Family Services')
rows(SRS, 'Administration on Aging', "Children's Bureau")        # pp. 377, 379
rows(FHWA, 'Bureau of Public Roads')                             # p. 410
rows(DEAD, 'Bureau of Transportation and International Services (Post Office)')
rows(PO, 'Bureau of Transportation (Post Office)')               # p. 235
rows(DEAD, 'Export-Import Bank of Washington. D. C.', 'National Capital Transportation Agency',
     'National Park Trust Fund Board')

rows(DEAD, 'St. Elizabeths Hospital', 'National Advisory Council (OEO)')
rows('National Institutes of Health', 'National Library of Medicine')
PHS_FDA = (46, 478)                                              # both Food and Drug Administration rows -> PHS

NEW = [
    ('National Advisory Council on Economic Opportunity', 'Office of Economic Opportunity'),  # p. 62
    ('National Council on Marine Resources and Engineering Development', EOP),         # p. 70
    ('Bureau of Narcotics and Dangerous Drugs', JUS),                                  # p. 228
    ('Alaska Power Administration', INT),                                              # p. 267
    ('Packers and Stockyards Administration', AG),                                     # p. 290
    ('Office of Foreign Direct Investments', COM),                                     # p. 312
    ('Bureau of Work-Training Programs', MA),                                          # p. 331
    (WLSA, LAB),                                                                       # p. 342
    (SRS, HEW),                                                                        # p. 374
    ('Assistance Payments Administration', SRS),                                       # p. 378
    ('Medical Services Administration', SRS),                                          # p. 380
    ('Rehabilitation Services Administration', SRS),                                   # p. 381
    ('National Highway Safety Bureau', FHWA),                                          # p. 411
    ('Administrative Conference of the United States', OTHER),                         # p. 418
    ('Export-Import Bank of the United States', OTHER),                                # p. 435
    ('New England Regional Commission', OTHER),                                        # p. 506
    ('Ozarks Regional Commission', OTHER),                                             # p. 508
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
O.update({r: 'Public Health Service' for r in PHS_FDA})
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
