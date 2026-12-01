"""Fill the 1973 columns from the United States Government Manual 1973-74 (revised as of July 1, 1973; the only
edition). Run after add_wage_appeals_1964_1972.py. Page numbers are printed pages (PDF = printed + 19). Rules as before;
headings named for a subject as in 1972. Evidence in data/Evidence 1973.xlsx.

1973 changes that matter:
  - Executive Office: new Council on Economic Policy (p. 88), Federal Property Council (p. 89), Energy Policy Office
    (p. 90). Gone: National Aeronautics and Space Council, Office of Emergency Preparedness, Office of Science and
    Technology, Office of Intergovernmental Relations; Office of Consumer Affairs is only named in HEW (p. 222).
  - Agriculture: new Rural Development Service (p. 98) and Rural Telephone Bank (p. 99, "under the general supervision
    and direction of the Secretary of Agriculture"; the chart's line from the REA is dashed).
  - Commerce: new Domestic and International Business Administration (p. 127) over the Bureau of International Commerce
    and the new Bureaus of Resources and Trade Assistance, Competitive Assessment and Business Policy, and East-West
    Trade (p. 128). Bureau of Domestic Commerce gone.
  - Army: United States Continental Army Command gone; the new commands are military units and are not added.
  - HEW: new Education Division (p. 222) over the Office of Education and the new National Institute of Education
    (p. 224). Public Health Service: Health Services and Mental Health Administration replaced by the Health Resources
    Administration (p. 229), Health Services Administration (p. 230) and Center for Disease Control (p. 231).
    Administration on Aging (chart and officials list only) and Youth Development and Delinquency Prevention
    Administration end. The Office of Human Development is on the chart without a description.
  - HUD: new Federal Disaster Assistance Administration (heading "Federal Disaster Assistance", p. 253).
  - Interior: new Mining Enforcement and Safety Administration (p. 277) and Office of Territorial Affairs (p. 266, the
    successor of the Office of Territories). Defense Electric Power Administration not printed.
  - Justice: Bureau of Narcotics and Dangerous Drugs replaced by the Drug Enforcement Administration (p. 305); new
    United States Marshals Service (p. 304, made a bureau May 10, 1973).
  - Labor: Office of Wage and Compensation Programs split: Wage and Hour Division back (heading "Wage-Hour", p. 321),
    Office of Workmen's Compensation Programs (p. 322), Office of Federal Employees' Compensation (p. 323). New
    Benefits Review Board (run-in, p. 312).
  - State: Bureau of Economic Affairs -> Bureau of Economic and Business Affairs (p. 338).
  - Treasury: new Consolidated Federal Law Enforcement Training Center (p. 387).
  - Independent: new Consumer Product Safety Commission (p. 415), Susquehanna River Basin Commission (p. 553). The
    Commission on Civil Rights has its own section for the first time (p. 414); before it was only in the Guide.
    Subversive Activities Control Board gone.
  - Economic stabilization (pp. 422-428, chart p. 423): Pay Board, Price Commission, Rent Advisory Board and the
    Committees on the Health Services Industry and on State and Local Government Cooperation gone; new advisory
    committees, all under the Cost of Living Council (the chart's dashed lines only mark advisory committees). The
    Construction Industry Stabilization Committee is now under the Council.
  - GSA: Property Management and Disposal Service gone.
  - Guide: the New England and Ozarks commissions have their own run-ins again (pp. 597-598). The Federal Fire Council
    is printed at the National Bureau of Standards (p. 590; Executive Order 11654) -> Department of Commerce.
  - Charts read: pp. 78, 95, 126, 149, 161, 171, 185, 221, 246, 261, 288, 310, 334, 351, 373, 393, 423, 481.
  - Not added: Office of the Vice President (p. 91), U.S. Department of Agriculture Graduate School (p. 123, a nonprofit
    school), offices among Interior's "Other Departmental Offices", Savings Bonds Division.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1972.xlsx'
DST = 'data/Spreadsheet 1935-1973.xlsx'
YEAR, PREV_YEAR = 1973, 1972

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

CLC, ESA, PHS = 'Cost of Living Council', 'Employment Standards Administration', 'Public Health Service'
DIBA, EDU = 'Domestic and International Business Administration', 'Education Division'

rows(DEAD, 'National Aeronautics and Space Council', 'Office of Emergency Preparedness', 'Office of Science and Technology',
     'Office of Intergovernmental Relations', 'Office of Consumer Affairs', 'Bureau of Domestic Commerce',
     'United States Continental Army Command', 'Health Services and Mental Health Administration',
     'Administration on Aging', 'Youth Development and Delinquency Prevention Administration',
     'Defense Electric Power Administration', 'Bureau of Narcotics and Dangerous Drugs',
     'Office of Wage and Compensation Programs', 'Bureau of Economic Affairs', 'Subversive Activities Control Board',
     'Pay Board', 'Price Commission', 'Rent Advisory Board', 'Committee on the Health Services Industry',
     'Committee on State and Local Government Cooperation', 'Property Management and Disposal Service')
rows(DIBA, 'Bureau of International Commerce')
rows(EDU, 'Office of Education')
rows(CLC, 'Construction Industry Stabilization Committee')
rows(OTHER, 'New England Regional Commission', 'Ozarks Regional Commission')
rows(COM, 'Federal Fire Council')
BYROW = {107: ESA}                                               # Wage and Hour Division

NEW = [
    ('Council on Economic Policy', EOP),                                               # p. 88
    ('Federal Property Council', EOP),                                                 # p. 89
    ('Energy Policy Office', EOP),                                                     # p. 90
    ('Rural Development Service', AG),                                                 # p. 98
    ('Rural Telephone Bank', AG),                                                      # p. 99
    (DIBA, COM),                                                                       # p. 127
    ('Bureau of Resources and Trade Assistance', DIBA),                                # p. 128
    ('Bureau of Competitive Assessment and Business Policy', DIBA),                    # p. 128
    ('Bureau of East-West Trade', DIBA),                                               # p. 128
    (EDU, HEW),                                                                        # p. 222
    ('National Institute of Education', EDU),                                          # p. 224
    ('Health Resources Administration', PHS),                                          # p. 229
    ('Health Services Administration', PHS),                                           # p. 230
    ('Center for Disease Control', PHS),                                               # p. 231
    ('Federal Disaster Assistance Administration', HUD),                               # p. 253
    ('Office of Territorial Affairs', INT),                                            # p. 266
    ('Mining Enforcement and Safety Administration', INT),                             # p. 277
    ('United States Marshals Service', JUS),                                           # p. 304
    ('Drug Enforcement Administration', JUS),                                          # p. 305
    ('Benefits Review Board', LAB),                                                    # p. 312
    ("Office of Workmen's Compensation Programs", ESA),                                # p. 322
    ("Office of Federal Employees' Compensation", ESA),                                # p. 323
    ('Bureau of Economic and Business Affairs', ST),                                   # p. 338
    ('Consolidated Federal Law Enforcement Training Center', TRE),                     # p. 387
    ('Commission on Civil Rights', OTHER),                                             # p. 414
    ('Consumer Product Safety Commission', OTHER),                                     # p. 415
    ('Labor-Management Advisory Committee', CLC),                                      # p. 425
    ('Cost of Living Council Committee on Health', CLC),                               # p. 425
    ('Health Industry Advisory Committee', CLC),                                       # p. 426
    ('Cost of Living Council Committee on Food', CLC),                                 # p. 427
    ('Food Industry Advisory Committee', CLC),                                         # p. 427
    ('Susquehanna River Basin Commission', OTHER),                                     # p. 553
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
