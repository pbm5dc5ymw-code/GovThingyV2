"""Fill the 1976 columns from the United States Government Manual 1976-77 (the only edition). Run after fill1975.py. Page
numbers are printed pages (PDF = printed + 15). Rules as before. Evidence in data/Evidence 1976.xlsx.

1976 changes that matter:
  - Executive Office: Special Action Office for Drug Abuse Prevention -> Office of Drug Abuse Policy (p. 98); new Office
    of Science and Technology Policy (p. 98). Presidential Clemency Board gone.
  - Commerce: Social and Economic Statistics Administration split into the Bureau of the Census (existing row 61,
    p. 148) and the new Bureau of Economic Analysis (p. 150).
  - Defense: new National Defense University (p. 228), "a new Joint Chiefs of Staff organization"; The National War
    College and the Industrial College of the Armed Forces are its components and keep their headings (p. 229).
  - HEW: Office of Human Development now has its own heading and description (p. 245). Its run-ins Administration on
    Aging (existing row 1193) and Rehabilitation Services Administration (row 1288, p. 247) come back under it. Its
    other run-ins are offices (Child Development, Youth Development, Native American Programs, ...) and are not added,
    nor SRS's Office of Child Support Enforcement (p. 261).
  - Labor: Manpower Administration -> Employment and Training Administration (p. 356), with the U.S. Employment
    Service, Unemployment Insurance Service, Bureau of Apprenticeship and Training and Job Corps.
  - Justice: Board of Parole -> United States Parole Commission (heading "Parole Commission", p. 346; chart p. 324).
  - Transportation: new Materials Transportation Bureau (p. 414).
  - Treasury: Consolidated Federal Law Enforcement Training Center -> Federal Law Enforcement Training Center (p. 438).
  - Independent: new Board for International Broadcasting (p. 460). GSA: new Federal Preparedness Agency (p. 545).
  - The Smithsonian Institution is now printed among the "Quasi-Official Agencies" (p. 666) with its own heading and
    description, so its row stays live.
  - Labor: the "International Affairs" section (p. 355) describes the Deputy Under Secretary's duties and no longer
    names the Bureau of International Labor Affairs, so that row ends.
  - Selective Service System: the National Selective Service Appeal Board is no longer printed.
  - Guide (pp. 657-662) is now a bare list of names and addresses with no descriptions. Rows listed there stay live
    under the Guide rule (2026-11-17); rows no longer listed end (Federal Fire Council, Federal Records Council,
    Interdepartmental Savings Bond Committee, the two U.S. Advisory Commissions). The Committee for Purchase is listed
    under its new name, Committee for Purchase from the Blind and Other Severely Handicapped (p. 658): renamed, new row.
    New England and Ozarks are listed as "... Regional Action Planning Commission" (p. 661), the same commissions.
  - Charts read: pp. 103, 136, 161, 174, 199, 242, 276, 293, 324, 352, 379, 380, 399.
  - Not added: Office of Revenue Sharing (a run-in of Treasury's Office of the Secretary, p. 426); Watergate Special
    Prosecution Force; Interior's departmental offices.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1975.xlsx'
DST = 'data/Spreadsheet 1935-1976.xlsx'
YEAR, PREV_YEAR = 1976, 1975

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

ETA, OHD, NDU = ('Employment and Training Administration', 'Office of Human Development',
                 'National Defense University')
GSA, JCS = 'General Services Administration', 'Joint Chiefs of Staff'

rows(DEAD, 'Special Action Office for Drug Abuse Prevention', 'Presidential Clemency Board',
     'Social and Economic Statistics Administration', 'Manpower Administration',
     'Consolidated Federal Law Enforcement Training Center', 'Bureau of International Labor Affairs', 'Board of Parole',
     'National Selective Service Appeal Board', 'Federal Fire Council', 'Federal Records Council',
     'Interdepartmental Savings Bond Committee', 'United States Advisory Commission on Information',
     'United States Advisory Commission on International Educational and Cultural Affairs',
     'Committee for Purchase of Products and Services of the Blind and Other Severely Handicapped')
rows(COM, 'Bureau of the Census')
rows(NDU, 'The National War College', 'Industrial College of the Armed Forces')
rows(OHD, 'Administration on Aging', 'Rehabilitation Services Administration')
rows(ETA, 'United States Employment Service', 'Unemployment Insurance Service', 'Bureau of Apprenticeship and Training',
     'Job Corps')
BYROW = {}

NEW = [
    ('Office of Drug Abuse Policy', EOP),                                              # p. 98
    ('Office of Science and Technology Policy', EOP),                                  # p. 98
    ('Bureau of Economic Analysis', COM),                                              # p. 150
    (NDU, JCS),                                                                        # p. 228
    (OHD, HEW),                                                                        # p. 245
    (ETA, LAB),                                                                        # p. 356
    ('United States Parole Commission', JUS),                                           # p. 346
    ('Materials Transportation Bureau', DOT),                                          # p. 414
    ('Federal Law Enforcement Training Center', TRE),                                  # p. 438
    ('Board for International Broadcasting', OTHER),                                   # p. 460
    ('Federal Preparedness Agency', GSA),                                              # p. 545
    ('Committee for Purchase from the Blind and Other Severely Handicapped', OTHER),   # p. 658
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
