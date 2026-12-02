"""Fill the 1975 columns from the United States Government Manual 1975-76 (the only edition). Run after
add_endowments_1972_1974.py. Page numbers are printed pages (PDF = printed + 15; printed pp. 492-644 are + 17). Rules as
before. Evidence in data/Evidence 1975.xlsx.

1975 changes that matter:
  - Executive Office: new Presidential Clemency Board (p. 93) and Energy Resources Council (p. 94). Council on Economic
    Policy gone. The Office of Economic Opportunity was replaced by the independent Community Services Administration
    (p. 440; named "(independent)" here because HEW's Community Services Administration is another row).
  - Commerce: Patent Office -> Patent and Trademark Office (p. 142); new National Fire Prevention and Control
    Administration (p. 145).
  - Defense: new Uniformed Services University of the Health Sciences (p. 216).
  - State: Bureau of International Scientific and Technological Affairs -> Bureau of Oceans and International
    Environmental and Scientific Affairs (run-in "OCEANS AND INTERNATIONAL ENVIRONMENTAL AND SCIENTIFIC AFFAIRS", p. 360).
  - Independent: Atomic Energy Commission split into the Energy Research and Development Administration (p. 445) and the
    Nuclear Regulatory Commission (p. 550); Office of Coal Research went to ERDA. New Commodity Futures Trading
    Commission (p. 439), which took over from the Commodity Exchange Authority and Commission; Federal Election
    Commission (p. 472); Pension Benefit Guaranty Corporation (p. 558). United States Tariff Commission -> United States
    International Trade Commission (p. 612).
  - Guide: National Historical Publications Commission -> National Historical Publications and Records Commission
    (p. 643). The scan lacks printed pp. 640-641; the index places the Interdepartmental Savings Bonds Committee (p. 640)
    and the Migratory Bird Conservation Commission (p. 641) there, so both rows stay live without an image check.
  - The scan's printed pages 642-647 are PDF pages 657-662 (offset + 15 again).
  - Interior: Defense Electric Power Administration has its own heading again (p. 281; on the chart p. 275); new Ocean
    Mining Administration (p. 281, a bureau box on the chart).
  - HEW: Rehabilitation Services Administration moved to the Office of Human Development and is only on the chart and
    in the officials list (p. 221), like the Administration on Aging in 1973, so it ends.
  - Charts read: pp. 80, 99, 130, 154, 166, 230, 258, 275, 305, 329, 355, 373.
  - Not added: Watergate Special Prosecution Force (p. 310), as in 1974.
"""
import openpyxl, shutil

SRC = 'data/Spreadsheet 1935-1974.xlsx'
DST = 'data/Spreadsheet 1935-1975.xlsx'
YEAR, PREV_YEAR = 1975, 1974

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

CSA = 'Community Services Administration (independent)'

rows(DEAD, 'Council on Economic Policy', 'Office of Economic Opportunity', 'Patent Office',
     'Bureau of International Scientific and Technological Affairs', 'Atomic Energy Commission',
     'United States Tariff Commission', 'Commodity Exchange Authority',
     'Commodity Exchange Commission', 'Office of Coal Research', 'National Historical Publications Commission',
     'Rehabilitation Services Administration')
rows(INT, 'Defense Electric Power Administration')
BYROW = {}

NEW = [
    ('Presidential Clemency Board', EOP),                                              # p. 93
    ('Energy Resources Council', EOP),                                                 # p. 94
    ('Patent and Trademark Office', COM),                                              # p. 142
    ('National Fire Prevention and Control Administration', COM),                      # p. 145
    ('Ocean Mining Administration', INT),                                              # p. 281
    ('Uniformed Services University of the Health Sciences', DOD),                     # p. 216
    ('Bureau of Oceans and International Environmental and Scientific Affairs', ST),   # p. 360
    ('Commodity Futures Trading Commission', OTHER),                                   # p. 439
    (CSA, OTHER),                                                                      # p. 440
    ('Energy Research and Development Administration', OTHER),                        # p. 445
    ('Federal Election Commission', OTHER),                                            # p. 472
    ('Nuclear Regulatory Commission', OTHER),                                          # p. 550
    ('Pension Benefit Guaranty Corporation', OTHER),                                   # p. 558
    ('United States International Trade Commission', OTHER),                           # p. 612
    ('National Historical Publications and Records Commission', 'National Archives and Records Service'),  # p. 643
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
