"""Parent check of 1950-1966 (user request, 2026-11-27). Run after fill1966.py, on the 1935-1966 workbook.

Every live row's coded department was compared with the running head of the page it is verified on (1959-1966),
and the organization charts were read for the departments in question (Commerce 1957-58, 1960-61, 1965-66, Defense 1961-62, 1966,
HEW 1958/1965, HHFA 1957/1965, and the 1966 department charts (Air Force and Post Office read later, finish_checks_1957_1967.py)). Parent rule order (coding-rules.md section 4):
chart (solid line) first, then creation text ("under the direction and supervision of ..."), then the section the
agency is printed in.

Corrected:
  1085 Saint Lawrence Seaway Development Corporation (coded independent since 1954)
       1954-1958  "subject to the direction and supervision of the Secretary of Defense" (Executive Order 10534;
                  1954 p. 450, 1958 p. 463) -> Department of Defense.
       1959-1966  Executive Order 10771 (June 20, 1958) gave the Secretary of Commerce "direction and supervision"
                  of the Corporation's general policies and operation (1959 p. 468, 1960 p. 477); printed in the
                  Commerce chapter from 1961 and drawn under Commerce with a solid line (1961 chart p. 626, 1965
                  p. 608, 1966 p. 619) -> Department of Commerce.
  457  Canal Zone Government (The Panama Canal until 1951; coded independent since 1950)
       1950-1966  administered by the Governor "under the supervision of the Secretary of the Army, who is the
                  representative of the President" (Executive Order 10101 of January 31, 1950; 1950 p. 397, 1957
                  p. 347, 1966 p. 404) -> Department of the Army, as the user's keyed years coded it under the War
                  Department. The Panama Canal Company stays independent: the Secretary of the Army only acts as the
                  President's "stockholder" (1957 p. 444).
  1130 Defense Atomic Support Agency (1959-1966), 1144 Defense Communications Agency (1961-1966),
  1153 Defense Intelligence Agency (1962-1966)
                  each "responsible to the Secretary of Defense through the Joint Chiefs of Staff" in every edition,
                  and drawn on the line below the Joint Chiefs of Staff (charts 1961 p. 618, 1962 p. 580, 1966
                  p. 611) -> Joint Chiefs of Staff (row 549).

Checked and unchanged: Howard University and Gallaudet College stay independent (joined to HEW by dashed lines as
"Federally Aided Corporations", 1958 chart p. 602, 1965 p. 610); the Virgin Islands Corporation stays under
Interior (Secretary of the Interior's supervision in its text); HHFA constituents are on solid lines (1957 p. 601,
1965 p. 624); FNMA stays under HUD in 1966 (the act "transferred to the Department" FNMA, p. 388, although the chart
joins it to an Assistant Secretary's box by a dashed line).

The Coding column of the evidence files is updated to match.
"""
import openpyxl

SHEET = 'data/Spreadsheet 1935-1966.xlsx'
NME, COM, ARMY, JCS = 'National Military Establishment', 'Department of Commerce', 'Department of the Army', 'Joint Chiefs of Staff'
CABINET = {NME, COM}
FIX = {
    1085: {**{y: NME for y in range(1954, 1959)}, **{y: COM for y in range(1959, 1967)}},
    457: {y: ARMY for y in range(1950, 1967)},
    1130: {y: JCS for y in range(1959, 1967)},
    1144: {y: JCS for y in range(1961, 1967)},
    1153: {y: JCS for y in range(1962, 1967)},
}


def vals(parent):
    return ['No', 'Yes', parent, 'None', 'No'] if parent in CABINET else ['No', 'Yes', 'None', parent, 'No']


wb = openpyxl.load_workbook(SHEET)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
names = {ws.cell(r, 1).value.strip(): r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value}
changed = []
for r, years in FIX.items():
    for y, parent in years.items():
        C = hdr.get(f'{y}_cabinet_agency')
        if C is None:
            continue
        cur = [ws.cell(r, C + i).value for i in range(5)]
        if cur[0] in (None, 'Dead') or cur == ['No', 'No', 'None', 'None', 'No']:
            continue                                    # not live that year
        if parent not in CABINET:                       # the parent row must be live that year
            pc = [ws.cell(names[parent], C + i).value for i in range(5)]
            assert pc[0] not in (None, 'Dead'), (parent, y)
        for i, v in enumerate(vals(parent)):
            ws.cell(r, C + i).value = v
        changed.append((r, y))
wb.save(SHEET)

label = {NME: NME, COM: COM, ARMY: ARMY, JCS: JCS}
for f in ['Evidence 1951-1956.xlsx', 'Evidence 1957-1958.xlsx'] + [f'Evidence {y}.xlsx' for y in range(1959, 1967)]:
    ev = openpyxl.load_workbook('data/' + f)
    es = ev.worksheets[0]
    head = [c.value for c in es[1]]
    rc, cc = head.index('Row'), head.index('Coding')
    yc = head.index('Year') if 'Year' in head else None
    single = None if yc is not None else int(f[9:13])
    for row in es.iter_rows(min_row=2):
        r = row[rc].value
        y = row[yc].value if yc is not None else single
        if r in FIX and y in FIX[r]:
            row[cc].value = label[FIX[r][y]]
    ev.save('data/' + f)
print(len(changed), 'row-years changed')
