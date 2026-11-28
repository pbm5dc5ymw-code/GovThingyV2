"""A renamed or merged agency gets a new row; the old row goes Dead (user rule, 2026-11-28: "If they are renamed or
merged or whatever just act as if it is dead and create a new row"). Replaces the earlier practice of keeping one row
through a rename. Run once, after fill1967.py, on the 1935-1967 workbook (earlier snapshots are not rebuilt).

1944-1967 only: the 1935-1943 columns are left alone, so a name that changed before 1944 switches rows in 1944.
Each start year is the first edition that prints the new name as a heading or run-in (found by exact heading match over
every edition 1944-1967, ambiguous years read in the text). If the new name already has a row, that row is used.
Parent cells naming a renamed agency use the name in force that year. Evidence files 1951-1967 are re-keyed.

Not renames: spelling, punctuation and label variants (St./Saint Elizabeths, Export-Import Bank, Council of National
Defense, Amphitheater, abbreviated row labels). Row 845 never held the singular "National Institute of Health" while
live (the plural is printed from 1949), so its label is corrected.
"""
import glob, re
import openpyxl

PATH = 'data/Spreadsheet 1935-1967.xlsx'
FIRST, LAST = 1944, 1967
# old row(s) -> [(new name, first year)]; an int in place of a name is an existing row
R = {
    (29,): [('Consumer and Marketing Service', 1965)],
    (34,): [('Bureau of Agricultural and Industrial Chemistry', 1944)],
    (41,): [('Bureau of Human Nutrition and Home Economics', 1944)],
    (42,): [('Bureau of Plant Industry, Soils, and Agricultural Engineering', 1944)],
    (51,): [('State Experiment Stations Division', 1956), (None, 1961),   # 1961 p. 263: a staff of ARS
            ('Cooperative State Experiment Station Service', 1962),
            ('Cooperative State Research Service', 1964)],
    (56,): [('Foreign Agricultural Service', 1953)],
    (100,): [('Bureau of Labor Standards', 1948)],
    (101, 107): [('Wage and Hour and Public Contracts Divisions', 1944)],
    (189,): [('Office of Territories', 1950)],
    (190,): [('United States Fish and Wildlife Service', 1957)],
    (195,): [('Bureau of Indian Affairs', 1948)],
    (209,): [('Board on Geographic Names', 1948)],
    (227,): [('United States Marine Corps', 1949)],
    (236,): [(260, 1948)],
    (239,): [('Internal Revenue Service', 1954)],
    (245,): [(518, 1944)],
    (264,): [('Bureau of Federal Supply', 1947), ('Federal Supply Service', 1950)],
    (266,): [('United States Secret Service', 1944)],
    (286,): [('Army Field Forces', 1948), ('Continental Army Command', 1955),
             ('United States Continental Army Command', 1957)],
    (302,): [('Farmer Cooperative Service', 1954)],
    (311,): [('Apprentice-Training Service', 1946), ('Bureau of Apprenticeship', 1948),
             ('Bureau of Apprenticeship and Training', 1957)],
    (360,): [('Office of the National Archives', 1967)],
    (361,): [('Federal Records Council', 1951)],
    (364,): [('National Capital Planning Commission', 1953)],
    (422,): [('Bureau of the Chief Post Office Inspector', 1950), ('Bureau of the Chief Postal Inspector', 1956)],
    (428,): [('Production Credit Associations', 1957)],
    (429,): [('Public Buildings Service', 1950)],
    (457,): [('Canal Zone Government', 1951)],
    (460,): [('Tax Court of the United States', 1944)],
    (485,): [('Bureau of Family Services', 1962)],
    (26, 519): [('Federal Personnel Council', 1947)],
    (523,): [('Office of Inter-American Affairs', 1945)],
    (561,): [('Vocational Rehabilitation Administration', 1963)],
    (570,): [('The National War College', 1947)],
    (626,): [('Federal Extension Service', 1954)],
    (652,): [('Community Facilities Service', 1950)],
    (714,): [('Office of the Foreign Liquidation Commissioner', 1948)],
    (803,): [('Department of Defense', 1950)],
    (806,): [('Armed Forces Policy Council', 1950)],
    (820,): [(322, 1956)],
    (843,): [("Office of Veterans' Reemployment Rights", 1964)],
    (849,): [('Gallaudet College', 1954)],
    (856,): [('Reserve Forces Policy Board', 1951)],
    (858,): [('Virgin Islands Corporation', 1950)],
    (861,): [('Office of Security and Consular Affairs', 1951)],
    (890,): [('National Advisory Council on International Monetary and Financial Policies', 1966)],
    (893,): [('Panama Canal Company', 1951)],
    (902,): [('Bureau of Near Eastern and South Asian Affairs', 1959)],
    (903,): [('Bureau of International Organization Affairs', 1955)],
    (941,): [('Bureau of Operations (Post Office)', 1958)],
    (943,): [('Bureau of Finance and Administration (Post Office)', 1964)],
    (944,): [('Bureau of Transportation and International Services (Post Office)', 1964)],
    (959,): [('Defense Minerals Exploration Administration', 1952), ('Office of Minerals Exploration', 1959)],
    (1004,): [('Public Advisory Board, Mutual Security Program', 1952),
              ('Public Advisory Board for Mutual Security', 1953), (1004, 1954)],   # plain name again in 1954
    (1011,): [('Defense Materials Service', 1957)],
    (1070,): [('Agricultural Stabilization and Conservation Service', 1962)],
    (1075,): [("President's Committee on Employment of the Handicapped", 1962)],
    (1083,): [("President's Committee on Government Contracts", 1960)],
    (1091,): [('Office of Defense Lending', 1958)],
    (1117,): [('Transportation and Communications Service', 1962)],
    (1118,): [('United States Advisory Commission on International Educational and Cultural Affairs', 1962)],
    (1127,): [('Office of Emergency Planning', 1962)],
    (1135,): [('Federal Aviation Administration', 1967)],
    (1168,): [('Office of Manpower Policy, Evaluation, and Research', 1966)],
    (1184,): [('Renewal Assistance Administration', 1967)],
}
DEAD, NOTYET = ['Dead'] * 5, ['No', 'No', 'None', 'None', 'No']

wb = openpyxl.load_workbook(PATH)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
YEARS = sorted(int(k[:4]) for k in hdr if k.endswith('_cabinet_agency'))
name = lambda r: ws.cell(r, 1).value.strip()
get = lambda r, y: [ws.cell(r, hdr[f'{y}_cabinet_agency'] + i).value for i in range(5)]
islive = lambda v: 'Yes' in [str(v[i] or '').strip() for i in (0, 1, 4)]   # some keyed cells hold 'Yes '


def put(r, y, v):
    for i, x in enumerate(v):
        ws.cell(r, hdr[f'{y}_cabinet_agency'] + i).value = x


last = max(r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value)
have = {name(r) for r in range(3, last + 1) if ws.cell(r, 1).value}
assert 'Department of Defense' not in have, 'already run'
before = {y: {} for y in YEARS}
for r in range(3, last + 1):
    if ws.cell(r, 1).value:
        for y in YEARS:
            before[y][r] = get(r, y)
ws.cell(845, 1).value = 'National Institutes of Health'

nxt, newparent, rekey, report = last + 1, {}, {}, []
for olds, segs in R.items():
    lead = olds[0]
    for k, (new, start) in enumerate(segs):
        end = segs[k + 1][1] - 1 if k + 1 < len(segs) else LAST
        if new is None:                                 # printed only as an organizational unit: no row
            for y in YEARS:
                if start <= y <= end:
                    for o in olds:
                        put(o, y, DEAD)
                        rekey[y, o] = None
            continue
        if isinstance(new, int):
            t = new
        else:
            assert new not in have, new
            t, nxt = nxt, nxt + 1
            have.add(new)
            ws.cell(t, 1).value, ws.cell(t, 2).value = new, 'Executive'
            for y in YEARS:
                put(t, y, NOTYET)
        ended = False
        for y in YEARS:
            if y < start:
                continue
            v = next((before[y][o] for o in olds if islive(before[y][o])), None) if y <= end else None
            for o in olds:
                if y <= end and o != t:
                    put(o, y, DEAD)
            if v:
                if not (isinstance(new, int) and islive(before[y][t])):
                    put(t, y, [x.strip() for x in v])
                for o in olds:
                    newparent[y, name(o)] = name(t)
                    rekey[y, o] = t
            elif not isinstance(new, int) and y > start:
                put(t, y, DEAD)
        yrs = [y for y in YEARS if islive(get(t, y)) and start <= y <= end]
        assert yrs and yrs[0] == start, (new, start, yrs[:1])
        report.append((olds, name(t), t, yrs[0], yrs[-1]))
    # old rows stay Dead after the last segment, as they were
changed = 0
for r in range(3, nxt):
    for y in YEARS:
        C = hdr[f'{y}_cabinet_agency']
        for i in (2, 3):
            v = ws.cell(r, C + i).value
            if v and (y, str(v).strip()) in newparent:
                ws.cell(r, C + i).value = newparent[y, str(v).strip()]
                changed += 1
for x in range(3, nxt):
    if ws.cell(x, 1).value:
        kind = (ws.cell(x, 2).value or '').strip()
        ws.row_dimensions[x].hidden = kind in ('Legislative', 'Judicial') or get(x, LAST)[0] == 'Dead'
wb.save(PATH)

# evidence files
def code(v):
    v = [str(x).strip() for x in v]
    return 'Cabinet' if v[0] == 'Yes' else 'Other' if v[4] == 'Yes' else (v[2] if v[2] != 'None' else v[3])

for f in sorted(glob.glob('data/Evidence 19*.xlsx')):
    ev = openpyxl.load_workbook(f)
    es = ev.worksheets[0]
    head = [c.value for c in es[1]]
    rc, nc, cc = head.index('Row'), head.index('Agency (row name)'), head.index('Coding')
    yc = head.index('Year') if 'Year' in head else None
    fy = int(re.search(r'Evidence (\d{4})', f).group(1))
    seen, drop = set(), []
    for row in es.iter_rows(min_row=2):
        if not isinstance(row[rc].value, int):
            continue
        y = row[yc].value if yc is not None else fy
        r = rekey.get((y, row[rc].value), row[rc].value)
        if r is None or (y, r) in seen:
            drop.append(row[0].row)                     # two old rows merged into one
            continue
        seen.add((y, r))
        row[rc].value, row[nc].value = r, ws.cell(r, 1).value
        row[cc].value = code(get(r, y)) if islive(get(r, y)) else row[cc].value
    for x in reversed(drop):
        es.delete_rows(x)
    ev.save(f)
for x in report:
    print(*x)
print('new rows', last + 1, '-', nxt - 1, '| parent cells renamed', changed)
