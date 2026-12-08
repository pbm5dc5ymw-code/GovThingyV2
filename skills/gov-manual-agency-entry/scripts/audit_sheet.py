"""Whole-sheet consistency audit: every row, every year, in one run.

Usage:  python audit_sheet.py ["data/Spreadsheet 1935-1977.xlsx"] [--out audit.txt]

check_sheet.py checks one year as you build it. This script checks all years at once and is meant to be run
before handing the sheet over, or after any script that touches earlier years. It prints a count per check and
then every finding. Nothing is changed. A finding is something to look at on the page, not automatically an error.

Checks
  invalid coding          the five cells are not one of the allowed patterns (codebook section 2)
  parent not live         a child names a parent that is not a live row with that exact name that year
  own parent              a row names itself as its parent
  hidden mismatch         a row is Dead in the last year but not hidden, or hidden but not Dead
  live-dead-live          a row goes live -> Dead/not listed -> live again (may be correct: the Guide rule and
                          agencies that drop out of the Manual for a year; read the page for each gap)
  same name disagrees     two rows with the same name are coded differently in some year (often two agencies
                          with the same name in different departments; check before changing)
  never live              an executive row that is never live in any year (expected for rows removed by the
                          organizational-units review; listed so nothing is forgotten)
"""
import collections, os, sys
import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '../../..'))
argv = sys.argv[1:]
args = [a for i, a in enumerate(argv) if not a.startswith('--') and (i == 0 or not argv[i - 1].startswith('--'))]
path = args[0] if args else os.path.join(ROOT, 'data', 'Spreadsheet 1935-1977.xlsx')
out = sys.argv[sys.argv.index('--out') + 1] if '--out' in sys.argv else None

ws = openpyxl.load_workbook(path).worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
YEARS = sorted(int(k[:4]) for k in hdr if str(k).endswith('_cabinet_agency'))
S = lambda v: str(v).strip() if v is not None else 'None'

NOTYET = ['No', 'No', 'None', 'None', 'No']
FIXED = (['Dead'] * 5, NOTYET, ['No', 'No', 'None', 'None', 'Yes'], ['Yes', 'No', 'None', 'None', 'No'])


def valid(v):
    if v in FIXED:
        return True
    return v[0] == 'No' and v[1] == 'Yes' and v[4] == 'No' and ((v[2] != 'None') != (v[3] != 'None'))


name = {r: S(ws.cell(r, 1).value) for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value}
kind = {r: S(ws.cell(r, 2).value) for r in name}
code = {(r, y): [S(ws.cell(r, hdr[f'{y}_cabinet_agency'] + i).value) for i in range(5)] for r in name for y in YEARS}
blank = lambda v: all(x in ('None', '') for x in v)
live = lambda r, y: not blank(code[(r, y)]) and code[(r, y)][0] != 'Dead' and code[(r, y)] != NOTYET
byname = collections.defaultdict(list)
for r, n in name.items():
    byname[n].append(r)

F = collections.defaultdict(list)
last = YEARS[-1]
for r in name:
    if kind[r] in ('Legislative', 'Judicial'):
        continue
    for y in YEARS:
        v = code[(r, y)]
        if blank(v):
            continue
        if not valid(v):
            F['invalid coding'].append(f'row {r} {name[r]} | {y} | {v}')
        if live(r, y) and v[1] == 'Yes':
            p = v[2] if v[2] != 'None' else v[3]
            if p == name[r]:
                F['own parent'].append(f'row {r} {name[r]} | {y}')
            elif not any(live(q, y) for q in byname.get(p, [])):
                F['parent not live'].append(f'row {r} {name[r]} | {y} | parent "{p}"')
    dead = code[(r, last)][0] == 'Dead'
    if dead != bool(ws.row_dimensions[r].hidden):
        F['hidden mismatch'].append(f'row {r} {name[r]} | Dead in {last}: {dead} | hidden: {bool(ws.row_dimensions[r].hidden)}')
    s = ''.join('L' if live(r, y) else ('D' if code[(r, y)][0] == 'Dead' else 'N') for y in YEARS)
    if 'L' in s:
        i0, i1 = s.index('L'), s.rindex('L')
        gaps = [f'{YEARS[i]} {"Dead" if s[i] == "D" else "not listed"}' for i in range(i0, i1) if s[i] != 'L']
        if gaps:
            F['live-dead-live'].append(f'row {r} {name[r]} | gap: ' + ', '.join(gaps))
    if kind[r] == 'Executive' and 'L' not in s:
        F['never live'].append(f'row {r} {name[r]}')

for n, rs in byname.items():
    if len(rs) > 1:
        ys = [y for y in YEARS if len({tuple(code[(r, y)]) for r in rs}) > 1 and any(live(r, y) for r in rs)]
        if ys:
            F['same name disagrees'].append(f'rows {rs} {n} | {ys[0]}-{ys[-1]} ({len(ys)} years)')

order = ['invalid coding', 'parent not live', 'own parent', 'hidden mismatch', 'live-dead-live', 'same name disagrees', 'never live']
lines = [f'Audit of {os.path.basename(path)}: {len(name)} rows, years {YEARS[0]}-{last} ({len(YEARS)} editions)', '']
lines += [f'{k:22} {len(F[k])}' for k in order] + ['']
for k in order:
    if F[k]:
        lines += [f'## {k} ({len(F[k])})'] + ['   ' + x for x in F[k]] + ['']
text = '\n'.join(lines)
if out:
    open(out, 'w').write(text)
    print('\n'.join(lines[:len(order) + 3]), f'\nFull list written to {out}')
else:
    print(text)
