"""Random spot-check list: N live rows per year, to verify by hand against the Manual page.

Usage:  python spot_check_sample.py ["data/Spreadsheet 1935-1977.xlsx"] [--n 25] [--seed 20261206] [--years 1975-1977]
Writes  data/Spot check <first>-<last>.xlsx  with one line per sampled row-year and empty columns to fill in:
  Correct? (Y/N), Printed page, Note.
The same seed always draws the same rows, so the check can be repeated and reported. Where an evidence file
(data/Evidence <year>.xlsx, 1951 on) records a page for the row, it is copied in to save looking it up.

To report an error rate: (number of N) / (rows checked) per year. The December 2026 audit used n=25, seed 20261206,
all years 1935-1977, and found 1 error in 1,050 (FCIC coded as existing in 1935-36; it was created in 1938).
"""
import glob, os, random, sys
import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '../../..'))
argv = sys.argv[1:]
opt = lambda k, d: argv[argv.index(k) + 1] if k in argv else d
pos = [a for i, a in enumerate(argv) if not a.startswith('--') and (i == 0 or not argv[i - 1].startswith('--'))]
path = pos[0] if pos else os.path.join(ROOT, 'data', 'Spreadsheet 1935-1977.xlsx')
n, seed = int(opt('--n', 25)), int(opt('--seed', 20261206))

ws = openpyxl.load_workbook(path).worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
YEARS = sorted(int(k[:4]) for k in hdr if str(k).endswith('_cabinet_agency'))
if '--years' in argv:
    a, _, b = opt('--years', '').partition('-')
    YEARS = [y for y in YEARS if int(a) <= y <= int(b or a)]
S = lambda v: str(v).strip() if v is not None else 'None'


def code(r, y):
    return [S(ws.cell(r, hdr[f'{y}_cabinet_agency'] + i).value) for i in range(5)]


def describe(v):
    if v[0] == 'Yes': return 'Cabinet department'
    if v[1] == 'Yes': return f'Child of {v[2] if v[2] != "None" else v[3]}'
    if v[4] == 'Yes': return 'Other (standalone)'
    return '?'


def is_live(v):
    return v[0] != 'Dead' and v != ['No', 'No', 'None', 'None', 'No'] and not all(x in ('None', '') for x in v)


# printed pages from the evidence files, where they exist
pages = {}
for f in glob.glob(os.path.join(ROOT, 'data', 'Evidence *.xlsx')):
    es = openpyxl.load_workbook(f, read_only=True).worksheets[0]
    rows = list(es.iter_rows(values_only=True))
    head = [str(h) for h in rows[0]]
    if 'Row' not in head:
        continue
    rc = head.index('Row')
    yc = head.index('Year') if 'Year' in head else None
    pc = next((i for i, h in enumerate(head) if 'page' in h.lower()), None)
    single = None
    if yc is None:
        try: single = int(os.path.basename(f)[9:13])
        except ValueError: continue
    for row in rows[1:]:
        if pc is not None and row[rc] is not None:
            pages[(row[rc], row[yc] if yc is not None else single)] = row[pc]

random.seed(seed)
out = openpyxl.Workbook()
o = out.active
o.title = 'Spot check'
o.append(['Year', 'Row', 'Agency', 'Coded as', 'Evidence page (if recorded)', 'Correct? (Y/N)', 'Printed page', 'Note'])
for y in YEARS:
    liv = [r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value and is_live(code(r, y))]
    for r in sorted(random.sample(liv, min(n, len(liv)))):
        o.append([y, r, S(ws.cell(r, 1).value), describe(code(r, y)), pages.get((r, y)), None, None, None])
for col, w in zip('ABCDEFGH', (6, 6, 55, 45, 14, 10, 10, 40)):
    o.column_dimensions[col].width = w
dst = os.path.join(ROOT, 'data', f'Spot check {YEARS[0]}-{YEARS[-1]}.xlsx')
out.save(dst)
print(f'{o.max_row - 1} row-years written to {dst}')
