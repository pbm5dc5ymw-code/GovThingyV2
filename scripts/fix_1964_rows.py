"""Correct three 1964 rows found during the 1965 verification (2026-11-27). Run after fill1964.py and before
fill1965.py.

The 1964-65 Manual no longer sets these apart by formatting; each is only named inside a sentence, so they fail the
formatting requirement (same rule as The Alaska Railroad in 1956). The 1964 evidence file had recorded them from the
earlier editions' wording; checked again on the 1964 page images:

  345  Franklin D. Roosevelt Library  } 1963 p. 428 still had the run-in "PRESIDENTIAL LIBRARIES (FRANKLIN D.
  1125 Harry S. Truman Library        } ROOSEVELT LIBRARY; HARRY S. TRUMAN LIBRARY; ...).—". In 1964 (p. 428) the
                                        run-in is "OFFICE OF PRESIDENTIAL LIBRARIES.—" (an organizational unit of the
                                        National Archives and Records Service) and the libraries are only listed in
                                        its sentence.
  1020 National Shipping Authority      1961-63 had the run-in "NATIONAL SHIPPING AUTHORITY.—". In 1964 (p. 302) the
                                        Maritime Administration text only says the Administrator holds "the residual
                                        powers and authorities of the Director, National Shipping Authority".

The rows are set to Dead for 1964 (and hidden), and removed from data/Evidence 1964.xlsx.
"""
import openpyxl

SHEET = 'data/Spreadsheet 1935-1964.xlsx'
EVIDENCE = 'data/Evidence 1964.xlsx'
YEAR = 1964
ROWS = (345, 1125, 1020)

wb = openpyxl.load_workbook(SHEET)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
C = hdr[f'{YEAR}_cabinet_agency']
for r in ROWS:
    for i in range(5):
        ws.cell(r, C + i).value = 'Dead'
for x in range(3, ws.max_row + 1):
    if ws.cell(x, 1).value:
        kind = (ws.cell(x, 2).value or '').strip()
        ws.row_dimensions[x].hidden = kind in ('Legislative', 'Judicial') or str(ws.cell(x, C).value).strip() == 'Dead'
wb.save(SHEET)

ev = openpyxl.load_workbook(EVIDENCE)
es = ev.worksheets[0]
for x in range(es.max_row, 1, -1):
    if es.cell(x, 1).value in ROWS:
        es.delete_rows(x)
ev.save(EVIDENCE)
print('set Dead in', YEAR, ROWS)
