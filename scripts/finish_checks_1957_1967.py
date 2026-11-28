"""Finish the page-image checks skipped in 1965-1967 (user request, 2026-11-28). Run after
renames_new_rows_1944_1967.py.

Opened: every 1965-67 page cited in the evidence files but never viewed as an image, the true heading page where the
cited page was only a personnel list, the 1957-62 pages of the two agencies missing from the evidence, and the charts
not read before (1966 pp. 614, 616; 1967 pp. 619, 625-628). All headings and parents hold, except:
  - Bureau of Intelligence and Research (1163): bold heading with a description already in 1958 (p. 83), so it is
    live from 1958 under State. 1957 (p. 82) has only the position heading "Special Assistant for Intelligence".
Evidence: page corrections below; National Library of Medicine 1957-61 and Intelligence and Research 1958-62 added.
"""
import openpyxl

S = 'data/Spreadsheet 1935-1967.xlsx'
wb = openpyxl.load_workbook(S)
ws = wb.worksheets[0]
hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(2, c).value}
row = {str(ws.cell(r, 1).value).strip(): r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value}
INR, NLM = row['Bureau of Intelligence and Research'], row['National Library of Medicine']
for i, v in enumerate(['No', 'Yes', 'Department of State', 'None', 'No']):
    ws.cell(INR, hdr['1958_cabinet_agency'] + i).value = v
wb.save(S)

NAC = 'National Advisory Council on International Monetary and Financial Policies'
PAGES = {1965: {'Bureau of Operations (Post Office)': 230},
         1966: {'Internal Revenue Service': 117, 'United States Information Agency': 524, 'Veterans Administration': 533, NAC: 563},
         1967: {NAC: 579, 'Veterans Administration': 549, 'Smithsonian Institution': 517}}
ADD = {1957: {NLM: 324}, 1958: {NLM: 334, INR: 83}, 1959: {NLM: 339, INR: 85}, 1960: {NLM: 346, INR: 86},
       1961: {NLM: 350, INR: 86}, 1962: {INR: 75}}
for y in range(1957, 1968):
    f = 'data/Evidence 1957-1958.xlsx' if y < 1959 else f'data/Evidence {y}.xlsx'
    ev = openpyxl.load_workbook(f)
    es = ev.worksheets[0]
    head = [c.value for c in es[1]]
    nc, pc = head.index('Agency (row name)'), head.index('Printed page')
    for name, pg in PAGES.get(y, {}).items():
        hit = [r for r in es.iter_rows(min_row=2) if str(r[nc].value).strip() == name]
        assert len(hit) == 1, (y, name, len(hit))
        hit[0][pc].value = pg
    for r, pg in ADD.get(y, {}).items():
        v = [ws.cell(r, hdr[f'{y}_cabinet_agency'] + i).value for i in range(5)]
        d = {'Year': y, 'Row': r, 'Agency (row name)': ws.cell(r, 1).value, 'Coding': v[2] if v[2] != 'None' else v[3],
             'Printed page': pg, 'Evidence': 'Bold/centered heading + description', 'Checked on page image': 'Yes'}
        assert v[1] == 'Yes', (y, r, v)
        es.append([d[h] for h in head])
    ev.save(f)
print('done', INR, NLM)
