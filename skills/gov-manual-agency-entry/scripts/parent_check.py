"""Parent check: compare each live row's coded department with the running head of the page it was verified on.

Usage (from a folder with the venv):  python parent_check.py YEAR "data/Spreadsheet 1935-YYYY.xlsx" "data/Evidence YYYY.xlsx"
Prints rows whose page belongs to a different department (or to the independent agencies) than the coding says.
Expect some noise from garbled running heads in older scans and from chapter-opening pages without a head; read
the real mismatches on the page image and the organization chart before changing anything (coding-rules.md s. 4).
"""
import sys, re, openpyxl, pymupdf, json
import os; R=os.path.abspath(os.path.join(os.path.dirname(__file__), '../../..')) + '/'
y=int(sys.argv[1]); sheet=sys.argv[2]; ev=sys.argv[3]
sys.path.insert(0,R+'skills/gov-manual-agency-entry/scripts')
import manual_kit as mk
a,b,p2i,T=mk.body(y)
doc=pymupdf.open(mk.pdfpath(y))
def head(pg):
    p=doc[p2i[pg]]; H=p.rect.height
    t=' '.join(s['text'] for bl in p.get_text('dict')['blocks'] for l in bl.get('lines',[]) for s in l['spans'] if l['bbox'][1]<H*.13)
    t=re.sub(r'\s+',' ',re.sub(r'[^A-Z ,.]','',t.upper())).strip()
    if 'ORGANIZATION MANUAL' in t or re.search(r'GOVERNMENT MANUA', t) or not t:
        for q in (pg+1,pg-1):
            if a<=q<=b and q!=pg:
                u=head1(q)
                if u and not re.search(r'(ORGANIZATION|GOVERNMENT) MANUA', u): return u
    return t
def head1(pg):
    p=doc[p2i[pg]]; H=p.rect.height
    t=' '.join(s['text'] for bl in p.get_text('dict')['blocks'] for l in bl.get('lines',[]) for s in l['spans'] if l['bbox'][1]<H*.13)
    return re.sub(r'\s+',' ',re.sub(r'[^A-Z ,.]','',t.upper())).strip()
ws=openpyxl.load_workbook(R+sheet).worksheets[0]
h={ws.cell(2,c).value:c for c in range(1,ws.max_column+1) if ws.cell(2,c).value}
C=h[f'{y}_cabinet_agency']
code={};byname={}
for r in range(3,ws.max_row+1):
    n=ws.cell(r,1).value
    if not n: continue
    v=[ws.cell(r,C+i).value for i in range(5)]
    code[r]=v; 
    if v[0] not in (None,'Dead'): byname.setdefault(n.strip(),r)
def dept(r,depth=0):
    v=code[r]
    if v[0]=='Yes': return ws.cell(r,1).value.strip()
    if v[4]=='Yes' or depth>6: return 'INDEPENDENT'
    if v[2] not in (None,'None'): return v[2]
    if (v[3] or '').strip()=='Executive Office of the President': return 'Executive Office of the President'
    pr=byname.get((v[3] or '').strip())
    return dept(pr,depth+1) if pr else 'INDEPENDENT'
KEY={'Department of State':'STATE','Department of the Treasury':'TREASURY','National Military Establishment':'DEFENSE|ARMY|NAVY|AIR FORCE|JOINT',
 'Department of Defense':'DEFENSE|ARMY|NAVY|AIR FORCE|JOINT','Department of Justice':'JUSTICE','Post Office Department':'POST OFFICE','Department of the Interior':'INTERIOR','Department of Agriculture':'AGRICULTURE',
 'Department of Commerce':'COMMERCE','Department of Labor':'LABOR','Department of Health, Education, and Welfare':'HEALTH','Department of Housing and Urban Development':'HOUSING AND URBAN',
 'Executive Office of the President':'EXECUTIVE OFFICE|PRESIDENT'}
DEPTS='STATE|TREASURY|DEFENSE|ARMY|NAVY|AIR FORCE|JUSTICE|POST OFFICE|INTERIOR|AGRICULTURE|COMMERCE|LABOR|HEALTH|HOUSING AND URBAN|EXECUTIVE OFFICE'
e=openpyxl.load_workbook(R+ev).worksheets[0]
for row in e.iter_rows(min_row=2,values_only=True):
    r,n,_,pg,_=row
    if not pg or not (a<=pg<=b): continue
    hd=head(pg)
    if 'SELECTED BOARDS' in hd: continue
    dp=dept(r)
    if code[r][0]=='Yes' or dp=='Executive Office of the President': continue
    want=KEY.get(dp)
    ok = re.search(want,hd) if want else not re.search(r'DEPARTMENT OF ('+DEPTS+')|EXECUTIVE OFFICE',hd)
    if not ok: print(f'{r:5} {n.strip()[:45]:45} coded:{dp[:30]:30} p{pg} head:{hd[:50]}')
