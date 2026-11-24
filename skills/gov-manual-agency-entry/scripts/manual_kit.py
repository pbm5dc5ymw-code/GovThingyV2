"""Working kit for one Manual year (1944+ editions). Text is cached next to this call in ./cache.

  python manual_kit.py text YEAR                      extract text (cache/gYEAR.txt), print body range + printed->PDF gaps
  python manual_kit.py heads YEAR                     layout inventory of centred headings and "NAME.--" run-ins (cache/invYEAR.json)
  python manual_kit.py diff YEAR PREVYEAR             headings in YEAR not in PREVYEAR (by page), and PREVYEAR headings now missing
  python manual_kit.py find YEAR 'regex' [a-b]        printed pages and context where regex occurs (flattened text)
  python manual_kit.py grid YEAR p1,p2,... out.png    page images, 4 across, 50 dpi, labelled with printed page
  python manual_kit.py rows YEAR SHEET [alias.json]   evidence page per live row, page grids (cache/pgYEAR/*.png + labels.txt)

PDFs are ~/Downloads/GPO-GOVMAN-<date>.pdf (EDITION below). Printed page numbers are read from running heads and
filled in where a head is missing; scans that skip or repeat pages are handled by the page map, not by an offset.
"""
import collections, json, os, re, sys

EDITION = {1944: '1944-06-01', 1945: '1945-02-01', 1946: '1946-01-01', 1947: '1947-02-01', 1948: '1948-01-01',
           1949: '1949-01-01'}
for _y in range(1950, 1977):
    EDITION[_y] = f'{_y}-01-01'
CACHE = os.path.join(os.getcwd(), 'cache')


def pdfpath(y):
    return os.path.expanduser(f'~/Downloads/GPO-GOVMAN-{EDITION[y]}.pdf')


def pages(y):
    f = os.path.join(CACHE, f'g{y}.txt')
    if not os.path.exists(f):
        import pymupdf
        os.makedirs(CACHE, exist_ok=True)
        d = pymupdf.open(pdfpath(y))
        with open(f, 'w') as o:
            for i, p in enumerate(d):
                o.write(f'=====PAGE {i + 1}\n' + p.get_text() + '\n')
    return [b.partition('\n')[2] for b in open(f).read().split('=====PAGE ')[1:]]


def pagemap(y):
    """printed page -> 0-based PDF index."""
    T = pages(y)
    det = {}
    for i, b in enumerate(T):
        L = [l.strip() for l in b.split('\n') if l.strip()]
        for l in L[:2] + L[-2:]:
            m = re.fullmatch(r'(\d{1,3})', l) or re.match(r'^(\d{1,3})\s+U\.?\s*S\.', l) or re.search(r'\s(\d{1,3})$', l)
            if m and 1 < int(m.group(1)) < 800:
                det[i] = int(m.group(1))
                break
    items = sorted(det.items())
    p2i = {}
    for k, (pi, pp) in enumerate(items):
        off = collections.Counter(q - p for q, p in items[max(0, k - 6):k + 7]).most_common(1)[0][0]
        if pi - pp == off:
            p2i.setdefault(pp, pi)
    ks = sorted(p2i)
    for p in range(ks[0], ks[-1]):
        if p not in p2i:
            lo = max(q for q in p2i if q < p)
            p2i[p] = p2i[lo] + (p - lo)
    return p2i, T


def body(y):
    """(first printed page of the Executive Branch, last page before Quasi-Official Agencies, p2i, T)."""
    p2i, T = pagemap(y)
    start = end = None
    for pp in sorted(p2i):
        t = T[p2i[pp]][:400]
        if start is None and 40 < pp < 80 and re.search(r'EXECUTIVE OFFICE OF THE PRESIDENT|THE PRESIDENT OF THE UNITED STATES', t):
            start = pp
        if end is None and pp > 300 and re.search(r'^\s*QUASI-OFFICIAL AGENCIES\s*$', T[p2i[pp]], re.M):
            end = pp - 1
    return start or 55, end or max(p2i), p2i, T


def flat(s):
    return re.sub(r'\s+', ' ', re.sub(r'-\n', '', s))


def cmd_text(y):
    a, b, p2i, T = body(y)
    gaps = [(p, p2i[p] - p) for p in range(a, b + 1)]
    changes = [g for k, g in enumerate(gaps) if k == 0 or g[1] != gaps[k - 1][1]]
    print(f'{y}: body printed pp. {a}-{b}; PDF index - printed page changes at {changes}')


def cmd_heads(y):
    import pymupdf
    a, b, p2i, T = body(y)
    d = pymupdf.open(pdfpath(y))
    res = []
    for pg in range(a, b + 1):
        p = d[p2i[pg]]
        W, H = p.rect.width, p.rect.height
        L = []
        for bl in p.get_text('dict')['blocks']:
            for l in bl.get('lines', []):
                t = re.sub(r'\s+', ' ', ''.join(s['text'] for s in l['spans'])).strip()
                if t:
                    x0, y0, x1, y1 = l['bbox']
                    L.append(dict(t=t, x0=x0, x1=x1, y0=y0, y1=y1))
        L = [l for l in L if H * .06 < l['y0'] < H * .95]
        mid = W / 2
        for l in L:
            c = (l['x0'] + l['x1']) / 2
            if abs(c - mid) < 12 and l['x0'] < mid - 15 and l['x1'] > mid + 15 and len(l['t']) < 60 and not re.search(r'\d{2}|[,.;:]$', l['t']):
                below = sorted([q for q in L if l['y1'] - 1 < q['y0'] < l['y1'] + 60 and q is not l], key=lambda q: (q['y0'], q['x0']))
                res.append(dict(printed=pg, kind='S', name=l['t'], after=' '.join(q['t'] for q in below[:4])[:160]))
        for side in (0, 1):
            C = sorted([l for l in L if (l['x0'] < mid - 20) == (side == 0)], key=lambda l: l['y0'])
            long_ = [l for l in C if len(l['t']) > 28]
            if len(long_) < 5:
                continue
            lft = sorted(l['x0'] for l in long_)[len(long_) // 10]
            rgt = sorted(l['x1'] for l in long_)[-len(long_) // 10 - 1]
            cw, cc = rgt - lft, (lft + rgt) / 2
            i = 0
            while i < len(C):
                l = C[i]
                c = (l['x0'] + l['x1']) / 2
                if abs(c - cc) < cw * .07 and l['x0'] > lft + 8 and l['x1'] < rgt - 8 and not re.search(r'(\d{3,}|[,;:]$|-$)', l['t']) and sum(ch.isalpha() for ch in l['t']) >= 4:
                    nm, j = l['t'], i + 1
                    while j < len(C) and C[j]['y0'] - C[j - 1]['y1'] < 4 and abs((C[j]['x0'] + C[j]['x1']) / 2 - cc) < cw * .07 and C[j]['x0'] > lft + 8 and C[j]['x1'] < rgt - 8:
                        nm += ' ' + C[j]['t']
                        j += 1
                    res.append(dict(printed=pg, kind='H', name=nm, after=' '.join(x['t'] for x in C[j:j + 3])[:160]))
                    i = j
                    continue
                m = re.match(r"^(.{3,110}?)\s?\.?\s?[—–]\s?(.*)$", l['t'])
                if l['x0'] > lft + 4 and m:
                    res.append(dict(printed=pg, kind='R', name=m.group(1), after=(m.group(2) + ' ' + ' '.join(x['t'] for x in C[i + 1:i + 3]))[:160]))
                i += 1
    json.dump(res, open(os.path.join(CACHE, f'inv{y}.json'), 'w'))
    print(len(res), 'items')


def z(s):
    return re.sub(r'[^a-z]', '', s.lower())


UNIT = re.compile(r'(?i)office|bureau|division|board|commission|corps|service|administration|agency|authority|council|committee|corporation|institute|center|college|survey|library|fund|system|company|foundation')
BAD = re.compile(r'GOVERNMENT ORG|CREATION|PURPOSE|OFFICIALS|MEMBERS|FIELD|DISTRICT|REGION|Bldg|Building|^\W*\d|ACTIVITIES|FUNCTIONS|^(Director|Chief|Assistant|Deputy|Commissioner|Administrator|Chairman|Executive|Secretary)')


def cmd_diff(y, y0):
    def names(yy):
        out = {}
        for x in json.load(open(os.path.join(CACHE, f'inv{yy}.json'))):
            if 6 < len(x['name']) < 90 and UNIT.search(x['name']) and not BAD.search(x['name']):
                out.setdefault(z(x['name']), (x['printed'], x['kind'], x['name'][:70], x['after'][:60]))
        return out
    a, b = names(y), names(y0)
    print(f'-- in {y}, not in {y0}')
    for k, v in sorted(a.items(), key=lambda t: t[1][0]):
        if k not in b:
            print(f'  p{v[0]} {v[1]} {v[2]} | {v[3]}')
    print(f'-- in {y0}, not in {y}')
    for k, v in sorted(b.items(), key=lambda t: t[1][0]):
        if k not in a:
            print(f'  p{v[0]} {v[1]} {v[2]} | {v[3]}')


def cmd_find(y, pat, rng=None):
    a, b, p2i, T = body(y)
    if rng:
        a, b = map(int, rng.split('-'))
    for p in range(a, b + 1):
        s = flat(T[p2i[p]])
        for m in re.finditer(pat, s):
            print(f'  p{p}: ...{s[max(0, m.start() - 50):m.end() + 90]}')


def cmd_grid(y, plist, out):
    import pymupdf
    from PIL import Image, ImageDraw
    a, b, p2i, T = body(y)
    d = pymupdf.open(pdfpath(y))
    ims = []
    for p in [int(x) for x in plist.split(',')]:
        pix = d[p2i[p]].get_pixmap(dpi=50)
        im = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
        c = Image.new('RGB', (im.width, im.height + 14), 'white')
        c.paste(im, (0, 14))
        ImageDraw.Draw(c).text((2, 1), f'p{p}', fill='red')
        ims.append(c)
    w, h = ims[0].width, ims[0].height
    G = Image.new('RGB', (w * 4, h * ((len(ims) + 3) // 4)), 'white')
    for i, im in enumerate(ims):
        G.paste(im, ((i % 4) * w, (i // 4) * h))
    G.save(out)


def cmd_rows(y, sheet, alias=None):
    """For every live row of YEAR in SHEET find the page where its name (or an alias) is followed by a description,
    and render page grids so each row can be checked on the image."""
    import openpyxl
    import pymupdf
    from PIL import Image, ImageDraw
    A = json.load(open(alias)) if alias else {}
    a, b, p2i, T = body(y)
    ws = openpyxl.load_workbook(sheet).worksheets[0]
    hdr = {ws.cell(2, c).value: c for c in range(1, ws.max_column + 1)}
    C = hdr[f'{y}_cabinet_agency']
    PT = {p: flat(T[p2i[p]]) for p in range(a, b + 1)}
    CUE = r"\s*(\([^)]{0,160}\)\s*)?(\.?\s*[—–-]{1,2}\s*)?(CREATION|PURPOSE|ORGANIZATION|AUTHORITY|FUNCTIONS|The\s|This\s|Under\s|was\s(established|created)|is\s(responsible|charged|the|a)\b)"
    rows = {}
    for r in range(3, ws.max_row + 1):
        n = ws.cell(r, 1).value
        if not n or str(ws.cell(r, 2).value or '').strip() in ('Legislative', 'Judicial'):
            continue
        v = [str(ws.cell(r, C + i).value or '').strip() for i in range(5)]
        if 'Yes' not in (v[0], v[1], v[4]):
            continue
        names = [re.sub(r'\(.*?\)', '', str(n)).strip()] + A.get(str(r), [])
        best = None
        for p, t in PT.items():
            for nm in names:
                if len(nm) < 5:
                    continue
                for m in re.finditer(r'(?i)(?<![a-z])' + r'[\s\-]*'.join(re.escape(w) for w in nm.split()) + r'(?![a-z])', t):
                    after, pre = t[m.end():m.end() + 200], t[max(0, m.start() - 3):m.start()]
                    if re.match(CUE, after):
                        sc = 2 if not re.search(r'[a-z,] $', pre) else 1
                    elif not re.search(r'[a-z,] $', pre):
                        sc = .5
                    else:
                        sc = .1
                    if best is None or sc > best[0]:
                        best = (sc, p)
        rows[r] = (str(n), best[1] if best else None, best[0] if best else 0)
    od = os.path.join(CACHE, f'pg{y}')
    os.makedirs(od, exist_ok=True)
    json.dump(rows, open(os.path.join(od, 'rows.json'), 'w'))
    byp = collections.defaultdict(list)
    for r, (n, p, s) in rows.items():
        byp[p].append((r, n))
    pl = sorted(p for p in byp if p)
    d = pymupdf.open(pdfpath(y))
    with open(os.path.join(od, 'labels.txt'), 'w') as lab:
        for s in range(0, len(pl), 12):
            ch, ims = pl[s:s + 12], []
            for p in ch:
                pix = d[p2i[p]].get_pixmap(dpi=50)
                im = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
                c = Image.new('RGB', (im.width, im.height + 14), 'white')
                c.paste(im, (0, 14))
                ImageDraw.Draw(c).text((2, 1), f"p{p}: " + ', '.join(str(r) for r, _ in byp[p]), fill='red')
                ims.append(c)
            w, h = ims[0].width, ims[0].height
            G = Image.new('RGB', (w * 4, h * ((len(ims) + 3) // 4)), 'white')
            for i, im in enumerate(ims):
                G.paste(im, ((i % 4) * w, (i // 4) * h))
            G.save(os.path.join(od, f'{s // 12:02d}.png'))
            lab.write(f'== {s // 12:02d}\n' + ''.join(f'  p{p}: ' + '; '.join(f'{r} {n[:34]}' for r, n in byp[p]) + '\n' for p in ch))
    print(f'{y}: {len(rows)} live rows on {len(pl)} pages ({(len(pl) + 11) // 12} grids); not found: {[(r, n) for r, (n, p, s) in rows.items() if not p]}')


if __name__ == '__main__':
    c, y = sys.argv[1], int(sys.argv[2])
    {'text': lambda: cmd_text(y), 'heads': lambda: cmd_heads(y), 'diff': lambda: cmd_diff(y, int(sys.argv[3])),
     'find': lambda: cmd_find(y, sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else None),
     'grid': lambda: cmd_grid(y, sys.argv[3], sys.argv[4]),
     'rows': lambda: cmd_rows(y, sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else None)}[c]()
