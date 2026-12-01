#!/usr/bin/env python3
"""Make every "2. Workbook-For-Student.docx" under D:\\AI_Claude\\LRM-ABBA-SS\\Lessons fit in 2 pages (all languages, all books).

Only workbooks that run past 2 pages are changed. Each one is tightened step by step (font size, paragraph and line spacing,
margins and, when needed, the size of the colouring picture) until Microsoft Word reports 2 pages.
Question / answer spacing is kept and made visible: every blank answer paragraph after a question becomes a ruled writing line
with a fixed height (never squeezed away), and each question keeps at least two writing lines.

Originals are copied first to  D:\\AI_Claude\\LRM-ABBA-SS\\_workbook_backup_2page\\<language>\\<book>\\<lesson>\\  (never overwritten).

Usage:
  python fit_workbooks_2pages.py --check                 only report page counts (writes fit_workbooks_report.csv), change nothing
  python fit_workbooks_2pages.py                         fix every language
  python fit_workbooks_2pages.py --lang=Japanese --lang=French       only these languages
  python fit_workbooks_2pages.py --book=4                only Book 4
  python fit_workbooks_2pages.py --workers=4             parallel Word instances (default 4)
Needs Python 3.8+, pywin32 and Microsoft Word.
"""
import os, re, sys, glob, shutil, zipfile, tempfile, csv, time
from multiprocessing import Pool

ROOT = r'D:\AI_Claude\LRM-ABBA-SS\Lessons'
BACKUP = r'D:\AI_Claude\LRM-ABBA-SS\_workbook_backup_2page'
REPORT = r'D:\AI_Claude\LRM-ABBA-SS\fit_workbooks_report.csv'
NAME = '2. Workbook-For-Student.docx'
MAXPAGES = 2

# text levels: (font scale, margin twips, max space before/after, max line spacing (240 = single), answer-line height twips)
LV = {
    1: (0.95, 1247, 100, 259, 360),
    2: (0.90, 1134, 80, 252, 340),
    3: (0.85, 1021, 60, 245, 320),
    4: (0.80, 907, 50, 240, 300),
    5: (0.75, 794, 40, 240, 280),
}
# candidates tried in this order: (picture-stays-on-own-page?, level, picture scale)
CANDS = ([(True, 1, 1.0), (True, 2, 1.0), (True, 3, 1.0)]
         + [(False, 2, s) for s in (0.9, 0.8, 0.7, 0.6)]
         + [(True, 4, 1.0)]
         + [(False, 3, s) for s in (0.8, 0.7, 0.6, 0.5)]
         + [(True, 5, 1.0)]
         + [(False, 4, s) for s in (0.7, 0.6, 0.5, 0.45)]
         + [(False, 5, s) for s in (0.6, 0.5, 0.4)])

PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
             'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
             'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
             'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']

# ------------------------------------------------------------------ Word page counting
_word = None
def word():
    global _word
    if _word is None:
        import win32com.client
        _word = win32com.client.DispatchEx('Word.Application')
        _word.Visible = False
        _word.DisplayAlerts = 0
    return _word

def count_pages(path):
    w = word()
    for attempt in range(3):
        try:
            d = w.Documents.Open(os.path.abspath(path), False, True, False)
            d.Repaginate()
            n = d.ComputeStatistics(2)
            d.Close(False)
            return n
        except Exception:
            time.sleep(1)
    return -1

# ------------------------------------------------------------------ docx editing
def split_body(x):
    """list of ('tbl'|'p', text) for the top level of <w:body> (sectPr kept inside the last chunk list as 'other')."""
    i = x.index('<w:body>') + len('<w:body>')
    j = x.rindex('</w:body>')
    body = x[i:j]
    parts, pos = [], 0
    for m in re.finditer(r'<w:tbl>.*?</w:tbl>|<w:p[ >].*?</w:p>|<w:p/>', body, flags=re.S):
        if m.start() > pos: parts.append(('other', body[pos:m.start()]))
        parts.append(('tbl' if m.group(0).startswith('<w:tbl>') else 'p', m.group(0)))
        pos = m.end()
    if pos < len(body): parts.append(('other', body[pos:]))
    return x[:i], parts, x[j:]

def is_blank(p):
    return (not re.search(r'<w:t[ >]', p)) and ('<w:drawing' not in p) and ('<w:pict' not in p) and ('w:type="page"' not in p) \
        and ('<w:sectPr' not in p) and ('pageBreakBefore' not in p) and ('<w:object' not in p) and ('<w:tab/>' not in p)

def ppr_parts(p):
    m = re.match(r'<w:p(?: [^>]*)?>\s*(<w:pPr>(.*?)</w:pPr>)?', p, flags=re.S)
    inner = m.group(2) if m and m.group(2) is not None else ''
    tags = re.findall(r'<w:(\w+)(?: [^>]*)?/>|<w:(\w+)(?: [^>]*)?>.*?</w:\2>', inner, flags=re.S)
    items = []
    for mm in re.finditer(r'<w:(\w+)(?: [^>]*)?/>|<w:(\w+)(?: [^>]*)?>.*?</w:\2>', inner, flags=re.S):
        items.append((mm.group(1) or mm.group(2), mm.group(0)))
    return m, items

def set_ppr(p, items):
    items.sort(key=lambda t: PPR_ORDER.index(t[0]) if t[0] in PPR_ORDER else 99)
    new = '<w:pPr>' + ''.join(t[1] for t in items) + '</w:pPr>'
    m = re.match(r'(<w:p(?: [^>]*)?>)\s*(<w:pPr>.*?</w:pPr>)?', p, flags=re.S)
    return m.group(1) + new + p[m.end():]

def answer_line(p, h):
    m, items = ppr_parts(p)
    items = [t for t in items if t[0] not in ('spacing', 'pBdr', 'rPr', 'ind', 'jc')]
    items.append(('pBdr', '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="0" w:color="8C8C8C"/><w:between w:val="single" w:sz="4" w:space="0" w:color="8C8C8C"/></w:pBdr>'))
    items.append(('spacing', f'<w:spacing w:before="0" w:after="0" w:line="{h}" w:lineRule="exact"/>'))
    return set_ppr(p, items)

def blank_answer_para(h):
    return ('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="0" w:color="8C8C8C"/><w:between w:val="single" w:sz="4" w:space="0" w:color="8C8C8C"/></w:pBdr>'
            f'<w:spacing w:before="0" w:after="0" w:line="{h}" w:lineRule="exact"/></w:pPr></w:p>')

def tighten_text(xml, scale, after_max, line_max):
    def sz(m):
        return f'{m.group(1)}{max(16, int(round(int(m.group(2)) * scale)))}"'
    xml = re.sub(r'(<w:sz w:val=")(\d+)"', sz, xml)
    xml = re.sub(r'(<w:szCs w:val=")(\d+)"', sz, xml)
    def spacing(m):
        tag = m.group(0)
        if 'lineRule="exact"' in tag or 'lineRule="atLeast"' in tag and False: return tag
        for a in ('before', 'after'):
            mm = re.search(rf'w:{a}="(\d+)"', tag)
            if mm and int(mm.group(1)) > after_max: tag = tag.replace(mm.group(0), f'w:{a}="{after_max}"')
        mm = re.search(r'w:line="(\d+)"', tag)
        if mm:
            rule = re.search(r'w:lineRule="(\w+)"', tag)
            if not rule or rule.group(1) == 'auto':
                if int(mm.group(1)) > line_max: tag = tag.replace(mm.group(0), f'w:line="{line_max}"')
            elif rule.group(1) == 'atLeast':
                tag = tag.replace(mm.group(0), f'w:line="{int(int(mm.group(1)) * scale)}"')
        return tag
    return re.sub(r'<w:spacing [^>]*/>', spacing, xml)

def scale_pictures(x, s):
    if s >= 0.999: return x
    x = re.sub(r'(<wp:extent cx=")(\d+)(" cy=")(\d+)(")', lambda m: f'{m.group(1)}{int(int(m.group(2)) * s)}{m.group(3)}{int(int(m.group(4)) * s)}{m.group(5)}', x)
    x = re.sub(r'(<a:ext cx=")(\d+)(" cy=")(\d+)(")', lambda m: f'{m.group(1)}{int(int(m.group(2)) * s)}{m.group(3)}{int(int(m.group(4)) * s)}{m.group(5)}', x)
    x = re.sub(r'(<wp:effectExtent l=")(-?\d+)(" t=")(-?\d+)(" r=")(-?\d+)(" b=")(-?\d+)(")', lambda m: m.group(1) + str(int(int(m.group(2)) * s)) + m.group(3) + str(int(int(m.group(4)) * s)) + m.group(5) + str(int(int(m.group(6)) * s)) + m.group(7) + str(int(int(m.group(8)) * s)) + m.group(9), x)
    return x

def transform_document(x, level, keep_pic_page, pic_scale):
    scale, margin, after_max, line_max, ans_h = LV[level]
    head, parts, tail = split_body(x)
    out, i, prev_text = [], 0, False
    n = len(parts)
    while i < n:
        kind, t = parts[i]
        if kind == 'p' and is_blank(t):
            j = i
            while j < n and parts[j][0] == 'p' and is_blank(parts[j][1]): j += 1
            run = j - i
            nxt = parts[j][1] if j < n else ''
            after_text = prev_text
            followed_ok = j < n and parts[j][0] in ('p', 'tbl') and '<w:drawing' not in nxt
            if after_text and followed_ok and run <= 8:
                for k in range(i, j): out.append(answer_line(parts[k][1], ans_h))
                for _ in range(max(0, 2 - run)): out.append(blank_answer_para(ans_h))   # at least two writing lines
            else:
                out.extend(parts[k][1] for k in range(i, j))
            prev_text = False
            i = j
            continue
        if kind == 'p':
            prev_text = bool(re.search(r'<w:t[ >]', t))
        else:
            prev_text = False
        out.append(t)
        i += 1
    body = ''.join(out)
    if not keep_pic_page:
        body = body.replace('<w:pageBreakBefore/>', '')
        body = re.sub(r'<w:r(?: [^>]*)?>(?:<w:rPr>.*?</w:rPr>)?<w:br w:type="page"/></w:r>', '', body, flags=re.S)
        # keep the heading of the picture together with the picture
        pp = re.split(r'(?=<w:p[ >])', body)
        for idx, seg in enumerate(pp):
            if '<w:drawing' in seg and idx > 0 and re.search(r'<w:t[ >]', pp[idx - 1]) and '<w:keepNext/>' not in pp[idx - 1]:
                m, items = ppr_parts(pp[idx - 1])
                items.append(('keepNext', '<w:keepNext/>'))
                pp[idx - 1] = set_ppr(pp[idx - 1], items)
        body = ''.join(pp)
        body = scale_pictures(body, pic_scale)
    body = tighten_text(body, scale, after_max, line_max)
    # margins
    def pg(m):
        t = m.group(0)
        for side in ('top', 'right', 'bottom', 'left'):
            t = re.sub(rf'w:{side}="(-?\d+)"', lambda k: f'w:{side}="{min(abs(int(k.group(1))), margin)}"', t)
        return t
    body = re.sub(r'<w:pgMar [^>]*/>', pg, body)
    return head + body + tail

def make_variant(src, dst, cand):
    keep_pic, level, pic = cand
    scale, margin, after_max, line_max, ans_h = LV[level]
    zin = zipfile.ZipFile(src)
    zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == 'word/document.xml':
            data = transform_document(data.decode('utf-8'), level, keep_pic, pic).encode('utf-8')
        elif item.filename == 'word/styles.xml':
            data = tighten_text(data.decode('utf-8'), scale, after_max, line_max).encode('utf-8')
        zout.writestr(item, data)
    zout.close(); zin.close()

# ------------------------------------------------------------------ per-file work
def rel(f): return os.path.relpath(f, ROOT)

def process(args):
    f, check_only = args
    try:
        before = count_pages(f)
        if before < 0: return (rel(f), before, before, 'could-not-open')
        if check_only or before <= MAXPAGES: return (rel(f), before, before, 'ok' if before <= MAXPAGES else 'too-long')
        bk = os.path.join(BACKUP, rel(f))
        if not os.path.exists(bk):
            os.makedirs(os.path.dirname(bk), exist_ok=True); shutil.copy2(f, bk)
        tmp = tempfile.mkdtemp()
        try:
            for ci, cand in enumerate(CANDS):
                v = os.path.join(tmp, f'v{ci}.docx')
                make_variant(bk, v, cand)           # always built from the saved original
                n = count_pages(v)
                if 0 < n <= MAXPAGES:
                    shutil.copy2(v, f)
                    kind = ('text' if cand[0] else 'flow') + f'-L{cand[1]}-pic{int(cand[2] * 100)}'
                    return (rel(f), before, n, 'fixed:' + kind)
            return (rel(f), before, before, 'STILL-TOO-LONG (original kept)')
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    except Exception as e:
        return (rel(f), -1, -1, 'error:' + str(e)[:80])

def main():
    argv = sys.argv[1:]
    check_only = '--check' in argv
    langs = [a.split('=', 1)[1] for a in argv if a.startswith('--lang=')]
    books = [a.split('=', 1)[1] for a in argv if a.startswith('--book=')]
    workers = int(next((a.split('=', 1)[1] for a in argv if a.startswith('--workers=')), 4))
    files = []
    for lang in sorted(os.listdir(ROOT)):
        if not lang.startswith('SundaySchool_'): continue
        if langs and lang.replace('SundaySchool_', '') not in langs and lang not in langs: continue
        for f in sorted(glob.glob(os.path.join(ROOT, lang, 'Book-*', '*', NAME))):
            if books and not re.search(r'Book-(%s)-' % '|'.join(books), f): continue
            files.append(f)
    print('Student workbooks found:', len(files), '| workers:', workers, '| mode:', 'CHECK ONLY' if check_only else 'FIX')
    t0 = time.time()
    rows = []
    with Pool(workers) as pool:
        for k, r in enumerate(pool.imap_unordered(process, [(f, check_only) for f in files], chunksize=4), 1):
            rows.append(r)
            if k % 100 == 0: print(f'  {k}/{len(files)}  ({int(time.time() - t0)} s)', flush=True)
    rows.sort()
    with open(REPORT, 'w', newline='', encoding='utf-8-sig') as fh:
        w = csv.writer(fh); w.writerow(['file', 'pages_before', 'pages_after', 'result']); w.writerows(rows)
    from collections import Counter
    c = Counter(r[3].split(':')[0] for r in rows)
    print('\nSummary:', dict(c))
    bad = [r for r in rows if r[3] not in ('ok',) and not r[3].startswith('fixed')]
    for r in bad[:40]: print('  ', r)
    print('Report:', REPORT)

if __name__ == '__main__':
    main()
