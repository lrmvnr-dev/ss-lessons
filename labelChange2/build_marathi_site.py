#!/usr/bin/env python3
"""Build the Marathi Sunday School Lessons section of the LRM India website.

Creates (using the Bengali pages as the template, so look and behaviour are identical):
  <site>\\Christian-Sunday-School-Kids-Children-Lessons-Marathi.html          (landing page)
  <site>\\Resources\\SundaySchool_Lessons\\Marathi\\assets\\                    (css/js copied from Bengali, marathi.css)
  <site>\\Resources\\SundaySchool_Lessons\\Marathi\\Book-N-...\\lesson-NN.html   (every lesson page)
  <site>\\Resources\\SundaySchool_Lessons\\Marathi\\Book-N-...\\lesson-index.html
  <site>\\Resources\\SundaySchool_Lessons\\Marathi\\Book-N-...\\lesson-NN\\*.docx (+ workbook-for-student.pdf)
and adds Marathi (after Bengali) to the language row of All-Resources.html.

Usage:  python build_marathi_site.py                 (build everything)
        python build_marathi_site.py --no-pdf        (skip the student-workbook PDFs)
        python build_marathi_site.py --dry-run       (only report what would be done)
        python build_marathi_site.py --site=D:\\path\\to\\lrmindia --src=D:\\AI_Claude\\SundaySchool_Marathi
Safe to run again: pages are regenerated, nothing else in the site is touched.
Needs Python 3.8+ only. For the student-workbook PDFs it uses Microsoft Word (or LibreOffice) if found.
Run fit_marathi_workbooks.py first, so the student workbooks are already 2 pages.
"""
import os, re, sys, shutil, zipfile, subprocess, tempfile, glob, html
import xml.etree.ElementTree as ET

def arg(name, default):
    for a in sys.argv[1:]:
        if a.startswith('--' + name + '='): return a.split('=', 1)[1]
    return default

SITE = arg('site', r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia')
SRC = arg('src', r'D:\AI_Claude\SundaySchool_Marathi')
DRY = '--dry-run' in sys.argv
NOPDF = '--no-pdf' in sys.argv
LESSONS = os.path.join(SITE, 'Resources', 'SundaySchool_Lessons')
BN = os.path.join(LESSONS, 'Bengali')
MR = os.path.join(LESSONS, 'Marathi')
LANDING_BN = os.path.join(SITE, 'Christian-Sunday-School-Kids-Children-Lessons-Bengali.html')
LANDING_MR = os.path.join(SITE, 'Christian-Sunday-School-Kids-Children-Lessons-Marathi.html')
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def rd(p):
    with open(p, encoding='utf-8') as f: return f.read()
def wr(p, s):
    if DRY: return
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, 'w', encoding='utf-8', newline='') as f: f.write(s)
def esc(s): return html.escape(s, quote=False)

# ------------------------------------------------------------------ docx -> html
def run_html(r):
    out = []
    rpr = r.find(W + 'rPr')
    b = i = False
    if rpr is not None:
        be = rpr.find(W + 'b'); ie = rpr.find(W + 'i')
        b = be is not None and be.get(W + 'val') not in ('0', 'false')
        i = ie is not None and ie.get(W + 'val') not in ('0', 'false')
    for c in r:
        if c.tag == W + 't': out.append(esc(c.text or ''))
        elif c.tag == W + 'tab': out.append('&emsp;')
        elif c.tag in (W + 'br', W + 'cr'): out.append('<br>')
    s = ''.join(out)
    if not s: return ''
    if i: s = '<em>' + s + '</em>'
    if b: s = '<strong>' + s + '</strong>'
    return s

def para_html(p):
    parts = []
    for ch in p.iter():
        if ch.tag == W + 'r': parts.append(run_html(ch))
    s = ''.join(parts)
    s = re.sub(r'^((?:<[a-z]+>)*)(?:&emsp;)+', r'\1', s)            # hanging-indent paragraphs start with a tab
    s = re.sub(r'^((?:<[a-z]+>)*(?:\d+|[A-Za-z]|[ऀ-ॿ]{1,3})[.)])(?=</)', r'\1&emsp;', s)  # "1." then gap
    s = s.replace('</strong><strong>', '').replace('</em><em>', '')
    return s

def para_info(p):
    ppr = p.find(W + 'pPr')
    style, num, ind = '', False, 0
    if ppr is not None:
        st = ppr.find(W + 'pStyle')
        if st is not None: style = st.get(W + 'val') or ''
        num = ppr.find(W + 'numPr') is not None
        ie = ppr.find(W + 'ind')
        if ie is not None:
            try: ind = int(ie.get(W + 'left') or ie.get(W + 'start') or 0)
            except ValueError: ind = 0
    return style, num, ind

def plain(p): return ''.join(t.text or '' for t in p.iter(W + 't')).strip()

def blocks_html(body, skip_before_table=False):
    out, in_ul = [], False
    kids = list(body)
    if skip_before_table:
        for k, e in enumerate(kids):
            if e.tag == W + 'tbl': kids = kids[k:]; break
    def close():
        nonlocal in_ul
        if in_ul: out.append('</ul>'); in_ul = False
    for e in kids:
        if e.tag == W + 'p':
            s = para_html(e)
            if not s.strip(): continue
            style, num, ind = para_info(e)
            sl = style.lower()
            m = re.match(r'heading\s*(\d)', sl.replace(' ', ''))
            if m or sl == 'title':
                close(); lv = int(m.group(1)) if m else 1
                out.append('<h%d>%s</h%d>' % (min(lv + 1, 4), re.sub(r'</?strong>', '', s), min(lv + 1, 4)))
            elif num or 'list' in sl:
                if not in_ul: out.append('<ul>'); in_ul = True
                out.append('<li>%s</li>' % s)
            else:
                close()
                if ind >= 360: out.append('<p style="margin-left:%.1frem">%s</p>' % (ind / 360 * 0.9, s))
                else: out.append('<p>%s</p>' % s)
        elif e.tag == W + 'tbl':
            close()
            rows = []
            for ti, tr in enumerate(e.findall(W + 'tr')):
                cl = []
                for tc in tr.findall(W + 'tc'):
                    ps = [para_html(p) for p in tc.findall(W + 'p')]
                    cl.append([x for x in ps if x.strip()])
                head = ti == 0 and len(cl) > 1 and all(c and all(x.startswith('<strong>') and x.endswith('</strong>') for x in c) for c in cl)
                tag = 'th' if head else 'td'
                rows.append('<tr>' + ''.join('<%s>%s</%s>' % (tag, ''.join('<p>%s</p>' % x for x in c), tag) for c in cl) + '</tr>')
            out.append('<table>\n' + '\n'.join(rows) + '\n</table>')
    close()
    return '\n'.join(out)

def docx_root(path):
    with zipfile.ZipFile(path) as z:
        return ET.fromstring(z.read('word/document.xml'))

def docx_paras(path):
    root = docx_root(path)
    return [plain(p) for p in root.iter(W + 'p') if plain(p)]

# ------------------------------------------------------------------ discovery
def num_prefix(name):
    m = re.match(r'(\d+)\.', name)
    return int(m.group(1)) if m else None

def find_books():
    books = {}
    for d in sorted(os.listdir(SRC)):
        m = re.match(r'Book-(\d+)-', d)
        if m and os.path.isdir(os.path.join(SRC, d)): books[int(m.group(1))] = os.path.join(SRC, d)
    return books

KINDS = {1: 'teachers-guide', 2: 'workbook-for-student', 3: 'crafts', 4: 'games', 5: 'workbook-for-teacher-with-answer'}

def find_lessons(bdir):
    res = []
    for d in os.listdir(bdir):
        n = num_prefix(d)
        full = os.path.join(bdir, d)
        if n is None or not os.path.isdir(full): continue
        files = {}
        for f in os.listdir(full):
            k = num_prefix(f)
            if k in KINDS and f.lower().endswith('.docx'): files[KINDS[k]] = os.path.join(full, f)
        res.append((n, re.sub(r'^\d+\.\s*', '', d), files))
    return sorted(res)

def marathi_title(files, en):
    tg = files.get('teachers-guide')
    for key in ('teachers-guide', 'workbook-for-student', 'workbook-for-teacher-with-answer'):
        if key not in files: continue
        ps = docx_paras(files[key])
        if not ps: continue
        if key == 'teachers-guide':
            if len(ps) > 1 and re.match(r'^\D{1,12}\s*\d+\s*$', ps[0]): return ps[1].strip()
        else:
            m = re.match(r'^.{1,15}?-?\s*\d+\s*[:：]\s*(.+)$', ps[0])
            if m: return m.group(1).strip()
    return en

# ------------------------------------------------------------------ templates
MENU_RE = re.compile(r'^([ \t]*)<li><a href="((?:\.\./)*)Christian-Sunday-School-Kids-Children-Lessons-Bengali\.html">Bengali</a></li>[ \t]*\r?\n', re.M)

def localise(t):
    """Bengali page text -> Marathi page text, keeping (and extending) the language menu."""
    keep = []
    def hold(m):
        pre, ind = m.group(2), m.group(1)
        keep.append(m.group(0).rstrip('\r\n') + '\n' + ind + '<li><a href="%sChristian-Sunday-School-Kids-Children-Lessons-Marathi.html">Marathi</a></li>' % pre + '\n')
        return '@@MENU%d@@\n' % (len(keep) - 1)
    t = MENU_RE.sub(hold, t)
    t = t.replace('Noto+Sans+Bengali', 'Noto+Sans+Devanagari').replace('Noto Sans Bengali', 'Noto Sans Devanagari')
    t = t.replace('Bengali', 'Marathi').replace('bengali', 'marathi')
    for i, k in enumerate(keep): t = t.replace('@@MENU%d@@\n' % i, k)
    return t

def one(pattern, repl, text, flags=re.S):
    new, n = re.subn(pattern, lambda m: repl, text, count=1, flags=flags)
    if n != 1: raise SystemExit('Template changed - could not find: ' + pattern[:70])
    return new

# ------------------------------------------------------------------ PDFs
def find_soffice():
    for p in (shutil.which('soffice'), r'C:\Program Files\LibreOffice\program\soffice.exe', r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if p and os.path.exists(p): return p

def word_ok():
    if os.name != 'nt': return False
    r = subprocess.run(['powershell', '-NoProfile', '-Command', 'try{$w=New-Object -ComObject Word.Application;$w.Quit();"OK"}catch{"NO"}'], capture_output=True, text=True)
    return 'OK' in r.stdout

def make_pdfs(pairs):
    """pairs: [(docx, pdf)] -> number created"""
    todo = [(d, p) for d, p in pairs if not os.path.exists(p) or os.path.getmtime(p) < os.path.getmtime(d)]
    if not todo: return 0
    if word_ok():
        tmp = tempfile.mkdtemp(); lst = os.path.join(tmp, 'l.txt'); ps = os.path.join(tmp, 'c.ps1')
        open(lst, 'w', encoding='utf-8-sig').write('\n'.join(d + '|' + p for d, p in todo))
        open(ps, 'w', encoding='utf-8-sig').write(r"""
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
foreach($l in Get-Content -Encoding UTF8 '%s'){ if(-not $l){continue}; $a=$l.Split('|')
  try{ $d=$w.Documents.Open($a[0],$false,$true); $d.SaveAs2($a[1],17); $d.Close($false) }catch{ Write-Host ('PDF failed: '+$a[0]) } }
$w.Quit()""" % lst)
        subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps])
        shutil.rmtree(tmp, ignore_errors=True)
    else:
        so = find_soffice()
        if not so: return 0
        for d, p in todo:
            tmp = tempfile.mkdtemp()
            subprocess.run([so, '--headless', '--convert-to', 'pdf', '--outdir', tmp, d], capture_output=True)
            g = glob.glob(os.path.join(tmp, '*.pdf'))
            if g: shutil.copy2(g[0], p)
            shutil.rmtree(tmp, ignore_errors=True)
    return sum(1 for _, p in todo if os.path.exists(p))

# ------------------------------------------------------------------ main
def main():
    for p in (SITE, SRC, BN, LANDING_BN):
        if not os.path.exists(p): sys.exit('Not found: ' + p)
    books = find_books()
    if not books: sys.exit('No Book-N folders in ' + SRC)

    # --- Bengali landing: book cards (colours, covers, folder names)
    land = rd(LANDING_BN)
    cards = re.findall(r'(<div class="lp-book" style="([^"]*)" data-title="Book (\d+) ([^"]*)"[^>]*>\s*(<div class="lp-cover">.*?</div>))', land, re.S)
    meta = {}
    for full, style, n, title, cover in cards:
        folder = re.search(r'SundaySchool_Lessons/Bengali/([^/]+)/lesson-01\.html', land[land.find(full):]).group(1)
        meta[int(n)] = dict(style=style, title=title, cover=cover.replace('Bengali', 'Marathi'), folder=folder)
    if set(meta) != set(books):
        sys.exit('Book mismatch: Bengali landing has %s, Marathi source has %s' % (sorted(meta), sorted(books)))

    tpl_lesson = rd(os.path.join(BN, meta[1]['folder'], 'lesson-01.html'))
    tpl_index = rd(os.path.join(BN, meta[1]['folder'], 'lesson-index.html'))

    # --- assets
    if not DRY:
        os.makedirs(os.path.join(MR, 'assets'), exist_ok=True)
        for f in os.listdir(os.path.join(BN, 'assets')):
            src = os.path.join(BN, 'assets', f)
            if not os.path.isfile(src): continue
            dst = os.path.join(MR, 'assets', f.replace('bengali', 'marathi'))
            if f.lower().endswith(('.css', '.js')):
                t = rd(src).replace('Noto Sans Bengali', 'Noto Sans Devanagari').replace('Noto+Sans+Bengali', 'Noto+Sans+Devanagari')
                t = t.replace('Bengali', 'Marathi').replace('bengali', 'marathi')
                wr(dst, t)
            else: shutil.copy2(src, dst)
    print('Assets ready:', os.path.join(MR, 'assets'))

    total = 0; pdf_pairs = []; landing_books = []
    for bn in sorted(books):
        m = meta[bn]; lessons = find_lessons(books[bn]); count = len(lessons)
        bt = m['title']; outdir = os.path.join(MR, m['folder'])
        print('Book %d: %s - %d lessons' % (bn, bt, count))
        titles = {}
        for n, en, files in lessons: titles[n] = marathi_title(files, en)

        # ---- index page
        items = []
        for n, en, files in lessons:
            ti = titles[n]; srch = ('%d %s %s' % (n, ti, en)).lower()
            items.append('      <li data-search="%s"><a href="lesson-%02d.html" data-lesson="%d" target="_top"><span class="idx-num">%d</span><span class="idx-titles"><span class="idx-title">%s</span></span><i class="bi bi-chevron-right" aria-hidden="true"></i></a></li>' % (html.escape(srch), n, n, n, esc(ti)))
        idx = localise(tpl_index)
        idx = one(r'<title>.*?</title>', '<title>Lesson Index - Book %d: %s | LRM India</title>' % (bn, bt), idx)
        idx = one(r'<h2>.*?</h2>', '<h2><i class="bi bi-journal-text" aria-hidden="true"></i> Book %d: %s <span class="index-count">(%d)</span></h2>' % (bn, bt, count), idx)
        idx = one(r'(<ol class="index-list" id="list">).*?(</ol>)', '<ol class="index-list" id="list">\n' + '\n'.join(items) + '\n  </ol>', idx)
        wr(os.path.join(outdir, 'lesson-index.html'), idx)

        # ---- lesson pages
        for k, (n, en, files) in enumerate(lessons):
            ti = titles[n]; nn = '%02d' % n; ld = os.path.join(outdir, 'lesson-' + nn)
            for kind, src in files.items():
                if not DRY:
                    os.makedirs(ld, exist_ok=True); shutil.copy2(src, os.path.join(ld, kind + '.docx'))
            spdf = os.path.join(ld, 'workbook-for-student.pdf')
            if 'workbook-for-student' in files: pdf_pairs.append((os.path.join(ld, 'workbook-for-student.docx'), spdf))
            prev = '<a href="lesson-%02d.html"><i class="bi bi-chevron-left"></i> Previous</a>' % lessons[k - 1][0] if k else '<span><i class="bi bi-chevron-left"></i> Previous</span>'
            nxt = '<a href="lesson-%02d.html">Next <i class="bi bi-chevron-right"></i></a>' % lessons[k + 1][0] if k + 1 < count else '<span>Next <i class="bi bi-chevron-right"></i></span>'

            def conv(kind, skip=False):
                if kind not in files: return '<p>Not available.</p>'
                return blocks_html(docx_root(files[kind]).find(W + 'body'), skip)
            def dl(kind, label='Download Word'):
                return '<div class="panel-actions"><a class="btn-dl" href="lesson-%s/%s.docx" download><i class="bi bi-file-earmark-word"></i> %s</a></div>' % (nn, kind, label)
            pdf_here = os.path.exists(spdf) or (not NOPDF and not DRY)
            guide = '<div class="lesson-panel" role="tabpanel" data-panel="guide" hidden>' + dl('teachers-guide') + '<div class="lesson-content">\n' + conv('teachers-guide', True) + '\n<p class="copyright-note" style="margin-top:2rem;padding-top:1rem;border-top:1px solid #e5e5e5;font-size:.85rem;color:#6c757d;">Copyright © Global Recordings Network. Used by permission.</p>\n</div></div>'
            tans = '<div class="lesson-panel" role="tabpanel" data-panel="tans" hidden>' + dl('workbook-for-teacher-with-answer') + '<div class="lesson-content">\n' + conv('workbook-for-teacher-with-answer') + '\n</div></div>'
            if pdf_here:
                student = ('<div class="lesson-panel" role="tabpanel" data-panel="student" hidden><div class="panel-actions"><a class="btn-dl primary" href="lesson-%s/workbook-for-student.pdf" download><i class="bi bi-file-earmark-pdf"></i> Download PDF</a><a class="btn-dl" href="lesson-%s/workbook-for-student.docx" download><i class="bi bi-file-earmark-word"></i> Download Word</a></div><iframe class="pdf-frame" data-src="lesson-%s/workbook-for-student.pdf#view=FitH" title="Workbook for Student – %s"></iframe>\n        <p class="pdf-note">If the workbook does not display on your device, use the <strong>Download PDF</strong> button above.</p></div>' % (nn, nn, nn, html.escape(ti)))
            else:
                student = '<div class="lesson-panel" role="tabpanel" data-panel="student" hidden>' + dl('workbook-for-student') + '<div class="lesson-content">\n' + conv('workbook-for-student') + '\n</div></div>'
            crafts = '<div class="lesson-panel" role="tabpanel" data-panel="crafts" hidden>' + dl('crafts') + '<div class="lesson-content">\n' + conv('crafts') + '\n</div></div>'
            games = '<div class="lesson-panel" role="tabpanel" data-panel="games" hidden>' + dl('games') + '<div class="lesson-content">\n' + conv('games') + '\n</div></div>'

            pg = localise(tpl_lesson)
            pg = one(r'<title>.*?</title>', '<title>Lesson %d: %s – Book %d: %s | Marathi Sunday School Lessons | LRM India</title>' % (n, esc(ti), bn, bt), pg)
            pg = one(r'<meta name="description" content="[^"]*">', '<meta name="description" content="Sunday School lesson %d: %s – Teacher’s Guide, workbooks, crafts and games. Book %d: %s.">' % (n, html.escape(ti), bn, bt), pg)
            pg = one(r'data-current-lesson="\d+"', 'data-current-lesson="%d"' % n, pg)
            pg = one(r'<li>Book \d+</li>', '<li>Book %d</li>' % bn, pg)
            pg = one(r'<li class="current">Lesson \d+</li>', '<li class="current">Lesson %d</li>' % n, pg)
            pg = one(r'src="lesson-index\.html\?active=\d+"', 'src="lesson-index.html?active=%d"' % n, pg)
            pg = one(r'<span class="lesson-no">.*?</span>', '<span class="lesson-no">Book %d · Lesson %d / %d</span>' % (bn, n, count), pg)
            pg = one(r'<div class="lesson-nav"[^>]*>.*?</div>', '<div class="lesson-nav" aria-label="Lesson navigation">%s%s</div>' % (prev, nxt), pg)
            pg = one(r'<h1 class="lesson-title">.*?</h1>', '<h1 class="lesson-title">%s</h1>' % esc(ti), pg)
            pg = one(r'<div class="lesson-panel" role="tabpanel" data-panel="guide".*?(?=\s*</article>)', '\n'.join([guide, tans, student, crafts, games]) + '\n', pg)
            wr(os.path.join(outdir, 'lesson-%s.html' % nn), pg)
            total += 1

        # ---- landing card
        base = 'Resources/SundaySchool_Lessons/Marathi/%s/' % m['folder']
        lis = ''.join('<li><a href="%slesson-%02d.html"><span class="n">%d</span><span>%s</span><span style="display:none">%s</span></a></li>' % (base, n, n, esc(titles[n]), esc(en)) for n, en, f in lessons)
        landing_books.append('      <div class="lp-book" style="%s" data-title="Book %d %s" data-aos="fade-up">\n        %s\n        <div class="lp-meta"><span class="lp-pill">%d lessons</span><a class="lp-start" href="%slesson-%02d.html">Start Lesson %d <i class="bi bi-arrow-right"></i></a></div>\n        <details><summary><span>Browse all %d lessons</span><i class="bi bi-chevron-down"></i></summary><ul class="lp-list">%s</ul></details>\n      </div>' % (m['style'], bn, bt, m['cover'], count, base, lessons[0][0], lessons[0][0], count, lis))

    # --- PDFs
    if not NOPDF and not DRY:
        print('Making student-workbook PDFs (a few minutes)...')
        made = make_pdfs(pdf_pairs)
        have = sum(1 for _, p in pdf_pairs if os.path.exists(p))
        print('PDFs: %d new, %d of %d present' % (made, have, len(pdf_pairs)))
        if have < len(pdf_pairs):
            print('  Lessons with no PDF show the workbook text instead of the PDF viewer. Install Word or LibreOffice and run again to add them.')
        else:
            pass
        # pages were written assuming PDFs exist; fall back for any that do not
        for bn in sorted(books):
            outdir = os.path.join(MR, meta[bn]['folder'])
            for n, en, files in find_lessons(books[bn]):
                if not os.path.exists(os.path.join(outdir, 'lesson-%02d' % n, 'workbook-for-student.pdf')):
                    pth = os.path.join(outdir, 'lesson-%02d.html' % n); t = rd(pth)
                    body = blocks_html(docx_root(files['workbook-for-student']).find(W + 'body'))
                    nn = '%02d' % n
                    t = re.sub(r'<div class="lesson-panel" role="tabpanel" data-panel="student".*?(?=<div class="lesson-panel" role="tabpanel" data-panel="crafts")',
                               lambda mm: '<div class="lesson-panel" role="tabpanel" data-panel="student" hidden><div class="panel-actions"><a class="btn-dl" href="lesson-%s/workbook-for-student.docx" download><i class="bi bi-file-earmark-word"></i> Download Word</a></div><div class="lesson-content">\n%s\n</div></div>\n' % (nn, body), t, count=1, flags=re.S)
                    wr(pth, t)

    # --- landing page
    L = localise(land)
    tt = sum(len(find_lessons(books[b])) for b in books)
    L = one(r'<title>.*?</title>', '<title>Sunday School Lessons - Marathi | Life Redemption Mission | LRM India</title>', L)
    L = one(r'<h1>Marathi - Bible Lessons for', '<h1>Marathi - Bible Lessons for', L)
    L = one(r'<p class="lead">.*?</p>', '<p class="lead">Nine books of Bible lessons in Marathi (मराठी), with a Teacher’s Guide, workbooks, crafts and games for every lesson.</p>', L)
    L = one(r'(<div class="lp-stat"><b>)\d+(</b><small>Lessons</small>)', '\\g<1>%d\\g<2>' % tt, L) if False else re.sub(r'(<div class="lp-stat"><b>)\d+(</b><small>Lessons</small>)', lambda mm: mm.group(1) + str(tt) + mm.group(2), L, count=1)
    L = one(r'(<div class="lp-books">).*?(\s*</div>\s*<p class="lp-noresult")', '<div class="lp-books">\n' + '\n'.join(landing_books) + '\n        </div>\n        <p class="lp-noresult"', L) if False else re.sub(r'(<div class="lp-books">).*?(</div>\s*<p class="lp-noresult")', lambda mm: '<div class="lp-books">\n' + '\n'.join(landing_books) + '\n        </div>\n        <p class="lp-noresult"', L, count=1, flags=re.S)
    wr(LANDING_MR, L)
    print('Landing page:', LANDING_MR)

    # --- All-Resources.html language row
    ar = os.path.join(SITE, 'All-Resources.html')
    if os.path.exists(ar):
        t = rd(ar)
        if 'Lessons-Marathi.html' not in t:
            t2 = re.sub(r'(<a href="Christian-Sunday-School-Kids-Children-Lessons-Bengali\.html">Bengali</a>)', r'\1<a href="Christian-Sunday-School-Kids-Children-Lessons-Marathi.html">Marathi</a>', t, count=1)
            if t2 != t: wr(ar, t2); print('Added Marathi to All-Resources.html')
            else: print('All-Resources.html: Bengali link not found, not changed')
    print('\nDone: %d lesson pages for %d books.%s' % (total, len(books), '  (dry run, nothing written)' if DRY else ''))
    print('Now run add_marathi_menu.py (if not done) so every page has the Marathi menu item, then open the landing page.')

main()
