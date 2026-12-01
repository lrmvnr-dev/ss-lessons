#!/usr/bin/env python3
r"""(International) Add 9 more languages after Malayalam - PDF + page text only, NO Word files. Based on add_languages.py.
Add Urdu, Odia and Gujarati Sunday School Lessons to the LRM India website (same look as Marathi).

For each language it creates (Marathi pages are the template, so look and behaviour are identical):
  <site>\Christian-Sunday-School-Kids-Children-Lessons-<Language>.html            (landing page)
  <site>\Resources\SundaySchool_Lessons\<Language>\assets\                         (css/js, <language>.css)
  <site>\Resources\SundaySchool_Lessons\<Language>\Book-N-...\lesson-NN.html + lesson-index.html
  <site>\Resources\SundaySchool_Lessons\<Language>\Book-N-...\lesson-NN\*.docx and workbook-for-student.pdf
Then it puts ALL languages in this order everywhere they are listed (Resources > Sunday School Lessons
menu on every page, the language cards on Christian-Sunday-School-Kids-Children-Lessons.html, and the
"Languages:" row of All-Resources.html):
  English, Hindi, Bengali, Marathi, Telugu, Tamil, Gujarati, Urdu, Kannada, Odia, Malayalam

Usage:  python add_languages.py                       (Urdu, Odia and Gujarati - everything)
        python add_languages.py --lang=Urdu,Odia      (only some languages)
        python add_languages.py --no-pdf              (skip the student-workbook PDFs)
        python add_languages.py --no-fit              (do not shrink workbooks to 2 pages first)
        python add_languages.py --menus-only          (only re-order the language lists)
        python add_languages.py --dry-run             (report only, write nothing)
Options: --site=D:\path\to\lrmindia   --src-root=D:\AI_Claude   (sources are <src-root>\SundaySchool_<Language>)
Safe to run again. Needs Python 3.8+. PDFs are made with Microsoft Word (or LibreOffice if Word is missing).
"""
import os, re, sys, shutil, zipfile, subprocess, tempfile, glob, html
import xml.etree.ElementTree as ET

def arg(name, default):
    for a in sys.argv[1:]:
        if a.startswith('--' + name + '='): return a.split('=', 1)[1]
    return default

SITE = arg('site', r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia')
SRC_ROOT = arg('src-root', r'D:\AI_Claude\International')
DRY = '--dry-run' in sys.argv
NOPDF = '--no-pdf' in sys.argv
NOFIT = True
MENUS_ONLY = '--menus-only' in sys.argv
WANT = [x.strip() for x in arg('lang', 'Mandarin-Chinese,Spanish,Standard-Arabic,French,Portuguese,Indonesian,Russian,German,Japanese').split(',') if x.strip()]
LESSONS = os.path.join(SITE, 'Resources', 'SundaySchool_Lessons')
TPL = 'Marathi'                                   # template language (already built and tested)
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
HERE = os.path.dirname(os.path.abspath(__file__))

ORDER = ['English', 'Hindi', 'Bengali', 'Marathi', 'Telugu', 'Tamil', 'Gujarati', 'Urdu', 'Kannada', 'Odia', 'Malayalam',
         'Mandarin-Chinese', 'Spanish', 'Standard-Arabic', 'French', 'Portuguese', 'Indonesian', 'Russian', 'German', 'Japanese']
INFO = {  # card letter, native name
    'English': ('A', 'English'), 'Hindi': ('हि', 'हिन्दी'), 'Bengali': ('বা', 'বাংলা'), 'Marathi': ('म', 'मराठी'),
    'Telugu': ('తె', 'తెలుగు'), 'Tamil': ('த', 'தமிழ்'), 'Gujarati': ('ગુ', 'ગુજરાતી'), 'Urdu': ('ا', 'اردو'),
    'Kannada': ('ಕ', 'ಕನ್ನಡ'), 'Odia': ('ଓ', 'ଓଡ଼ିଆ'), 'Malayalam': ('മ', 'മലയാളം'),
    'Mandarin-Chinese': ('中', '中文'), 'Spanish': ('Es', 'Español'), 'Standard-Arabic': ('ع', 'العربية'), 'French': ('Fr', 'Français'),
    'Portuguese': ('Pt', 'Português'), 'Indonesian': ('Id', 'Bahasa Indonesia'), 'Russian': ('Р', 'Русский'), 'German': ('De', 'Deutsch'), 'Japanese': ('日', '日本語')}
def disp(l): return l.replace('-', ' ')
LATIN = ('Noto+Sans:wght@400;500;600;700', '"Noto Sans","Segoe UI","Arial",sans-serif', False)
# google font query, css font stack, right-to-left?
FONTS = {
    'Urdu': ('Noto+Naskh+Arabic:wght@400;500;600;700', '"Noto Naskh Arabic","Segoe UI","Arial",serif', True),
    'Odia': ('Noto+Sans+Oriya:wght@400;500;600;700', '"Noto Sans Oriya","Nirmala UI","Kalinga",sans-serif', False),
    'Gujarati': ('Noto+Sans+Gujarati:wght@400;500;600;700', '"Noto Sans Gujarati","Nirmala UI","Shruti",sans-serif', False),
    'Standard-Arabic': ('Noto+Naskh+Arabic:wght@400;500;600;700', '"Noto Naskh Arabic","Segoe UI","Arial",serif', True),
    'Mandarin-Chinese': ('Noto+Sans+SC:wght@400;500;700', '"Noto Sans SC","Microsoft YaHei","PingFang SC","Arial",sans-serif', False),
    'Japanese': ('Noto+Sans+JP:wght@400;500;700', '"Noto Sans JP","Yu Gothic","Meiryo","Arial",sans-serif', False)}
for _l in ('Spanish', 'French', 'Portuguese', 'Indonesian', 'Russian', 'German'): FONTS[_l] = LATIN

def page_of(lang): return 'Christian-Sunday-School-Kids-Children-Lessons-%s.html' % lang

def rd(p):
    with open(p, encoding='utf-8') as f: return f.read()
def wr(p, s):
    if DRY: return
    os.makedirs(os.path.dirname(p), exist_ok=True)
    s = re.sub(r'(?<![/\w-])(Mandarin|Standard)-(Chinese|Arabic)(?![\w/.-])', lambda m: m.group(1) + ' ' + m.group(2), s)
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
    s = re.sub(r'^((?:<[a-z]+>)*(?:\d+|[A-Za-z]|[\u0600-\u06FF\u0900-\u097F\u0A80-\u0AFF\u0B00-\u0B7F]{1,3})[.)])(?=</)', r'\1&emsp;', s)  # "1." then gap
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

def find_books(SRC):
    books = {}
    for d in sorted(os.listdir(SRC)):
        m = re.match(r'Book-(\d+)-', d)
        if m and os.path.isdir(os.path.join(SRC, d)): books[int(m.group(1))] = os.path.join(SRC, d)
    return books

KINDS = {1: 'teachers-guide', 2: 'workbook-for-student', 3: 'crafts', 4: 'games', 5: 'workbook-for-teacher-with-answer'}

def kind_of(fname):
    """Kind from the file name (a few books name the guide '10. Teacher's-Guide-...' after the lesson number)."""
    low = fname.lower()
    if 'teacher' in low and 'guide' in low: return 'teachers-guide'
    if 'workbook' in low and 'student' in low: return 'workbook-for-student'
    if 'workbook' in low and 'teacher' in low: return 'workbook-for-teacher-with-answer'
    if 'craft' in low: return 'crafts'
    if 'game' in low: return 'games'
    return KINDS.get(num_prefix(fname))

def find_lessons(bdir):
    res = []
    for d in os.listdir(bdir):
        n = num_prefix(d)
        full = os.path.join(bdir, d)
        if n is None or not os.path.isdir(full): continue
        files = {}
        for f in os.listdir(full):
            k = kind_of(f)
            if k and f.lower().endswith('.docx'): files[k] = os.path.join(full, f)
        res.append((n, re.sub(r'^\d+\.\s*', '', d), files))
    return sorted(res)

def lesson_title(files, en):
    tg = files.get('teachers-guide')
    for key in ('teachers-guide', 'workbook-for-student', 'workbook-for-teacher-with-answer'):
        if key not in files: continue
        ps = docx_paras(files[key])
        if not ps: continue
        if key == 'teachers-guide':
            if len(ps) > 1 and re.match(r'^\D{1,12}\s*\d+\s*$', ps[0]): return ps[1].strip()
        else:
            m = re.match(r'^[^\d]{1,15}?[-–]?\s*\d+\s*[^\d:：]{0,4}[:：]\s*(.+)$', ps[0])
            if m: return m.group(1).strip()
    return en

# ------------------------------------------------------------------ templates
MENU_LI = re.compile(r'^[ \t]*<li><a href="(?:\.\./)*Christian-Sunday-School-Kids-Children-Lessons-[\w-]+\.html">[\w ]+</a></li>[ \t]*\r?\n', re.M)

def localise(t, lang):
    """Marathi page text -> <lang> page text (the language menu lines are left alone; they are rebuilt later)."""
    gfont, stack, rtl = FONTS[lang]
    keep = []
    def hold(m): keep.append(m.group(0)); return '@@MENU%d@@\n' % (len(keep) - 1)
    t = MENU_LI.sub(hold, t)
    t = t.replace('Noto+Sans+Devanagari:wght@400;500;600;700', gfont).replace('Noto Sans Devanagari', stack.split(',')[0].strip('"'))
    t = t.replace(TPL, lang).replace(TPL.lower(), lang.lower())
    for i, k in enumerate(keep): t = t.replace('@@MENU%d@@\n' % i, k)
    return t

def one(pattern, repl, text, flags=re.S):
    new, n = re.subn(pattern, lambda m: repl, text, count=1, flags=flags)
    if n != 1: raise SystemExit('Template changed - could not find: ' + pattern[:70])
    return new

def lang_css(template_css, lang):
    gfont, stack, rtl = FONTS[lang]
    t = re.sub(r'font-family:[^}]*?sans-serif', 'font-family:' + stack, template_css, count=1)
    if rtl:
        t += ('\n.lesson-content{direction:rtl;text-align:right;line-height:2.1}.lesson-content ul,.lesson-content ol{padding-right:1.4rem;padding-left:0}'
              '\n.lesson-title,.idx-title{direction:rtl;text-align:right}.lp-list a span:nth-child(2){direction:rtl}.lp-cover h3,.lp-hero p,.book-card{unicode-bidi:plaintext}\n')
    return t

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

# ------------------------------------------------------------------ one language
def fit_workbooks(lang):
    fit = os.path.join(HERE, 'fit_marathi_workbooks.py')
    if NOFIT or DRY or not os.path.exists(fit): return
    print('Fitting %s student workbooks to 2 pages (first run only changes the long ones)...' % lang)
    subprocess.run([sys.executable, fit, '--lang=' + lang])

def build_language(lang):
    SRC = os.path.join(SRC_ROOT, 'SundaySchool_' + lang.replace('-', '_'))
    MR = os.path.join(LESSONS, TPL); OUT = os.path.join(LESSONS, lang)
    LANDING_T = os.path.join(SITE, page_of(TPL)); LANDING_O = os.path.join(SITE, page_of(lang))
    for p in (SITE, SRC, MR, LANDING_T):
        if not os.path.exists(p): print('Not found: ' + p); return False
    fit_workbooks(lang)
    books = find_books(SRC)
    if not books: print('No Book-N folders in ' + SRC); return False
    native = INFO[lang][1]; DL = disp(lang)

    land = rd(LANDING_T)
    cards = re.findall(r'(<div class="lp-book" style="([^"]*)" data-title="Book (\d+) ([^"]*)"[^>]*>\s*(<div class="lp-cover">.*?</div>))', land, re.S)
    meta = {}
    for full, style, n, title, cover in cards:
        folder = re.search(r'SundaySchool_Lessons/%s/([^/]+)/lesson-01\.html' % TPL, land[land.find(full):]).group(1)
        meta[int(n)] = dict(style=style, title=title, cover=cover.replace(TPL, lang), folder=folder)
    sys.path.insert(0, HERE)
    import combine_workbooks_international as _cw
    en_t = {n: v[1] for n, v in _cw.BOOKS.items()}
    BOOKWORD = {'Mandarin-Chinese': '第%d册', 'Spanish': 'Libro %d', 'Standard-Arabic': 'الكتاب %d', 'French': 'Livre %d', 'Portuguese': 'Livro %d',
                'Indonesian': 'Buku %d', 'Russian': 'Книга %d', 'German': 'Buch %d', 'Japanese': '第%d巻'}
    nat_t = _cw.BOOK_TITLES[lang.replace('-', '_')]
    for n in meta:
        meta[n]['title'] = '%s %s' % (en_t[n], nat_t[n])
        meta[n]['cover'] = re.sub(r'<small>.*?</small><h3>.*?</h3>', lambda mm: '<small>%s</small><h3>%s</h3>' % (BOOKWORD[lang] % n, nat_t[n]), meta[n]['cover'], count=1)
    if set(meta) != set(books):
        print('Book mismatch: %s landing has %s, %s source has %s' % (TPL, sorted(meta), lang, sorted(books))); return False
    tpl_lesson = rd(os.path.join(MR, meta[1]['folder'], 'lesson-01.html'))
    tpl_index = rd(os.path.join(MR, meta[1]['folder'], 'lesson-index.html'))

    if not DRY:
        os.makedirs(os.path.join(OUT, 'assets'), exist_ok=True)
        for f in os.listdir(os.path.join(MR, 'assets')):
            src = os.path.join(MR, 'assets', f)
            if not os.path.isfile(src): continue
            if f == TPL.lower() + '.css': wr(os.path.join(OUT, 'assets', lang.lower() + '.css'), lang_css(rd(src), lang)); continue
            dst = os.path.join(OUT, 'assets', f)
            if f.lower().endswith(('.css', '.js')): wr(dst, rd(src).replace(TPL, lang).replace(TPL.lower(), lang.lower()))
            else: shutil.copy2(src, dst)
    print('[%s] assets ready' % lang)

    total = 0; pdf_pairs = []; landing_books = []
    for bn in sorted(books):
        m = meta[bn]; lessons = find_lessons(books[bn]); count = len(lessons)
        bt = m['title']; outdir = os.path.join(OUT, m['folder'])
        print('[%s] Book %d: %s - %d lessons' % (lang, bn, bt, count))
        titles = {n: lesson_title(files, en) for n, en, files in lessons}

        items = []
        for n, en, files in lessons:
            ti = titles[n]; srch = ('%d %s %s' % (n, ti, en)).lower()
            items.append('      <li data-search="%s"><a href="lesson-%02d.html" data-lesson="%d" target="_top"><span class="idx-num">%d</span><span class="idx-titles"><span class="idx-title">%s</span></span><i class="bi bi-chevron-right" aria-hidden="true"></i></a></li>' % (html.escape(srch), n, n, n, esc(ti)))
        idx = localise(tpl_index, lang)
        idx = one(r'<title>.*?</title>', '<title>Lesson Index - Book %d: %s | LRM India</title>' % (bn, bt), idx)
        idx = one(r'<h2>.*?</h2>', '<h2><i class="bi bi-journal-text" aria-hidden="true"></i> Book %d: %s <span class="index-count">(%d)</span></h2>' % (bn, bt, count), idx)
        idx = one(r'(<ol class="index-list" id="list">).*?(</ol>)', '<ol class="index-list" id="list">\n' + '\n'.join(items) + '\n  </ol>', idx)
        wr(os.path.join(outdir, 'lesson-index.html'), idx)

        for k, (n, en, files) in enumerate(lessons):
            ti = titles[n]; nn = '%02d' % n; ld = os.path.join(outdir, 'lesson-' + nn)
            spdf = os.path.join(ld, 'workbook-for-student.pdf')
            if 'workbook-for-student' in files:
                if not DRY: os.makedirs(ld, exist_ok=True)
                pdf_pairs.append((files['workbook-for-student'], spdf))
            prev = '<a href="lesson-%02d.html"><i class="bi bi-chevron-left"></i> Previous</a>' % lessons[k - 1][0] if k else '<span><i class="bi bi-chevron-left"></i> Previous</span>'
            nxt = '<a href="lesson-%02d.html">Next <i class="bi bi-chevron-right"></i></a>' % lessons[k + 1][0] if k + 1 < count else '<span>Next <i class="bi bi-chevron-right"></i></span>'

            def conv(kind, skip=False):
                if kind not in files: return '<p>Not available.</p>'
                return blocks_html(docx_root(files[kind]).find(W + 'body'), skip)
            def dl(kind, label=''): return ''
            pdf_here = os.path.exists(spdf) or (not NOPDF and not DRY)
            guide = '<div class="lesson-panel" role="tabpanel" data-panel="guide" hidden>' + dl('teachers-guide') + '<div class="lesson-content">\n' + conv('teachers-guide', True) + '\n<p class="copyright-note" style="margin-top:2rem;padding-top:1rem;border-top:1px solid #e5e5e5;font-size:.85rem;color:#6c757d;">Copyright © Global Recordings Network. Used by permission.</p>\n</div></div>'
            tans = '<div class="lesson-panel" role="tabpanel" data-panel="tans" hidden>' + dl('workbook-for-teacher-with-answer') + '<div class="lesson-content">\n' + conv('workbook-for-teacher-with-answer') + '\n</div></div>'
            if pdf_here:
                student = ('<div class="lesson-panel" role="tabpanel" data-panel="student" hidden><div class="panel-actions"><a class="btn-dl primary" href="lesson-%s/workbook-for-student.pdf" download><i class="bi bi-file-earmark-pdf"></i> Download PDF</a></div><iframe class="pdf-frame" data-src="lesson-%s/workbook-for-student.pdf#view=FitH" title="Workbook for Student – %s"></iframe>\n        <p class="pdf-note">If the workbook does not display on your device, use the <strong>Download PDF</strong> button above.</p></div>' % (nn, nn, html.escape(ti)))
            else:
                student = '<div class="lesson-panel" role="tabpanel" data-panel="student" hidden>' + dl('workbook-for-student') + '<div class="lesson-content">\n' + conv('workbook-for-student') + '\n</div></div>'
            crafts = '<div class="lesson-panel" role="tabpanel" data-panel="crafts" hidden>' + dl('crafts') + '<div class="lesson-content">\n' + conv('crafts') + '\n</div></div>'
            games = '<div class="lesson-panel" role="tabpanel" data-panel="games" hidden>' + dl('games') + '<div class="lesson-content">\n' + conv('games') + '\n</div></div>'

            pg = localise(tpl_lesson, lang)
            pg = one(r'<title>.*?</title>', '<title>Lesson %d: %s – Book %d: %s | %s Sunday School Lessons | LRM India</title>' % (n, esc(ti), bn, bt, DL), pg)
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

        base = 'Resources/SundaySchool_Lessons/%s/%s/' % (lang, m['folder'])
        lis = ''.join('<li><a href="%slesson-%02d.html"><span class="n">%d</span><span>%s</span><span style="display:none">%s</span></a></li>' % (base, n, n, esc(titles[n]), esc(en)) for n, en, f in lessons)
        landing_books.append('      <div class="lp-book" style="%s" data-title="Book %d %s" data-aos="fade-up">\n        %s\n        <div class="lp-meta"><span class="lp-pill">%d lessons</span><a class="lp-start" href="%slesson-%02d.html">Start Lesson %d <i class="bi bi-arrow-right"></i></a></div>\n        <details><summary><span>Browse all %d lessons</span><i class="bi bi-chevron-down"></i></summary><ul class="lp-list">%s</ul></details>\n        <a class="lp-download" href="%sBook-%d-Student-Workbook.pdf" download="Book-%d-Student-Workbook.pdf"><i class="bi bi-file-earmark-pdf"></i><span>Book-%d-Student-Workbook</span><i class="bi bi-download"></i></a>\n      </div>' % (m['style'], bn, bt, m['cover'], count, base, lessons[0][0], lessons[0][0], count, lis, base, bn, bn, bn))
        for g in glob.glob(os.path.join(SRC, 'Book-%d-*-Student-Workbook.pdf' % bn)):   # combined book PDF (combine_workbooks_international.py)
            if not DRY: shutil.copy2(g, os.path.join(outdir, 'Book-%d-Student-Workbook.pdf' % bn))

    if not NOPDF and not DRY:
        print('[%s] Making student-workbook PDFs (a few minutes)...' % lang)
        made = make_pdfs(pdf_pairs)
        have = sum(1 for _, p in pdf_pairs if os.path.exists(p))
        print('[%s] PDFs: %d new, %d of %d present' % (lang, made, have, len(pdf_pairs)))
        for bn in sorted(books):
            outdir = os.path.join(OUT, meta[bn]['folder'])
            for n, en, files in find_lessons(books[bn]):
                if not os.path.exists(os.path.join(outdir, 'lesson-%02d' % n, 'workbook-for-student.pdf')):
                    pth = os.path.join(outdir, 'lesson-%02d.html' % n); t = rd(pth)
                    body = blocks_html(docx_root(files['workbook-for-student']).find(W + 'body'))
                    nn = '%02d' % n
                    t = re.sub(r'<div class="lesson-panel" role="tabpanel" data-panel="student".*?(?=<div class="lesson-panel" role="tabpanel" data-panel="crafts")',
                               lambda mm: '<div class="lesson-panel" role="tabpanel" data-panel="student" hidden><div class="lesson-content">\n%s\n</div></div>\n' % body, t, count=1, flags=re.S)
                    wr(pth, t)
                    print('  no PDF for %s book %d lesson %d - showing the workbook text instead' % (lang, bn, n))

    L = localise(land, lang)
    tt = sum(len(find_lessons(books[b])) for b in books)
    L = one(r'<title>.*?</title>', '<title>Sunday School Lessons - %s | Life Redemption Mission | LRM India</title>' % lang, L)
    L = one(r'<p class="lead">.*?</p>', '<p class="lead">Nine books of Bible lessons in %s (%s), with a Teacher’s Guide, workbooks, crafts and games for every lesson.</p>' % (lang, native), L)
    L = re.sub(r'(<div class="lp-stat"><b>)\d+(</b><small>Lessons</small>)', lambda mm: mm.group(1) + str(tt) + mm.group(2), L, count=1)
    L = re.sub(r'(<div class="lp-books">).*?(</div>\s*<p class="lp-noresult")', lambda mm: '<div class="lp-books">\n' + '\n'.join(landing_books) + '\n        </div>\n        <p class="lp-noresult"', L, count=1, flags=re.S)
    wr(LANDING_O, L)
    print('[%s] landing page: %s  (%d lesson pages)' % (lang, LANDING_O, total))
    return True

# ------------------------------------------------------------------ language lists, in the requested order
SKIP = {'.git', 'node_modules', '_workbook_backup', 'vendor'}
GROUP_LI = re.compile(r'((?:^[ \t]*<li><a href="(?:\.\./)*Christian-Sunday-School-Kids-Children-Lessons-[\w-]+\.html">[\w ]+</a></li>[ \t]*\r?\n)+)', re.M)
ONE_LI = re.compile(r'^([ \t]*)<li><a href="((?:\.\./)*)Christian-Sunday-School-Kids-Children-Lessons-[\w-]+\.html">[\w ]+</a></li>[ \t]*(\r?\n)', re.M)
GROUP_CARD = re.compile(r'((?:^[^\n]*<a class="lang-card" href="Christian-Sunday-School-Kids-Children-Lessons-[\w-]+\.html">[^\n]*\r?\n)+)', re.M)
CARD = '<div class="col-12 col-sm-6 col-lg-4"><a class="lang-card" href="%s"><span class="lc">%s</span><span><h3>%s</h3><p>View all %s</p></span><i class="bi bi-arrow-right-circle go"></i></a></div>'
ROW = re.compile(r'(<div class="res-langs"><span class="lbl">Languages:</span>)((?:<a href="Christian-Sunday-School-Kids-Children-Lessons-[\w-]+\.html">[\w ]+</a>)+)(</div>)')

def reorder_text(t, fname, have):
    langs = [l for l in ORDER if l in have]
    def menu(m):
        first = ONE_LI.match(m.group(1))
        ind, pre, nl = first.group(1), first.group(2), first.group(3)
        return ''.join('%s<li><a href="%s%s">%s</a></li>%s' % (ind, pre, page_of(l), disp(l), nl) for l in langs)
    t = GROUP_LI.sub(menu, t)
    if fname == 'Christian-Sunday-School-Kids-Children-Lessons.html':
        def cards(m):
            nl = '\r\n' if '\r\n' in m.group(1) else '\n'
            return ''.join(CARD % (page_of(l), INFO[l][0], INFO[l][1], disp(l)) + nl for l in langs)
        t = GROUP_CARD.sub(cards, t)
    if fname == 'All-Resources.html':
        t = ROW.sub(lambda m: m.group(1) + ''.join('<a href="%s">%s</a>' % (page_of(l), disp(l)) for l in langs) + m.group(3), t)
    return t

def reorder_menus():
    have = {l for l in ORDER if os.path.exists(os.path.join(SITE, page_of(l)))}
    print('Language lists will show:', ', '.join(l for l in ORDER if l in have))
    changed = 0
    for root, dirs, files in os.walk(SITE):
        dirs[:] = [d for d in dirs if d not in SKIP]
        for f in files:
            if not f.lower().endswith('.html'): continue
            p = os.path.join(root, f)
            try: t = open(p, 'rb').read().decode('utf-8')
            except Exception: print('skipped (not utf-8):', p); continue
            if 'Children-Lessons-' not in t: continue
            n = reorder_text(t, f, have)
            if n != t:
                changed += 1
                if not DRY: open(p, 'wb').write(n.encode('utf-8'))
    print('%s %d pages (language menu / cards / All-Resources row)' % ('Would update' if DRY else 'Updated', changed))

def main():
    if not os.path.exists(SITE): sys.exit('Site not found: ' + SITE)
    if not MENUS_ONLY:
        for lang in WANT:
            if lang not in FONTS: print('Unknown language:', lang); continue
            ok = build_language(lang)
            print('[%s] %s' % (lang, 'DONE' if ok else 'SKIPPED'))
    reorder_menus()
    print('\nFinished. Open Christian-Sunday-School-Kids-Children-Lessons.html to check the new language cards.')

main()
