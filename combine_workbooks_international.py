#!/usr/bin/env python3
r"""Combine the student workbooks into one PDF per book - Urdu and Odia.

For each book it makes  Book-N-<title>-Student-Workbook.pdf  =  cover page + every lesson's
"2. Workbook-For-Student.docx" (as it is now - nothing is shrunk or changed), with a bookmark per lesson.
Saved in  D:\AI_Claude\SundaySchool_<Language>\   (same place and names as the Gujarati / Marathi ones).
The website is NOT touched.

Usage:  python combine_workbooks.py                   (Urdu and Odia, all 9 books)
        python combine_workbooks.py --lang=Odia       (one language)
        python combine_workbooks.py --book=1,2        (only some books)
Options: --src-root=D:\AI_Claude
Needs Python 3.8+, Microsoft Word (or LibreOffice) to turn the .docx into PDF, and pypdf (installed automatically
if missing; that needs internet once).
"""
import os, re, sys, shutil, zipfile, subprocess, tempfile, glob, html
import xml.etree.ElementTree as ET

def arg(name, default):
    for a in sys.argv[1:]:
        if a.startswith('--' + name + '='): return a.split('=', 1)[1]
    return default

SRC_ROOT = arg('src-root', r'D:\AI_Claude\International')
LANGS = [x.strip() for x in arg('lang', 'Mandarin_Chinese,Spanish,Standard_Arabic,French,Portuguese,Indonesian,Russian,German,Japanese').split(',') if x.strip()]
ONLY = [int(x) for x in arg('book', '').split(',') if x.strip()]
DRY = False
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
INFO = {'Mandarin_Chinese': ('', '中文'), 'Spanish': ('', 'Español'), 'Standard_Arabic': ('', 'العربية'), 'French': ('', 'Français'),
        'Portuguese': ('', 'Português'), 'Indonesian': ('', 'Bahasa Indonesia'), 'Russian': ('', 'Русский'), 'German': ('', 'Deutsch'), 'Japanese': ('', '日本語')}
BOOKS = {1: ('Beginning-with-God', 'Beginning with God'), 2: ('Mighty-Men-of-God', 'Mighty Men of God'), 3: ('Victory-through-God', 'Victory through God'),
         4: ('Servants-of-God', 'Servants of God'), 5: ('On-Trial-for-God', 'On Trial for God'), 6: ('Jesus-Teacher-and-Healer', 'Jesus, Teacher and Healer'),
         7: ('Jesus-Lord-and-Saviour', 'Jesus, Lord and Saviour'), 8: ('Acts-of-the-Holy-Spirit', 'Acts of the Holy Spirit'), 9: ('Good-News', 'Good News')}

def rd(p):
    with open(p, encoding='utf-8') as f: return f.read()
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


BOOK_TITLES = {
    'Mandarin_Chinese': {1: '从神开始', 2: '神的大能之人', 3: '靠神得胜', 4: '神的仆人', 5: '为神受审', 6: '耶稣——教师与医治者', 7: '耶稣——主与救主', 8: '圣灵的作为', 9: '好消息'},
    'Spanish': {1: 'Comenzando con Dios', 2: 'Hombres poderosos de Dios', 3: 'Victoria por medio de Dios', 4: 'Siervos de Dios', 5: 'A juicio por Dios', 6: 'Jesús, Maestro y Sanador', 7: 'Jesús, Señor y Salvador', 8: 'Hechos del Espíritu Santo', 9: 'Buenas Noticias'},
    'Standard_Arabic': {1: 'البداية مع الله', 2: 'رجال الله الأقوياء', 3: 'النصر بالله', 4: 'خدام الله', 5: 'المحاكمة من أجل الله', 6: 'يسوع المعلم والشافي', 7: 'يسوع الرب والمخلص', 8: 'أعمال الروح القدس', 9: 'البشارة'},
    'French': {1: 'Au commencement avec Dieu', 2: 'Des hommes de Dieu puissants', 3: 'La victoire par Dieu', 4: 'Serviteurs de Dieu', 5: 'Mis à l’épreuve pour Dieu', 6: 'Jésus, Maître et Guérisseur', 7: 'Jésus, Seigneur et Sauveur', 8: 'Les Actes du Saint-Esprit', 9: 'La Bonne Nouvelle'},
    'Portuguese': {1: 'Começando com Deus', 2: 'Homens Poderosos de Deus', 3: 'Vitória por meio de Deus', 4: 'Servos de Deus', 5: 'Em Julgamento por Deus', 6: 'Jesus Mestre e Curador', 7: 'Jesus Senhor e Salvador', 8: 'Atos do Espírito Santo', 9: 'Boas-Novas'},
    'Indonesian': {1: 'Memulai bersama Allah', 2: 'Orang-orang Perkasa Allah', 3: 'Kemenangan melalui Allah', 4: 'Hamba-Hamba Allah', 5: 'Diuji demi Allah', 6: 'Yesus, Guru dan Penyembuh', 7: 'Yesus Tuhan dan Juruselamat', 8: 'Kisah Roh Kudus', 9: 'Kabar Baik'},
    'Russian': {1: 'Начало с Богом', 2: 'Могучие мужи Божьи', 3: 'Победа через Бога', 4: 'Слуги Божьи', 5: 'Перед судом за Бога', 6: 'Иисус — Учитель и Целитель', 7: 'Иисус — Господь и Спаситель', 8: 'Деяния Святого Духа', 9: 'Добрая весть'},
    'German': {1: 'Der Anfang mit Gott', 2: 'Mächtige Männer Gottes', 3: 'Sieg durch Gott', 4: 'Diener Gottes', 5: 'Vor Gericht für Gott', 6: 'Jesus, Lehrer und Heiler', 7: 'Jesus, Herr und Retter', 8: 'Taten des Heiligen Geistes', 9: 'Gute Nachricht'},
    'Japanese': {1: '神とともに始まる', 2: '神の勇士たち', 3: '神による勝利', 4: '神のしもべたち', 5: '神のための試練', 6: '教える方、癒やす方イエス', 7: '主であり救い主イエス', 8: '聖霊の働き', 9: '良い知らせ'},
}
DOC_FONT = {'Mandarin_Chinese': 'Microsoft YaHei', 'Spanish': 'Arial', 'Standard_Arabic': 'Arial', 'French': 'Arial', 'Portuguese': 'Arial', 'Indonesian': 'Arial', 'Russian': 'Arial', 'German': 'Arial', 'Japanese': 'Yu Gothic'}
RTL = {'Standard_Arabic'}

def x(s): return html.escape(s, quote=False)

def _r(text, sz, font, bold=False, color=None, rtl=False):
    pr = '<w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s" w:eastAsia="%s"/>' % ((font,) * 4)
    if bold: pr += '<w:b/><w:bCs/>'
    if color: pr += '<w:color w:val="%s"/>' % color
    pr += '<w:sz w:val="%d"/><w:szCs w:val="%d"/>' % (sz, sz)
    if rtl: pr += '<w:rtl/>'
    return '<w:r><w:rPr>%s</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>' % (pr, x(text))

def _p(runs, align='center', before=0, after=0, ind=0, bidi=False):
    return '<w:p><w:pPr>' + ('<w:bidi/>' if bidi else '') + '<w:spacing w:before="%d" w:after="%d"/><w:ind w:left="%d" w:right="%d"/><w:jc w:val="%s"/></w:pPr>%s</w:p>' % (before, after, ind, ind, align, runs)

def cover_docx(path, lang, bn, native, english, items):
    """items: [(n, native title, english title)]. Writes a one-page A4 cover as a plain .docx (no extra libraries)."""
    f = DOC_FONT[lang]; rtl = lang in RTL; RED = 'DC3545'
    W_ = lambda t, sz, **k: _r(t, sz, 'Arial', **k)
    band = ('<w:tbl><w:tblPr><w:tblW w:w="11906" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="400" w:type="dxa"/><w:right w:w="400" w:type="dxa"/></w:tblCellMar></w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="11906"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="5200" w:hRule="atLeast"/></w:trPr>'
            '<w:tc><w:tcPr><w:tcW w:w="11906" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="%s"/><w:vAlign w:val="center"/></w:tcPr>' % RED
            + _p(W_('ABBA SUNDAY SCHOOL', 22, color='FFFFFF'), after=300)
            + _p(W_('BOOK %d' % bn, 22, bold=True, color='FFFFFF'), after=200)
            + _p(_r(native, 68, f, bold=False, color='FFFFFF', rtl=rtl), after=200)
            + _p(W_(english, 28, color='FFFFFF'), after=500)
            + _p(W_('Student Workbook', 22, color='FFFFFF'))
            + '</w:tc></w:tr></w:tbl>')
    head = (_p(_r(INFO[lang][1], 60, f, color=RED, rtl=rtl), before=500, after=100)
            + _p(W_('%s Edition' % lang, 20, bold=True, color=RED), after=60)
            + _p(W_('%d Lessons' % len(items), 18, color='777777'), after=300))
    half = (len(items) + 1) // 2
    def col(sub):
        out = ''
        for n, nat, en in sub:
            out += _p(_r('%d. %s' % (n, nat), 19, f, rtl=rtl), align='left', before=40, bidi=rtl) + _p(W_(en, 15, color='6C757D'), align='left', after=100, bidi=rtl)
        return out or _p('')
    lst = ('<w:tbl><w:tblPr><w:tblW w:w="10400" w:type="dxa"/><w:tblInd w:w="750" w:type="dxa"/>' + ('<w:bidiVisual/>' if rtl else '') + '<w:tblLayout w:type="fixed"/></w:tblPr>'
           '<w:tblGrid><w:gridCol w:w="5200"/><w:gridCol w:w="5200"/></w:tblGrid><w:tr>'
           '<w:tc><w:tcPr><w:tcW w:w="5200" w:type="dxa"/></w:tcPr>%s</w:tc><w:tc><w:tcPr><w:tcW w:w="5200" w:type="dxa"/></w:tcPr>%s</w:tc></w:tr></w:tbl>') % (col(items[:half]), col(items[half:]))
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document %s><w:body>%s%s%s<w:sectPr><w:footerReference w:type="default" r:id="rId1"/>'
           '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="0" w:right="0" w:bottom="1134" w:left="0" w:header="0" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>') % (ns, band, head, lst)
    foot = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr %s><w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="6" w:space="6" w:color="%s"/></w:pBdr><w:ind w:left="750" w:right="750"/><w:jc w:val="center"/></w:pPr>%s</w:p></w:ftr>'
            % (ns, RED, W_('LRM India - lrmindia.org', 16, color='6C757D')))
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>')
    rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    drels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>'
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', ct); z.writestr('_rels/.rels', rels)
        z.writestr('word/document.xml', doc); z.writestr('word/footer1.xml', foot); z.writestr('word/_rels/document.xml.rels', drels)

def pdf_writer():
    try:
        from pypdf import PdfWriter, PdfReader
    except ImportError:
        try:
            from PyPDF2 import PdfWriter, PdfReader
        except ImportError:
            print('  installing pypdf (needed once to join the PDFs)...')
            subprocess.run([sys.executable, '-m', 'pip', 'install', '--quiet', 'pypdf'])
            try: from pypdf import PdfWriter, PdfReader
            except ImportError: return None
    return PdfWriter, PdfReader


def combine(lang):
    SRC = os.path.join(SRC_ROOT, 'SundaySchool_' + lang)
    if not os.path.isdir(SRC): print('Not found: ' + SRC); return
    pw = pdf_writer()
    if not pw: print('pypdf is not available - run:  pip install pypdf'); return
    PdfWriter, PdfReader = pw
    for bn, bdir in sorted(find_books(SRC).items()):
        if ONLY and bn not in ONLY: continue
        key, en_title = BOOKS[bn]
        lessons = find_lessons(bdir)
        tmp = tempfile.mkdtemp(); pairs = []; items = []; parts = []
        for n, en, files in lessons:
            items.append((n, lesson_title(files, en), en))
            if 'workbook-for-student' in files:
                pdf = os.path.join(tmp, 'w%02d.pdf' % n); pairs.append((files['workbook-for-student'], pdf)); parts.append((n, en, pdf))
        cdocx = os.path.join(tmp, 'cover.docx'); cpdf = os.path.join(tmp, 'cover.pdf')
        cover_docx(cdocx, lang, bn, BOOK_TITLES[lang][bn], en_title, items)
        print('[%s] Book %d: converting %d workbooks to PDF...' % (lang, bn, len(pairs)))
        make_pdfs(pairs + [(cdocx, cpdf)])
        if not os.path.exists(cpdf): print('  could not make the cover page (needs Word or LibreOffice)'); shutil.rmtree(tmp, ignore_errors=True); continue
        titles = {n: t for n, t, _e in items}
        w = PdfWriter()
        for pg in PdfReader(cpdf).pages: w.add_page(pg)
        for n, en, pdf in parts:
            if not os.path.exists(pdf): print('  lesson %d: no PDF made - left out' % n); continue
            start = len(w.pages)
            for pg in PdfReader(pdf).pages: w.add_page(pg)
            w.add_outline_item('%d. %s' % (n, titles.get(n, en)), start)
        w.add_metadata({'/Title': '%s - Book %d - %s - Student Workbook' % (lang, bn, en_title), '/Author': 'LRM India'})
        outp = os.path.join(SRC, 'Book-%d-%s-Student-Workbook.pdf' % (bn, key))
        with open(outp, 'wb') as f: w.write(f)
        print('[%s] saved %s  (%d pages)' % (lang, outp, len(w.pages)))
        shutil.rmtree(tmp, ignore_errors=True)

def main():
    for lang in LANGS:
        if lang in BOOK_TITLES: combine(lang)
        else: print('Unknown language:', lang)
    print('\nDone.')

if __name__ == '__main__': main()
