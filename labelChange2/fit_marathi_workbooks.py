#!/usr/bin/env python3
"""Make every "2. Workbook-For-Student.docx" under D:\\AI_Claude\\SundaySchool_Marathi fit in 2 pages.

Only workbooks that run past 2 pages are touched. Each one is tightened step by step
(slightly smaller font, tighter spacing, slightly narrower margins) until it fits in 2 pages.
Originals are saved first in  D:\\AI_Claude\\SundaySchool_Marathi\\_workbook_backup\\ .

Usage:  python fit_marathi_workbooks.py            (all books)
        python fit_marathi_workbooks.py 1 2        (only Books 1 and 2)
        python fit_marathi_workbooks.py --check    (only report page counts, change nothing)
        python fit_marathi_workbooks.py --lang=Telugu   (same for another language folder; default is Marathi)
Needs Python 3.8+ and Microsoft Word (best for Devanagari) or LibreOffice for counting pages.
"""
import os, re, sys, shutil, subprocess, zipfile, glob, tempfile

LANG = next((a.split('=',1)[1] for a in sys.argv[1:] if a.startswith('--lang=')), 'Marathi')
ROOT = r'D:\AI_Claude\SundaySchool_' + LANG
MAXPAGES = 2
NAME = '2. Workbook-For-Student.docx'
BACKUP = os.path.join(ROOT, '_workbook_backup')

# (font scale, margin twips, max space before/after twips, max line spacing (240 = single))
LEVELS = [
    (1.00, 1134, 120, 259),
    (0.93, 1000, 100, 250),
    (0.88,  900,  80, 245),
    (0.83,  800,  60, 240),
    (0.78,  720,  40, 240),
]

# ---------------------------------------------------------------- page counting
def find_soffice():
    for p in (shutil.which('soffice'), r'C:\Program Files\LibreOffice\program\soffice.exe', r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if p and os.path.exists(p): return p
def word_ok():
    if os.name != 'nt': return False
    r = subprocess.run(['powershell','-NoProfile','-Command','try{$w=New-Object -ComObject Word.Application;$w.Quit();"OK"}catch{"NO"}'], capture_output=True, text=True)
    return 'OK' in r.stdout
USE_WORD = word_ok()
SOFFICE = None if USE_WORD else find_soffice()
if not USE_WORD and not SOFFICE: sys.exit('Need Microsoft Word or LibreOffice to count pages.')
print('Counting pages with', 'Microsoft Word' if USE_WORD else 'LibreOffice')

def count_pages(paths):
    """returns {path: pages}"""
    res = {}
    if not paths: return res
    if USE_WORD:
        tmp = tempfile.mkdtemp()
        lst, out, ps = (os.path.join(tmp, n) for n in ('l.txt','o.txt','c.ps1'))
        open(lst,'w',encoding='utf-8-sig').write('\n'.join(paths))
        open(ps,'w',encoding='utf-8-sig').write(r"""
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$o=New-Object System.Collections.ArrayList
foreach($f in Get-Content -Encoding UTF8 '%s'){ if(-not $f){continue}
  try{ $d=$w.Documents.Open($f,$false,$true); $d.Repaginate(); $n=$d.ComputeStatistics(2); $d.Close($false); [void]$o.Add("$n|$f") }catch{ [void]$o.Add("-1|$f") } }
$w.Quit(); [IO.File]::WriteAllLines('%s',$o,(New-Object Text.UTF8Encoding($true)))""" % (lst, out))
        subprocess.run(['powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',ps])
        for line in open(out,encoding='utf-8-sig').read().splitlines():
            n,p = line.split('|',1); res[p] = int(n)
        shutil.rmtree(tmp, ignore_errors=True)
    else:
        for p in paths:
            tmp = tempfile.mkdtemp()
            subprocess.run([SOFFICE,'--headless','--convert-to','pdf','--outdir',tmp,p], capture_output=True)
            pdfs = glob.glob(os.path.join(tmp,'*.pdf'))
            res[p] = len(re.findall(rb'/Type\s*/Page[^s]', open(pdfs[0],'rb').read())) if pdfs else -1
            shutil.rmtree(tmp, ignore_errors=True)
    return res

# ---------------------------------------------------------------- docx tightening
def tighten_xml(xml, scale, after_max, line_max, is_doc):
    def sz(m):
        v = max(16, int(round(int(m.group(2)) * scale)))
        return f'{m.group(1)}{v}"'
    xml = re.sub(r'(<w:sz w:val=")(\d+)"', sz, xml)
    xml = re.sub(r'(<w:szCs w:val=")(\d+)"', sz, xml)
    def spacing(m):
        tag = m.group(0)
        for a in ('before','after'):
            mm = re.search(rf'w:{a}="(\d+)"', tag)
            if mm and int(mm.group(1)) > after_max: tag = tag.replace(mm.group(0), f'w:{a}="{after_max}"')
        mm = re.search(r'w:line="(\d+)"', tag)
        if mm:
            rule = re.search(r'w:lineRule="(\w+)"', tag)
            if not rule or rule.group(1) == 'auto':
                if int(mm.group(1)) > line_max: tag = tag.replace(mm.group(0), f'w:line="{line_max}"')
            else:
                tag = tag.replace(mm.group(0), f'w:line="{int(int(mm.group(1))*scale)}"')
        return tag
    xml = re.sub(r'<w:spacing [^>]*/>', spacing, xml)
    if is_doc:
        pass
    return xml

def make_variant(src, dst, level):
    scale, margin, after_max, line_max = LEVELS[level]
    zin = zipfile.ZipFile(src)
    zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename in ('word/document.xml','word/styles.xml'):
            x = data.decode('utf-8')
            x = tighten_xml(x, scale, after_max, line_max, item.filename.endswith('document.xml'))
            if item.filename.endswith('document.xml'):
                def pg(m):
                    t = m.group(0)
                    for side in ('top','right','bottom','left'):
                        t = re.sub(rf'w:{side}="(-?\d+)"', lambda k: f'w:{side}="{min(abs(int(k.group(1))), margin)}"', t)
                    return t
                x = re.sub(r'<w:pgMar [^>]*/>', pg, x)
            data = x.encode('utf-8')
        zout.writestr(item, data)
    zout.close(); zin.close()

# ---------------------------------------------------------------- main
check_only = '--check' in sys.argv
books = [int(a) for a in sys.argv[1:] if a.isdigit()]
files = []
for b in sorted(glob.glob(os.path.join(ROOT, 'Book-*'))):
    m = re.match(r'Book-(\d+)-', os.path.basename(b))
    if not m or (books and int(m.group(1)) not in books): continue
    for l in sorted(glob.glob(os.path.join(b, '*')), key=lambda p: int((re.match(r'(\d+)\.', os.path.basename(p)) or [0,0])[1]) if re.match(r'(\d+)\.', os.path.basename(p)) else 0):
        f = os.path.join(l, NAME)
        if os.path.isfile(f): files.append(f)
print('Student workbooks found:', len(files))
pages = count_pages(files)
over = [f for f in files if pages.get(f, 0) > MAXPAGES]
bad = [f for f in files if pages.get(f, -1) < 0]
print(f'Within {MAXPAGES} pages: {len(files)-len(over)-len(bad)}   Longer than {MAXPAGES} pages: {len(over)}   Could not count: {len(bad)}')
for f in bad: print('  could not count (skipped):', f)
if check_only or not over:
    for f in over: print(f'  {pages[f]} pages: {os.path.relpath(f, ROOT)}')
    sys.exit()

# back up originals once
for f in over:
    rel = os.path.relpath(f, ROOT); bk = os.path.join(BACKUP, rel)
    if not os.path.exists(bk):
        os.makedirs(os.path.dirname(bk), exist_ok=True); shutil.copy2(f, bk)
print('Originals of the long ones saved in', BACKUP)

orig = {f: os.path.join(BACKUP, os.path.relpath(f, ROOT)) for f in over}   # always tighten from the original
final = {}
remaining = list(over)
tmpdir = tempfile.mkdtemp()
for lv in range(len(LEVELS)):
    if not remaining: break
    variants = {}
    for f in remaining:
        v = os.path.join(tmpdir, f'{abs(hash(f))}_{lv}.docx'); make_variant(orig[f], v, lv); variants[f] = v
    cnt = count_pages(list(variants.values()))
    nxt = []
    for f in remaining:
        n = cnt.get(variants[f], -1)
        if 0 < n <= MAXPAGES:
            shutil.copy2(variants[f], f); final[f] = (lv, n)
        else:
            nxt.append(f)
    print(f'Step {lv+1}/{len(LEVELS)} (font x{LEVELS[lv][0]}): fixed {len(remaining)-len(nxt)}, still long {len(nxt)}')
    remaining = nxt
shutil.rmtree(tmpdir, ignore_errors=True)
print(f'\nFixed {len(final)} of {len(over)} workbooks.')
if remaining:
    print('Still more than 2 pages even at the smallest step (check these by hand; the original is unchanged):')
    for f in remaining: print('  ', os.path.relpath(f, ROOT))
