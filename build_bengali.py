#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
build_bengali.py
================
Make every Bengali "Workbook-For-Student.docx" fit EXACTLY 2 pages:

    page 1 = the questions / verses / table
    page 2 = the colouring picture ("ছবিতে রং করো")

How it works
------------
For each Workbook-For-Student.docx found under ROOT, the script tries a ladder of
"layout levels" - from the gentlest (original 12 pt, normal margins) to the
tightest (8.5 pt, narrow margins). Each level changes only:
    * font size            (styles.xml / numbering.xml)
    * line + paragraph spacing
    * page margins
    * picture size         (always fitted inside the page, never enlarged)
It asks Microsoft Word (or LibreOffice) how many pages the result has and keeps the
LEAST-shrunk level that gives 2 pages, found with a binary search. Text is never
changed, only its size/spacing, so the translation stays exactly as it is.

Safe by default
---------------
* The first time a file is touched, the untouched original is copied to
  ROOT\\_original_workbooks\\<same sub-folders>\\...   Re-running always starts from
  that original, so results never "compound".
* A report  build_bengali_report.csv  is written into ROOT.

Requirements
------------
* Python 3.8+  (standard library only for the editing part)
* To COUNT PAGES one of:
    - Microsoft Word on Windows + pywin32      ->  pip install pywin32     (best; has Nirmala UI)
    - LibreOffice ("soffice" on PATH)          ->  Bengali font must be installed

Usage (Windows, from a Command Prompt)
--------------------------------------
    python build_bengali.py
    python build_bengali.py --root "D:\\AI_Claude\\SundaySchool_Bengali"
    python build_bengali.py --only "Book-9"            # only paths containing this text
    python build_bengali.py --dry-run                  # measure only, change nothing
    python build_bengali.py --out-root "D:\\AI_Claude\\Bengali_2page"   # write copies elsewhere
    python build_bengali.py --engine libreoffice
"""
import argparse
import csv
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

DEFAULT_ROOT = r"D:\AI_Claude\SundaySchool_Bengali"
TARGET_NAME = "workbook-for-student.docx"     # matched case-insensitively (endswith)
BACKUP_DIR = "_original_workbooks"
REPORT = "build_bengali_report.csv"

# --------------------------------------------------------------------------
# Layout ladder (gentlest -> tightest).
#   font  : body font size in points
#   line  : line spacing in 240ths of a line (240 = single; never go lower, Bengali
#           vowel signs above/below the line would be clipped)
#   space : multiplier for space-before/after paragraph spacing
#   tb    : top/bottom page margin (twips, 1440 = 2.54 cm)
#   lr    : left/right page margin (twips)
# --------------------------------------------------------------------------
LEVELS = [
    dict(font=12.0, line=278, space=1.00, tb=1440, lr=1440),   # original look
    dict(font=12.0, line=264, space=1.00, tb=1247, lr=1304),
    dict(font=11.5, line=252, space=0.90, tb=1134, lr=1191),
    dict(font=11.0, line=252, space=0.85, tb=1077, lr=1134),
    dict(font=11.0, line=240, space=0.75, tb=1021, lr=1077),
    dict(font=10.5, line=240, space=0.70, tb=964, lr=1021),
    dict(font=10.0, line=240, space=0.60, tb=907, lr=964),
    dict(font=9.5, line=240, space=0.50, tb=850, lr=907),
    dict(font=9.0, line=240, space=0.40, tb=794, lr=850),
    dict(font=8.5, line=240, space=0.30, tb=737, lr=794),
]
SAFETY_TWIPS = 360          # spare room kept at the bottom of the picture page
EMU_PER_TWIP = 635


# ============================ XML editing =================================
def _scale_sz(xml, factor):
    """Scale every <w:sz w:val=..> and <w:szCs w:val=..> by factor."""
    def rep(m):
        v = max(2, int(round(int(m.group(2)) * factor)))
        return '%s%d"/>' % (m.group(1), v)
    return re.sub(r'(<w:(?:sz|szCs) w:val=")(\d+)"\s*/>', rep, xml)


def _set_docdefaults(styles, font_pt, line):
    """Set default font size and line spacing in <w:docDefaults>."""
    m = re.search(r'<w:docDefaults>.*?</w:docDefaults>', styles, re.S)
    if not m:
        return styles
    dd = m.group(0)
    half = int(round(font_pt * 2))
    dd = re.sub(r'(<w:sz w:val=")\d+("/>)', r'\g<1>%d\2' % half, dd)
    dd = re.sub(r'(<w:szCs w:val=")\d+("/>)', r'\g<1>%d\2' % half, dd)
    dd = re.sub(r'w:line="\d+"', 'w:line="%d"' % line, dd)
    return styles[:m.start()] + dd + styles[m.end():]


def _scale_spacing(doc, space, line):
    """Scale w:before / w:after of every paragraph, cap w:line."""
    def rep_sp(m):
        tag = m.group(0)
        def num(attr):
            def f(mm):
                return '%s="%d"' % (attr, int(round(int(mm.group(1)) * space)))
            return f
        tag = re.sub(r'w:before="(\d+)"', num('w:before'), tag)
        tag = re.sub(r'w:after="(\d+)"', num('w:after'), tag)
        tag = re.sub(r'w:line="(\d+)"',
                     lambda mm: 'w:line="%d"' % min(int(mm.group(1)), line)
                     if 'lineRule="auto"' in tag or 'lineRule' not in tag else mm.group(0), tag)
        return tag
    return re.sub(r'<w:spacing [^>]*/>', rep_sp, doc)


def _page_geometry(doc):
    pg = re.search(r'<w:pgSz [^>]*w:w="(\d+)"[^>]*w:h="(\d+)"', doc)
    w, h = (int(pg.group(1)), int(pg.group(2))) if pg else (11906, 16838)
    return w, h


def _set_margins(doc, tb, lr):
    def rep(m):
        tag = m.group(0)
        for k, v in (('top', tb), ('bottom', tb), ('left', lr), ('right', lr)):
            tag = re.sub(r'w:%s="-?\d+"' % k, 'w:%s="%d"' % (k, v), tag)
        # keep header/footer inside the (possibly smaller) margin
        hd = min(708, max(300, tb // 2))
        tag = re.sub(r'w:header="\d+"', 'w:header="%d"' % hd, tag)
        tag = re.sub(r'w:footer="\d+"', 'w:footer="%d"' % hd, tag)
        return tag
    return re.sub(r'<w:pgMar [^>]*/>', rep, doc)


def _split_paragraphs(doc):
    """Return list of (start, end) spans of all <w:p ...>...</w:p> (non-nested)."""
    return [(m.start(), m.end()) for m in re.finditer(r'<w:p(?: [^>]*)?>.*?</w:p>', doc, re.S)]


def _ensure_page_break(doc):
    """Guarantee the picture heading starts page 2 (5 source files lack the break)."""
    if '<w:pageBreakBefore' in doc:
        return doc
    spans = _split_paragraphs(doc)
    for i, (s, e) in enumerate(spans):
        if '<w:drawing' in doc[s:e]:
            if i == 0:
                return doc
            hs, he = spans[i - 1]
            p = doc[hs:he]
            m = re.match(r'(<w:p(?: [^>]*)?>)', p)
            if '<w:pPr>' in p:
                p = p.replace('<w:pPr>', '<w:pPr><w:pageBreakBefore/>', 1)
            elif '<w:pPr/>' in p:
                p = p.replace('<w:pPr/>', '<w:pPr><w:pageBreakBefore/></w:pPr>', 1)
            else:
                p = m.group(1) + '<w:pPr><w:pageBreakBefore/></w:pPr>' + p[m.end():]
            return doc[:hs] + p + doc[he:]
    return doc


def _fit_picture(doc, lvl):
    """Re-size the picture to fit the page area and tidy its paragraph."""
    pw, ph = _page_geometry(doc)
    avail_w = pw - 2 * lvl['lr']
    # room taken on page 2 by the heading line above the picture
    head_h = int(lvl['font'] * 20 * 1.9) + int(160 * lvl['space'])
    avail_h = ph - 2 * lvl['tb'] - head_h - SAFETY_TWIPS

    spans = _split_paragraphs(doc)
    out, last = [], 0
    for (s, e) in spans:
        p = doc[s:e]
        if '<w:drawing' not in p:
            continue
        m = re.search(r'<wp:extent cx="(\d+)" cy="(\d+)"\s*/>', p)
        if not m:
            continue
        cx, cy = int(m.group(1)), int(m.group(2))
        scale = min(1.0, avail_w * EMU_PER_TWIP / cx, avail_h * EMU_PER_TWIP / cy)
        ncx, ncy = int(cx * scale), int(cy * scale)
        p = re.sub(r'(<wp:extent cx=")\d+(" cy=")\d+(")', r'\g<1>%d\g<2>%d\3' % (ncx, ncy), p)
        p = re.sub(r'(<a:ext cx=")\d+(" cy=")\d+(")', r'\g<1>%d\g<2>%d\3' % (ncx, ncy), p)
        # centred, no indent, single line spacing, no extra space (inline picture
        # on a 1.16-spaced line would otherwise grow the line and spill to page 3)
        newppr = ('<w:pPr><w:keepLines/><w:spacing w:before="0" w:after="0" '
                  'w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>')
        if re.search(r'<w:pPr>.*?</w:pPr>', p, re.S):
            p = re.sub(r'<w:pPr>.*?</w:pPr>', newppr, p, count=1, flags=re.S)
        elif '<w:pPr/>' in p:
            p = p.replace('<w:pPr/>', newppr, 1)
        else:
            mm = re.match(r'<w:p(?: [^>]*)?>', p)
            p = mm.group(0) + newppr + p[mm.end():]
        out.append(doc[last:s]); out.append(p); last = e
    out.append(doc[last:])
    doc = ''.join(out)

    # delete empty paragraphs that follow the picture (they would spill onto page 3)
    k = doc.rfind('</w:drawing>')
    if k != -1:
        tail_start = doc.find('</w:p>', k) + len('</w:p>')
        sect = doc.find('<w:sectPr', tail_start)
        if sect != -1:
            tail = doc[tail_start:sect]
            kept = []
            for pm in re.finditer(r'<w:p(?: [^>]*)?>.*?</w:p>|<w:p(?: [^>]*)?/>', tail, re.S):
                if '<w:t' in pm.group(0) or '<w:drawing' in pm.group(0) or '<w:tbl' in pm.group(0):
                    kept.append(pm.group(0))
            doc = doc[:tail_start] + ''.join(kept) + doc[sect:]
    return doc


def build_variant(parts, lvl):
    """parts = dict(name -> text) of the xml files we edit. Returns edited copies."""
    f = lvl['font'] / 12.0
    doc = parts['word/document.xml']
    doc = _ensure_page_break(doc)
    doc = _scale_sz(doc, f)
    doc = _scale_spacing(doc, lvl['space'], lvl['line'])
    doc = _set_margins(doc, lvl['tb'], lvl['lr'])
    doc = _fit_picture(doc, lvl)
    new = {'word/document.xml': doc}

    st = parts.get('word/styles.xml')
    if st is not None:
        st = _scale_sz(st, f)                                   # every style's own size
        st = _set_docdefaults(st, lvl['font'], lvl['line'])      # defaults (12 pt)
        st = re.sub(r'w:line="(\d+)"',
                    lambda m: 'w:line="%d"' % min(int(m.group(1)), lvl['line']), st)
        new['word/styles.xml'] = st
    nm = parts.get('word/numbering.xml')
    if nm is not None:
        new['word/numbering.xml'] = _scale_sz(nm, f)             # bullet / number size
    return new


EDITED = ('word/document.xml', 'word/styles.xml', 'word/numbering.xml')


def load_parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n).decode('utf-8') for n in EDITED if n in z.namelist()}


def write_variant(src, dst, new_parts):
    """Copy src docx to dst replacing the edited xml parts."""
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            data = zi.read(item.filename)
            if item.filename in new_parts:
                data = new_parts[item.filename].encode('utf-8')
            zo.writestr(item, data)


# ============================ page counting ===============================
class WordEngine:
    name = 'word'

    def __init__(self):
        import win32com.client                                   # noqa
        self._win32 = win32com.client
        self.app = None
        self._start()

    def _start(self):
        self.app = self._win32.DispatchEx('Word.Application')
        self.app.Visible = False
        self.app.DisplayAlerts = 0

    def pages(self, path):
        for attempt in (1, 2):
            try:
                doc = self.app.Documents.Open(FileName=os.path.abspath(path), ReadOnly=True,
                                              AddToRecentFiles=False, Visible=False,
                                              ConfirmConversions=False)
                try:
                    doc.Repaginate()
                    n = int(doc.ComputeStatistics(2))            # wdStatisticPages
                finally:
                    doc.Close(False)
                return n
            except Exception:
                if attempt == 2:
                    raise
                try:
                    self.app.Quit()
                except Exception:
                    pass
                self._start()

    def close(self):
        try:
            self.app.Quit()
        except Exception:
            pass


class LibreOfficeEngine:
    name = 'libreoffice'

    def __init__(self):
        self.exe = shutil.which('soffice') or shutil.which('soffice.exe') or shutil.which('libreoffice')
        if not self.exe:
            for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
                if os.path.exists(c):
                    self.exe = c
        if not self.exe:
            raise RuntimeError('LibreOffice (soffice) not found')

    def pages(self, path):
        out = tempfile.mkdtemp(prefix='bn_lo_')
        try:
            subprocess.run([self.exe, '--headless', '--convert-to', 'pdf', '--outdir', out,
                            os.path.abspath(path)], stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, timeout=180, check=False)
            pdf = os.path.join(out, os.path.splitext(os.path.basename(path))[0] + '.pdf')
            return _pdf_pages(pdf)
        finally:
            shutil.rmtree(out, ignore_errors=True)

    def close(self):
        pass


def _pdf_pages(pdf):
    try:
        from pypdf import PdfReader                              # noqa
        return len(PdfReader(pdf).pages)
    except Exception:
        pass
    exe = shutil.which('pdfinfo')
    if exe:
        r = subprocess.run([exe, pdf], capture_output=True, text=True)
        m = re.search(r'Pages:\s+(\d+)', r.stdout)
        if m:
            return int(m.group(1))
    data = open(pdf, 'rb').read()
    n = len(re.findall(rb'/Type\s*/Page(?![s\w])', data))
    if n:
        return n
    raise RuntimeError('cannot count pages in ' + pdf)


def make_engine(choice):
    errs = []
    order = {'word': ['word'], 'libreoffice': ['libreoffice'], 'auto': ['word', 'libreoffice']}[choice]
    for o in order:
        try:
            return WordEngine() if o == 'word' else LibreOfficeEngine()
        except Exception as ex:                                  # noqa
            errs.append('%s: %s' % (o, ex))
    sys.exit('No page-counting engine available.\n  ' + '\n  '.join(errs) +
             '\nInstall Microsoft Word + "pip install pywin32", or LibreOffice.')


# ============================== main loop =================================
def find_files(root, only):
    res = []
    for d, dirs, files in os.walk(root):
        dirs[:] = [x for x in dirs if x != BACKUP_DIR]
        for fn in files:
            if fn.lower().endswith(TARGET_NAME) and not fn.startswith('~$'):
                p = os.path.join(d, fn)
                if only and only.lower() not in p.lower():
                    continue
                res.append(p)
    return sorted(res)


def solve(engine, src, tmpdir):
    """Binary-search the gentlest level that gives <= 2 pages. Returns (level, pages)."""
    parts = load_parts(src)
    cache = {}

    def pages_at(i):
        if i not in cache:
            tmp = os.path.join(tmpdir, 'cand_%d.docx' % i)
            write_variant(src, tmp, build_variant(parts, LEVELS[i]))
            cache[i] = engine.pages(tmp)
        return cache[i]

    lo, hi = 0, len(LEVELS) - 1
    if pages_at(0) <= 2:
        return 0, cache[0]
    if pages_at(hi) > 2:
        return hi, cache[hi]                                     # cannot fit even at the tightest
    while hi - lo > 1:
        mid = (lo + hi) // 2
        if pages_at(mid) <= 2:
            hi = mid
        else:
            lo = mid
    return hi, cache[hi]


def main():
    ap = argparse.ArgumentParser(description='Fit every Bengali Workbook-For-Student.docx on 2 pages.')
    ap.add_argument('--root', default=DEFAULT_ROOT, help='folder holding the 9 Book-* folders')
    ap.add_argument('--out-root', default=None, help='write results here instead of in place')
    ap.add_argument('--engine', choices=['auto', 'word', 'libreoffice'], default='auto')
    ap.add_argument('--only', default=None, help='process only paths containing this text')
    ap.add_argument('--dry-run', action='store_true', help='measure only, write nothing')
    ap.add_argument('--no-backup', action='store_true', help='do not keep originals (not advised)')
    a = ap.parse_args()

    root = os.path.abspath(a.root)
    if not os.path.isdir(root):
        sys.exit('Folder not found: ' + root)
    files = find_files(root, a.only)
    if not files:
        sys.exit('No Workbook-For-Student.docx found under ' + root)
    engine = make_engine(a.engine)
    print('Engine: %s | files: %d | root: %s' % (engine.name, len(files), root))
    if engine.name == 'libreoffice':
        print('NOTE: LibreOffice needs a Bengali font (e.g. Nirmala UI / Noto Sans Bengali) '
              'or the page counts will not match Word.')

    tmpdir = tempfile.mkdtemp(prefix='bn_fit_')
    rows, bad = [], 0
    try:
        for n, path in enumerate(files, 1):
            rel = os.path.relpath(path, root)
            backup = os.path.join(root, BACKUP_DIR, rel)
            src = backup if os.path.exists(backup) else path     # always start from the original
            try:
                lvl, pg = solve(engine, src, tmpdir)
                ok = pg <= 2
                status = 'OK' if ok else 'STILL %d PAGES' % pg
                if not ok:
                    bad += 1
                if not a.dry_run:
                    if a.out_root:
                        dst = os.path.join(os.path.abspath(a.out_root), rel)
                    else:
                        dst = path
                        if not a.no_backup and not os.path.exists(backup):
                            os.makedirs(os.path.dirname(backup), exist_ok=True)
                            shutil.copy2(path, backup)
                    os.makedirs(os.path.dirname(dst), exist_ok=True)
                    tmp_out = os.path.join(tmpdir, 'final.docx')
                    write_variant(src, tmp_out, build_variant(load_parts(src), LEVELS[lvl]))
                    shutil.copyfile(tmp_out, dst)
                L = LEVELS[lvl]
                print('[%3d/%d] %-8s level %d (%.1f pt, margins %d/%d)  %s'
                      % (n, len(files), status, lvl, L['font'], L['tb'], L['lr'], rel))
                rows.append([rel, lvl, L['font'], L['line'], L['tb'], L['lr'], pg, status])
            except Exception as ex:                              # noqa
                bad += 1
                print('[%3d/%d] ERROR    %s : %s' % (n, len(files), rel, ex))
                rows.append([rel, '', '', '', '', '', '', 'ERROR ' + str(ex)])
    finally:
        engine.close()
        shutil.rmtree(tmpdir, ignore_errors=True)

    if not a.dry_run:
        rep = os.path.join(a.out_root or root, REPORT)
        os.makedirs(os.path.dirname(rep), exist_ok=True)
        with open(rep, 'w', newline='', encoding='utf-8-sig') as fh:
            w = csv.writer(fh)
            w.writerow(['file', 'level', 'font_pt', 'line', 'margin_tb', 'margin_lr', 'pages', 'status'])
            w.writerows(rows)
        print('Report:', rep)
    lv = [r[1] for r in rows if r[1] != '']
    if lv:
        print('Done. %d files, %d unchanged-look (level 0), %d tightened, %d problems.'
              % (len(files), sum(1 for x in lv if x == 0), sum(1 for x in lv if x > 0), bad))
    if bad:
        print('Files marked STILL/ERROR need a manual look (e.g. very long text).')


if __name__ == '__main__':
    main()
