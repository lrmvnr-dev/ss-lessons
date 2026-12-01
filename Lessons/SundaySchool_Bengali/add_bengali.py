#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
add_bengali.py  -  adds BENGALI to  Resources > Sunday School Lessons  (as the last language).

What it does (safe to run again and again):
  1. Copies every lesson's Word files from  D:\\AI_Claude\\SundaySchool_Bengali  into the website:
        Resources/SundaySchool_Lessons/Bengali/Book-N-.../lesson-NN/<teachers-guide|crafts|games|...>.docx
  2. (optional, needs Microsoft Word + pywin32) exports  workbook-for-student.pdf  for every lesson
        - the same PDF preview the other languages have.  Use --no-pdf to skip.
  3. Builds all Bengali web pages exactly like the Hindi ones:
        lesson-NN.html (226 lessons), lesson-index.html for every book,
        Bengali/assets/*, and  Christian-Sunday-School-Kids-Children-Lessons-Bengali.html
  4. Adds a Bengali card on  Christian-Sunday-School-Kids-Children-Lessons.html
  5. Adds  "Bengali"  as the LAST item of  Resources > Sunday School Lessons  in the menu of EVERY page.

Needs only Python 3.8+ (standard library).  PDF export additionally needs:  pip install pywin32  + MS Word.

Usage (Windows, from any folder):
    python add_bengali.py
    python add_bengali.py --no-pdf                (skip the Word -> PDF step)
    python add_bengali.py --only-nav              (only the menu / landing-card changes)
    python add_bengali.py --site "D:\\...\\lrmindia" --src "D:\\AI_Claude\\SundaySchool_Bengali"
"""
import argparse
import html
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

DEFAULT_SITE = r"D:\Paul\Ministry\LRM\Website\webProject\lrmindia"
DEFAULT_SRC = r"D:\AI_Claude\SundaySchool_Bengali"

LANG = "Bengali"
LANG_NATIVE = "বাংলা"
LESSONS_REL = Path("Resources") / "SundaySchool_Lessons"
LANDING_NAME = "Christian-Sunday-School-Kids-Children-Lessons-Bengali.html"
TEMPLATE_LANGS = ["Hindi", "Tamil", "Telugu", "Kannada", "Malayalam", "English"]

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def q(ns, tag):
    return "{%s}%s" % (ns, tag)


def log(*a):
    print(*a, flush=True)


# ----------------------------------------------------------------------------------------
#  Bengali names for the nine books (English cover titles are kept on the cards, as in Hindi)
# ----------------------------------------------------------------------------------------
BOOK_EN = {
    1: "Beginning with God", 2: "Mighty Men of God", 3: "Victory through God",
    4: "Servants of God", 5: "On Trial for God", 6: "Jesus Teacher and Healer",
    7: "Jesus Lord and Saviour", 8: "Acts of the Holy Spirit", 9: "Good News",
}

# ----------------------------------------------------------------------------------------
#  DOCX  ->  HTML  (small, dependency-free converter good enough for these lesson files)
# ----------------------------------------------------------------------------------------


class Docx:
    def __init__(self, path):
        self.path = Path(path)
        self.z = zipfile.ZipFile(str(path))
        self.doc = ET.fromstring(self.z.read("word/document.xml"))
        self.rels = {}
        try:
            for rel in ET.fromstring(self.z.read("word/_rels/document.xml.rels")):
                self.rels[rel.get("Id")] = (rel.get("Target"), rel.get("TargetMode"))
        except KeyError:
            pass
        self.numfmt = {}
        try:
            self._load_numbering()
        except KeyError:
            pass
        self.images = []  # (zip name, file name)

    def _load_numbering(self):
        root = ET.fromstring(self.z.read("word/numbering.xml"))
        abstract = {}
        for an in root.findall(q(W, "abstractNum")):
            aid = an.get(q(W, "abstractNumId"))
            lv = {}
            for l in an.findall(q(W, "lvl")):
                f = l.find(q(W, "numFmt"))
                lv[l.get(q(W, "ilvl"))] = f.get(q(W, "val")) if f is not None else "decimal"
            abstract[aid] = lv
        for n in root.findall(q(W, "num")):
            a = n.find(q(W, "abstractNumId"))
            if a is not None:
                self.numfmt[n.get(q(W, "numId"))] = abstract.get(a.get(q(W, "val")), {})

    def close(self):
        self.z.close()

    # ---- helpers
    def paragraphs_text(self):
        out = []
        body = self.doc.find(q(W, "body"))
        for p in body.iter(q(W, "p")):
            t = "".join(x.text or "" for x in p.iter(q(W, "t"))).strip()
            if t:
                out.append(t)
        return out

    def first_texts(self, n=3):
        return self.paragraphs_text()[:n]

    # ---- conversion
    def to_html(self, img_prefix, img_dir):
        """img_prefix: URL prefix for <img src>; img_dir: folder on disk to extract pictures to."""
        self.img_prefix = img_prefix
        self.img_dir = Path(img_dir)
        self.img_count = 0
        body = self.doc.find(q(W, "body"))
        blocks = []  # (kind, html, meta)
        for el in list(body):
            if el.tag == q(W, "p"):
                blocks.append(self._para(el))
            elif el.tag == q(W, "tbl"):
                blocks.append(("table", self._table(el), None))
        return blocks

    def _para(self, p):
        ppr = p.find(q(W, "pPr"))
        style = ""
        numid = ilvl = None
        align = ""
        ind = 0
        if ppr is not None:
            ps = ppr.find(q(W, "pStyle"))
            if ps is not None:
                style = ps.get(q(W, "val")) or ""
            npr = ppr.find(q(W, "numPr"))
            if npr is not None:
                ni = npr.find(q(W, "numId"))
                il = npr.find(q(W, "ilvl"))
                if ni is not None and ni.get(q(W, "val")) not in (None, "0"):
                    numid = ni.get(q(W, "val"))
                    ilvl = il.get(q(W, "val")) if il is not None else "0"
            jc = ppr.find(q(W, "jc"))
            if jc is not None:
                align = jc.get(q(W, "val")) or ""
            ie = ppr.find(q(W, "ind"))
            if ie is not None:
                try:
                    ind = int(ie.get(q(W, "left")) or ie.get(q(W, "start")) or 0)
                except ValueError:
                    ind = 0
        inner, has_img, plain = self._runs(p)
        m = re.match(r"(?i)heading\s*(\d)", style.replace(" ", ""))
        if not plain.strip() and not has_img:
            return ("empty", "", None)
        if m:
            lvl = min(int(m.group(1)) + 1, 4)
            return ("heading", "<h%d>%s</h%d>" % (lvl, inner, lvl), plain)
        if numid is not None:
            fmt = self.numfmt.get(numid, {}).get(ilvl or "0", "bullet")
            kind = "ul" if fmt in ("bullet", "none") else "ol"
            return ("li", "<li>%s</li>" % inner, kind)
        attrs = ""
        if align in ("center", "right"):
            attrs = ' style="text-align:%s"' % align
        elif ind >= 360:
            attrs = ' style="margin-left:%.1frem"' % min(ind / 360.0 * 0.9, 4)
        return ("p", "<p%s>%s</p>" % (attrs, inner), plain)

    def _runs(self, p):
        parts = []
        plain = []
        has_img = [False]

        def walk(node, link=None):
            for ch in node:
                tag = ch.tag
                if tag == q(MC, "AlternateContent"):
                    choice = ch.find(q(MC, "Choice"))
                    if choice is not None:
                        walk(choice, link)
                    continue
                if tag == q(MC, "Fallback"):
                    continue
                if tag == q(W, "hyperlink"):
                    href = None
                    rid = ch.get(q(R, "id"))
                    if rid and rid in self.rels and self.rels[rid][1] == "External":
                        href = self.rels[rid][0]
                    if href:
                        parts.append('<a href="%s" target="_blank" rel="noopener noreferrer">' % html.escape(href, True))
                        walk(ch, href)
                        parts.append("</a>")
                    else:
                        walk(ch, link)
                elif tag == q(W, "r"):
                    self._run(ch, parts, plain, has_img)
                elif tag in (q(W, "ins"), q(W, "smartTag"), q(W, "sdt"), q(W, "sdtContent"), q(W, "fldSimple")):
                    walk(ch, link)

        walk(p)
        return "".join(parts), has_img[0], "".join(plain)

    def _run(self, r, parts, plain, has_img):
        rpr = r.find(q(W, "rPr"))
        bold = ital = und = False
        if rpr is not None:
            b = rpr.find(q(W, "b"))
            if b is not None and (b.get(q(W, "val")) or "1") not in ("0", "false", "off"):
                bold = True
            i = rpr.find(q(W, "i"))
            if i is not None and (i.get(q(W, "val")) or "1") not in ("0", "false", "off"):
                ital = True
            u = rpr.find(q(W, "u"))
            if u is not None and (u.get(q(W, "val")) or "single") not in ("none", "0"):
                und = True
        buf = []
        for ch in r:
            if ch.tag == q(W, "t"):
                buf.append(html.escape(ch.text or "", False))
                plain.append(ch.text or "")
            elif ch.tag == q(W, "tab"):
                buf.append("&emsp;")
                plain.append(" ")
            elif ch.tag in (q(W, "br"), q(W, "cr")):
                if ch.get(q(W, "type")) != "page":
                    buf.append("<br>")
                    plain.append(" ")
            elif ch.tag == q(W, "noBreakHyphen"):
                buf.append("&#8209;")
                plain.append("-")
            elif ch.tag in (q(W, "drawing"), q(W, "pict")):
                img = self._image(ch)
                if img:
                    buf.append(img)
                    has_img[0] = True
        s = "".join(buf)
        if not s:
            return
        if und:
            s = "<u>%s</u>" % s
        if ital:
            s = "<em>%s</em>" % s
        if bold:
            s = "<strong>%s</strong>" % s
        parts.append(s)

    def _image(self, drawing):
        blip = None
        for e in drawing.iter():
            if e.tag == q(A, "blip"):
                blip = e
                break
            if e.tag.endswith("}imagedata"):
                blip = e
                break
        if blip is None:
            return ""
        rid = blip.get(q(R, "embed")) or blip.get(q(R, "id"))
        if not rid or rid not in self.rels:
            return ""
        target = self.rels[rid][0]
        zname = "word/" + target.lstrip("/") if not target.startswith("/") else target.lstrip("/")
        zname = os.path.normpath(zname).replace("\\", "/")
        if zname not in self.z.namelist():
            return ""
        ext = os.path.splitext(zname)[1].lower()
        if ext in (".emf", ".wmf"):
            return ""  # browsers cannot show these
        self.img_count += 1
        fname = os.path.basename(zname)
        self.img_dir.mkdir(parents=True, exist_ok=True)
        with open(str(self.img_dir / fname), "wb") as f:
            f.write(self.z.read(zname))
        style = "max-width:100%;height:auto"
        for e in drawing.iter(q(WP, "extent")):
            try:
                cx = int(e.get("cx"))
                style = "width:%.2fin;max-width:100%%;height:auto" % (cx / 914400.0)
            except (TypeError, ValueError):
                pass
            break
        return '<img src="%s%s" alt="" style="%s" loading="lazy">' % (self.img_prefix, html.escape(fname, True), style)

    def _table(self, tbl):
        rows = []
        for tr in tbl.findall(q(W, "tr")):
            trpr = tr.find(q(W, "trPr"))
            is_head = trpr is not None and trpr.find(q(W, "tblHeader")) is not None
            cells = []
            for tc in tr.findall(q(W, "tc")):
                tcpr = tc.find(q(W, "tcPr"))
                span = 1
                vmerge_cont = False
                if tcpr is not None:
                    gs = tcpr.find(q(W, "gridSpan"))
                    if gs is not None:
                        try:
                            span = int(gs.get(q(W, "val")))
                        except (TypeError, ValueError):
                            span = 1
                    vm = tcpr.find(q(W, "vMerge"))
                    if vm is not None and (vm.get(q(W, "val")) or "continue") == "continue":
                        vmerge_cont = True
                if vmerge_cont:
                    continue
                inner = []
                lst = None
                for el in tc:
                    if el.tag == q(W, "p"):
                        kind, h, meta = self._para(el)
                        if kind == "empty":
                            continue
                        if kind == "li":
                            if lst != meta:
                                if lst:
                                    inner.append("</%s>" % lst)
                                inner.append("<%s>" % meta)
                                lst = meta
                            inner.append(h)
                        else:
                            if lst:
                                inner.append("</%s>" % lst)
                                lst = None
                            inner.append(h)
                    elif el.tag == q(W, "tbl"):
                        if lst:
                            inner.append("</%s>" % lst)
                            lst = None
                        inner.append(self._table(el))
                if lst:
                    inner.append("</%s>" % lst)
                tag = "th" if is_head else "td"
                cells.append("<%s%s>%s</%s>" % (tag, ' colspan="%d"' % span if span > 1 else "", "".join(inner), tag))
            rows.append("<tr>%s</tr>" % "".join(cells))
        return "<table>\n%s\n</table>" % "\n".join(rows)


def blocks_to_html(blocks, strip_title_block=False):
    """blocks from Docx.to_html -> html string.  Joins list items into <ul>/<ol>."""
    blocks = [b for b in blocks]
    if strip_title_block:
        # drop the "Lesson N / title / subtitle" lines that sit before the first table/heading
        first = None
        for i, b in enumerate(blocks):
            if b[0] in ("table", "heading", "li"):
                first = i
                break
        if first is not None:
            lead = [b for b in blocks[:first] if b[0] != "empty"]
            if 0 < len(lead) <= 4 and all(b[0] == "p" for b in lead):
                blocks = blocks[first:]
    out = []
    lst = None
    for kind, h, meta in blocks:
        if kind == "empty":
            continue
        if kind == "li":
            if lst != meta:
                if lst:
                    out.append("</%s>" % lst)
                out.append("<%s>" % meta)
                lst = meta
            out.append(h)
            continue
        if lst:
            out.append("</%s>" % lst)
            lst = None
        out.append(h)
    if lst:
        out.append("</%s>" % lst)
    return "\n".join(out)


# ----------------------------------------------------------------------------------------
#  file helpers
# ----------------------------------------------------------------------------------------
def read(p):
    with open(str(p), "rb") as f:
        return f.read().decode("utf-8")


def write(p, text):
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(str(p), "wb") as f:
        f.write(text.encode("utf-8"))


def num_of(name):
    m = re.match(r"\s*(\d+)", name)
    return int(m.group(1)) if m else None


KIND_PATTERNS = [
    ("guide", re.compile(r"teacher.?s.?guide", re.I), "teachers-guide"),
    ("tans", re.compile(r"workbook.?for.?teacher", re.I), "workbook-for-teacher-with-answer"),
    ("student", re.compile(r"workbook.?for.?student", re.I), "workbook-for-student"),
    ("crafts", re.compile(r"crafts", re.I), "crafts"),
    ("games", re.compile(r"games", re.I), "games"),
]


def classify(fname):
    for kind, rx, out in KIND_PATTERNS:
        if rx.search(fname):
            return kind, out
    return None, None


# ----------------------------------------------------------------------------------------
#  1. discover the Bengali lessons
# ----------------------------------------------------------------------------------------
def discover(src, lessons_root):
    books = []
    for bd in sorted(Path(src).iterdir(), key=lambda p: (num_of(p.name.replace("Book-", "")) or 99, p.name)):
        m = re.match(r"Book-(\d+)-", bd.name)
        if not bd.is_dir() or not m:
            continue
        b = int(m.group(1))
        site_name = None
        for lang in TEMPLATE_LANGS:
            hits = sorted((lessons_root / lang).glob("Book-%d-*" % b))
            if hits:
                site_name = hits[0].name
                break
        if not site_name:
            site_name = bd.name
        lessons = []
        for ld in bd.iterdir():
            if not ld.is_dir():
                continue
            mm = re.match(r"\s*(\d+)\.\s*(.*)$", ld.name)
            if not mm:
                continue
            files = {}
            for f in ld.iterdir():
                if f.suffix.lower() == ".docx" and not f.name.startswith("~$"):
                    kind, out = classify(f.name)
                    if kind:
                        files[kind] = (f, out)
            lessons.append({"n": int(mm.group(1)), "en": mm.group(2).strip(), "dir": ld, "files": files})
        lessons.sort(key=lambda x: x["n"])
        books.append({"b": b, "src": bd, "site": site_name, "en": BOOK_EN.get(b, ""), "lessons": lessons})
    return books


def lesson_title(lz):
    """Bengali lesson title from the Word files."""
    cands = []
    for kind in ("tans", "student"):
        if kind in lz["files"]:
            try:
                d = Docx(lz["files"][kind][0])
                t = d.first_texts(1)
                d.close()
                if t:
                    m = re.match(r"^\s*[^\d:：]*\d+\s*[:：\-–]\s*(.+)$", t[0])
                    if m:
                        cands.append(m.group(1).strip())
            except Exception:
                pass
    if cands:
        return cands[0]
    if "guide" in lz["files"]:
        try:
            d = Docx(lz["files"]["guide"][0])
            t = d.first_texts(2)
            d.close()
            if len(t) >= 2:
                return t[1].strip()
        except Exception:
            pass
    return lz["en"]


# ----------------------------------------------------------------------------------------
#  2. lesson pages
# ----------------------------------------------------------------------------------------
COPYRIGHT = ('<p class="copyright-note" style="margin-top:2rem;padding-top:1rem;border-top:1px solid #e5e5e5;'
             'font-size:.85rem;color:#6c757d;">Copyright © Global Recordings Network. Used by permission.</p>')

PANEL_ORDER = ["guide", "tans", "student", "crafts", "games"]


def find_template(lessons_root, site_book, n):
    for lang in TEMPLATE_LANGS:
        p = lessons_root / lang / site_book / ("lesson-%02d.html" % n)
        if p.exists():
            return lang, p
    # fall back to any lesson of that book (page chrome is identical)
    for lang in TEMPLATE_LANGS:
        hits = sorted((lessons_root / lang / site_book).glob("lesson-[0-9][0-9].html"))
        if hits:
            return lang, hits[0]
    return None, None


def localise(htm, tlang):
    """turn a page of language `tlang` into a Bengali page shell (the site menu is NOT touched here)."""
    htm = htm.replace(tlang + " Sunday School Lessons", LANG + " Sunday School Lessons")
    htm = htm.replace("Sunday School Lessons (%s)" % tlang, "Sunday School Lessons (%s)" % LANG)
    # breadcrumb link and the "All books" link of the index page (never the menu)
    htm = re.sub(r'Children-Lessons-%s\.html("[^>]*>(?:Sunday School Lessons \(|<i class="bi bi-arrow-left"></i> All books))' % tlang,
                 r"Children-Lessons-%s.html\1" % LANG, htm)
    htm = htm.replace("SundaySchool_Lessons/%s/" % tlang, "SundaySchool_Lessons/%s/" % LANG)
    htm = re.sub(r"Noto\+Sans\+(?!Bengali)[A-Za-z]+(?=:wght)", "Noto+Sans+Bengali", htm)
    htm = re.sub(r"assets/(?:hindi|tamil|telugu|kannada|malayalam|english)\.css", "assets/bengali.css", htm)
    if "assets/bengali.css" not in htm:
        htm = re.sub(r'(<link href="\.\./assets/lessonbook\.css" rel="stylesheet">)',
                     r'\1\n  <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Bengali:wght@400;500;600;700&display=swap" rel="stylesheet">\n  <link href="../assets/bengali.css" rel="stylesheet">',
                     htm, count=1)
    return htm


def build_panels(lz, book, rel_dir, pdf_ok, title):
    lesson_url = "lesson-%02d" % lz["n"]
    panels = []
    for kind in PANEL_ORDER:
        f = lz["files"].get(kind)
        if kind == "student":
            if not f:
                body = '<div class="lesson-content"><p>This material is not available yet.</p></div>'
                panels.append('<div class="lesson-panel" role="tabpanel" data-panel="student" hidden>%s</div>' % body)
                continue
            base = "%s/workbook-for-student" % lesson_url
            btns = []
            if pdf_ok:
                btns.append('<a class="btn-dl primary" href="%s.pdf" download><i class="bi bi-file-earmark-pdf"></i> Download PDF</a>' % base)
            btns.append('<a class="btn-dl%s" href="%s.docx" download><i class="bi bi-file-earmark-word"></i> Download Word</a>' % ("" if pdf_ok else " primary", base))
            inner = '<div class="panel-actions">%s</div>' % "".join(btns)
            if pdf_ok:
                inner += ('<iframe class="pdf-frame" data-src="%s.pdf#view=FitH" title="Workbook for Student – %s"></iframe>\n'
                          '        <p class="pdf-note">If the workbook does not display on your device, use the <strong>Download PDF</strong> button above.</p>'
                          % (base, html.escape(title)))
            panels.append('<div class="lesson-panel" role="tabpanel" data-panel="student" hidden>%s</div>' % inner)
            continue
        if not f:
            panels.append('<div class="lesson-panel" role="tabpanel" data-panel="%s" hidden><div class="lesson-content"><p>This material is not available yet.</p></div></div>' % kind)
            continue
        src_file, outname = f
        d = Docx(src_file)
        try:
            blocks = d.to_html("%s/media-%s/media/" % (lesson_url, kind),
                               rel_dir / lesson_url / ("media-%s" % kind) / "media")
        finally:
            d.close()
        content = blocks_to_html(blocks, strip_title_block=(kind == "guide"))
        if kind == "guide":
            content += "\n" + COPYRIGHT
        btn = ('<div class="panel-actions"><a class="btn-dl" href="%s/%s.docx" download>'
               '<i class="bi bi-file-earmark-word"></i> Download Word</a></div>' % (lesson_url, outname))
        panels.append('<div class="lesson-panel" role="tabpanel" data-panel="%s" hidden>%s<div class="lesson-content">\n%s\n</div></div>' % (kind, btn, content))
    return "\n".join(panels)


def build_lesson_page(lessons_root, bengali_root, book, lz, total, title, pdf_ok):
    tlang, tpath = find_template(lessons_root, book["site"], lz["n"])
    if not tpath:
        log("   ! no template page for", book["site"], lz["n"])
        return False
    htm = localise(read(tpath), tlang)
    n = lz["n"]
    # <title>/description
    t_esc = html.escape(title, False)
    htm = re.sub(r"<title>.*?</title>",
                 "<title>Lesson %d: %s – Book %d: %s | %s Sunday School Lessons | LRM India</title>" % (n, t_esc, book["b"], book["en"], LANG),
                 htm, count=1, flags=re.S)
    htm = re.sub(r'<meta name="description" content="[^"]*">',
                 '<meta name="description" content="Sunday School lesson %d: %s – Teacher’s Guide, workbooks, crafts and games. Book %d: %s.">'
                 % (n, html.escape(title, True), book["b"], book["en"]), htm, count=1)
    # body
    htm = re.sub(r'data-current-lesson="\d+"', 'data-current-lesson="%d"' % n, htm, count=1)
    htm = re.sub(r'(<iframe class="index-frame"[^>]*src="lesson-index\.html\?active=)\d+', r"\g<1>%d" % n, htm, count=1)
    htm = re.sub(r"(<li>)(?:Lesson \d+)(</li>)", r"\g<1>Lesson %d\2" % n, htm)
    htm = re.sub(r'<li class="current">Lesson \d+</li>', '<li class="current">Lesson %d</li>' % n, htm, count=1)
    htm = re.sub(r"<li>Book \d+</li>", "<li>Book %d</li>" % book["b"], htm, count=1)
    prev = ('<a href="lesson-%02d.html"><i class="bi bi-chevron-left"></i> Previous</a>' % (n - 1)
            if n > 1 else '<span><i class="bi bi-chevron-left"></i> Previous</span>')
    nxt = ('<a href="lesson-%02d.html">Next <i class="bi bi-chevron-right"></i></a>' % (n + 1)
           if n < total else '<span>Next <i class="bi bi-chevron-right"></i></span>')
    htm = re.sub(r'<span class="lesson-no">[^<]*</span>',
                 '<span class="lesson-no">Book %d · Lesson %d / %d</span>' % (book["b"], n, total), htm, count=1)
    htm = re.sub(r'<div class="lesson-nav" aria-label="Lesson navigation">.*?</div>',
                 '<div class="lesson-nav" aria-label="Lesson navigation">%s%s</div>' % (prev, nxt), htm, count=1, flags=re.S)
    htm = re.sub(r'<h1 class="lesson-title">.*?</h1>', '<h1 class="lesson-title">%s</h1>' % t_esc, htm, count=1, flags=re.S)
    rel_dir = bengali_root / book["site"]
    panels = build_panels(lz, book, rel_dir, pdf_ok, title)
    a = htm.index('<div class="lesson-panel" role="tabpanel" data-panel="guide"')
    z = htm.index("</article>")
    htm = htm[:a] + panels + "\n\n              " + htm[z:]
    write(rel_dir / ("lesson-%02d.html" % n), htm)
    return True


def build_book_index(lessons_root, bengali_root, book, titles):
    tlang = None
    tpath = None
    for lang in TEMPLATE_LANGS:
        p = lessons_root / lang / book["site"] / "lesson-index.html"
        if p.exists():
            tlang, tpath = lang, p
            break
    if not tpath:
        log("   ! no lesson-index template for", book["site"])
        return
    htm = localise(read(tpath), tlang)
    items = []
    for lz in book["lessons"]:
        n = lz["n"]
        t = html.escape(titles[n], False)
        srch = html.escape("%d %s %s" % (n, titles[n], lz["en"].lower()), True).lower()
        items.append('      <li data-search="%s"><a href="lesson-%02d.html" data-lesson="%d" target="_top"><span class="idx-num">%d</span>'
                     '<span class="idx-titles"><span class="idx-title">%s</span></span><i class="bi bi-chevron-right" aria-hidden="true"></i></a></li>'
                     % (srch, n, n, n, t))
    htm = re.sub(r'(<ol class="index-list" id="list">\n).*?(\n  </ol>)', lambda m: m.group(1) + "\n".join(items) + m.group(2), htm, count=1, flags=re.S)
    htm = re.sub(r'<span class="index-count">\(\d+\)</span>', '<span class="index-count">(%d)</span>' % len(book["lessons"]), htm, count=1)
    write(bengali_root / book["site"] / "lesson-index.html", htm)


# ----------------------------------------------------------------------------------------
#  3. landing page
# ----------------------------------------------------------------------------------------
def build_landing(site, lessons_root, books, all_titles):
    tlang = None
    tpath = None
    for lang in TEMPLATE_LANGS:
        p = site / ("Christian-Sunday-School-Kids-Children-Lessons-%s.html" % lang)
        if p.exists():
            tlang, tpath = lang, p
            break
    if not tpath:
        log("! no landing page template found")
        return
    htm = read(tpath)
    native = {"Hindi": "हिन्दी", "Tamil": "தமிழ்", "Telugu": "తెలుగు", "Kannada": "ಕನ್ನಡ", "Malayalam": "മലയാളം", "English": "English"}[tlang]
    htm = htm.replace("(%s)" % native, "(%s)" % LANG_NATIVE)
    htm = htm.replace("Sunday School Lessons - %s" % tlang, "Sunday School Lessons - %s" % LANG)
    htm = htm.replace("<h1>%s - Bible Lessons" % tlang, "<h1>%s - Bible Lessons" % LANG)
    htm = htm.replace("lessons in %s" % tlang, "lessons in %s" % LANG)
    htm = htm.replace("SundaySchool_Lessons/%s/" % tlang, "SundaySchool_Lessons/%s/" % LANG)
    htm = re.sub(r"Noto\+Sans\+(?!Bengali)[A-Za-z]+(?=:wght)", "Noto+Sans+Bengali", htm)
    htm = re.sub(r"assets/(?:hindi|tamil|telugu|kannada|malayalam|english)\.css", "assets/bengali.css", htm)
    total = sum(len(b["lessons"]) for b in books)
    htm = re.sub(r'(<div class="lp-stat"><b>)\d+(</b><small>Lessons</small>)', r"\g<1>%d\2" % total, htm, count=1)
    htm = re.sub(r'(<div class="lp-stat"><b>)\d+(</b><small>Books</small>)', r"\g<1>%d\2" % len(books), htm, count=1)
    # rebuild each book block
    m = re.search(r'(<div class="lp-books">)(.*)(\n        </div>\n        <p class="lp-noresult")', htm, re.S)
    if m:
        inner = m.group(2)
        blocks = re.split(r'(?=<div class="lp-book" )', inner)
        head, blocks = blocks[0], blocks[1:]
        out = []
        by_b = {b["b"]: b for b in books}
        for blk in blocks:
            mb = re.search(r'data-title="Book (\d+)', blk)
            if not mb or int(mb.group(1)) not in by_b:
                continue
            bk = by_b[int(mb.group(1))]
            titles = all_titles[bk["b"]]
            li = "".join('<li><a href="Resources/SundaySchool_Lessons/%s/%s/lesson-%02d.html"><span class="n">%d</span><span>%s</span></a></li>'
                         % (LANG, bk["site"], lz["n"], lz["n"], html.escape(titles[lz["n"]], False)) for lz in bk["lessons"])
            blk = re.sub(r'<ul class="lp-list">.*?</ul>', lambda _m: '<ul class="lp-list">%s</ul>' % li, blk, count=1, flags=re.S)
            blk = re.sub(r'<span class="lp-pill">\d+ lessons</span>', '<span class="lp-pill">%d lessons</span>' % len(bk["lessons"]), blk, count=1)
            blk = re.sub(r"Browse all \d+ lessons", "Browse all %d lessons" % len(bk["lessons"]), blk, count=1)
            blk = re.sub(r'(<a class="lp-start" href=")[^"]*(">Start Lesson )\d+',
                         lambda _m: '%sResources/SundaySchool_Lessons/%s/%s/lesson-%02d.html%s%d'
                         % (_m.group(1), LANG, bk["site"], bk["lessons"][0]["n"], _m.group(2), bk["lessons"][0]["n"]), blk, count=1)
            out.append(blk)
        htm = htm[:m.start(2)] + head + "".join(out) + htm[m.end(2):]
    write(site / LANDING_NAME, htm)


# ----------------------------------------------------------------------------------------
#  4. menu + card on every page
# ----------------------------------------------------------------------------------------
NAV_RX = re.compile(
    r'([ \t]*)<li>\s*<a href="((?:\.\./)*)Christian-Sunday-School-Kids-Children-Lessons-Malayalam\.html">Malayalam</a>\s*</li>')
CARD_RX = re.compile(r'(<div class="col-12 col-sm-6 col-lg-4"><a class="lang-card" href="Christian-Sunday-School-Kids-Children-Lessons-Malayalam\.html">.*?</a></div>)', re.S)


def patch_site_pages(site):
    changed = 0
    for p in site.rglob("*.html"):
        parts = set(p.parts)
        if ".git" in parts or "node_modules" in parts:
            continue
        try:
            txt = read(p)
        except Exception:
            continue
        orig = txt
        # menu
        def add_nav(m):
            indent, prefix = m.group(1), m.group(2)
            return "%s\n%s<li><a href=\"%sChristian-Sunday-School-Kids-Children-Lessons-Bengali.html\">Bengali</a></li>" % (m.group(0), indent, prefix)
        if "Children-Lessons-Bengali.html\">Bengali</a>" not in txt:
            txt = NAV_RX.sub(add_nav, txt)
        # card on the language chooser
        if p.name == "Christian-Sunday-School-Kids-Children-Lessons.html" and 'Lessons-Bengali.html"' not in txt:
            card = ('\n<div class="col-12 col-sm-6 col-lg-4"><a class="lang-card" href="Christian-Sunday-School-Kids-Children-Lessons-Bengali.html">'
                    '<span class="lc">বা</span><span><h3>বাংলা</h3><p>View all Bengali</p></span><i class="bi bi-arrow-right-circle go"></i></a></div>')
            txt = CARD_RX.sub(lambda m: m.group(1) + card, txt, count=1)
        if txt != orig:
            write(p, txt)
            changed += 1
    return changed


# ----------------------------------------------------------------------------------------
#  5. PDFs (MS Word)
# ----------------------------------------------------------------------------------------
def export_pdfs(todo):
    """todo: list of (docx_path, pdf_path)"""
    if not todo:
        return
    try:
        import win32com.client  # type: ignore
    except Exception:
        log("   (pywin32 / MS Word not available - skipping PDF export.  Install with:  pip install pywin32)")
        return
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        for i, (d, p) in enumerate(todo, 1):
            try:
                doc = word.Documents.Open(str(Path(d).resolve()), ReadOnly=True, AddToRecentFiles=False)
                doc.ExportAsFixedFormat(str(Path(p).resolve()), 17)  # 17 = wdExportFormatPDF
                doc.Close(False)
                if i % 20 == 0 or i == len(todo):
                    log("   PDF %d/%d" % (i, len(todo)))
            except Exception as e:  # noqa
                log("   ! PDF failed:", d, e)
                try:
                    doc.Close(False)
                except Exception:
                    pass
    finally:
        word.Quit()


# ----------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Add Bengali to Resources > Sunday School Lessons")
    ap.add_argument("--site", default=DEFAULT_SITE)
    ap.add_argument("--src", default=DEFAULT_SRC)
    ap.add_argument("--no-pdf", action="store_true", help="do not export workbook PDFs with MS Word")
    ap.add_argument("--only-nav", action="store_true", help="only add the menu entries and the language card")
    ap.add_argument("--only-book", type=int, default=None, help="build only this book number (testing)")
    a = ap.parse_args()

    site = Path(a.site)
    src = Path(a.src)
    lessons_root = site / LESSONS_REL
    bengali_root = lessons_root / LANG
    if not lessons_root.exists():
        sys.exit("Website folder not found: %s" % lessons_root)

    if not a.only_nav:
        if not src.exists():
            sys.exit("Bengali source folder not found: %s" % src)
        books = discover(src, lessons_root)
        if a.only_book:
            books = [b for b in books if b["b"] == a.only_book]
        if not books:
            sys.exit("No Book-N folders found in %s" % src)
        log("Found %d books, %d lessons" % (len(books), sum(len(b["lessons"]) for b in books)))

        # assets
        tmpl_assets = None
        for lang in TEMPLATE_LANGS:
            if (lessons_root / lang / "assets").exists():
                tmpl_assets = lessons_root / lang / "assets"
                break
        (bengali_root / "assets").mkdir(parents=True, exist_ok=True)
        for fn in ("landing.css", "lessonbook.css", "lessonindex.css", "lessonindex.js", "lessons.js"):
            if (tmpl_assets / fn).exists():
                shutil.copyfile(str(tmpl_assets / fn), str(bengali_root / "assets" / fn))
        write(bengali_root / "assets" / "bengali.css",
              '.lesson-content,.lesson-title,.idx-title,.lp-list,.lp-cover h3,.lp-hero h1,.lp-hero p,.lp-feature,.index-head h2,.lesson-tabs button,.book-card,.lang-card h3{'
              'font-family:"Noto Sans Bengali","Nirmala UI","Vrinda","Shonar Bangla",sans-serif}\n'
              '.lesson-content{line-height:1.85}\n.lesson-title{line-height:1.5}\n')

        # copy word files
        log("Copying Word files ...")
        pdf_todo = []
        for bk in books:
            for lz in bk["lessons"]:
                dest = bengali_root / bk["site"] / ("lesson-%02d" % lz["n"])
                dest.mkdir(parents=True, exist_ok=True)
                for kind, (f, out) in lz["files"].items():
                    shutil.copyfile(str(f), str(dest / (out + ".docx")))
                if "student" in lz["files"] and not a.no_pdf:
                    pdf = dest / "workbook-for-student.pdf"
                    dsrc = lz["files"]["student"][0]
                    if (not pdf.exists()) or pdf.stat().st_mtime < dsrc.stat().st_mtime:
                        pdf_todo.append((dest / "workbook-for-student.docx", pdf))
        if not a.no_pdf:
            log("Exporting %d workbook PDFs with Word ..." % len(pdf_todo))
            export_pdfs(pdf_todo)

        # pages
        log("Building pages ...")
        all_titles = {}
        for bk in books:
            titles = {lz["n"]: lesson_title(lz) for lz in bk["lessons"]}
            all_titles[bk["b"]] = titles
            total = len(bk["lessons"])
            ok = 0
            for lz in bk["lessons"]:
                pdf_ok = (bengali_root / bk["site"] / ("lesson-%02d" % lz["n"]) / "workbook-for-student.pdf").exists()
                try:
                    if build_lesson_page(lessons_root, bengali_root, bk, lz, total, titles[lz["n"]], pdf_ok):
                        ok += 1
                except Exception as e:  # noqa
                    log("   ! lesson %d of book %d failed: %s" % (lz["n"], bk["b"], e))
            build_book_index(lessons_root, bengali_root, bk, titles)
            log("  Book %d  %-36s %d/%d lessons" % (bk["b"], bk["en"], ok, total))
        build_landing(site, lessons_root, books, all_titles)

    n = patch_site_pages(site)
    log("Menu / language-card updated on %d pages" % n)
    log("Done.  Now commit and push the website.")


if __name__ == "__main__":
    main()
