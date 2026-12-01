#!/usr/bin/env python3
"""Make sure Bengali AND Marathi appear (in that order, after Malayalam) everywhere languages of the
Sunday School Lessons are listed, in every page of the site:

  1. the  Resources > Sunday School Lessons  dropdown menu (every .html file, any folder depth)
  2. the language cards on  Christian-Sunday-School-Kids-Children-Lessons.html
  3. the "Languages:" row on  All-Resources.html

Only adds what is missing; running it again changes nothing. Original files are not backed up, so
keep your git history / a copy. Use --dry-run to see the list of pages that would change.

Usage:  python add_bengali_marathi_everywhere.py [--dry-run] [--site=D:\\path\\to\\lrmindia]
"""
import os, re, sys

SITE = next((a.split('=', 1)[1] for a in sys.argv[1:] if a.startswith('--site=')), r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia')
DRY = '--dry-run' in sys.argv
SKIP = {'.git', 'node_modules', '_workbook_backup', 'vendor'}
BASE = 'Christian-Sunday-School-Kids-Children-Lessons-%s.html'

# 1. dropdown menu items
LI = re.compile(r'^([ \t]*)<li><a href="((?:\.\./)*)Christian-Sunday-School-Kids-Children-Lessons-(Malayalam|Bengali)\.html">\3</a></li>[ \t]*(\r?\n)', re.M)

def fix_menu(t):
    has = {l: (BASE % l) + '">' + l in t for l in ('Bengali', 'Marathi')}
    last = None
    for m in LI.finditer(t): last = m          # the last Malayalam/Bengali item of the (single) lessons dropdown
    if not last: return t, 0
    # work per dropdown: process every group of consecutive items separately
    out, pos, added = [], 0, 0
    ms = list(LI.finditer(t))
    groups, cur = [], []
    for m in ms:
        if cur and t[cur[-1].end():m.start()].strip() == '': cur.append(m)
        else:
            if cur: groups.append(cur)
            cur = [m]
    groups.append(cur)
    for g in groups:
        names = [m.group(3) for m in g]
        ind, pre, nl = g[-1].group(1), g[-1].group(2), g[-1].group(4)
        new = ''
        if 'Bengali' not in names and (BASE % 'Bengali') + '">Bengali' not in t[g[0].start():g[-1].end() + 400]:
            new += '%s<li><a href="%s%s">Bengali</a></li>%s' % (ind, pre, BASE % 'Bengali', nl); added += 1
        # Marathi: present anywhere right after the group?
        if (BASE % 'Marathi') + '">Marathi' not in t[g[0].start():g[-1].end() + 400]:
            new += '%s<li><a href="%s%s">Marathi</a></li>%s' % (ind, pre, BASE % 'Marathi', nl); added += 1
        if new:
            out.append(t[pos:g[-1].end()]); out.append(new); pos = g[-1].end()
    out.append(t[pos:])
    return ''.join(out), added

# 2. language cards
CARD = '<div class="col-12 col-sm-6 col-lg-4"><a class="lang-card" href="%s"><span class="lc">%s</span><span><h3>%s</h3><p>View all %s</p></span><i class="bi bi-arrow-right-circle go"></i></a></div>'
def fix_cards(t):
    m = re.search(r'[^\n]*<a class="lang-card" href="Christian-Sunday-School-Kids-Children-Lessons-Malayalam\.html">.*?</div>[ \t]*(\r?\n)', t)
    if not m: return t, 0
    add = ''
    if (BASE % 'Bengali') not in t.split('lang-card')[-1] and 'Lessons-Bengali.html"><span class="lc">' not in t:
        add += CARD % (BASE % 'Bengali', 'বা', 'বাংলা', 'Bengali') + m.group(1)
    if 'Lessons-Marathi.html"><span class="lc">' not in t:
        add += CARD % (BASE % 'Marathi', 'म', 'मराठी', 'Marathi') + m.group(1)
    if not add: return t, 0
    return t[:m.end()] + add + t[m.end():], 1

# 3. All-Resources language row
def fix_row(t):
    n = 0
    row = re.search(r'(<div class="res-langs">(?:(?!</div>).)*?Lessons-Malayalam\.html">Malayalam</a>)((?:(?!</div>).)*?)(</div>)', t, re.S)
    if not row: return t, 0
    mid = row.group(2)
    add = ''
    if 'Lessons-Bengali.html' not in mid: add += '<a href="%s">Bengali</a>' % (BASE % 'Bengali')
    if 'Lessons-Marathi.html' not in mid: add += '<a href="%s">Marathi</a>' % (BASE % 'Marathi')
    if not add: return t, 0
    return t[:row.end(2)] + add + t[row.end(2):], 1

changed = []
for root, dirs, files in os.walk(SITE):
    dirs[:] = [d for d in dirs if d not in SKIP]
    for f in files:
        if not f.lower().endswith('.html'): continue
        p = os.path.join(root, f)
        try: raw = open(p, 'rb').read(); t = raw.decode('utf-8')
        except Exception: print('skipped (not utf-8):', p); continue
        t0 = t
        t, a = fix_menu(t)
        if f == 'Christian-Sunday-School-Kids-Children-Lessons.html': t, b = fix_cards(t); a += b
        if f == 'All-Resources.html': t, b = fix_row(t); a += b
        if t != t0:
            changed.append(os.path.relpath(p, SITE))
            if not DRY: open(p, 'wb').write(t.encode('utf-8'))
print(('Would change' if DRY else 'Changed'), len(changed), 'pages')
for c in changed[:400]: print('  ', c)
