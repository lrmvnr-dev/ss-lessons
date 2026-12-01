#!/usr/bin/env python3
"""Add "Marathi" to the  Resources > Sunday School Lessons  menu, right after "Bengali",
on every HTML page of the LRM India website (top-level pages and all pages under Resources).

Usage:  python add_marathi_menu.py                 (patch D:\\Paul\\Ministry\\LRM\\Website\\webProject\\lrmindia)
        python add_marathi_menu.py --dry-run       (only report what would change)
        python add_marathi_menu.py "C:\\other\\site\\folder"
Safe to run again: pages that already have the Marathi entry are skipped.
The new link is  <same relative prefix>Christian-Sunday-School-Kids-Children-Lessons-Marathi.html
"""
import os, re, sys

ROOT = next((a for a in sys.argv[1:] if not a.startswith('--')), r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia')
DRY = '--dry-run' in sys.argv

# the Bengali menu entry:  <li><a href="<prefix>Christian-Sunday-School-Kids-Children-Lessons-Bengali.html">Bengali</a></li>
PAT = re.compile(r'^([ \t]*)<li><a href="((?:\.\./)*)Christian-Sunday-School-Kids-Children-Lessons-Bengali\.html">Bengali</a></li>[ \t]*(\r?\n)', re.M)

def patch(text):
    if 'Christian-Sunday-School-Kids-Children-Lessons-Marathi.html">Marathi</a>' in text:
        return text, 0
    def rep(m):
        indent, prefix, nl = m.group(1), m.group(2), m.group(3)
        return m.group(0) + f'{indent}<li><a href="{prefix}Christian-Sunday-School-Kids-Children-Lessons-Marathi.html">Marathi</a></li>{nl}'
    return PAT.subn(rep, text)

changed = skipped = nomenu = 0
for d, dirs, files in os.walk(ROOT):
    dirs[:] = [x for x in dirs if x not in ('.git', 'node_modules', '_workbook_backup')]
    for f in files:
        if not f.lower().endswith('.html'): continue
        p = os.path.join(d, f)
        raw = open(p, 'rb').read()
        try: text = raw.decode('utf-8')
        except UnicodeDecodeError: print('skipped (not UTF-8):', p); continue
        new, n = patch(text)
        if n:
            changed += 1
            if not DRY: open(p, 'wb').write(new.encode('utf-8'))
        elif 'Lessons-Marathi.html">Marathi' in text: skipped += 1
        else: nomenu += 1
print(('Would update' if DRY else 'Updated'), changed, 'pages;', skipped, 'already had Marathi;', nomenu, 'pages have no Sunday School menu.')
