#!/usr/bin/env python3
"""Build the English Sunday School lesson pages (Books 1-9) for the LRM India site.

Usage (Windows, in a Command Prompt):
    python build_lessons.py                 -> builds all 9 books
    python build_lessons.py 3 4             -> builds only Books 3 and 4
Needs: Python 3.8+ and Pandoc (https://pandoc.org/installing.html) on PATH.
"""
import os, re, shutil, subprocess, html, json, sys, glob

SRC  = r'D:\AI_Claude\SundaySchool_English'
SITE = r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia'
OUT = SITE
LROOT = os.path.join(SITE, 'Resources', 'SundaySchool_Lessons', 'English').replace('\\', '/')
OUT = OUT.replace('\\', '/')
LAND = f'{OUT}/Christian-Sunday-School-Kids-Children-Lessons-English.html'

BOOKS=[("Beginning with God","Book-1-Beginning-with-God",24),("Mighty Men of God","Book-2-Mighty-Men-of-God",24),
("Victory through God","Book-3-Victory-through-God",24),("Servants of God","Book-4-Servants-of-God",24),
("On Trial for God","Book-5-On-Trial-for-God",24),("Jesus, Teacher and Healer","Book-6-Jesus-Teacher-and-Healer",24),
("Jesus, Lord and Saviour","Book-7-Jesus-Lord-and-Saviour",24),("Acts of the Holy Spirit","Book-8-Acts-of-the-Holy-Spirit",24),
("Good News","Book-9-Good-News",34)]
E=html.escape
if not shutil.which('pandoc'): sys.exit('Pandoc was not found. Install it from https://pandoc.org/installing.html and run again.')

# lesson titles come from the lesson folder names ("12. Job is Restored")
T={}; SRCBOOK={}
for i in range(1,10):
    g=glob.glob(os.path.join(SRC,f'Book-{i}-*'))
    g=[x for x in g if os.path.isdir(x)]
    if not g: continue
    SRCBOOK[i]=g[0].replace('\\','/')
    ls={}
    for d in os.listdir(g[0]):
        m=re.match(r'^(\d+)\.\s+(.*)$',d)
        if m and os.path.isdir(os.path.join(g[0],d)): ls[int(m.group(1))]=m.group(2)
    T[i]=[ls[k] for k in sorted(ls)]
    assert sorted(ls)==list(range(1,len(ls)+1)), f'Book {i}: lesson folders are not numbered 1..N'
BUILTD={i:list(range(1,len(T[i])+1)) for i in T}
TODO=[int(x) for x in sys.argv[1:]] or sorted(T)
BUILT_LESSONS=[]

def lname(n): return f'lesson-{n:02d}'

land=open(LAND,encoding='utf-8').read()
land=re.sub(r'\s*<!-- Lesson Book CSS -->\s*<link href="Resources/SundaySchool_Lessons/English/assets/lessonbook.css" rel="stylesheet">','',land)
head=land[:land.index('</head>')]
header=land[land.index('<header'):land.index('</header>')+9]
footer=land[land.index('<footer'):land.index('</footer>')+9]
tail=land[land.index('<!-- Scroll Top -->'):land.index('</body>')]
def rewrite(t,prefix):
    return re.sub(r'(href|src)="(?!https?:|//|#|mailto:|tel:|javascript:|data:)([^"]+)"',lambda m:f'{m.group(1)}="{prefix}{m.group(2)}"',t)

# ---------- lesson content ----------
def pandoc(docx,outdir,mediadir):
    if not os.path.exists(docx): return None
    r=subprocess.run(['pandoc',docx,'-t','html','--wrap=none',f'--extract-media={mediadir}'],cwd=outdir,capture_output=True,text=True,encoding='utf-8')
    if r.returncode: raise SystemExit(r.stderr)
    h=r.stdout
    h=re.sub(r'<table>\s*<colgroup>.*?</colgroup>',lambda m:'<table>',h,flags=re.S)  # let CSS size columns
    return h

def build_lesson(bi,n,title,src):
    global BUILT_LESSONS
    BUILT_LESSONS=BUILTD[bi]
    bkname,bkfolder,count=BOOKS[bi-1][0],BOOKS[bi-1][1],BOOKS[bi-1][2]
    bdir=f'{LROOT}/{bkfolder}'; ldir=f'{bdir}/{lname(n)}'
    os.makedirs(ldir,exist_ok=True)
    files=os.listdir(src)
    def find(prefix,ext): 
        for f in files:
            if f.endswith(ext) and ((prefix=='1. Teacher' and "Teacher's-Guide" in f) or (prefix!='1. Teacher' and f.startswith(prefix))): return f'{src}/{f}'
    spec={'guide':('1. Teacher',"teachers-guide"),'tans':('5. Workbook-For-Teacher','workbook-for-teacher-with-answer'),
          'student':('2. Workbook-For-Student','workbook-for-student'),'crafts':('3. Crafts','crafts'),'games':('4. Games','games')}
    avail={}
    for k,(pre,slug) in spec.items():
        for ext in ('.docx','.pdf'):
            s=find(pre,ext)
            if s:
                shutil.copy(s,f'{ldir}/{slug}{ext}'); avail[(k,ext)]=f'{lname(n)}/{slug}{ext}'
    content={}
    for k,(pre,slug) in spec.items():
        if k=='student': continue
        d=find(pre,'.docx')
        h=pandoc(d,ldir,f'media-{slug}') if d else None
        if h and k=='guide':
            h=re.sub(r'^\s*<p><strong>LESSON[^<]*</strong></p>\s*<p><strong>[^<]*</strong></p>','',h)
        if h: h=h.replace('src="media-',f'src="{lname(n)}/media-')
        content[k]=h
    def dl(k,label_docx='Download Word',label_pdf='Download PDF'):
        b=''
        if (k,'.pdf') in avail: b+=f'<a class="btn-dl primary" href="{avail[(k,".pdf")]}" download><i class="bi bi-file-earmark-pdf"></i> {label_pdf}</a>'
        if (k,'.docx') in avail: b+=f'<a class="btn-dl" href="{avail[(k,".docx")]}" download><i class="bi bi-file-earmark-word"></i> {label_docx}</a>'
        return f'<div class="panel-actions">{b}</div>' if b else ''
    tabs=[('guide',"Teacher’s Guide",'bi-journal-richtext'),('tans','Workbook for Teacher (with Answers)','bi-patch-check'),
          ('student','Workbook for Student','bi-pencil-square'),('crafts','Crafts','bi-scissors'),('games','Games','bi-controller')]
    tabhtml='';panelhtml=''
    for k,label,icon in tabs:
        tabhtml+=f'<button type="button" role="tab" data-tab="{k}" aria-selected="false"><i class="bi {icon}" aria-hidden="true"></i> {label}</button>'
        if k=='student':
            if ('student','.pdf') in avail:
                pdf=avail[('student','.pdf')]
                body=f'''{dl('student')}<iframe class="pdf-frame" data-src="{pdf}#view=FitH" title="Workbook for Student – {E(title)}"></iframe>
        <p class="pdf-note">If the workbook does not display on your device, use the <strong>Download PDF</strong> button above.</p>'''
            else: body='<div class="lesson-missing">Workbook not available yet.</div>'
        else:
            c=content.get(k)
            body=dl(k)+(f'<div class="lesson-content">{c}</div>' if c else '<div class="lesson-missing">Not available for this lesson.</div>')
        panelhtml+=f'<div class="lesson-panel" role="tabpanel" data-panel="{k}" hidden>{body}</div>\n'
    prev=f'<a href="{lname(n-1)}.html"><i class="bi bi-chevron-left"></i> Previous</a>' if (n-1) in BUILT_LESSONS else '<span><i class="bi bi-chevron-left"></i> Previous</span>'
    nxt=f'<a href="{lname(n+1)}.html">Next <i class="bi bi-chevron-right"></i></a>' if (n+1) in BUILT_LESSONS else '<span>Next <i class="bi bi-chevron-right"></i></span>'
    P='../../../../'
    h=head.replace('</title>','</title>') 
    h=re.sub(r'<title>.*?</title>',f'<title>Lesson {n}: {E(title)} – Book {bi}: {E(bkname)} | English Sunday School Lessons | LRM India</title>',h,flags=re.S)
    h=re.sub(r'<meta name="description" content="[^"]*">',f'<meta name="description" content="Sunday School lesson {n}: {E(title)} – Teacher’s Guide, workbooks, crafts and games. Book {bi}: {E(bkname)}.">',h)
    h=h.replace('<link href="assets/css/main.css" rel="stylesheet">','<link href="assets/css/main.css" rel="stylesheet">\n\n  <!-- Lesson Book CSS -->\n  <link href="Resources/SundaySchool_Lessons/English/assets/lessonbook.css" rel="stylesheet">')
    h=rewrite(h,P).replace(P+'Resources/SundaySchool_Lessons/English/assets/lessonbook.css','../assets/lessonbook.css')
    h=h.replace('<body','<body',1)
    page=f'''{h}
</head>

<body class="songbook-page" data-current-lesson="{n}">

  {rewrite(header,P)}

  <main class="main">

    <div class="page-title">
      <nav class="breadcrumbs">
        <div class="container">
          <ol>
            <li><a href="{P}index.html">Home</a></li>
            <li><a href="{P}Christian-Sunday-School-Kids-Children-Lessons-English.html">Sunday School Lessons (English)</a></li>
            <li>Book {bi}</li>
            <li class="current">Lesson {n}</li>
          </ol>
        </div>
      </nav>
    </div>

    <section id="lesson-viewer" class="section songbook-section">
      <div class="container" data-aos="fade-up">
        <div class="songbook-wrap">
          <div class="songbook-shell">

            <!-- Lesson index of this book lives in its own file: lesson-index.html -->
            <div class="index-panel-col" data-index-panel id="indexPanel">
              <iframe class="index-frame" data-index-frame src="lesson-index.html?active={n}" title="Lesson index" loading="eager"></iframe>
            </div>

            <div class="songbook-viewer-col">
              <button type="button" class="index-toggle" id="indexToggle" aria-controls="indexPanel" aria-expanded="true" aria-label="Hide lesson index">
                <i class="bi bi-chevron-left" aria-hidden="true"></i>
                <span class="index-toggle-label">Index</span>
              </button>

              <article class="lesson-card" id="lesson">
                <div class="lesson-top">
                  <span class="lesson-no">Book {bi} · Lesson {n} / {count}</span>
                  <div class="lesson-nav" aria-label="Lesson navigation">{prev}{nxt}</div>
                </div>
                <h1 class="lesson-title">{E(title)}</h1>
                <div class="lesson-tabs" role="tablist" aria-label="Lesson materials">{tabhtml}</div>
                {panelhtml}
              </article>
            </div>

          </div>
        </div>
      </div>
    </section>

  </main>

  {rewrite(footer,P)}

  {rewrite(tail,P)}
  <script src="../assets/lessons.js"></script>

</body>
</html>
'''
    open(f'{bdir}/{lname(n)}.html','w',encoding='utf-8').write(page)

def build_index(bi):
    global BUILT_LESSONS
    BUILT_LESSONS=BUILTD[bi]
    bkname,bkfolder,count=BOOKS[bi-1][0],BOOKS[bi-1][1],BOOKS[bi-1][2]
    li=''
    for n,t in enumerate(T[bi],1):
        s=f'{n} {t}'.lower()
        if n in BUILT_LESSONS:
            li+=f'      <li data-search="{E(s)}"><a href="{lname(n)}.html" data-lesson="{n}" target="_top"><span class="idx-num">{n}</span><span class="idx-titles"><span class="idx-title">{E(t)}</span></span><i class="bi bi-chevron-right" aria-hidden="true"></i></a></li>\n'
        else:
            li+=f'      <li data-search="{E(s)}"><div class="idx-soon"><span class="idx-num">{n}</span><span class="idx-titles"><span class="idx-title">{E(t)}</span></span><span class="tag">Coming soon</span></div></li>\n'
    pg=f'''<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Lesson Index - Book {bi}: {E(bkname)} | LRM India</title>
  <meta name="robots" content="noindex">
  <link href="https://fonts.googleapis.com/css2?family=Roboto:wght@400;500&family=Ubuntu:wght@500;700&display=swap" rel="stylesheet">
  <link href="../../../../assets/vendor/bootstrap-icons/bootstrap-icons.css" rel="stylesheet">
  <link href="../assets/lessonindex.css" rel="stylesheet">
</head>
<body>
  <div class="index-head">
    <a class="back-link" href="../../../../Christian-Sunday-School-Kids-Children-Lessons-English.html" target="_top"><i class="bi bi-arrow-left"></i> All books</a>
    <h2><i class="bi bi-journal-text" aria-hidden="true"></i> Book {bi}: {E(bkname)} <span class="index-count">({count})</span></h2>
    <input type="search" id="q" placeholder="Search lessons..." aria-label="Search lessons">
  </div>
  <ol class="index-list" id="list">
{li}  </ol>
  <p class="index-empty" id="empty" hidden>No lessons match your search.</p>
  <script src="../assets/lessonindex.js"></script>
</body>
</html>
'''
    os.makedirs(f'{LROOT}/{bkfolder}',exist_ok=True)
    open(f'{LROOT}/{bkfolder}/lesson-index.html','w',encoding='utf-8').write(pg)

# fix: assets path inside book folder is ../assets ; lesson pages are in book folder too
for bi in TODO:
    if bi not in T: print('skip Book',bi,'(source not found)'); continue
    print('Book',bi,BOOKS[bi-1][0],'-',len(T[bi]),'lessons')
    build_index(bi)
    for n in BUILTD[bi]:
        build_lesson(bi,n,T[bi][n-1],f'{SRCBOOK[bi]}/{n}. {T[bi][n-1]}')

# ---------- landing page ----------
cards=''
for i,(t,f,c) in enumerate(BOOKS,1):
    if BUILTD.get(i):
        items=''
        for n,lt in enumerate(T[i],1):
            if n in BUILTD[i]:
                items+=f'<li><a href="Resources/SundaySchool_Lessons/English/{f}/{lname(n)}.html"><span class="n">{n}</span><span class="t">{E(lt)}</span><i class="bi bi-chevron-right ms-auto"></i></a></li>'
            else:
                items+=f'<li><div class="soon"><span class="n">{n}</span><span class="t">{E(lt)}</span><span class="tag">Coming soon</span></div></li>'
        inner=f'<ul class="book-lessons">{items}</ul>'
    else:
        inner='<div class="book-soon">Lessons coming soon.</div>'
    cards+=f'''
          <div class="book-card">
            <div class="book-card-head">
              <div class="book-badge"><small>Book</small><b>{i}</b></div>
              <div><h2>{E(t)}</h2><p>{c} lessons</p></div>
            </div>
            {inner}
          </div>'''
grid=f'''<div class="book-grid">{cards}
        </div>'''
new,k=re.subn(r'<div class="book-grid">.*?</div>\s*</div>\s*</div>\s*</section><!-- /Lesson books -->',lambda m:grid+'\n      </div>\n    </section><!-- /Lesson books -->',land,flags=re.S)
if k!=1: sys.exit('Could not find the book list in the landing page')
open(LAND,'w',encoding='utf-8').write(new)
print('Done. Landing page and lesson pages updated in',OUT)
