#!/usr/bin/env python3
"""Malayalam Sunday School lessons: (1) converts every "2. Workbook-For-Student.docx" to PDF,
(2) builds the Malayalam lesson pages (Books 1-9) for the LRM India site.

Usage (Windows, in a Command Prompt):
    python build_lessons.py                 -> builds all 9 books
    python build_lessons.py 3 4             -> builds only Books 3 and 4
Needs: Python 3.8+, Pandoc on PATH, and either Microsoft Word or LibreOffice (for the PDF step).
The English lesson pages/assets must already exist (they are the source of the shared CSS/JS).
"""
import os, re, shutil, subprocess, html, json, sys, glob

SRC  = r'D:\AI_Claude\SundaySchool_Malayalam'
SITE = r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia'
OUT = SITE
LROOT = os.path.join(SITE, 'Resources', 'SundaySchool_Lessons', 'Malayalam').replace('\\', '/')
EN_ASSETS = os.path.join(SITE, 'Resources', 'SundaySchool_Lessons', 'English', 'assets')
OUT = OUT.replace('\\', '/')
LAND = f'{OUT}/Christian-Sunday-School-Kids-Children-Lessons-Malayalam.html'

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

# ---------- step 1: convert "2. Workbook-For-Student.docx" -> PDF ----------
def find_soffice():
    for p in (shutil.which('soffice'), r'C:\Program Files\LibreOffice\program\soffice.exe', r'C:\Program Files (x86)\LibreOffice\program\soffice.exe'):
        if p and os.path.exists(p): return p
def word_ok():
    if os.name != 'nt': return False
    r=subprocess.run(['powershell','-NoProfile','-Command','try{$w=New-Object -ComObject Word.Application;$w.Quit();"OK"}catch{"NO"}'],capture_output=True,text=True)
    return 'OK' in r.stdout
def convert_pdfs():
    todo=[]
    for i in sorted(T):
        for n in range(1,len(T[i])+1):
            d=f'{SRCBOOK[i]}/{n}. {T[i][n-1]}'
            dx=f'{d}/2. Workbook-For-Student.docx'; pf=f'{d}/2. Workbook-For-Student.pdf'
            if os.path.exists(dx) and (not os.path.exists(pf) or os.path.getmtime(pf)<os.path.getmtime(dx)): todo.append((dx,pf))
    print('Student workbooks to convert to PDF:',len(todo))
    if not todo: return
    if word_ok():
        print('Using Microsoft Word for PDF conversion...')
        lst=os.path.join(os.environ.get('TEMP','.'),'wb_list.txt'); ps=os.path.join(os.environ.get('TEMP','.'),'wb_conv.ps1')
        open(lst,'w',encoding='utf-8-sig').write('\n'.join(a.replace('/','\\') for a,b in todo))
        open(ps,'w',encoding='utf-8-sig').write(r"""
$w=New-Object -ComObject Word.Application; $w.Visible=$false; $w.DisplayAlerts=0
$n=0; foreach($f in Get-Content -Encoding UTF8 '%s'){ if(-not $f){continue}
  try{ $d=$w.Documents.Open($f,$false,$true); $d.SaveAs2(([IO.Path]::ChangeExtension($f,'pdf')),17); $d.Close($false); $n++ ; if($n %% 20 -eq 0){Write-Host "  $n converted"} }catch{ Write-Host "FAILED: $f $_" } }
$w.Quit(); Write-Host "Word converted $n files" """ % lst)
        subprocess.run(['powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',ps])
    else:
        so=find_soffice()
        if not so: sys.exit('PDF step needs Microsoft Word or LibreOffice (https://www.libreoffice.org). Install one and run again.')
        print('Using LibreOffice for PDF conversion (Malayalam font: install "Noto Sans Malayalam" for best results)...')
        for k,(a,b) in enumerate(todo,1):
            subprocess.run([so,'--headless','--convert-to','pdf','--outdir',os.path.dirname(a),a],capture_output=True)
            if k%20==0: print(f'  {k} converted')
    miss=[a for a,b in todo if not os.path.exists(b)]
    print('PDF step done.', f'{len(miss)} not converted:' if miss else 'All converted.')
    for a in miss[:10]: print('   ',a)
convert_pdfs()

# ---------- Malayalam lesson titles: second line of each Teacher's Guide ----------
def kn_title(d,fallback):
    for f in os.listdir(d):
        if f.endswith('.docx') and "Teacher's-Guide" in f:
            r=subprocess.run(['pandoc',f'{d}/{f}','-t','plain','--wrap=none'],capture_output=True,text=True,encoding='utf-8')
            ls=[x.strip() for x in r.stdout.splitlines() if x.strip()]
            if len(ls)>1 and len(ls[1])<120: return ls[1]
    return fallback
D={i:[kn_title(f'{SRCBOOK[i]}/{n}. {T[i][n-1]}',T[i][n-1]) for n in range(1,len(T[i])+1)] for i in T}
BUILTD={i:list(range(1,len(T[i])+1)) for i in T}
TODO=[int(x) for x in sys.argv[1:]] or sorted(T)
BUILT_LESSONS=[]

def lname(n): return f'lesson-{n:02d}'

# shared css/js come from the English site
os.makedirs(f'{LROOT}/assets',exist_ok=True)
for f in ('lessonbook.css','lessonindex.css','lessons.js','lessonindex.js'):
    if not os.path.exists(f'{EN_ASSETS}/{f}'): sys.exit(f'English assets not found ({EN_ASSETS}). Build the English site first.')
    shutil.copy(f'{EN_ASSETS}/{f}',f'{LROOT}/assets/{f}')
ML_CSS=""".lesson-content,.lesson-title,.idx-title,.lp-list,.lp-cover h3,.lp-hero h1,.lp-hero p,.lp-feature,.index-head h2,.lesson-tabs button,.book-card{font-family:"Noto Sans Malayalam","Nirmala UI","Kartika",sans-serif}
.lesson-content{line-height:1.85}
.lesson-title{line-height:1.5}
"""
open(f'{LROOT}/assets/malayalam.css','w',encoding='utf-8').write(ML_CSS)
KFONT='<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Malayalam:wght@400;500;600;700&display=swap" rel="stylesheet">'

# the Malayalam landing page does not exist yet: start from the Kannada landing page (same site template)
if not os.path.exists(LAND):
    KN=f'{OUT}/Christian-Sunday-School-Kids-Children-Lessons-Kannada.html'
    if not os.path.exists(KN): sys.exit('Malayalam landing page not found and no Kannada landing page to copy. Run build_kannada.py first.')
    t=open(KN,encoding='utf-8').read()
    t=re.sub(r'\s*<link href="[^"]*(kannada\.css|landing\.css)" rel="stylesheet">','',t)
    t=re.sub(r'\s*<link href="https://fonts.googleapis.com/css2\?family=Noto\+Sans\+Kannada[^"]*" rel="stylesheet">','',t)
    t=t.replace('Sunday School Lessons - Kannada','Sunday School Lessons - Malayalam')
    open(LAND,'w',encoding='utf-8').write(t)
land=open(LAND,encoding='utf-8').read()
# first run: the Malayalam page is still the blank template -> turn it into the lesson landing page
if 'id="lesson-books"' not in land:
    land,k=re.subn(r'<section id="department-details".*?</section><!-- /Department Details Section -->','<section id="lesson-books"></section><!-- /Lesson books -->',land,flags=re.S)
    if k!=1: sys.exit('Landing page template not recognised')
    land=re.sub(r'Christian-Sunday-School-Kids-Children-Lessons-English(?!\.html)','Sunday School Lessons - Malayalam',land)  # keep dropdown hrefs (…English.html) intact
land=re.sub(r'\s*<link href="Resources/SundaySchool_Lessons/Malayalam/assets/(malayalam|landing)\.css" rel="stylesheet">','',land)
land=re.sub(r'\s*<link href="https://fonts.googleapis.com/css2\?family=Noto\+Sans\+Malayalam[^"]*" rel="stylesheet">','',land)
land=re.sub(r'\s*<!-- Lesson Book CSS -->\s*<link href="Resources/SundaySchool_Lessons/Malayalam/assets/lessonbook.css" rel="stylesheet">','',land)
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
            if f.endswith(ext) and 'Copy' not in f and ((prefix=='1. Teacher' and "Teacher's-Guide" in f) or (prefix!='1. Teacher' and f.startswith(prefix))): return f'{src}/{f}'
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
            h=re.sub(r'^\s*<p><strong>(?:LESSON|പാഠം)[^<]*</strong></p>\s*<p><strong>[^<]*</strong></p>','',h)
            h+='<p class="copyright-note" style="margin-top:2rem;padding-top:1rem;border-top:1px solid #e5e5e5;font-size:.85rem;color:#6c757d;">Copyright © Global Recordings Network. Used by permission.</p>'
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
    h=re.sub(r'<title>.*?</title>',f'<title>Lesson {n}: {E(title)} – Book {bi}: {E(bkname)} | Malayalam Sunday School Lessons | LRM India</title>',h,flags=re.S)
    h=re.sub(r'<meta name="description" content="[^"]*">',f'<meta name="description" content="Sunday School lesson {n}: {E(title)} – Teacher’s Guide, workbooks, crafts and games. Book {bi}: {E(bkname)}.">',h)
    h=h.replace('<link href="assets/css/main.css" rel="stylesheet">','<link href="assets/css/main.css" rel="stylesheet">\n\n  <!-- Lesson Book CSS -->\n  <link href="Resources/SundaySchool_Lessons/Malayalam/assets/lessonbook.css" rel="stylesheet">\n  '+KFONT+'\n  <link href="Resources/SundaySchool_Lessons/Malayalam/assets/malayalam.css" rel="stylesheet">')
    h=rewrite(h,P).replace(P+'Resources/SundaySchool_Lessons/Malayalam/assets/lessonbook.css','../assets/lessonbook.css').replace(P+'Resources/SundaySchool_Lessons/Malayalam/assets/malayalam.css','../assets/malayalam.css')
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
            <li><a href="{P}Christian-Sunday-School-Kids-Children-Lessons-Malayalam.html">Sunday School Lessons (Malayalam)</a></li>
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
    for n,t in enumerate(D[bi],1):
        s=f'{n} {t} {T[bi][n-1]}'.lower()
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
  {KFONT}
  <link href="../assets/malayalam.css" rel="stylesheet">
</head>
<body>
  <div class="index-head">
    <a class="back-link" href="../../../../Christian-Sunday-School-Kids-Children-Lessons-Malayalam.html" target="_top"><i class="bi bi-arrow-left"></i> All books</a>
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
        build_lesson(bi,n,D[bi][n-1],f'{SRCBOOK[bi]}/{n}. {T[bi][n-1]}')

# ---------- landing page ----------
LANDING_CSS = r"""
/* Malayalam Sunday School lessons - landing page */
.lp-hero{position:relative;overflow:hidden;border-radius:24px;padding:3.2rem 2.2rem 2.6rem;color:#fff;text-align:center;
  background:radial-gradient(circle at 15% 20%,rgba(255,255,255,.18),transparent 40%),radial-gradient(circle at 85% 80%,rgba(255,193,7,.28),transparent 45%),linear-gradient(135deg,#1b2a4e 0%,#5b2a86 52%,#dc3545 100%);
  box-shadow:0 18px 50px rgba(27,42,78,.30);margin-bottom:2.2rem}
.lp-hero:before,.lp-hero:after{content:"";position:absolute;border-radius:50%;background:rgba(255,255,255,.07)}
.lp-hero:before{width:260px;height:260px;left:-80px;bottom:-110px}
.lp-hero:after{width:180px;height:180px;right:-50px;top:-60px}
.lp-hero>*{position:relative;z-index:1}
.lp-kicker{display:inline-flex;align-items:center;gap:.5rem;padding:.35rem .9rem;border-radius:50px;background:rgba(255,255,255,.16);font-size:.8rem;letter-spacing:.08em;text-transform:uppercase;font-weight:600}
.lp-hero h1{font-family:"Ubuntu",sans-serif;font-weight:700;font-size:clamp(1.9rem,4.5vw,3rem);margin:.9rem 0 .6rem;color:#fff;line-height:1.15}
.lp-hero h1 span{color:#ffd166}
.lp-hero p.lead{max-width:680px;margin:0 auto 1.6rem;font-size:1.05rem;opacity:.93}
.lp-stats{display:flex;flex-wrap:wrap;justify-content:center;gap:.9rem;margin-bottom:1.7rem}
.lp-stat{min-width:120px;padding:.8rem 1.1rem;border-radius:16px;background:rgba(255,255,255,.14);backdrop-filter:blur(4px);border:1px solid rgba(255,255,255,.22)}
.lp-stat b{display:block;font-family:"Ubuntu",sans-serif;font-size:1.7rem;line-height:1.1}
.lp-stat small{font-size:.75rem;letter-spacing:.05em;text-transform:uppercase;opacity:.85}
.lp-search{position:relative;max-width:520px;margin:0 auto}
.lp-search i{position:absolute;left:1.1rem;top:50%;transform:translateY(-50%);color:#8a96a1;font-size:1.05rem}
.lp-search input{width:100%;border:0;border-radius:50px;padding:.95rem 1.2rem .95rem 2.9rem;font-size:1rem;box-shadow:0 8px 24px rgba(0,0,0,.22);outline:none;color:#2b3440}
.lp-search input:focus{box-shadow:0 8px 24px rgba(0,0,0,.22),0 0 0 4px rgba(255,209,102,.55)}
.lp-features{display:grid;grid-template-columns:repeat(5,1fr);gap:1rem;margin-bottom:2.6rem}
.lp-feature{background:#fff;border-radius:18px;padding:1.2rem 1rem;text-align:center;box-shadow:0 6px 22px rgba(78,93,107,.10);border-bottom:4px solid var(--c);transition:.25s}
.lp-feature:hover{transform:translateY(-5px);box-shadow:0 14px 30px rgba(78,93,107,.18)}
.lp-feature i{display:inline-flex;width:52px;height:52px;border-radius:50%;align-items:center;justify-content:center;font-size:1.5rem;color:#fff;background:var(--c);margin-bottom:.6rem}
.lp-feature h3{font-size:.98rem;font-weight:700;margin:0 0 .15rem}
.lp-feature p{font-size:.8rem;margin:0;color:#6b7785}
.lp-section-title{text-align:center;margin-bottom:1.6rem}
.lp-section-title h2{font-family:"Ubuntu",sans-serif;font-weight:700;font-size:1.7rem;margin:0}
.lp-section-title h2:after{content:"";display:block;width:64px;height:4px;border-radius:4px;margin:.6rem auto 0;background:linear-gradient(90deg,#5b2a86,#dc3545)}
.lp-books{display:grid;grid-template-columns:repeat(auto-fill,minmax(330px,1fr));gap:1.7rem;align-items:start}
.lp-book{position:relative;background:#fff;border-radius:22px;overflow:hidden;box-shadow:0 10px 30px rgba(78,93,107,.14);transition:.3s;display:flex;flex-direction:column}
.lp-book:hover{transform:translateY(-6px);box-shadow:0 20px 44px rgba(78,93,107,.24)}
.lp-cover{position:relative;overflow:hidden;color:#fff;padding:1.5rem 1.5rem 1.3rem;background:linear-gradient(135deg,var(--a),var(--b));min-height:150px;display:flex;flex-direction:column;justify-content:flex-end}
.lp-cover .big{position:absolute;right:-6px;top:-22px;font-family:"Ubuntu",sans-serif;font-weight:700;font-size:8.5rem;line-height:1;color:rgba(255,255,255,.17)}
.lp-cover .ico{position:absolute;left:1.3rem;top:1.15rem;width:44px;height:44px;border-radius:14px;background:rgba(255,255,255,.22);display:flex;align-items:center;justify-content:center;font-size:1.35rem}
.lp-cover small{font-size:.74rem;letter-spacing:.1em;text-transform:uppercase;opacity:.9;font-weight:600}
.lp-cover h3{font-family:"Ubuntu",sans-serif;font-size:1.35rem;margin:.15rem 0 0;color:#fff;line-height:1.25}
.lp-meta{display:flex;align-items:center;justify-content:space-between;gap:.6rem;padding:.9rem 1.3rem;border-bottom:1px solid #eef1f4}
.lp-pill{font-size:.78rem;font-weight:700;padding:.28rem .75rem;border-radius:50px;background:color-mix(in srgb,var(--a),#fff 88%);color:var(--a)}
.lp-pill.soon{background:#eef1f4;color:#7b8794}
.lp-start{font-size:.85rem;font-weight:700;color:var(--a);text-decoration:none;display:inline-flex;align-items:center;gap:.3rem}
.lp-start:hover{color:var(--b)}
.lp-book details summary{list-style:none;cursor:pointer;display:flex;align-items:center;justify-content:space-between;padding:.85rem 1.3rem;font-weight:600;font-size:.92rem;color:#3b4654;user-select:none}
.lp-book details summary::-webkit-details-marker{display:none}
.lp-book details summary i{transition:.25s;color:var(--a)}
.lp-book details[open] summary i{transform:rotate(180deg)}
.lp-book details summary:hover{background:#f7f8fa}
.lp-list{list-style:none;margin:0;padding:0 0 .7rem;max-height:420px;overflow:auto}
.lp-list li a,.lp-list li div{display:flex;align-items:center;gap:.75rem;padding:.5rem 1.3rem;color:#3b4654;text-decoration:none;font-size:.9rem;transition:.18s}
.lp-list li a:hover{background:color-mix(in srgb,var(--a),#fff 91%);color:var(--a);padding-left:1.6rem}
.lp-list .n{flex:0 0 auto;width:27px;height:27px;border-radius:50%;display:inline-flex;align-items:center;justify-content:center;background:linear-gradient(135deg,var(--a),var(--b));color:#fff;font-weight:700;font-size:.72rem}
.lp-list .soon{opacity:.5}
.lp-list .soon .n{background:#aab4be}
.lp-list .tag{margin-left:auto;font-size:.66rem;font-weight:700;text-transform:uppercase;color:#8a96a1}
.lp-list li.hide{display:none}
.lp-comingsoon{padding:1.1rem 1.3rem 1.4rem;color:#7b8794;font-size:.9rem;display:flex;align-items:center;gap:.5rem}
.lp-noresult{text-align:center;color:#7b8794;padding:1.5rem;display:none}
@media (max-width:991px){.lp-features{grid-template-columns:repeat(2,1fr)}.lp-books{grid-template-columns:1fr}.lp-hero{padding:2.4rem 1.2rem 2rem;border-radius:18px}}
"""
LANDING_JS = r"""
(function(){
  var q=document.getElementById('lp-q'); if(!q) return;
  var books=[].slice.call(document.querySelectorAll('.lp-book'));
  var none=document.getElementById('lp-none');
  q.addEventListener('input',function(){
    var t=q.value.trim().toLowerCase(), any=false;
    books.forEach(function(b){
      var hit=false;
      [].forEach.call(b.querySelectorAll('.lp-list li'),function(li){
        var m=!t||li.textContent.toLowerCase().indexOf(t)>-1; li.classList.toggle('hide',!m); if(m&&t) hit=true;
      });
      var title=b.getAttribute('data-title').toLowerCase();
      var show=!t||hit||title.indexOf(t)>-1;
      b.style.display=show?'':'none'; if(show) any=true;
      var d=b.querySelector('details'); if(d&&t&&hit) d.open=true;
    });
    none.style.display=any?'none':'block';
  });
})();
"""
PALETTE=[("#dc3545","#ff7a59","bi-stars"),("#0d6efd","#4cc9f0","bi-shield-shaded"),("#198754","#7bd88f","bi-trophy"),
         ("#fd7e14","#ffc107","bi-heart"),("#6f42c1","#d63384","bi-lightning-charge"),("#0aa2c0","#20c997","bi-book"),
         ("#b02a37","#fd7e14","bi-patch-check-fill"),("#5b2a86","#0d6efd","bi-fire"),("#146c43","#0aa2c0","bi-globe-americas")]
FEATS=[("Teacher’s Guide","Step-by-step lesson plan","bi-journal-richtext","#dc3545"),
       ("Workbook with Answers","For the teacher","bi-patch-check","#198754"),
       ("Student Workbook","Printable activity pages","bi-pencil-square","#0d6efd"),
       ("Crafts","Hands-on activities","bi-scissors","#fd7e14"),
       ("Games","Learn through play","bi-controller","#6f42c1")]
nlessons=sum(len(T[i]) for i in BUILTD)
nbooks=len(BUILTD)
cards=''
for i,(t,f,c) in enumerate(BOOKS,1):
    A,B,ico=PALETTE[i-1]
    if BUILTD.get(i):
        n_=len(BUILTD[i])
        items=''.join(f'<li><a href="Resources/SundaySchool_Lessons/Malayalam/{f}/{lname(n)}.html"><span class="n">{n}</span><span>{E(D[i][n-1])}</span></a></li>' for n in BUILTD[i])
        meta=f'<span class="lp-pill">{n_} lessons</span><a class="lp-start" href="Resources/SundaySchool_Lessons/Malayalam/{f}/lesson-01.html">Start Lesson 1 <i class="bi bi-arrow-right"></i></a>'
        body=f'<details><summary><span>Browse all {n_} lessons</span><i class="bi bi-chevron-down"></i></summary><ul class="lp-list">{items}</ul></details>'
    else:
        meta=f'<span class="lp-pill soon">{c} lessons</span><span class="lp-pill soon">Coming soon</span>'
        body='<div class="lp-comingsoon"><i class="bi bi-hourglass-split"></i> Lessons for this book are on the way.</div>'
    cards+=f"""
      <div class="lp-book" style="--a:{A};--b:{B}" data-title="Book {i} {E(t)}" data-aos="fade-up">
        <div class="lp-cover"><span class="big">{i}</span><span class="ico"><i class="bi {ico}"></i></span><small>Book {i}</small><h3>{E(t)}</h3></div>
        <div class="lp-meta">{meta}</div>
        {body}
      </div>"""
feats=''.join(f'<div class="lp-feature" style="--c:{c}"><i class="bi {ic}"></i><h3>{E(h)}</h3><p>{E(p)}</p></div>' for h,p,ic,c in FEATS)
section=f"""<section id="lesson-books" class="section">
      <div class="container">
        <div class="lp-hero" data-aos="fade-up">
          <span class="lp-kicker"><i class="bi bi-book-half"></i> Christian Sunday School</span>
          <h1>Malayalam - Bible Lessons for <span>Kids &amp; Children</span></h1>
          <p class="lead">Nine books of Bible lessons in Malayalam (മലയാളം), with a Teacher’s Guide, workbooks, crafts and games for every lesson.</p>
          <div class="lp-stats">
            <div class="lp-stat"><b>{nbooks}</b><small>Books</small></div>
            <div class="lp-stat"><b>{nlessons}</b><small>Lessons</small></div>
            <div class="lp-stat"><b>5</b><small>Resources each</small></div>
          </div>
          <div class="lp-search"><i class="bi bi-search"></i><input id="lp-q" type="search" placeholder="Search a lesson, e.g. Noah, David, Jesus..." aria-label="Search lessons"></div>
        </div>
        <div class="lp-features" data-aos="fade-up">{feats}</div>
        <div class="lp-section-title"><h2>Choose a Book</h2></div>
        <div class="lp-books">{cards}
        </div>
        <p class="lp-noresult" id="lp-none">No lessons match your search.</p>
      </div>
    </section><!-- /Lesson books -->
    <script>{LANDING_JS}</script>"""
os.makedirs(f'{LROOT}/assets',exist_ok=True)
open(f'{LROOT}/assets/landing.css','w',encoding='utf-8').write(LANDING_CSS)
new=land
new,k=re.subn(r'<section id="lesson-books".*?</section><!-- /Lesson books -->(\s*<script>\s*\(function\(\)\{\s*var q=document\.getElementById\(\'lp-q\'\).*?</script>)?',lambda m:section,new,flags=re.S)
if k!=1: sys.exit('Could not find the lesson list in the landing page')
new=new.replace('</head>','  '+KFONT+'\n  <link href="Resources/SundaySchool_Lessons/Malayalam/assets/landing.css" rel="stylesheet">\n  <link href="Resources/SundaySchool_Lessons/Malayalam/assets/malayalam.css" rel="stylesheet">\n</head>',1)
open(LAND,'w',encoding='utf-8').write(new)
print('Done. Landing page and lesson pages updated in',OUT)
