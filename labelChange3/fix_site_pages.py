"""One-time patch for the already-built lesson pages (all languages, all books).
  1. Footer address  -> Jesus House, Nirai Valvu Nagar, 2nd Street, Opp to Car set, Virudhunagar 626001
  2. Resources > Sunday School Lessons > English link  -> Christian-Sunday-School-Kids-Children-Lessons-English.html
  3. Adds Malayalam after Kannada in that dropdown (if missing)
Run:  python fix_site_pages.py "D:\\Paul\\Ministry\\LRM\\Website\\webProject\\lrmindia"
Safe to run more than once. Only files that need a change are rewritten."""
import os,re,sys
root=sys.argv[1] if len(sys.argv)>1 else r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia'
ADDR=re.compile(r'(?P<i>[ \t]*)<p>45, ?Monni street, ?Virudhunagar</p>(?P<nl>\r?\n)')
BAD=re.compile(r'href="(?P<p>(?:\.\./)*)Sunday School Lessons - (?:Hindi|Kannada|Telugu|Tamil|Malayalam|English)\.html">English')
KAN=re.compile(r'(?P<i>[ \t]*)<li><a href="(?P<p>(?:\.\./)*)Christian-Sunday-School-Kids-Children-Lessons-Kannada\.html">Kannada</a></li>(?P<nl>\r?\n)')
cnt={'files':0,'footer':0,'english':0,'malayalam':0}
for dp,dn,fs in os.walk(root):
    dn[:]=[d for d in dn if d not in ('.git','.github','node_modules')]
    for f in fs:
        if not f.lower().endswith('.html'): continue
        p=os.path.join(dp,f)
        try: s=open(p,encoding='utf-8',newline='').read()
        except Exception: continue
        o=s
        s,n1=ADDR.subn(lambda m:f'{m["i"]}<p>Jesus House, Nirai Valvu Nagar, 2nd Street,</p>{m["nl"]}{m["i"]}<p>Opp to Car set, Virudhunagar 626001</p>{m["nl"]}',s)
        s,n2=BAD.subn(lambda m:f'href="{m["p"]}Christian-Sunday-School-Kids-Children-Lessons-English.html">English',s)
        n3=0
        if 'Lessons-Malayalam.html">Malayalam' not in s:
            s,n3=KAN.subn(lambda m:m.group(0)+f'{m["i"]}<li><a href="{m["p"]}Christian-Sunday-School-Kids-Children-Lessons-Malayalam.html">Malayalam</a></li>{m["nl"]}',s)
        if s!=o:
            open(p,'w',encoding='utf-8',newline='').write(s)
            cnt['files']+=1;cnt['footer']+=n1;cnt['english']+=n2;cnt['malayalam']+=n3
print('pages changed: %(files)d | footer fixed: %(footer)d | English link fixed: %(english)d | Malayalam added: %(malayalam)d'%cnt)
