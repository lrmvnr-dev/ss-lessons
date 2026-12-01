"""Adds the copyright note to the end of the Teacher's Guide text on every already-built lesson page.
Run:  python add_copyright.py "D:\\Paul\\Ministry\\LRM\\Website\\webProject\\lrmindia\\Resources\\SundaySchool_Lessons"
Safe to run more than once (pages that already have the note are skipped)."""
import os,sys,re
root=sys.argv[1] if len(sys.argv)>1 else r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia\Resources\SundaySchool_Lessons'
NOTE='<p class="copyright-note" style="margin-top:2rem;padding-top:1rem;border-top:1px solid #e5e5e5;font-size:.85rem;color:#6c757d;">Copyright © Global Recordings Network. Used by permission.</p>'
done=skip=miss=0
for dp,_,fs in os.walk(root):
    for f in fs:
        if not re.match(r'lesson-\d+\.html$',f): continue
        p=os.path.join(dp,f); h=open(p,encoding='utf-8').read()
        if 'copyright-note' in h: skip+=1; continue
        a=h.find('data-panel="guide"')
        if a<0: miss+=1; continue
        b=h.find('<div class="lesson-panel"',a+10)
        if b<0: miss+=1; continue
        seg=h[a:b]
        if 'class="lesson-content"' not in seg: miss+=1; continue
        i=seg.rfind('</div>'); j=seg.rfind('</div>',0,i)   # j = end of lesson-content
        seg=seg[:j]+NOTE+seg[j:]
        open(p,'w',encoding='utf-8',newline='').write(h[:a]+seg+h[b:])
        done+=1
print(f'added: {done}, already had: {skip}, no guide text: {miss}')
