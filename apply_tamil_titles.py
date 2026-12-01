#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""Apply the corrected Tamil lesson titles (90 lessons, Books 1-9) everywhere:

  1. Word files   D:\AI_Claude\SundaySchool_Tamil\Book-N-...\<n>. <Lesson>\*.docx      (title line only)
  2. Website      lesson-NN.html, lesson-index.html of each book, the Tamil lessons landing page,
                  and the Word copies in  ...\Tamil\Book-N-...\lesson-NN\*.docx
  3. App data     ABBA-Sunday-School\data\tamil.json  (then run  python extract_and_upload.py --upload  for the live app)
  4. PDFs         re-makes each changed "Workbook-For-Student" PDF (source + website copy) and the 9 combined
                  "Book-N-Student-Workbook" PDFs (needs Microsoft Word - or LibreOffice - and pypdf).

Usage:  python apply_tamil_titles.py                 (everything)
        python apply_tamil_titles.py --dry           (only report what would change)
        python apply_tamil_titles.py --no-pdf        (steps 1-3 only)
Options: --src=  --web=  --landing=  --json=   (override the default folders)
"""
import os, re, sys, json, zipfile, shutil, glob, html, io

def arg(n, d=None):
    for a in sys.argv[1:]:
        if a.startswith('--' + n + '='): return a.split('=', 1)[1]
    return d
DRY = '--dry' in sys.argv
NOPDF = '--no-pdf' in sys.argv
SRC = arg('src', r'D:\AI_Claude\SundaySchool_Tamil')
WEBROOT = r'D:\Paul\Ministry\LRM\Website\webProject\lrmindia'
WEB = arg('web', WEBROOT + r'\Resources\SundaySchool_Lessons\Tamil')
LANDING = arg('landing', WEBROOT + r'\Christian-Sunday-School-Kids-Children-Lessons-Tamil.html')
JSONP = arg('json', r'D:\AI_Claude\ABBA-Sunday-School\data\tamil.json')

MAP = {
"1-9": {
"old": "யோபு தேவபக்தியான வாழ்க்கை வாழ்கிறான்",
"new": "யோபுவின் தேவபக்தியுள்ள வாழ்க்கை"
},
"1-11": {
"old": "யோபு துன்பப்படுகிறான்",
"new": "யோபுவின் துன்பம்"
},
"1-12": {
"old": "யோபு மீண்டும் ஆசீர்வதிக்கப்படுகிறான்",
"new": "யோபு மீண்டும் ஆசீர்வதிக்கப்படுதல்"
},
"1-13": {
"old": "ஆபிரகாம் தேவனுக்குக் கீழ்ப்படிகிறான்",
"new": "தேவனுக்குக் கீழ்ப்படிந்த ஆபிரகாம்"
},
"1-14": {
"old": "லோத்தின் தெரிவு",
"new": "லோத்தின் தெரிந்தெடுப்பு"
},
"1-15": {
"old": "ஆபிரகாம் லோத்தை மீட்கிறான்",
"new": "ஆபிரகாமினால் மீட்கப்பட்ட லோத்து"
},
"1-17": {
"old": "இஸ்மவேல் பிறக்கிறான்",
"new": "இஸ்மவேலின் பிறப்பு"
},
"1-18": {
"old": "தேவன் தம் வாக்குத்தத்தத்தைப் புதுப்பிக்கிறார்",
"new": "வாக்குமாறாத தேவன்"
},
"1-19": {
"old": "சோதோமுக்காக ஆபிரகாம் ஜெபிக்கிறான்",
"new": "சோதோமுக்காக ஆபிரகாமின் விண்ணப்பம்"
},
"1-20": {
"old": "தேவன் ஆபிரகாமைச் சோதிக்கிறார்",
"new": "தேவன் ஆபிரகாமை சோதித்தல்"
},
"1-21": {
"old": "ஈசாக்குக்கு மனைவியைத் தேடுதல்",
"new": "ஈசாக்கின் திருமணம்"
},
"1-22": {
"old": "தேவன் வாக்குப்பண்ணிய குமாரனை அனுப்புகிறார்",
"new": "வாக்குத்தத்தம் பண்ணப்பட்ட தேவ குமாரன்"
},
"1-24": {
"old": "தோமா உயிர்த்தெழுந்த இயேசுவைச் சந்திக்கிறான்",
"new": "உயிர்த்தெழுந்த இயேசுவை சந்தித்த தோமா"
},
"2-22": {
"old": "இயேசு மோசேயோடு பேசுகிறார்",
"new": "மோசேயோடு பேசிய இயேசு"
},
"3-1": {
"old": "யோசுவா அமலேக்கியரோடு போரிடுகிறான்",
"new": "யோசுவா அமலேக்கியரோடு போரிடுதல்"
},
"3-2": {
"old": "பன்னிரண்டு இஸ்ரவேலர் வாக்குத்தத்த தேசத்தை ஆராய்கிறார்கள்",
"new": "பன்னிரண்டு இஸ்ரவேலர் வாக்குத்தத்த தேசத்தை வேவு பார்த்தல்"
},
"3-3": {
"old": "இஸ்ரவேலர் யோர்தானைக் கடந்து கானானுக்குள் செல்கிறார்கள்",
"new": "இஸ்ரவேலர் யோர்தானைக் கடந்து கானானுக்குள் செல்லுதல்"
},
"3-4": {
"old": "எரிகோவின் மதில்கள் இடிந்து விழுகின்றன",
"new": "இடிந்த எரிகோவின் மதில்கள்"
},
"3-7": {
"old": "தேவன் ஒரு நாளை நீட்டிக்கிறார்",
"new": "தேவன் ஒரு நாளை நீட்டித்தல்"
},
"3-8": {
"old": "இஸ்ரவேலின் தலைவன் யோசுவா விடைபெறுகிறான்",
"new": "இஸ்ரவேலின் தலைவன் யோசுவா விடைபெறுதல்"
},
"3-9": {
"old": "தெபோராள் தேவனுடைய குரலாகச் செயல்படுகிறாள்",
"new": "தெபோராள் தேவனுடைய குரலாகச் செயல்படுதல்"
},
"3-10": {
"old": "இஸ்ரவேலர் சிசெராவை வெல்ல தேவன் உதவுகிறார்",
"new": "சிசெராவை வெல்ல இஸ்ரவேலருக்கு தேவன் உதவுதல்"
},
"3-11": {
"old": "யவேல் சிசெராவைக் கொல்கிறாள்",
"new": "சிசெராவைக் கொன்ற யாகேல்"
},
"3-12": {
"old": "இஸ்ரவேலர் கொண்டாடி தேவனைத் துதிக்கிறார்கள்",
"new": "இஸ்ரவேலர் தேவனைத் துதித்துக் கொண்டாடுதல்"
},
"4-1": {
"old": "ஒரு குடும்பம் பஞ்சத்திலிருந்து தப்பி ஓடுகிறது",
"new": "பஞ்சத்தில் தப்பிய குடும்பம்"
},
"4-2": {
"old": "நகோமியும் ரூத்தும் இஸ்ரவேலுக்குத் திரும்புகிறார்கள்",
"new": "நகோமியும் ரூத்தும் இஸ்ரவேலுக்குத் திரும்புதல்"
},
"4-7": {
"old": "அன்னாள் தேவனிடம் ஜெபிக்கிறாள்",
"new": "அன்னாள் தேவனிடம் ஜெபித்தல்"
},
"4-9": {
"old": "சாமுவேல் இஸ்ரவேலுக்காக ஜெபிக்கிறார்",
"new": "சாமுவேல் இஸ்ரவேலுக்காக ஜெபித்தல்"
},
"4-10": {
"old": "சாமுவேல் சவுலை எண்ணெயால் அபிஷேகம் செய்கிறார்",
"new": "சாமுவேல் சவுலை எண்ணெயால் அபிஷேகம் செய்தல்"
},
"4-11": {
"old": "சவுல் சாமுவேலின் அங்கியைக் கிழிக்கிறான்",
"new": "சாமுவேலின் அங்கியைக் கிழித்த சவுல்"
},
"4-13": {
"old": "மேய்ப்பர் சிறுவன் தாவீது",
"new": "மேய்ப்பனாகிய சிறுவன் தாவீது"
},
"4-15": {
"old": "தாவீதைக் கொல்ல சவுல் முயல்கிறான்",
"new": "தாவீதைக் கொல்ல முயன்ற சவுல்"
},
"4-16": {
"old": "தாவீது சவுலின் உயிரைக் காப்பாற்றுகிறான்",
"new": "சவுலின் உயிரைக் காப்பாற்றிய தாவீது"
},
"4-17": {
"old": "தாவீது ராஜாவாக்கப்படுகிறான்",
"new": "தாவீது ராஜாவாக்கப்படுதல்"
},
"4-20": {
"old": "இயேசு எருசலேமுக்குள் நுழைகிறார்",
"new": "இயேசு எருசலேமுக்குள் நுழைதல்"
},
"4-21": {
"old": "பறவைகள் எலியாவுக்கு உணவளிக்கின்றன",
"new": "எலியாவுக்கு உணவளித்த காகங்கள்"
},
"4-23": {
"old": "எலியா என்றென்றும் தேவனோடு வாழப் போகிறார்",
"new": "எலியாவின் பரலோகப் பயணம்"
},
"4-24": {
"old": "மோசேயும் எலியாவும் இயேசுவோடு தோன்றுகிறார்கள்",
"new": "மோசேயும் எலியாவும் இயேசுவோடு தோன்றுதல்"
},
"5-1": {
"old": "நாகமான் எலிசாவைச் சந்திக்கிறான்",
"new": "நாகமான் எலிசாவைச் சந்தித்தல்"
},
"5-2": {
"old": "நாகமான் குணமடைகிறான்",
"new": "நாகமான் குணமடைதல்"
},
"5-6": {
"old": "நான்கு குஷ்டரோகிகள் நற்செய்தியைக் கொண்டு செல்கிறார்கள்",
"new": "நற்செய்தியைக் கொண்டு சென்ற நான்கு குஷ்டரோகிகள்"
},
"5-7": {
"old": "யோனா தேவனை விட்டு ஓடுகிறான்",
"new": "தவறான திசையில் பயணித்த யோனா"
},
"5-11": {
"old": "மொர்தெகாய் உண்மையற்றவனாக இருக்க மறுக்கிறான்",
"new": "மொர்தெகாயின் நேர்மை"
},
"6-9": {
"old": "கணக்குப் பார்ப்பது மன்னிப்பல்ல",
"new": "மன்னித்த ராஜா; மன்னிக்காத ஊழியன்!"
},
"6-13": {
"old": "இயேசு ஞானஸ்நானம் பெறுகிறார்",
"new": "இயேசு ஞானஸ்நானம் பெறுதல்"
},
"6-14": {
"old": "இயேசு தம் சீடர்களை அழைக்கிறார்",
"new": "சீடனாக வாழ இயேசுவின் அழைப்பு"
},
"6-15": {
"old": "இயேசு குஷ்டரோகியைக் குணமாக்குகிறார்",
"new": "இயேசு குஷ்டரோகியைக் குணமாக்குதல்"
},
"6-16": {
"old": "முடக்குவாதமுள்ளவன் நடக்கிறான்",
"new": "முடக்குவாதமுள்ளவன் பெற்ற அற்புதம்"
},
"6-18": {
"old": "இயேசு புயலை அமர்த்துகிறார்",
"new": "இயேசு புயலை அமர்த்துதல்"
},
"6-19": {
"old": "ஒரு பெண் கடைசியில் குணமடைகிறாள்",
"new": "பெரும்பாடுள்ள பெண் குணமடைதல்"
},
"6-20": {
"old": "இறந்த சிறுமி மீண்டும் உயிர் பெறுகிறாள்",
"new": "இறந்த சிறுமி மீண்டும் உயிர் பெறுதல்"
},
"6-22": {
"old": "செவிடும் ஊமையுமான மனிதன் கேட்டுப் பேசுகிறான்",
"new": "செவிடும் ஊமையுமான மனிதன் பேசுதல்"
},
"6-23": {
"old": "இயேசு குருட்டுத்தன்மையைக் குணமாக்குகிறார்",
"new": "இயேசு குருடனை குணமாக்குதல்"
},
"7-1": {
"old": "இயேசு பெத்லகேமில் பிறந்தார்",
"new": "இயேசுவின் பிறப்பு"
},
"7-2": {
"old": "இயேசு தண்ணீரைத் திராட்சரசமாக்கினார்",
"new": "இயேசு தண்ணீரைத் திராட்சை ரசம் ஆக்குதல்"
},
"7-3": {
"old": "இயேசு நிக்கொதேமுவுடன் பேசுகிறார்",
"new": "இயேசு நிக்கொதேமுவுடன் பேசுதல்"
},
"7-4": {
"old": "அரசு அதிகாரி இயேசுவின் முன் முழங்கால்படியிடுகிறான்",
"new": "இயேசுவின் வார்த்தைக்கு வல்லமை உண்டு!"
},
"7-6": {
"old": "இயேசு 5000 பேருக்கு உணவளிக்கிறார்",
"new": "இயேசு 5000 பேருக்கு உணவளித்தல்"
},
"7-7": {
"old": "இயேசு தண்ணீர்மேல் நடக்கிறார்",
"new": "இயேசு தண்ணீர்மேல் நடத்தல்"
},
"7-8": {
"old": "இயேசு குருடனைக் குணமாக்குகிறார்",
"new": "இயேசு குருடனை குணமாக்குதல்"
},
"7-9": {
"old": "இயேசு லாசருவைக் கல்லறையிலிருந்து அழைக்கிறார்",
"new": "மரித்த லாசருவை உயிரோடு எழுப்பிய இயேசு"
},
"7-10": {
"old": "இயேசு சிலுவையில் மரிக்கிறார்",
"new": "இயேசு சிலுவையில் மரித்தல்"
},
"7-12": {
"old": "இயேசு தம் நண்பர்களுக்குத் தோன்றுகிறார்",
"new": "உயிர்த்தெழுந்த பின் இயேசு தம் சீடர்களுக்கு காட்சியளித்தல்"
},
"7-13": {
"old": "உயிர்த்தெழுந்த இயேசு இரண்டு நண்பர்களுக்குப் போதிக்கிறார்",
"new": "உயிர்த்தெழுந்த பின் எம்மாவு சீடர்களை சந்தித்த இயேசு"
},
"7-14": {
"old": "பன்றிகளுக்கு நடுவே அன்பான மகன்",
"new": "பன்றி மேய்த்த செல்வந்தனின் அன்பான மகன்"
},
"7-15": {
"old": "காணாமற்போன மகன் வீடு திரும்புகிறான்",
"new": "வீடு திரும்பிய செல்வந்தனின் அன்பான மகன்"
},
"7-19": {
"old": "இருவர் தேவனுக்கு முன்பாக வருகிறார்கள்",
"new": "தேவாலயத்துக்கு வந்த இருவர்"
},
"7-22": {
"old": "காயமடைந்த அந்நியனைப் பராமரித்தல்",
"new": "நல்ல சமாரியன்"
},
"7-23": {
"old": "வீட்டின் எஜமான் திரும்பி வருகிறார்",
"new": "வீட்டின் எஜமான் திரும்பி வருதல்"
},
"7-24": {
"old": "இயேசுவைக் காண மரத்தின் மேல்",
"new": "இயேசுவை காணவந்த சகேயு"
},
"8-1": {
"old": "கர்த்தராகிய இயேசு பிதாவிடம் திரும்புதல்",
"new": "பரலோகத்திற்கு சென்ற இயேசு"
},
"8-3": {
"old": "பேதுரு பிரசங்கிக்கத் தொடங்குகிறார்",
"new": "பேதுருவின் பிரசங்கம்"
},
"8-7": {
"old": "ஸ்தேவான் – மரணபரியந்தம் உண்மையுள்ளவன்",
"new": "மரண பரியந்தம் உண்மையாயிருந்த ஸ்தேவான்"
},
"8-8": {
"old": "நற்செய்தி ஆப்பிரிக்காவைச் சென்றடைகிறது",
"new": "ஆப்பிரிக்காவை சென்றடைந்த நற்செய்தி"
},
"8-10": {
"old": "பேதுரு கொர்நேலியுவின் வீட்டுக்குச் செல்கிறார்",
"new": "கொர்நேலியுவின் வீட்டில் பேதுரு"
},
"8-14": {
"old": "அனனியா பவுலைச் சந்திக்கிறான்",
"new": "அனனியா பவுல் சந்திப்பு"
},
"8-15": {
"old": "சபை மிஷனரிகளை அனுப்புகிறது",
"new": "ஊழியர்களை அனுப்பிய சபை"
},
"8-16": {
"old": "மிஷனரி செய்தி",
"new": "நற்செய்தி அறிவித்தல்"
},
"8-17": {
"old": "தேவன் பவுலை வழிநடத்துகிறார்",
"new": "பவுலை வழிநடத்திய தேவன்"
},
"8-18": {
"old": "பிலிப்பியில் பவுலும் சீலாவும் சிக்கலில்",
"new": "பிலிப்பி சிறையில் பவுலும் சீலாவும்"
},
"8-21": {
"old": "பவுல் மரணத்தை எதிர்கொள்கிறான்",
"new": "பவுலின் மரணம்"
},
"8-22": {
"old": "அரசர்களுக்கு ஒரு செய்தி",
"new": "ஆட்சியாளர்களுக்கும் நற்செய்தி"
},
"9-2": {
"old": "பாடம் 2 – தேவன் முதல் ஆணையும் பெண்ணையும் படைக்கிறார்",
"new": "தேவன் படைத்த முதல் மனிதன்"
},
"9-3": {
"old": "பாடம் 3 – உலகில் பாவம் வருகிறது",
"new": "பாவத்தின் துவக்கம்"
},
"9-11": {
"old": "பாடம் 11 – இயேசு பிறக்கிறார்",
"new": "இயேசுவின் பிறப்பு"
},
"9-14": {
"old": "இயேசு சிலுவையில் அறையப்படுகிறார்",
"new": "இயேசு சிலுவையில் அறையப்படுதல்"
},
"9-16": {
"old": "இயேசு தம் சீடர்களுக்குத் தரிசனமாகிறார்",
"new": "இயேசு தம் சீடர்களுக்குத் தரிசனமாகுதல்"
},
"9-17": {
"old": "இயேசு பரலோகத்துக்குத் திரும்புகிறார்",
"new": "இயேசு பரலோகத்திற்கு செல்லுதல்"
},
"9-25": {
"old": "தேவனுக்கு தீய ஆவிகள்மேல் அதிகாரம் உண்டு",
"new": "அசுத்த ஆவியின் மேல் அதிகாரமுள்ள இயேசு"
},
"9-32": {
"old": "இயேசு மீண்டும் வருகிறார்",
"new": "இயேசு மீண்டும் வரப்போகிறார்"
}
}

PRE = r'^[\s\*#]*(?:பாடம்\s*[-–]?\s*\d+\s*[:–\-]\s*)?'
POST = r'[\s\*]*$'
def variants(old):
    v = [old]
    s = re.sub(r'^பாடம்\s*[-–]?\s*\d+\s*[–\-:]\s*', '', old)
    if s != old: v.append(s)
    return v
def full_re(old):
    return re.compile(PRE + '(' + '|'.join(re.escape(x) for x in variants(old)) + ')' + POST)

TAM = re.compile('[\u0b80-\u0bff]')
def ctx_ok(s, i, j):
    p = s[max(0, i - 12):i]; n = s[j:j + 4]
    pre = p.endswith(('>', '"', ': ', '– ', '- ', "'")) or re.search(r'(?:^|[">\s])\d+ $', p) is not None
    post = (n[:1] in ('<', '"', "'") or n.startswith(' –') or re.match(r' [A-Za-z]', n) is not None
            or re.match(r'\s*<', s[j:j + 12]) is not None)
    return pre and post

def html_replace(s, old, new):
    """replace the title inside one HTML fragment, only where it stands alone (not inside a longer sentence)"""
    cnt = 0
    for v in sorted(variants(old), key=len, reverse=True):
        out = []; pos = 0
        while True:
            i = s.find(v, pos)
            if i < 0: out.append(s[pos:]); break
            j = i + len(v)
            if ctx_ok(s, i, j): out.append(s[pos:i]); out.append(new); cnt += 1
            else: out.append(s[pos:j])
            pos = j
        s = ''.join(out)
    return s, cnt

LI = re.compile(r'<li\b[^>]*>(?:(?!</li>).)*?</li>', re.S)
def li_replace(s, rx_href, old, new):
    cnt = 0
    def f(m):
        nonlocal cnt
        t = m.group(0)
        if not rx_href.search(t): return t
        t2, c = html_replace(t, old, new); cnt += c; return t2
    return LI.sub(f, s), cnt

# ------------------------------------------------------------------ docx
P = re.compile(r'<w:p[ >].*?</w:p>', re.S)
T = re.compile(r'(<w:t(?: [^>]*)?>)([^<]*)(</w:t>)')
def unesc(x): return x.replace('&lt;', '<').replace('&gt;', '>').replace('&quot;', '"').replace('&apos;', "'").replace('&amp;', '&')
def esc(x): return x.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

def fix_para(p, rx, new):
    ts = list(T.finditer(p))
    if not ts: return p, 0
    texts = [unesc(m.group(2)) for m in ts]
    joined = ''.join(texts)
    m = rx.match(joined)
    if not m: return p, 0
    s, e = m.start(1), m.end(1)
    out = []; pos = 0; placed = False
    for k, tm in enumerate(ts):
        a, b = pos, pos + len(texts[k]); pos = b
        if b <= s or a >= e:
            nt = texts[k]
        else:
            keep_l = texts[k][:max(0, s - a)]; keep_r = texts[k][max(0, e - a):] if e < b else ''
            nt = keep_l + (new if not placed else '') + keep_r; placed = True
        out.append(nt)
    res = []; last = 0
    for k, tm in enumerate(ts):
        open_tag = tm.group(1)
        if 'xml:space' not in open_tag: open_tag = open_tag[:-1] + ' xml:space="preserve">'
        res.append(p[last:tm.start()]); res.append(open_tag + esc(out[k]) + tm.group(3)); last = tm.end()
    res.append(p[last:])
    return ''.join(res), 1

def fix_docx(path, old, new):
    rx = full_re(old); n = 0
    zin = zipfile.ZipFile(path); buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if re.match(r'word/(document|header\d*|footer\d*)\.xml$', it.filename):
                x = data.decode('utf-8'); c = [0]
                def f(m):
                    r, k = fix_para(m.group(0), rx, new); c[0] += k; return r
                x2 = P.sub(f, x)
                if c[0]: data = x2.encode('utf-8'); n += c[0]
            zout.writestr(it, data)
    zin.close()
    if n and not DRY:
        with open(path, 'wb') as f: f.write(buf.getvalue())
    return n

def find_dir(parent, prefix):
    if not os.path.isdir(parent): return None
    for d in sorted(os.listdir(parent)):
        if d.startswith(prefix) and os.path.isdir(os.path.join(parent, d)): return os.path.join(parent, d)
def rd(p):
    with open(p, encoding='utf-8') as f: return f.read()
def wr(p, s):
    with open(p, 'w', encoding='utf-8', newline='') as f: f.write(s)

def main():
    rep = []; changed_lessons = []
    docx_n = html_n = web_docx_n = 0
    for key, v in MAP.items():
        b, l = map(int, key.split('-')); old, new = v['old'], v['new']
        # ---- 1. Word files (source)
        bdir = find_dir(SRC, 'Book-%d-' % b); ldir = find_dir(bdir, '%d. ' % l) if bdir else None
        hit_files = []
        if ldir:
            for f in sorted(glob.glob(os.path.join(ldir, '*.docx'))):
                k = fix_docx(f, old, new)
                if k: hit_files.append(os.path.basename(f)[:1]); docx_n += 1
            if not any(h in hit_files for h in ('2',)): rep.append('Book %d lesson %d: title not found in the student workbook (%s)' % (b, l, ldir))
            if hit_files: changed_lessons.append((b, l, ldir))
        else: rep.append('Book %d lesson %d: source folder not found' % (b, l))
        # ---- 2. website
        wb = find_dir(WEB, 'Book-%d-' % b)
        if wb:
            nn = 'lesson-%02d' % l
            pg = os.path.join(wb, nn + '.html')
            if os.path.exists(pg):
                s = rd(pg); s2, c = html_replace(s, old, new)
                if c:
                    if not DRY: wr(pg, s2)
                    html_n += 1
                else: rep.append('Book %d lesson %d: title not found in %s' % (b, l, pg))
            ix = os.path.join(wb, 'lesson-index.html')
            if os.path.exists(ix):
                s = rd(ix); s2, c = li_replace(s, re.compile(r'href="%s\.html"' % nn), old, new)
                if c:
                    if not DRY: wr(ix, s2)
                else: rep.append('Book %d lesson %d: not found in lesson-index.html' % (b, l))
            wd = os.path.join(wb, nn)
            if os.path.isdir(wd):
                for f in glob.glob(os.path.join(wd, '*.docx')):
                    if fix_docx(f, old, new): web_docx_n += 1
    # landing page
    if os.path.exists(LANDING):
        s = rd(LANDING)
        for key, v in MAP.items():
            b, l = map(int, key.split('-'))
            s, c = li_replace(s, re.compile(r'Book-%d-[^"]*/lesson-%02d\.html' % (b, l)), v['old'], v['new'])
            if not c: rep.append('Book %d lesson %d: not found on the landing page' % (b, l))
        if not DRY: wr(LANDING, s)
    # ---- 3. app data
    if os.path.exists(JSONP):
        d = json.load(open(JSONP, encoding='utf-8')); nj = 0
        for x in d['lessons']:
            v = MAP.get('%d-%d' % (x['book_no'], x['lesson_no']))
            if v and x['title_native'] in variants(v['old']): x['title_native'] = v['new']; nj += 1
        for c in d['contents']:
            v = MAP.get('%d-%d' % (c['book_no'], c['lesson_no']))
            if not v: continue
            rx = full_re(v['old']); lines = c['body'].split('\n'); ch = False
            for i, ln in enumerate(lines):
                m = rx.match(ln)
                if m: lines[i] = ln[:m.start(1)] + v['new'] + ln[m.end(1):]; ch = True
            if ch: c['body'] = '\n'.join(lines)
        if not DRY:
            with open(JSONP, 'w', encoding='utf-8') as f: json.dump(d, f, ensure_ascii=False)
        print('app data: %d lesson titles updated in %s' % (nj, JSONP))
    print('Word files changed: %d (source) + %d (website copies); web pages: %d' % (docx_n, web_docx_n, html_n))
    for r in rep: print('  NOTE:', r)
    if DRY or NOPDF: return
    pdfs(changed_lessons)

def pdfs(changed):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    try: import combine_workbooks as cw
    except Exception as e: print('PDF step skipped - combine_workbooks.py not found next to this script:', e); return
    pairs = []
    for b, l, ldir in changed:
        dx = os.path.join(ldir, '2. Workbook-For-Student.docx'); pf = os.path.join(ldir, '2. Workbook-For-Student.pdf')
        if os.path.exists(dx): pairs.append((dx, pf))
    print('Making %d lesson PDFs...' % len(pairs)); cw.make_pdfs(pairs)
    for b, l, ldir in changed:
        pf = os.path.join(ldir, '2. Workbook-For-Student.pdf'); wb = find_dir(WEB, 'Book-%d-' % b)
        if wb and os.path.exists(pf) and os.path.isdir(os.path.join(wb, 'lesson-%02d' % l)):
            shutil.copy2(pf, os.path.join(wb, 'lesson-%02d' % l, 'workbook-for-student.pdf'))
    # combined book PDFs (cover page lists the new titles)
    d = json.load(open(JSONP, encoding='utf-8'))
    cw.INFO['Tamil'] = ('த', 'தமிழ்'); cw.DOC_FONT['Tamil'] = 'Nirmala UI'
    cw.BOOK_TITLES['Tamil'] = {x['book_no']: x['title_native'] for x in d['books']}
    cw.SRC_ROOT = os.path.dirname(SRC.rstrip('\\/'))
    cw.combine('Tamil')
    for f in glob.glob(os.path.join(SRC, 'Book-*-Student-Workbook.pdf')):
        n = int(re.match(r'Book-(\d+)-', os.path.basename(f)).group(1)); wb = find_dir(WEB, 'Book-%d-' % n)
        if wb: shutil.copy2(f, os.path.join(wb, 'Book-%d-Student-Workbook.pdf' % n))
    print('PDFs done.')

if __name__ == '__main__': main()
