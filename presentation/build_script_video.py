# -*- coding: utf-8 -*-
import sys
sys.path.insert(0,sys.argv[1])
from docx import Document
from docx.shared import Pt,RGBColor,Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
D=Document(); st=D.styles['Normal']; st.font.name='Arial'; st.font.size=Pt(11)
for x in D.sections: x.left_margin=x.right_margin=Cm(2); x.top_margin=x.bottom_margin=Cm(1.8)
def el(p,t,**a):
    e=OxmlElement(t)
    for k,v in a.items(): e.set(qn('w:'+k),v)
    p.append(e); return e
def fill(p,text,bold=False,size=11,color=None):
    el(p._p.get_or_add_pPr(),'w:bidi')
    for i,part in enumerate(text.split('**')):
        if not part: continue
        r=p.add_run(part); b=bold or i%2==1; r.bold=b; r.font.size=Pt(size); r.font.name='Arial'
        if color: r.font.color.rgb=RGBColor(*color)
        q=r._r.get_or_add_rPr(); q.rFonts.set(qn('w:cs'),'Arial')
        if b: el(q,'w:bCs')
        el(q,'w:szCs',val=str(size*2)); el(q,'w:rtl')
    p.paragraph_format.space_after=Pt(5); return p
P=lambda t,**k: fill(D.add_paragraph(),t,**k)
def H(t):
    p=P(t,bold=True,size=14,color=(0xC8,0x50,0x10)); p.paragraph_format.space_before=Pt(12); p.paragraph_format.keep_with_next=True
def L(items,num=False):
    for i,t in enumerate(items,1):
        p=P(('%d. '%i if num else '• ')+t); p.paragraph_format.space_after=Pt(3)
        el(p._p.pPr,'w:ind',right='0',left='360',hanging='260')
def T(rows):
    t=D.add_table(len(rows),len(rows[0])); t.style='Table Grid'; el(t._tbl.tblPr,'w:bidiVisual')
    for i,r in enumerate(rows):
        for j,c in enumerate(r): fill(t.cell(i,j).paragraphs[0],c,bold=i==0,size=10)
    D.add_paragraph().paragraph_format.space_after=Pt(2)
import json
I = json.load(open(sys.argv[3], encoding='utf-8'))
P('תסריט למצגת הסופית', bold=True, size=18)
P('נועה לוי · SiamDT ו-Anti-UAV410', color=(110,110,110))
tot = sum(d['sec'] for d in I if not d['hidden'])
P('**זמן משוער:** כ-%.1f דקות, לפי 120 מילים בדקה ו-2 שניות מעבר בין שקפים. החלוקה: כ-5 דקות לבעיה, כ-5 לשיטה ולתוצאות המאמר, וכ-5 לתחרות ולניסוי. כדאי לתרגל עם שעון.' % (tot/60))
P('**סרטונים:** בשקפים 4, 5, 6, 13, 14, 18, 19 ו-20 הסרטון מתחיל לבד וחוזר בלולאה. בשקפים 2 ו-23 לוחצים על הסרטון כדי להפעיל.')
T([['חלק','שקפים','זמן'],['למה: הבעיה','1–7','%.1f דק\'' % (sum(d['sec'] for d in I[:7])/60)],['איך ומה: השיטה ותוצאות המאמר','8–16','%.1f דק\'' % (sum(d['sec'] for d in I[7:16])/60)],['אז מה: התחרות והניסוי','17–27','%.1f דק\'' % (sum(d['sec'] for d in I[16:27])/60)]])
H('מילון קצר')
T([['מונח','הסבר פשוט'],['פריים','תמונה אחת מתוך הסרטון'],['Baseline','הגרסה הבסיסית שאליה משווים, כאן בלי סף הביטחון'],['SOT / MOT','מעקב אחרי מטרה אחת / אחרי הרבה מטרות'],['תבנית','איך הרחפן נראה בפריים הראשון'],['הסחה','כתם ברקע שנראה כמו רחפן'],['Ablation','מסירים רכיב ובודקים כמה הציון יורד'],['IoU','השטח המשותף של שני מלבנים חלקי השטח הכולל'],['SA','המדד של המאמר: ממוצע הציון בכל הפריימים'],['DetA, DetPr, DetRe','איכות הזיהוי; כמה מהמלבנים נכונים; כמה מהרחפנים נמצאו'],['AssA, IDF1','עד כמה כל רחפן שומר על אותו מספר'],['HOTA','המדד הקובע בתחרות: משלב זיהוי ושיוך'],['MOTA','1 פחות מספר הטעויות חלקי מספר הרחפנים האמיתיים'],['סף ביטחון','ציון מינימלי שמתחתיו לא מדווחים על מלבן'],['Domain Gap','הבדל בין הנתונים של המאמר לנתונים של התחרות']])
t = 0
for d in I:
    H('שקף %d: %s%s' % (d['n'], d['title'].replace('\u200e',''), ' (מוסתר, לשאלות)' if d['hidden'] else ''))
    if not d['hidden']:
        P('זמן: %d שניות · מתחילים בדקה %d:%02d' % (d['sec'], t//60, t%60), color=(110,110,110)); t += d['sec']
    P('**מה לומר:** ' + d['say'])
    if d['ask']: P('**אם ישאלו:** ' + d['ask'])
    if d['body']: P('**על השקף:** ' + d['body'].replace('\u200e',''))
    P('**איור:** ' + d['fig'])
    P('**מקור:** ' + d['src'])
D.save(sys.argv[2])