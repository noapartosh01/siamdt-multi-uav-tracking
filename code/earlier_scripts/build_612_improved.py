# -*- coding: utf-8 -*-
"""Build 'מצגת 6.12 משופרת.pptx' from 'מצגת 6.12 מעודכנת.pptx'.

Changes (requested 12/12/2026):
  * remove the dataset slide (old slide 5)
  * architecture slide becomes a roadmap: known parts (grey) vs. the paper's novelties (orange)
  * one detail slide per novelty only: DS-RPN, VR-CNN, background-distractor suppression
  * decision slide: add the rule as it is actually implemented in the code
  * critique: the single image slide is replaced by 3 slides, 2 disadvantages each
  * slide numbers re-written to the new order
Facts: paper (TPAMI 2024) tables IV-VI, code trackers/SiamDT, our run (notes.txt section 11).
"""
import copy, io, sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

SRC = r'F:\seminar\presentation\מצגת 6.12 מעודכנת.pptx'
DST = r'F:\seminar\presentation\מצגת 6.12 משופרת.pptx'
if len(sys.argv) > 1:
    DST = sys.argv[1]

C = {'or': MSO_THEME_COLOR.ACCENT_1, 'gray': MSO_THEME_COLOR.ACCENT_2,
     'peach': MSO_THEME_COLOR.ACCENT_3, 'beige': MSO_THEME_COLOR.ACCENT_4,
     'dark': MSO_THEME_COLOR.ACCENT_5, 'tx1': MSO_THEME_COLOR.TEXT_1,
     'tx2': MSO_THEME_COLOR.TEXT_2, 'bg': MSO_THEME_COLOR.BACKGROUND_1}

prs = Presentation(SRC)
S = list(prs.slides)
s_title, s_video, s_task, s_chal, s_data, s_arch, s_dec, s_sa, s_res, s_abl, s_run, s_crit, s_hota = S
LAYOUT = s_arch.slide_layout


# ---------------------------------------------------------------- helpers
def set_par(p, align='r', rtl=True, space_after=None, space_before=None):
    pPr = p._p.get_or_add_pPr()
    pPr.set('algn', align)
    pPr.set('rtl', '1' if rtl else '0')
    if space_after is not None:
        p.space_after = Pt(space_after)
    if space_before is not None:
        p.space_before = Pt(space_before)


def add_run(p, text, size=12, bold=False, color='tx1', lang='he-IL'):
    r = p.add_run()
    r.text = text
    f = r.font
    f.size = Pt(size)
    f.bold = bold
    f.color.theme_color = C[color]
    r._r.get_or_add_rPr().set('lang', lang)
    return r


def text(slide, x, y, w, h, paras, align='r', anchor='t', rtl=True, inset=0.0, autofit=False):
    """paras: list of paragraphs; each paragraph is a list of (text, size, bold, color) runs
    or a dict {'runs': [...], 'after': pt, 'before': pt, 'align': 'r'}."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, m, Inches(inset))
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
    first = True
    for para in paras:
        if isinstance(para, dict):
            runs, after, before, al = para['runs'], para.get('after'), para.get('before'), para.get('align', align)
        else:
            runs, after, before, al = para, None, None, align
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        set_par(p, al, rtl, after, before)
        for r in runs:
            t, size, bold, color = (list(r) + [12, False, 'tx1'][len(r) - 1:])[:4]
            add_run(p, t, size, bold, color, 'he-IL' if rtl else 'en-US')
    return tb


def box(slide, x, y, w, h, fill='peach', shape=MSO_SHAPE.ROUNDED_RECTANGLE, line=None, radius=0.07):
    sh = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.theme_color = C[fill]
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.theme_color = C[line]
        sh.line.width = Pt(1.25)
    sh.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = radius
    sh.text_frame.text = ''
    return sh


def arrow_left(slide, x, y, w=0.32, h=0.26, color='gray'):
    return box(slide, x, y, w, h, color, MSO_SHAPE.LEFT_ARROW)


def card(slide, x, y, w, h, fill, title, sub, tcol='tx1', scol='tx2', tsize=12, ssize=9.5):
    box(slide, x, y, w, h, fill)
    paras = [[(title, tsize, True, tcol)]]
    if sub:
        paras.append({'runs': [(sub, ssize, False, scol)], 'before': 2})
    text(slide, x + 0.06, y, w - 0.12, h, paras, align='ctr', anchor='m')


def picture_blob(slide, descr):
    for sh in slide.shapes:
        if sh.shape_type == 13 and sh._element.xpath('./p:nvPicPr/p:cNvPr/@descr') == [descr]:
            return sh.image.blob
    raise KeyError(descr)


def new_slide(kicker, title):
    s = prs.slides.add_slide(LAYOUT)
    for ph in s.placeholders:
        idx = ph.placeholder_format.idx
        if idx == 100:
            ph.left, ph.top, ph.width, ph.height = Inches(0.5), Inches(0.3), Inches(9.0), Inches(0.3)
            tf = ph.text_frame
            set_par(tf.paragraphs[0])
            add_run(tf.paragraphs[0], kicker, 12, True, 'or')
        elif idx == 101:
            ph.left, ph.top, ph.width, ph.height = Inches(0.5), Inches(0.6), Inches(9.0), Inches(0.65)
            tf = ph.text_frame
            set_par(tf.paragraphs[0])
            add_run(tf.paragraphs[0], title, 26, True, 'tx1')
        else:
            ph._element.getparent().remove(ph._element)
    return s


def set_notes(slide, txt):
    ns = slide.notes_slide
    if ns.notes_text_frame is None:
        # the notes master has no body placeholder: copy the one from an existing notes page
        src = s_title.notes_slide.notes_placeholder._element
        ns.shapes._spTree.append(copy.deepcopy(src))
    tf = ns.notes_text_frame
    tf.text = txt
    for p in tf.paragraphs:
        set_par(p, 'r')


ROAD = [('רשת בסיס', 'ידוע'), ('DS-RPN', 'חדש'), ('VR-CNN', 'חדש'), ('סינון הסחות', 'חדש'), ('ההחלטה', '')]


def roadmap(slide, current):
    """Small 'table of contents' strip, top-left. Order right-to-left like the overview slide."""
    w, gap, y, h = 0.92, 0.06, 0.3, 0.26
    x_right = 0.5 + 5 * w + 4 * gap
    for i, (name, kind) in enumerate(ROAD):
        x = x_right - (i + 1) * w - i * gap
        if i == current:
            fill, col = 'or', 'bg'
        elif kind == 'ידוע':
            fill, col = None, 'tx2'
        else:
            fill, col = 'beige', 'tx2'
        sh = box(slide, x, y, w, h, fill, line='gray' if fill is None else None, radius=0.3)
        text(slide, x, y, w, h, [[(f'{i + 1}  {name}', 8.5, i == current, col)]], align='ctr', anchor='m')


# images reused from the decision slide (crops of the paper's Fig. 3)
IMG_T = picture_blob(s_dec, 'c_template.png')
IMG_X = picture_blob(s_dec, 'c_search.png')
IMG_D = picture_blob(s_dec, 'c_distr.png')


def pic(slide, blob, x, y, w=None, h=None):
    kw = {}
    if w: kw['width'] = Inches(w)
    if h: kw['height'] = Inches(h)
    return slide.shapes.add_picture(io.BytesIO(blob), Inches(x), Inches(y), **kw)


# ---------------------------------------------------------------- 1. overview -> roadmap
def find(slide, sid):
    for sh in slide.shapes:
        if sh.shape_id == sid:
            return sh
    raise KeyError(sid)


def retext(sh, t, size, bold, color):
    tf = sh.text_frame
    p = tf.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    for extra in tf.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)
    set_par(p, 'r')
    add_run(p, t, size, bold, color)


retext(find(s_arch, 2), 'איך SiamDT עובד · מפת החלק', 12, True, 'or')
retext(find(s_arch, 3), 'הארכיטקטורה: מה ידוע ומה חדש', 26, True, 'tx1')
for sid in (27, 31):                      # step 1 = known parts -> grey
    sh = find(s_arch, sid)
    sh.fill.solid(); sh.fill.fore_color.theme_color = C['gray']
retext(find(s_arch, 32), 'רשת בסיס משותפת', 11, True, 'tx2')
retext(find(s_arch, 33), 'ידוע: Swin + Siamese', 9.5, False, 'tx2')
retext(find(s_arch, 35), 'מועמדים מכל הפריים', 11, True, 'tx1')
retext(find(s_arch, 36), 'חדש · DS-RPN · שקף 6', 9.5, True, 'or')
retext(find(s_arch, 38), 'שתי שאלות לכל מועמד', 11, True, 'tx1')
retext(find(s_arch, 39), 'חדש · VR-CNN · שקף 7', 9.5, True, 'or')
retext(find(s_arch, 41), 'סינון הסחות מהרקע', 11, True, 'tx1')
retext(find(s_arch, 42), 'חדש · BDS · שקף 8', 9.5, True, 'or')
# legend, top-left
box(s_arch, 0.55, 0.84, 0.13, 0.13, 'or', MSO_SHAPE.OVAL)
text(s_arch, 0.72, 0.76, 1.9, 0.28, [[('חדש: שקף לכל אחד', 9.5, False, 'tx2')]], align='l', anchor='m')
box(s_arch, 2.55, 0.84, 0.13, 0.13, 'gray', MSO_SHAPE.OVAL)
text(s_arch, 2.72, 0.76, 1.6, 0.28, [[('ידוע: לא נפרט', 9.5, False, 'tx2')]], align='l', anchor='m')
set_notes(s_arch,
    'זו הארכיטקטורה מהמאמר, איור 3, והיא גם מפת החלק הזה. באפור מה שידוע: רשת בסיס Swin Transformer, '
    'ותבנית Siamese שבה התבנית והפריים עוברים באותה רשת עם אותם משקלות. את זה לא נפרט, זה קיים בעוקבים רבים. '
    'בכתום שלושת החידושים של המאמר, וכל אחד מקבל שקף משלו: '
    'שתיים, DS-RPN, שמציע מועמדים מכל הפריים ומשני סוגי מידע. '
    'שלוש, VR-CNN, ששואל על כל מועמד שתי שאלות נפרדות. '
    'ארבע, סינון הסחות מהרקע. ובסוף נראה איך שלושתם מתחברים להחלטה אחת בכל פריים.')

# ---------------------------------------------------------------- 2. novelty slides
# --- DS-RPN
ds = new_slide('איך SiamDT עובד · חידוש 1', 'DS-RPN: מועמדים מכל הפריים, משני סוגי מידע')
roadmap(ds, 1)
y0 = 1.4
# column 1 (right): inputs
pic(ds, IMG_T, 8.35, y0, w=1.15)
text(ds, 7.55, y0 + 0.78, 1.95, 0.22, [[('התבנית: הרחפן מפריים 1', 9, False, 'tx2')]], align='r')
pic(ds, IMG_X, 8.35, y0 + 1.05, w=1.15)
text(ds, 7.55, y0 + 1.82, 1.95, 0.22, [[('הפריים הנוכחי, כולו', 9, True, 'or')]], align='r')
arrow_left(ds, 7.85, y0 + 0.3); arrow_left(ds, 7.85, y0 + 1.3)
# column 2: two semantic maps
card(ds, 5.55, y0, 2.2, 0.85, 'peach', 'מפת התאמה לתבנית', 'כמה כל מקום דומה לרחפן שלי', 'or')
card(ds, 5.55, y0 + 1.0, 2.2, 0.85, 'peach', 'מפת "יש פה עצם?"', 'בלי השוואה לתבנית', 'or')
arrow_left(ds, 5.15, y0 + 0.78)
# column 3: concat + RPN
card(ds, 3.35, y0 + 0.4, 1.7, 1.05, 'beige', 'שרשור שתי המפות', 'ואז RPN על כל הפריים')
arrow_left(ds, 2.95, y0 + 0.78)
# column 4: output
card(ds, 0.5, y0 + 0.4, 2.35, 1.05, 'dark', 'כ-1,000 מועמדים', 'מכל הפריים, לא רק ליד המיקום הקודם', 'bg', 'bg')
# formula
text(ds, 0.5, y0 + 1.6, 3.6, 0.3, [[('DSprs = RPNHead( Concat( φcorr(x,z), φ(x) ) )', 10, False, 'tx2')]],
     align='l', rtl=False)
text(ds, 3.9, y0 + 1.6, 1.1, 0.3, [[('משוואה 2', 9, False, 'tx2')]], align='r')
# bottom cards
yb = 3.5
box(ds, 4.85, yb, 4.65, 1.55, 'beige')
text(ds, 5.0, yb + 0.08, 4.35, 1.45, [
    [('מה חדש', 12, True, 'or')],
    {'runs': [('• עוקבים רגילים (SiamRPN) מחפשים בחלון קטן. כאן ה-RPN רץ על כל התמונה.', 10.5, False, 'tx1')], 'before': 3},
    {'runs': [('• ה-RPN מקבל שתי מפות יחד: דמיון לתבנית, ו"יש פה עצם". ברחפן של כמה פיקסלים הדמיון לתבנית חלש, ומפת העצם משלימה.', 10.5, False, 'tx1')], 'before': 3},
])
box(ds, 0.5, yb, 4.15, 1.55, 'peach')
text(ds, 0.65, yb + 0.08, 3.85, 0.4, [[('בלי חיפוש בכל הפריים', 11, True, 'tx1')]])
text(ds, 0.65, yb + 0.42, 3.85, 0.6, [[('68.2 → 55.7', 26, True, 'or')]], align='ctr', rtl=False)
text(ds, 0.65, yb + 1.08, 3.85, 0.4, [[('ידוע ולא נפרט: רשת המועמדים של Faster R-CNN, וחיפוש גלובלי שכבר יש ב-GlobalTrack', 9, False, 'tx2')]])
set_notes(ds,
    'החידוש הראשון: DS-RPN. מה ידוע: RPN הוא רשת שמציעה מלבנים מועמדים, מ-Faster R-CNN, ורעיון החיפוש בכל הפריים קיים כבר ב-GlobalTrack. '
    'מה חדש: ה-RPN כאן מקבל שתי מפות יחד. הראשונה: מפת התאמה, כמה כל מקום בפריים דומה לתבנית, כלומר לרחפן שסימנו בפריים הראשון. '
    'השנייה: מפת "יש פה עצם", שמחושבת מהפריים לבד, בלי התבנית. משוואה 2 במאמר: משרשרים את שתי המפות ומכניסים ל-RPN. '
    'למה צריך את השנייה? רחפן של 11 על 9 פיקסלים כמעט בלי פרטים, ולכן ההתאמה לתבנית חלשה. המפה השנייה אומרת "יש פה משהו שנראה כמו רחפן" גם כשההתאמה מהוססת. '
    'התוצאה: כאלף מועמדים מכל הפריים. וזה הרכיב שהכי חשוב: בניסוי ההסרה, בלי חיפוש בכל הפריים הציון יורד מ-68.2 ל-55.7. '
    'למקרה שישאלו: בקוד שתי המפות מחוברות בחיבור ולא בשרשור (siamdt_rcnn.py שורה 440).')

# --- VR-CNN
vr = new_slide('איך SiamDT עובד · חידוש 2', 'VR-CNN: שתי שאלות נפרדות לכל מועמד')
roadmap(vr, 2)
y0 = 1.4
card(vr, 8.0, y0 + 0.45, 1.5, 0.95, 'dark', 'מועמד', 'אחד מתוך כאלף', 'bg', 'bg')
# top path: with template
arrow_left(vr, 7.6, y0 + 0.2)
pic(vr, IMG_T, 6.65, y0 - 0.02, w=0.85)
text(vr, 6.3, y0 + 0.56, 1.55, 0.22, [[('× התבנית', 9, True, 'tx2')]], align='ctr')
arrow_left(vr, 6.25, y0 + 0.2)
card(vr, 4.35, y0, 1.8, 0.7, 'beige', 'ראש R-CNN', '')
arrow_left(vr, 3.95, y0 + 0.2)
card(vr, 1.9, y0, 1.95, 0.7, 'peach', 'S₁: הרחפן שלי?', 'דמיון לתבנית', 'or')
# bottom path: without template
arrow_left(vr, 7.6, y0 + 1.25)
text(vr, 6.3, y0 + 1.2, 1.55, 0.35, [[('בלי התבנית', 9, True, 'tx2')]], align='ctr', anchor='m')
arrow_left(vr, 6.25, y0 + 1.25)
card(vr, 4.35, y0 + 1.05, 1.8, 0.7, 'beige', 'אותו ראש R-CNN', '')
arrow_left(vr, 3.95, y0 + 1.25)
card(vr, 1.9, y0 + 1.05, 1.95, 0.7, 'peach', 'S₂: רחפן בכלל?', 'בלי השוואה לתבנית', 'or')
text(vr, 4.35, y0 + 0.72, 1.8, 0.3, [[('אותם משקלות', 9, False, 'tx2')]], align='ctr', anchor='m')
text(vr, 0.5, y0 + 0.6, 1.3, 0.6, [[('שני ציונים, לא אחד', 10, True, 'tx1')]], align='ctr', anchor='m')
yb = 3.5
box(vr, 4.85, yb, 4.65, 1.55, 'beige')
text(vr, 5.0, yb + 0.08, 4.35, 1.45, [
    [('מה חדש', 12, True, 'or')],
    {'runs': [('• אותו ראש רץ פעמיים: פעם עם מידע מהתבנית, ופעם בלעדיו.', 10.5, False, 'tx1')], 'before': 3},
    {'runs': [('• יוצאים שני ציונים נפרדים ולא ציון אחד משולב, "כדי ששגיאה בסוג מידע אחד לא תפיל את כל המעקב" (המאמר).', 10.5, False, 'tx1')], 'before': 3},
    {'runs': [('• באימון: סכום שני הפסדים, אחד לכל שאלה (משוואה 6).', 10.5, False, 'tx1')], 'before': 3},
])
box(vr, 0.5, yb, 4.15, 1.55, 'peach')
text(vr, 0.65, yb + 0.08, 3.85, 0.3, [[('ניסוי ההסרה (SA, טבלה VI)', 11, True, 'tx1')]])
for i, (lab, val, hl) in enumerate([('רק "הרחפן שלי?"', '63.3', False), ('רק "רחפן בכלל?"', '62.9', False), ('שתי השאלות', '64.2', True)]):
    yy = yb + 0.4 + i * 0.28
    text(vr, 1.6, yy, 2.9, 0.28, [[(lab, 10.5, hl, 'tx1')]], anchor='m')
    text(vr, 0.65, yy, 0.9, 0.28, [[(val, 13, True, 'or' if hl else 'tx2')]], align='l', anchor='m', rtl=False)
text(vr, 0.65, yb + 1.27, 3.85, 0.25, [[('ידוע ולא נפרט: ראש R-CNN דו-שלבי, כמו ב-Siam R-CNN', 9, False, 'tx2')]])
set_notes(vr,
    'החידוש השני: VR-CNN. מה ידוע: ראש R-CNN, השלב השני של גלאי דו-שלבי, שמקבל מועמד ומחזיר ציון ומלבן מדויק. Siam R-CNN כבר השתמש בזה למעקב. '
    'מה חדש: אותו ראש בדיוק, עם אותם משקלות, רץ על כל מועמד פעמיים. בפעם הראשונה המועמד מוכפל במאפיינים של התבנית, והשאלה היא "האם זה הרחפן שלי?". '
    'בפעם השנייה המועמד נכנס כמו שהוא, והשאלה היא "האם זה רחפן בכלל?". '
    'למה לא לשלב לציון אחד? כי ברחפן זעיר ההשוואה לתבנית לא יציבה. אם ציון אחד טועה, השני עדיין מחזיק. כך כותבים במאמר. '
    'באימון סוכמים שני הפסדים, אחד לכל שאלה, משוואה 6. '
    'בניסוי ההסרה: רק השאלה הראשונה 63.3, רק השנייה 62.9, שתיהן יחד 64.2. כלומר הן משלימות זו את זו.')

# --- background distractor suppression
bd = new_slide('איך SiamDT עובד · חידוש 3', 'סינון הסחות: זוכרים מה ברקע דומה לרחפן')
roadmap(bd, 3)
y0 = 1.2
steps = [
    ('פריים 1', 'מריצים RPN גם על פריים התבנית', 'beige', 'tx1'),
    ('שומרים הסחות', 'מועמדים עם ציון גבוה שלא חופפים לרחפן', 'peach', 'or'),
    ('בכל פריים', 'משווים כל מועמד מוביל לכל ההסחות', 'beige', 'tx1'),
    ('מורידים ציון', 'ציון פחות הדמיון הגבוה ביותר להסחה', 'dark', 'bg'),
]
w, gap = 1.95, 0.4
for i, (t, sub, fill, col) in enumerate(steps):
    x = 9.5 - (i + 1) * w - i * gap
    card(bd, x, y0 + 0.35, w, 1.05, fill, t, sub, col, 'bg' if fill == 'dark' else 'tx2', 12, 9.5)
    if i < 3:
        arrow_left(bd, x - 0.36, y0 + 0.75)
text(bd, 0.5, y0 + 1.6, 9.0, 0.3, [[('הסחות = כתמים חמים ברקע שנראים כמו רחפן. הזיכרון מתעדכן רק כשהעוקב בטוח מאוד.', 10, False, 'tx2')]], align='ctr')
yb = 3.5
box(bd, 4.85, yb, 4.65, 1.55, 'beige')
text(bd, 5.0, yb + 0.08, 4.35, 1.45, [
    [('מה חדש', 12, True, 'or')],
    {'runs': [('• עוקב סיאמי רגיל לומד רק איך נראית המטרה. כאן הוא זוכר גם מה איננו המטרה.', 10.5, False, 'tx1')], 'before': 3},
    {'runs': [('• זה ענף שלישי בהחלטה: הדמיון להסחה מוריד את הציון (משוואה 7).', 10.5, False, 'tx1')], 'before': 3},
    {'runs': [('• במאמר: עד 50 הסחות. בקוד בפועל: 11.', 10.5, False, 'tx1')], 'before': 3},
])
box(bd, 0.5, yb, 4.15, 1.55, 'peach')
text(bd, 0.65, yb + 0.08, 3.85, 0.3, [[('כמה זה שווה (SA, טבלה VI)', 11, True, 'tx1')]])
for i, (lab, val) in enumerate([('מעל "הרחפן שלי?" בלבד: מ-63.3 ל-64.9', '+1.6'), ('מעל שתי השאלות: מ-64.2 ל-68.2', '+4.0')]):
    yy = yb + 0.45 + i * 0.36
    text(bd, 1.45, yy, 3.05, 0.34, [[(lab, 10.5, False, 'tx1')]], anchor='m')
    text(bd, 0.65, yy, 0.8, 0.34, [[(val, 14, True, 'or')]], align='l', anchor='m', rtl=False)
text(bd, 0.65, yb + 1.2, 3.85, 0.3, [[('ידוע: רעיון ההסחות כבר קיים ב-DaSiamRPN. החדש: הסחות מפריים התבנית, כענף בהחלטה', 9, False, 'tx2')]])
set_notes(bd,
    'החידוש השלישי: סינון הסחות מהרקע. בפריים הראשון מריצים את ה-RPN גם על פריים התבנית, לא רק על פריים החיפוש. '
    'כל מועמד שקיבל ציון גבוה אבל לא חופף בכלל לרחפן הוא הסחה: כתם חם ברקע, למשל חלון של בניין או ענף, שנראה כמו רחפן. את המאפיינים שלהם שומרים בזיכרון. '
    'בכל פריים לוקחים את המועמדים המובילים, משווים כל אחד לכל ההסחות עם אותו ראש R-CNN, ומורידים מהציון את הדמיון הגבוה ביותר. '
    'מועמד שדומה מאוד להסחה מאבד ניקוד. הזיכרון מתעדכן רק כשהעוקב בטוח מאוד. '
    'שימו לב: במאמר כתוב עד 50 הסחות, ובקוד נשמרות 11 בלבד (siamdt_rcnn.py שורה 382). '
    'כמה זה שווה: מעל השוואה לתבנית בלבד, תוספת של 1.6. ומעל שתי השאלות, תוספת של 4 נקודות, מ-64.2 ל-68.2. '
    'הרעיון עצמו של "הסחות" קיים כבר ב-DaSiamRPN. החידוש הוא שההסחות נלקחות מפריים התבנית ונכנסות כענף בהחלטה.')

# ---------------------------------------------------------------- 3. decision slide: as implemented
retext(find(s_dec, 2), 'איך SiamDT עובד · איך הכל מתחבר', 12, True, 'or')
roadmap(s_dec, 4)
box(s_dec, 0.66, 4.62, 8.68, 0.5, 'beige')
text(s_dec, 0.76, 4.62, 8.48, 0.5, [
    [('בקוד: לוקחים 5 מועמדים מובילים משני הענפים, מחסרים מכל אחד את הדמיון הגבוה ביותר להסחה, ומוסיפים בונוס כששני מועמדים חופפים מעל 0.8', 9.5, False, 'tx1')],
    [('עדכון התבנית (רק 1% בכל פעם) וההסחות: רק כששני המובילים חופפים מעל 0.8 וסכום הציונים שלהם מעל 1.9', 9.5, False, 'tx2')],
], align='ctr', anchor='m')
set_notes(s_dec,
    'איך כל זה הופך להחלטה אחת? לכל מועמד יש ציון "הרחפן שלי?", ציון "רחפן בכלל?", ודמיון להסחות. '
    'בצורה פשוטה: הציון הסופי הוא שני הראשונים פחות השלישי, והמועמד עם הציון הגבוה ביותר הוא התחזית. '
    'בקוד זה עובד כך (siamdt_rcnn.py שורות 452-497): לוקחים את 5 המועמדים המובילים משני הענפים יחד. מכל אחד מחסרים את הדמיון הגבוה ביותר שלו להסחה. '
    'ואם שני מועמדים חופפים ביותר מ-0.8, כלומר שני הענפים מצביעים על אותו מקום, כל אחד מקבל בונוס. כל המשקלים שווים 1, הם לא נלמדו. '
    'עדכון: רק כשהעוקב בטוח מאוד, כששני המלבנים המובילים חופפים ביותר מ-0.8 וסכום הציונים מעל 1.9. וגם אז התבנית מתעדכנת רק ב-1%, כדי לא לקלקל אותה בטעות.')

# ---------------------------------------------------------------- 4. critique: 3 slides x 2 disadvantages
def crit_card(slide, x, num, title, stat, stat_cap, rows, stat_rtl=False):
    y, w, h = 1.38, 4.4, 3.72
    box(slide, x, y, w, h, 'beige')
    text(slide, x + 0.15, y + 0.08, w - 0.3, 0.34, [[(f'{num}. {title}', 13, True, 'or')]])
    box(slide, x + 0.15, y + 0.47, w - 0.3, 0.55, 'peach')
    text(slide, x + 0.25, y + 0.47, 1.55, 0.55, [[(stat, 16, True, 'or')]], align='ctr', anchor='m', rtl=stat_rtl)
    text(slide, x + 1.8, y + 0.47, w - 2.05, 0.55, [[(stat_cap, 9, False, 'tx2')]], anchor='m')
    paras = []
    for lab, body in rows:
        paras.append({'runs': [(lab + ': ', 11, True, 'tx1'), (body, 11, False, 'tx1')], 'after': 7})
    text(slide, x + 0.15, y + 1.12, w - 0.3, h - 1.2, paras)


c1 = new_slide('ביקורת 1/3 · מה העוקב לא יודע לעשות', 'חסרונות 1 ו-2: לא אומר "אין מטרה", ואין מודל תנועה')
crit_card(c1, 5.1, 1, 'אף פעם לא אומר "אין מטרה"', '16,227', 'פריימים בהרצה שלנו, ובכולם הוחזר מלבן', rows=[
    ('הבעיה', 'בכל פריים נבחר המועמד עם הציון הגבוה ביותר, גם כשהרחפן בכלל לא בתמונה. בקוד אין אפשרות להחזיר "אין מטרה".'),
    ('הראיה', 'ב-2% מפריימי הבדיקה אין רחפן: 2,653 מתוך 129,691, ב-39 מתוך 120 סרטונים. בכל אחד מהם SA נותן 0.'),
    ('למה זה חשוב', 'בציון זה עולה עד כ-2 נקודות. במערכת התראה אמיתית: התראת שווא בכל פעם שהרחפן יוצא מהתמונה.'),
    ('שיפור', 'סף על הציון "רחפן בכלל?": מתחתיו מחזירים "אין מטרה". הענף כבר קיים, צריך רק לכייל סף על סט הוולידציה.'),
])
crit_card(c1, 0.5, 2, 'אין מודל תנועה', 'פריים 20', 'בסרטון הפתיחה גם SiamDT קפץ לרגע לכתם רחוק', stat_rtl=True, rows=[
    ('הבעיה', 'כל פריים נבדק מחדש בכל התמונה, בלי לשאול איפה הרחפן אמור להיות לפי המהירות והכיוון שלו.'),
    ('הראיה', 'בסרטון הפתיחה, בפריים 20, גם SiamDT בחר מקום לא נכון, וחזר לרחפן רק בפריים 21.'),
    ('למה זה חשוב', 'רחפן לא יכול לקפוץ חצי תמונה בין שני פריימים (25 בשנייה). מודל תנועה היה פוסל קפיצה כזאת מראש.'),
    ('שיפור', 'מסנן קלמן שמנבא את המיקום הבא ומוריד ציון למועמדים רחוקים מהניבוי. הכותבים עצמם מציעים להוסיף נתוני מצלמה (זווית והגבהה) לבניית מודל תנועה.'),
])
set_notes(c1,
    'עכשיו ביקורת, שני חסרונות בכל שקף. '
    'חיסרון ראשון: SiamDT אף פעם לא אומר "אין מטרה". בקוד, בכל פריים מוחזר המועמד עם הציון הגבוה ביותר, ואין מסלול שמחזיר "אין מטרה" (siamdt_tracking.py שורות 82-83). '
    'בדקנו בהרצה שלנו: בכל 16,227 הפריימים הוחזר מלבן. חישבנו מהתיוגים: ב-2% מפריימי הבדיקה אין רחפן, 2,653 מתוך 129,691, ב-39 מתוך 120 סרטונים. '
    'במדד SA כל פריים כזה מקבל 0, ולכן זה עולה עד כ-2 נקודות. במערכת אמיתית זו התראת שווא. '
    'שיפור: כבר יש ענף ששואל "רחפן בכלל?". מספיק לקבוע סף, לכייל אותו על סט הוולידציה, ומתחתיו להחזיר "אין מטרה". '
    'חיסרון שני: אין מודל תנועה. העוקב מחפש בכל התמונה מחדש בכל פריים, וזה גם היתרון שלו, אבל הוא לא משתמש בכלל במהירות ובכיוון של הרחפן. '
    'ראינו את זה בסרטון: בפריים 20 גם SiamDT קפץ לכתם רחוק. רחפן לא קופץ חצי תמונה ב-1/25 שנייה. '
    'שיפור: מסנן קלמן שמנבא את המיקום הבא ומוריד ציון למועמדים רחוקים. זו גם העבודה העתידית שהכותבים עצמם מציעים: להוסיף נתוני זווית של המצלמה.')

c2 = new_slide('ביקורת 2/3 · המחיר והמגבלות', 'חסרונות 3 ו-4: איטי, ורחפן אחד בלבד')
crit_card(c2, 5.1, 3, 'איטי', '~7 FPS', 'בהרצה שלנו: 39 דקות ל-16,227 פריימים. הווידאו: 25 פריימים בשנייה', rows=[
    ('הבעיה', 'בכל פריים: Swin על כל התמונה, כאלף מועמדים, ראש R‑CNN פעמיים, והשוואה לכל ההסחות.'),
    ('הראיה', 'כ-0.14 שניות לפריים על כרטיס המסך במעבדה. המאמר לא מדווח מהירות בכלל.'),
    ('למה זה חשוב', 'מערכת נגד רחפנים צריכה לעבוד בזמן אמת, וכאן העוקב איטי פי 3.5 מהווידאו.'),
    ('שיפור', 'חיפוש היברידי: חלון מקומי כשהעוקב בטוח, וחיפוש בכל הפריים רק כשהביטחון יורד. ופחות מועמדים בכל פריים.'),
])
crit_card(c2, 0.5, 4, 'רחפן אחד בלבד', 'SOT', 'מטרה אחת, שמסומנת ביד בפריים הראשון', rows=[
    ('הבעיה', 'מישהו צריך לסמן את הרחפן בפריים הראשון, והעוקב עוקב רק אחריו. רחפן חדש שנכנס לתמונה לא יתגלה.'),
    ('הראיה', 'גם הדאטהסט וגם הקוד בנויים לסרטון עם רחפן אחד, ואין בהם שיוך זהויות.'),
    ('למה זה חשוב', 'באיום אמיתי יכולים להיות כמה רחפנים, ואף אחד לא מסמן אותם מראש.'),
    ('שיפור', 'הענף "רחפן בכלל?" הוא בעצם גלאי רחפנים. אפשר לבנות עליו MOT (גילוי ושיוך זהויות) ולמדוד ב-HOTA, למשל בבנצ׳מרק Multi‑UAV.'),
])
set_notes(c2,
    'חיסרון שלישי: איטי. בכל פריים מריצים Swin על כל התמונה, מקבלים כאלף מועמדים, מריצים ראש R-CNN פעמיים ומשווים להסחות. '
    'בהרצה שלנו: 39 דקות ל-16,227 פריימים, כלומר כ-0.14 שניות לפריים, כ-7 פריימים בשנייה. הווידאו מצולם ב-25. המאמר לא מדווח מהירות בכלל. '
    'שיפור: חיפוש היברידי. כשהעוקב בטוח, לחפש בחלון קטן, וזה מהיר. רק כשהביטחון יורד, לעבור לחיפוש בכל הפריים. '
    'חיסרון רביעי: רחפן אחד בלבד. זה Single Object Tracking: מישהו מסמן את הרחפן בפריים הראשון. רחפן חדש לא יתגלה, ואין זהויות. '
    'וזה בדיוק מה שאנחנו לומדים בסמינר: MOT. השיפור: הענף "רחפן בכלל?" הוא כבר גלאי רחפנים. אפשר לבנות עליו גילוי ושיוך זהויות, ולמדוד ב-HOTA, למשל בבנצ\'מרק Multi-UAV Tracking.')

c3 = new_slide('ביקורת 3/3 · איך המאמר מציג את התוצאות', 'חסרונות 5 ו-6: השוואה חלקית, ופער בין המאמר לקוד')
crit_card(c3, 5.1, 5, 'היתרון על GlobalTrack קטן, ומוצג חלקית', '+1.7', 'היתרון של SiamDT על GlobalTrack בטבלה IV', rows=[
    ('הבעיה', 'המתחרה החזק הוא GlobalTrack מ-2020, שגם הוא מחפש בכל הפריים. הפער 1.7 נקודות, ובדאטהסט הישן Anti‑UAV רק 0.9 נקודות.'),
    ('הראיה', 'הגרפים לפי אתגר ולפי גודל, איורים 4 ו-5, משווים רק ל-6 עוקבים, בלי GlobalTrack ובלי Siam R‑CNN.'),
    ('למה זה חשוב', 'לא ברור כמה מהיתרון בא מהחידושים, וכמה מהחיפוש בכל הפריים שכבר היה קיים.'),
    ('שיפור', 'להשוות ל-GlobalTrack ול-Siam R‑CNN בכל הגרפים, ולדווח מהירות ושונות בין הרצות.'),
])
crit_card(c3, 0.5, 6, 'המאמר והקוד לא תמיד מתאימים', '11', 'הסחות בקוד, מול "עד 50" במאמר', rows=[
    ('הבעיה', 'חלק מהפרטים שמתוארים במאמר שונים ממה שרץ בפועל.'),
    ('הראיה', 'הסחות: עד 50 במאמר, 11 בקוד. משוואה 2: שרשור, ובקוד חיבור. עדכון התבנית בערבוב של 1% לא מוזכר במאמר.'),
    ('למה זה חשוב', 'מי שיממש לפי המאמר לא יקבל את אותו עוקב, וקשה לדעת מה בדיוק נבדק בניסוי ההסרה.'),
    ('שיפור', 'לפרסם את כל הפרמטרים יחד עם הקוד, ולבדוק שהמאמר תואם לו.'),
])
set_notes(c3,
    'חיסרון חמישי: ההשוואה במאמר. המתחרה החזק באמת הוא GlobalTrack, עוקב מ-2020 שגם הוא מחפש בכל הפריים. הפער 1.7 נקודות, והמאמר עצמו קורא לזה "שיפור קל". '
    'גם על הדאטהסט הישן, Anti-UAV, הפער רק 0.9: ‏72.2 מול 71.3, טבלה V. '
    'ובגרפים לפי אתגר ולפי גודל, איורים 4 ו-5, המאמר משווה רק לשישה עוקבים, בלי GlobalTrack ובלי Siam R-CNN, שני העוקבים הגלובליים. שם כתוב ש-SiamDT מוביל בפער על AiATrack, שהוא רק חמישי בטבלה IV. '
    'לכן לא ברור כמה מהיתרון בא מהחידושים וכמה מהחיפוש בכל הפריים, שכבר היה קיים. '
    'חיסרון שישי: קראנו את הקוד ומצאנו פערים מהמאמר. במאמר עד 50 הסחות, בקוד 11. במשוואה 2 המפות משורשרות, בקוד הן מחוברות. '
    'והתבנית מתעדכנת בקוד בערבוב של 1%, פרט שלא מופיע במאמר. מי שיממש לפי המאמר יקבל עוקב אחר. '
    'אם ישאלו על הכללה: על LaSOT, מטרות כלליות, SiamDT מקבל 57.7 מול 71.3 לטובה של SwinTrack-Base, מקום שביעי. הכותבים עצמם אומרים שהוא מתאים בעיקר לרחפנים.')

# ---------------------------------------------------------------- 5. small note on removed dataset slide
set_notes(s_chal, s_chal.notes_slide.notes_text_frame.text +
          ' על הדאטהסט במשפט: המאמר בנה 410 סרטונים תרמיים עם 438 אלף מלבנים שסומנו ביד. SiamDT ו-16 עוקבים מתחרים אומנו על 200 סרטוני האימון, וכל התוצאות על 120 סרטוני הבדיקה.')

# ---------------------------------------------------------------- 6. reorder, delete, renumber
sldIdLst = prs.slides._sldIdLst
ids = {s.part: el for s in prs.slides for el in sldIdLst if int(el.get('id')) == s.slide_id}
order = [s_title, s_video, s_task, s_chal, s_arch, ds, vr, bd, s_dec, s_sa, s_res, s_abl, s_run, c1, c2, c3, s_hota]
els = [ids[s.part] for s in order]
for gone in (s_data, s_crit):
    prs.part.drop_rel(ids[gone.part].get(qn('r:id')))
for el in list(sldIdLst):
    sldIdLst.remove(el)
for el in els:
    sldIdLst.append(el)

for n, s in enumerate(order, 1):
    nums = [sh for sh in s.shapes if sh.has_text_frame and sh.name.startswith('Slide Number')]
    if nums:
        retext(nums[0], str(n), 10, False, 'tx2')
        nums[0].text_frame.paragraphs[0]._p.get_or_add_pPr().set('algn', 'l')
        nums[0].text_frame.paragraphs[0]._p.get_or_add_pPr().set('rtl', '0')
    elif s not in (s_title, s_video):
        text(s, 0.35, 5.2, 0.4, 0.25, [[(str(n), 10, False, 'tx2')]], align='l', rtl=False)

prs.save(DST)
print('saved', DST, 'slides:', len(order))
