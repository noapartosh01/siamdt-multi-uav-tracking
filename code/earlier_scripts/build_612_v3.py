# -*- coding: utf-8 -*-
"""Build 'מצגת 6.12 משופרת v3.pptx' from the original 'מצגת 6.12 מעודכנת.pptx'.

  v3 (13.12): challenge slides = two halves (right / left), each a vertical strip of 3 frames
  + a few big words; architecture part slides shortened to 3 short blocks; decision slide (12)
  rebuilt to match the real code (siamdt_rcnn.py _process_gallary).

  * dataset slide (old 5) removed
  * challenges slide -> 3 slides, 2 challenges each, frames from the paper's Fig. 6
  * after the architecture overview: one slide per part (4)
  * everything else as in the original; slide numbers rewritten
"""
import io, sys, copy
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn

SRC = r'F:\seminar\presentation\מצגת 6.12 מעודכנת.pptx'
DST = sys.argv[1] if len(sys.argv) > 1 else r'F:\seminar\presentation\מצגת 6.12 משופרת v3.pptx'
LRM = '\u200e'

C = {'or': MSO_THEME_COLOR.ACCENT_1, 'gray': MSO_THEME_COLOR.ACCENT_2, 'peach': MSO_THEME_COLOR.ACCENT_3,
     'beige': MSO_THEME_COLOR.ACCENT_4, 'dark': MSO_THEME_COLOR.ACCENT_5, 'tx1': MSO_THEME_COLOR.TEXT_1,
     'tx2': MSO_THEME_COLOR.TEXT_2, 'bg': MSO_THEME_COLOR.BACKGROUND_1}
ORANGE = (211, 84, 14)
BG = (250, 246, 240)

prs = Presentation(SRC)
S = list(prs.slides)
s_title, s_video, s_task, s_chal, s_data, s_arch, s_dec, s_sa, s_res, s_abl, s_run, s_crit, s_hota = S
LAYOUT = s_arch.slide_layout


# ------------------------------------------------------------------ helpers
def set_par(p, align='r', rtl=True, after=None, before=None):
    pPr = p._p.get_or_add_pPr()
    pPr.set('algn', align); pPr.set('rtl', '1' if rtl else '0')
    if after is not None: p.space_after = Pt(after)
    if before is not None: p.space_before = Pt(before)


def add_run(p, t, size, bold, color, rtl=True):
    r = p.add_run(); r.text = t
    r.font.size = Pt(size); r.font.bold = bold; r.font.color.theme_color = C[color]
    r._r.get_or_add_rPr().set('lang', 'he-IL' if rtl else 'en-US')


def text(slide, x, y, w, h, paras, align='r', anchor='t', rtl=True):
    """paras: list of paragraphs, each a list of runs (text, size, bold, color); a paragraph may be
    a dict {'runs': [...], 'after': pt}."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
        setattr(tf, m, 0)
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE}[anchor]
    for i, para in enumerate(paras):
        runs, after = (para['runs'], para.get('after')) if isinstance(para, dict) else (para, None)
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        set_par(p, align, rtl, after)
        for t, size, bold, color in runs:
            add_run(p, t, size, bold, color, rtl)
    return tb


def box(slide, x, y, w, h, fill, line=None, radius=0.06):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill: sh.fill.solid(); sh.fill.fore_color.theme_color = C[fill]
    else: sh.fill.background()
    if line: sh.line.color.theme_color = C[line]; sh.line.width = Pt(1.25)
    else: sh.line.fill.background()
    sh.shadow.inherit = False
    sh.adjustments[0] = radius
    return sh


def pic_fit(slide, img, x, y, w, h):
    """add PIL image centred inside the box (x, y, w, h) inches, keeping aspect."""
    iw, ih = img.size
    sc = min(w / iw, h / ih)
    pw, ph = iw * sc, ih * sc
    buf = io.BytesIO(); img.save(buf, 'PNG'); buf.seek(0)
    return slide.shapes.add_picture(buf, Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))


def new_slide(kicker, title):
    s = prs.slides.add_slide(LAYOUT)
    for ph in list(s.placeholders):
        idx = ph.placeholder_format.idx
        if idx in (100, 101):
            top, hgt, size, col = (0.3, 0.3, 12, 'or') if idx == 100 else (0.6, 0.65, 26, 'tx1')
            ph.left, ph.top, ph.width, ph.height = Inches(0.5), Inches(top), Inches(9.0), Inches(hgt)
            p = ph.text_frame.paragraphs[0]; set_par(p)
            add_run(p, kicker if idx == 100 else title, size, True, col)
        else:
            ph._element.getparent().remove(ph._element)
    return s


def set_notes(slide, txt):
    ns = slide.notes_slide
    if ns.notes_text_frame is None:
        ns.shapes._spTree.append(copy.deepcopy(s_title.notes_slide.notes_placeholder._element))
    tf = ns.notes_text_frame; tf.text = txt
    for p in tf.paragraphs: set_par(p)


def blob_of(slide, shape_id):
    for sh in slide.shapes:
        if sh.shape_id == shape_id: return sh.image.blob
    raise KeyError(shape_id)


# ------------------------------------------------------------------ 1. challenges: 3 slides x 2
fig6 = Image.open(io.BytesIO(blob_of(s_chal, [sh.shape_id for sh in s_chal.shapes if sh.shape_type == 13][0]))).convert('RGB')
# column/row positions measured on the slide render (image spans x 64-1216, y 166-584 of a 1280-wide render)
sx, sy = fig6.size[0] / (1216 - 64), fig6.size[1] / (584 - 166)
COLS = {'TC': (70, 257), 'SV': (262, 449), 'OC': (453, 637), 'OV': (642, 828), 'DBC': (833, 1019), 'FM': (1023, 1208)}
ROWS = [(198, 315), (320, 436), (441, 557)]


def strip(code):
    """the 3 frames of one Fig. 6 column, stacked vertically (top = earliest)."""
    c0, c1 = COLS[code]
    frames = [fig6.crop((int((c0 - 64) * sx) + 2, int((r0 - 166) * sy) + 2, int((c1 - 64) * sx) - 2, int((r1 - 166) * sy) - 2))
              for r0, r1 in ROWS]
    gap = 10
    h = sum(f.size[1] for f in frames) + gap * 2
    out = Image.new('RGB', (frames[0].size[0], h), BG)
    y = 0
    for f in frames:
        out.paste(f, (0, y)); y += f.size[1] + gap
    return out


# name, test videos (of 120), what it is (short lines), what SiamDT does (short)
CHAL = {
    'TC': ('חצייה תרמית', 81, ['חום הרחפן = חום הרקע', 'כמעט לא רואים אותו'], 'שואל: רחפן בכלל?'),
    'DBC': ('רקע עמוס', 21, ['הרבה כתמים חמים', 'שנראים כמו רחפן'], 'זוכר את ההסחות'),
    'FM': ('תנועה מהירה', 52, ['קופץ מעל 60 פיקסלים', 'התמונה מטושטשת'], 'מחפש בכל הפריים'),
    'OV': ('יציאה מהפריים', 31, ['יוצא מהתמונה', 'וחוזר במקום אחר'], 'מוצא אותו מחדש'),
    'SV': ('שינוי גודל', 27, ['מתקרב ומתרחק', 'הגודל משתנה מאוד'], 'מתקן מלבן לכל מועמד'),
    'OC': ('הסתרה', 12, ['עץ או בניין', 'מסתירים את הרחפן'], 'לא לומד כשלא בטוח'),
}


def chal_half(s, code, x0):
    """one challenge in a 4.4" wide half starting at x0: vertical strip, then text (RTL: strip on the right)."""
    name, cnt, what, how = CHAL[code]
    img_w = 1.95
    pic_fit(s, strip(code), x0 + 4.4 - img_w, 1.35, img_w, 3.72)
    tx, tw = x0, 4.4 - img_w - 0.22
    paras = [{'runs': [(name, 24, True, 'or')], 'after': 10}]
    for line in what:
        paras.append({'runs': [(line, 16, False, 'tx1')], 'after': 4})
    text(s, tx, 1.55, tw, 1.9, paras)
    box(s, tx, 3.5, tw, 0.95, 'peach', radius=0.12)
    text(s, tx + 0.12, 3.55, tw - 0.24, 0.85, [
        {'runs': [('SiamDT', 13, True, 'or')], 'after': 2},
        [(how, 14, True, 'tx1')]], anchor='m')
    text(s, tx, 4.72, tw, 0.3, [[(f'{cnt} מתוך 120 סרטוני הבדיקה', 10.5, False, 'tx2')]])


def chal_slide(n, title, codes, notes):
    s = new_slide(f'הבעיה · למה זה קשה · {n}/3', title)
    chal_half(s, codes[0], 5.1)     # right half
    chal_half(s, codes[1], 0.5)     # left half
    div = s.shapes.add_connector(1, Inches(5.0), Inches(1.5), Inches(5.0), Inches(4.95))   # thin divider
    div.line.color.theme_color = C['gray']; div.line.width = Pt(0.75)
    text(s, 1.0, 5.15, 8.0, 0.25, [[('איור 6 מהמאמר · ירוק: המיקום האמיתי · אדום: SiamDT', 9, False, 'tx2')]], align='ctr')
    set_notes(s, notes)
    return s


ch1 = chal_slide(1, 'הרחפן נבלע ברקע', ['TC', 'DBC'],
    'פריימים אמיתיים מהמאמר. ירוק: המיקום האמיתי, אדום: SiamDT. '
    'חצייה תרמית, האתגר הכי נפוץ, 81 מתוך 120: הרחפן באותה טמפרטורה כמו הבניינים, ולכן כמעט לא בולט. '
    'רקע עמוס, 21 סרטונים: הרבה כתמים חמים שנראים כמו רחפן, ועוקבים קופצים אליהם. '
    'ועל הכל, הרחפן זעיר: בסרטון הפתיחה 11 על 9 פיקסלים. '
    'SiamDT: שואל על כל מועמד גם "רחפן בכלל?", וזוכר את ההסחות מהרקע.')
ch2 = chal_slide(2, 'הרחפן בורח מחלון החיפוש', ['FM', 'OV'],
    'תנועה מהירה, 52 סרטונים: יותר מ-60 פיקסלים בין שני פריימים, ורואים שהתמונה מטושטשת. '
    'יציאה מהפריים, 31 סרטונים: הרחפן יוצא וחוזר במקום אחר. '
    'שניהם שוברים את ההנחה של רוב העוקבים, שהמטרה תהיה ליד המקום הקודם. '
    'SiamDT מחפש בכל הפריים, ולכן לא משנה לאן הרחפן קפץ. זה מה שראינו בסרטון.')
ch3 = chal_slide(3, 'המראה של הרחפן משתנה', ['SV', 'OC'],
    'שינוי גודל, 27 סרטונים: הרחפן מתקרב או מתרחק, הגודל משתנה ביותר מפי 1.5. '
    'הסתרה, 12 סרטונים: עץ או בניין מסתירים את הרחפן. '
    'הסכנה: העוקב "ילמד" את העץ במקום את הרחפן. '
    'SiamDT מעדכן את התבנית רק כשהוא בטוח מאוד, ורק ב-1% בכל פעם, ואחרי ההסתרה מוצא את הרחפן מחדש כי הוא מחפש בכל הפריים.')

# ------------------------------------------------------------------ 2. architecture: one slide per part
arch = Image.open(io.BytesIO(blob_of(s_arch, 26))).convert('RGB')
ax, ay = arch.size[0] / (1237 - 23), arch.size[1] / (592 - 140)   # render -> image


def acrop(x0, y0, x1, y1):
    return tuple(int(v) for v in ((x0 - 23) * ax, max(0, (y0 - 140) * ay), (x1 - 23) * ax, min(arch.size[1], (y1 - 140) * ay)))


PARTS = [acrop(28, 142, 332, 592), acrop(322, 165, 488, 592), acrop(488, 312, 775, 592), acrop(383, 142, 1000, 320),
         acrop(873, 326, 1223, 565)]    # 5 = final decision (minus / plus / IoU / prediction)

# overview slide (7): no numbers on the diagram and no numbered labels below it; centre the diagram
for sh in list(s_arch.shapes):
    if sh.shape_type in (1, 17) and not sh.is_placeholder:      # the number ovals and the label text boxes
        sh._element.getparent().remove(sh._element)
for sh in s_arch.shapes:
    if sh.shape_type == 13:
        sh.top = Inches(1.5)
    elif sh.has_text_frame and 'ארבעה שלבים' in sh.text_frame.text:      # title: 5 parts now, no count
        runs = sh.text_frame.paragraphs[0].runs
        runs[0].text = 'מהקלט עד המלבן: התרשים המלא'
        for r in runs[1:]: r._r.getparent().remove(r._r)
set_notes(s_arch,
    'זה התרשים המלא של SiamDT מהמאמר. נכנסות שתי תמונות: הפריים הראשון, שבו סימנו את הרחפן, והפריים הנוכחי. '
    'בסוף יוצא מלבן אחד, איפה הרחפן עכשיו. '
    'נעבור על הדרך בחמישה חלקים, לפי הסדר: רשת בסיס, מועמדים מכל הפריים, שתי שאלות לכל מועמד, סינון הסחות, וההחלטה.')


def thumb(i):
    t = arch.copy()
    d = ImageDraw.Draw(t)
    d.rectangle(PARTS[i], outline=ORANGE, width=14)
    return t


NPARTS = 5


def flow_line(s, x, y, w, inp, out):
    """'נכנס: ... ← יוצא: ...' strip: the output of one part is the input of the next."""
    box(s, x, y, w, 0.4, 'beige', radius=0.2)
    text(s, x + 0.1, y, w - 0.2, 0.4, [[('נכנס: ', 12.5, True, 'or'), (inp, 12.5, False, 'tx1'),
                                        ('   ←   ', 12.5, True, 'or'),
                                        ('יוצא: ', 12.5, True, 'or'), (out, 12.5, False, 'tx1')]], align='ctr', anchor='m')


def lines(items, size):
    out = []
    for it in items:
        runs = [(it[0], size, True, 'tx1'), (it[1], size, False, 'tx1')] if isinstance(it, tuple) else [(it, size, False, 'tx1')]
        out.append({'runs': runs, 'after': 3})
    return out


def part_slide(i, title, inp, out, what, new, value, value_lbl, notes):
    """what / new: lists of short lines (str, or (bold, rest) tuples). value: the key number."""
    s = new_slide(f'הארכיטקטורה · חלק {i + 1} מתוך {NPARTS}', title)
    pic_fit(s, thumb(i), 0.5, 0.28, 2.1, 0.8)
    # big zoom (left) + in/out strip under it
    box(s, 0.5, 1.38, 4.9, 3.2, 'bg', line='gray')
    pic_fit(s, arch.crop(PARTS[i]), 0.6, 1.45, 4.7, 3.06)
    flow_line(s, 0.5, 4.68, 4.9, inp, out)

    x, w = 5.6, 3.9
    sz = 14 if len(what) > 2 else 15
    box(s, x, 1.38, w, 1.3, 'peach')
    text(s, x + 0.18, 1.38, w - 0.36, 1.3, [{'runs': [('מה קורה כאן', 12, True, 'or')], 'after': 2}] + lines(what, sz), anchor='m')
    box(s, x, 2.78, w, 1.15, 'beige')
    text(s, x + 0.18, 2.78, w - 0.36, 1.15, [{'runs': [('מה חדש', 12, True, 'or')], 'after': 2}] + lines(new, 15), anchor='m')
    box(s, x, 4.03, w, 1.05, None, line='gray')
    text(s, x + 1.55, 4.03, w - 1.7, 1.05, [[(value_lbl, 13, False, 'tx1')]], anchor='m')
    text(s, x + 0.1, 4.03, 1.4, 1.05, [[(value, 30, True, 'or')]], align='ctr', anchor='m', rtl=False)
    set_notes(s, notes)
    return s


p1 = part_slide(0, 'רשת בסיס משותפת',
    'שתי התמונות', 'מאפיינים לכל תמונה',
    [('קלט: ', 'פריים ראשון עם מלבן + פריים נוכחי'), ('Siamese: ', 'שתיהן באותה רשת (Swin)')],
    ['לא חדש: כך בנויים רוב העוקבים'],
    '+1.3', 'Swin לעומת ResNet',
    'כאן מתחיל התהליך. נכנסות שתי תמונות: הפריים הראשון, שבו מישהו סימן מלבן סביב הרחפן, והפריים הנוכחי שבו מחפשים אותו. '
    'שתיהן עוברות באותה רשת, Swin Transformer, עם אותם משקלות. זה Siamese, וכך המאפיינים של שתיהן ניתנים להשוואה. '
    'יוצאת מפת מאפיינים לכל תמונה. זה לא החידוש, כך בנויים רוב העוקבים. Swin נותנת 68.2, ResNet50 נותנת 66.9.')
p2 = part_slide(1, 'DS-RPN: מועמדים מכל הפריים',
    'המאפיינים', 'תבנית, הסחות, 1,000 מועמדים',
    [('פריים ראשון: ', 'הרחפן ← תבנית (ירוק)'), 'כתמים דומים ברקע ← הסחות (סגול)',
     ('פריים נוכחי: ', 'כ-1,000 מועמדים (צהוב)')],
    [('בכל הפריים', ', לא בחלון קטן'), ('שתי מפות: ', 'דומה לתבנית? יש פה עצם?')],
    '−12.5', 'בלי חיפוש בכל הפריים',
    'מהמאפיינים מוציאים שלושה דברים. מהפריים הראשון: גוזרים את הרחפן לפי המלבן, זו התבנית, הקובייה הירוקה. '
    'וגם כתמים ברקע שנראים כמו רחפן, הקוביות הסגולות, נשמרים כהסחות. נחזור אליהן בחלק 4. '
    'מהפריים הנוכחי: RPN מציעה כאלף מלבנים מועמדים, הקוביות הצהובות. היא לא מחליטה, רק מציעה. '
    'החידוש: מחפשים בכל הפריים, לא רק בחלון קטן ליד המיקום הקודם. ו-Dual-semantic: ה-RPN מקבלת שתי מפות, דמיון לתבנית ו"יש פה עצם". '
    'זה החלק הכי חשוב: בלעדיו הציון יורד ב-12.5 נקודות. '
    'אם ישאלו: במאמר המפות משורשרות, בקוד הן מחוברות (siamdt_rcnn.py שורה 440).')
p3 = part_slide(2, 'VR-CNN: שתי שאלות לכל מועמד',
    'המועמדים + התבנית', '2 ציונים לכל מועמד',
    [('Query Conv: ', 'משלב את התבנית במועמד'), ('ראש R-CNN: ', 'ציון ומלבן מדויק')],
    ['שתי שאלות נפרדות:', '"הרחפן שלי?"  ·  "רחפן בכלל?"'],
    '+0.9', 'שתי שאלות לעומת שאלה אחת',
    'עכשיו כל אחד מאלף המועמדים מקבל ציון. שאלה ראשונה, בשורה האמצעית: Query Convolution משלב את התבנית בתוך המועמד, '
    'וראש R-CNN שואל: האם זה הרחפן שלי? '
    'שאלה שנייה, בשורה התחתונה: אותו ראש, בלי התבנית, שואל: האם זה רחפן בכלל? '
    'יוצאים שני ציונים נפרדים לכל מועמד, ומלבן מדויק יותר. טעות באחד לא מפילה את המעקב. '
    'שתי השאלות יחד 64.2, רק "הרחפן שלי" 63.3, רק "רחפן בכלל" 62.9.')
p4 = part_slide(3, 'סינון הסחות מהרקע',
    'המובילים + ההסחות', 'כמה כל מועמד דומה להסחה',
    [('הסחה: ', 'כתם ברקע שנראה כמו רחפן'), 'כל מועמד מוביל מושווה להסחות'],
    ['זוכר גם מה איננו המטרה', 'דומה להסחה ← ציון נמוך'],
    '+1.6', 'לעומת השוואה לתבנית בלבד',
    'זוכרים את ההסחות מחלק 2, הקוביות הסגולות? כאן משתמשים בהן. '
    'המועמדים המובילים מהשאלות מושווים להסחות, באותו ראש R-CNN. יוצא ציון: כמה כל מועמד דומה להסחה. '
    'עוקב רגיל זוכר רק איך נראית המטרה, כאן הוא זוכר גם מה היא לא. '
    'אם ישאלו: במאמר עד 50 הסחות, בקוד נשמרות 11 (siamdt_rcnn.py שורה 382).')

# ------------------------------------------------------------------ 2b. decision slide, as the code really does it
# siamdt_rcnn.py _process_gallary: top-5 of both heads pooled -> minus max similarity to a distractor
# -> plus score_j * IoU for every other top-5 box with IoU > 0.8 -> highest wins.
def pic_by_name(slide, name):
    for sh in slide.shapes:
        if sh.name == name: return Image.open(io.BytesIO(sh.image.blob)).convert('RGB')
    raise KeyError(name)


def agree_img():
    """two almost-identical boxes around a dot = two candidates that agree."""
    im = Image.new('RGB', (600, 420), (62, 66, 60))
    d = ImageDraw.Draw(im)
    d.ellipse((282, 196, 318, 224), fill=(235, 235, 235))
    d.rectangle((250, 170, 352, 250), outline=(230, 40, 40), width=7)
    d.rectangle((258, 178, 362, 258), outline=(255, 200, 0), width=7)
    return im


dec = new_slide(f'הארכיטקטורה · חלק 5 מתוך {NPARTS}', 'ההחלטה: איך נבחר המלבן')
pic_fit(dec, thumb(4), 0.5, 0.28, 2.1, 0.8)
# picture cards + short captions; the rule as in siamdt_rcnn.py 455-497 (+ argmax in siamdt_tracking.py 82):
# own score - max similarity to a distractor + (neighbour's score x IoU, for every other top box with IoU > 0.8)
STEPS = [  # (image, title, caption, dark?)
    (pic_by_name(s_dec, 'Picture 26'), 'ציון מהשאלה', 'כל מועמד מגיע עם ציון משתי השאלות', False),
    (pic_by_name(s_dec, 'Picture 36'), '− דמיון להסחה', 'דומה למשהו מהרקע? מורידים מהציון', False),
    (agree_img(), '+ בונוס הסכמה', 'שתי השאלות על אותו מקום? מוסיפים לציון', False),
    (pic_by_name(s_dec, 'Picture 41'), 'הגבוה = הרחפן', 'המלבן שנבחר בפריים', True),
]
cw, gap, cy, ch = 2.05, 0.33, 1.42, 2.5
for k, (img, ttl, sub, dark) in enumerate(STEPS):
    cx = 9.5 - cw - k * (cw + gap)
    box(dec, cx, cy, cw, ch, 'dark' if dark else ('beige' if k == 1 else 'peach'), radius=0.08)
    pic_fit(dec, img, cx + 0.15, cy + 0.15, cw - 0.3, 1.2)
    col = 'bg' if dark else 'tx1'
    paras = [{'runs': [(ttl, 15, True, 'bg' if dark else 'or')], 'after': 4}, [(sub, 12, False, col)]]
    text(dec, cx + 0.12, cy + 1.45, cw - 0.24, 1.0, paras, align='ctr', anchor='t')
    if k < 3:
        ar = dec.shapes.add_shape(MSO_SHAPE.LEFT_ARROW, Inches(cx - gap + 0.05), Inches(cy + 0.6), Inches(gap - 0.1), Inches(0.28))
        ar.fill.solid(); ar.fill.fore_color.theme_color = C['gray']; ar.line.fill.background(); ar.shadow.inherit = False
# the whole rule in words, one line
text(dec, 0.5, 4.02, 9.0, 0.36, [[('ציון סופי = ', 16, True, 'tx1'), ('ציון מהשאלה', 16, True, 'or'), ('  −  ', 16, True, 'tx1'),
                                  ('דמיון להסחה', 16, True, 'or'), ('  +  ', 16, True, 'tx1'), ('בונוס הסכמה', 16, True, 'or')]],
     align='ctr', anchor='m')
flow_line(dec, 2.25, 4.5, 5.5, 'כל הציונים', 'מלבן אחד = הרחפן')
text(dec, 0.5, 4.98, 9.0, 0.26, [[('ואם בטוח מאוד: מעדכן את התבנית ואת ההסחות לפריים הבא', 11, False, 'tx2')]], align='ctr')
set_notes(dec,
    'החלק האחרון: איך מכל הציונים בוחרים מלבן אחד. '
    'כל מועמד מגיע עם ציון מאחת השאלות, "הרחפן שלי?" או "רחפן בכלל?". '
    'מינוס: אם הוא דומה להסחה ששמרנו, למשל חלון חם, מורידים לו מהציון. '
    'פלוס: אם מועמד אחר נמצא כמעט באותו מקום, כלומר שתי השאלות מצביעות על אותו מקום, הוא מקבל בונוס מהציון של השכן. '
    'שתי שאלות נפרדות שמסכימות הן עדות חזקה. '
    'בסוף נבחר המועמד עם הציון הכי גבוה. כך חלון חם, גם אם התחיל עם ציון גבוה, יורד. '
    'ואם העוקב בטוח מאוד, הוא מעדכן את התבנית, ב-1% בלבד, ואת ההסחות, לקראת הפריים הבא. '
    'אם ישאלו: בקוד לוקחים את 5 המועמדים המובילים. הבונוס הוא הציון של השכן כפול החפיפה, וחפיפה צריכה להיות מעל 0.8. '
    'המאמר רק אומר "צירוף ליניארי של שלושה ציונים", וזה מה שהקוד עושה בפועל: siamdt_rcnn.py שורות 455 עד 497, והבחירה ב-siamdt_tracking.py שורה 82. '
    '"בטוח מאוד" זה סכום שני הציונים מעל 1.9 והמלבנים חופפים מעל 0.8.')

# ------------------------------------------------------------------ 2e. SA slide: no formulas, mark the "no target" branch
# matches Evaluation_for_SA.py: per frame IoU (drone visible) or 1/0 for saying "no target"; mean over frames, then over videos.
def shape_named(slide, name):
    for sh in slide.shapes:
        if sh.name == name: return sh
    raise KeyError(name)


for nm in ('TextBox 35', 'TextBox 54'):                 # IoU formula with undefined G/P, and the symbol legend
    el = shape_named(s_sa, nm)._element; el.getparent().remove(el)
sa_box, sa_txt = shape_named(s_sa, 'Rounded Rectangle 52'), shape_named(s_sa, 'TextBox 53')
for sh in (sa_box, sa_txt):
    sh.top = Inches(4.62)
p = sa_txt.text_frame.paragraphs[0]
for r in list(p.runs): r._r.getparent().remove(r._r)
set_par(p, 'ctr')
add_run(p, 'SA', 16, True, 'or', False)
add_run(p, ' = ממוצע על כל הפריימים, ואז על כל הסרטונים', 15, True, 'or')
no_box = shape_named(s_sa, 'Rounded Rectangle 50')     # "לא: ציון 0" - where SiamDT always lands
no_box.line.color.theme_color = C['or']; no_box.line.width = Pt(2.5)
text(s_sa, no_box.left / 914400 - 0.35, no_box.top / 914400 + no_box.height / 914400 + 0.04, no_box.width / 914400 + 0.7, 0.28,
     [[('SiamDT', 11.5, True, 'or'), (' תמיד כאן', 11.5, True, 'or')]], align='ctr')
set_notes(s_sa,
    'איך מודדים: SA. בכל פריים שואלים: הרחפן נראה? '
    'אם כן, הציון הוא IoU: כמה המלבן של העוקב חופף לאמת, החיתוך חלקי האיחוד. '
    'אם הרחפן לא נראה, העוקב צריך להגיד "אין מטרה". אמר, מקבל 1. סימן מלבן, מקבל 0. '
    'שימו לב לענף הזה: SiamDT אף פעם לא אומר "אין מטרה", אז כאן הוא תמיד מקבל 0. נחזור לזה בביקורת. '
    'הציון הסופי: ממוצע על כל הפריימים בסרטון, ואז ממוצע על הסרטונים, כל סרטון באותו משקל. '
    'אם ישאלו למה הציונים לא גבוהים: ברחפן של 11 על 9 פיקסלים, טעות של 3 פיקסלים הצידה מורידה את ה-IoU ל-0.57. '
    'במטרה של 100 על 100 אותה טעות נותנת 0.94. '
    'אם ישאלו על HOTA: זה מדד למעקב אחרי הרבה מטרות. כאן יש מטרה אחת, ויש שקף גיבוי בסוף.')

# ------------------------------------------------------------------ 2c. critique, rebuilt as editable slide (added AFTER the old one)
# numbers: our 15-video run (results\UAVtir_test\siamdt_swin_tiny_sgd): 0 empty boxes in 16,227 frames;
# 289 frames without a drone always score 0 -> mean over videos of the absent share = 4.63 SA points lost.
crit_img = Image.open(io.BytesIO([sh for sh in s_crit.shapes if sh.shape_type == 13][0].image.blob)).convert('RGB')
crit_img = crit_img.crop((89, 218, 718, 724))      # the tracker frame inside the old flat screenshot
crit2 = new_slide('ביקורת על השיטה', 'חיסרון והמלצה לשיפור')
pic_fit(crit2, crit_img, 0.5, 1.38, 4.9, 3.45)
text(crit2, 0.5, 4.88, 4.9, 0.3, [[('אין רחפן בפריים, ובכל זאת כל העוקבים מסמנים מלבן', 10.5, False, 'tx2')]], align='ctr')
x, w = 5.6, 3.9
box(crit2, x, 1.38, w, 1.1, 'peach')
text(crit2, x + 0.18, 1.38, w - 0.36, 1.1, [
    {'runs': [('החיסרון', 12, True, 'or')], 'after': 2},
    {'runs': [('אף פעם לא אומר "אין מטרה"', 15, True, 'tx1')], 'after': 3},
    [('גם כשהרחפן יצא מהפריים', 15, False, 'tx1')]], anchor='m')
box(crit2, x, 2.6, w, 1.25, None, line='gray')
text(crit2, x + 1.55, 2.6, w - 1.7, 1.25, [
    {'runs': [('מדדנו בהרצה שלנו', 12, True, 'or')], 'after': 2},
    {'runs': [('נקודות SA שהולכות לאיבוד', 13, False, 'tx1')], 'after': 2},
    [('15 סרטונים, 0 פעמים "אין מטרה"', 10.5, False, 'tx2')]], anchor='m')
text(crit2, x + 0.1, 2.6, 1.4, 1.25, [[('−4.6', 30, True, 'or')]], align='ctr', anchor='m', rtl=False)
box(crit2, x, 3.97, w, 1.11, 'beige')
text(crit2, x + 0.18, 3.97, w - 0.36, 1.11, [
    {'runs': [('ההמלצה שלי', 12, True, 'or')], 'after': 2},
    {'runs': [('ציון נמוך מסף ← "אין מטרה"', 15, True, 'tx1')]}], anchor='m')
set_notes(crit2,
    'החיסרון: SiamDT תמיד מחזיר מלבן, גם כשאין רחפן בפריים. בתמונה מהמאמר הרחפן יצא מהפריים, ובכל זאת כל העוקבים, כולל SiamDT, מסמנים משהו. '
    'זה לא רק בתמונה הזאת. בדקנו בהרצה שלנו: ב-16,227 פריימים SiamDT לא אמר אף פעם "אין מטרה". '
    'ב-289 פריימים הרחפן לא נראה, ושם הוא מקבל תמיד 0. זה 4.6 נקודות SA שהולכות לאיבוד על 15 הסרטונים. '
    'בסרטון אחד הרחפן חסר ב-62% מהפריימים, ו-SiamDT קיבל שם רק 0.29. '
    'ההמלצה: אם הציון הכי גבוה נמוך מסף, להחזיר "אין מטרה". '
    'אם ישאלו: סף גבוה מדי יגרום לו להגיד "אין מטרה" גם כשהרחפן שם, ולכן את הסף צריך לכייל על סט האימות, לא על סט הבדיקה.')

# ------------------------------------------------------------------ 3. order, delete, renumber
sld = prs.slides._sldIdLst
ids = {s.part: el for s in prs.slides for el in sld if int(el.get('id')) == s.slide_id}
order = [s_title, s_video, s_task, ch1, ch2, ch3, s_arch, p1, p2, p3, p4, dec, s_sa, s_res, s_abl, s_run, s_crit, crit2, s_hota]
els = [ids[s.part] for s in order]
for gone in (s_chal, s_data, s_dec):
    prs.part.drop_rel(ids[gone.part].get(qn('r:id')))
for el in list(sld): sld.remove(el)
for el in els: sld.append(el)

for n, s in enumerate(order, 1):
    nums = [sh for sh in s.shapes if sh.has_text_frame and sh.name.startswith('Slide Number')]
    if nums:
        p = nums[0].text_frame.paragraphs[0]
        for r in list(p.runs)[1:]: r._r.getparent().remove(r._r)
        if p.runs: p.runs[0].text = str(n)
    elif s is s_crit:   # flat picture with an old number baked in: cover it
        box(s, 0.25, 5.18, 0.55, 0.3, 'bg', radius=0.01)
        text(s, 0.35, 5.2, 0.4, 0.25, [[(str(n), 10, False, 'tx2')]], align='l', rtl=False)
    elif s not in (s_title, s_video):
        text(s, 0.35, 5.2, 0.4, 0.25, [[(str(n), 10, False, 'tx2')]], align='l', rtl=False)

# speaker notes = the talk script (F:\seminar\presentation\script_v3.txt), one "=== שקופית N ..." section per slide
import re
SCRIPT = r'F:\seminar\presentation\script_v3.txt'
secs = re.split(r'^=== שקופית (\d+)[^\n]*$', open(SCRIPT, encoding='utf-8').read(), flags=re.M)
for num, body in zip(secs[1::2], secs[2::2]):
    n = int(num)
    if 1 <= n <= len(order):
        set_notes(order[n - 1], body.strip())

prs.save(DST)
print('saved', len(order), 'slides')
