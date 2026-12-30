# -*- coding: utf-8 -*-
"""Build 'מצגת 6.12 משופרת.pptx' (version 2) from the original 'מצגת 6.12 מעודכנת.pptx'.

  * dataset slide (old 5) removed
  * challenges slide -> 3 slides, 2 challenges each, frames from the paper's Fig. 6 enlarged
  * after the architecture overview: one slide per part (4), big zoom of that part of Fig. 3,
    thumbnail with the part highlighted, and three short boxes: terms / what's new / what the code does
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
DST = sys.argv[1] if len(sys.argv) > 1 else r'F:\seminar\presentation\מצגת 6.12 משופרת.pptx'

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
    c0, c1 = COLS[code]
    frames = [fig6.crop((int((c0 - 64) * sx) + 2, int((r0 - 166) * sy) + 2, int((c1 - 64) * sx) - 2, int((r1 - 166) * sy) - 2))
              for r0, r1 in ROWS]
    gap = 14
    w = sum(f.size[0] for f in frames) + gap * 2
    out = Image.new('RGB', (w, frames[0].size[1]), BG)
    x = 0
    for f in frames:
        out.paste(f, (x, 0)); x += f.size[0] + gap
    return out


CHAL = {
    'TC': ('חצייה תרמית', 81, 'הרחפן כמעט באותה טמפרטורה כמו הרקע, ולכן כמעט לא נראה בתמונה.',
           'שואל גם "רחפן בכלל?", לא רק "דומה לתבנית?"'),
    'DBC': ('רקע עמוס', 21, 'הרקע סביב הרחפן משתנה ומלא בכתמים חמים שנראים כמוהו.',
            'זוכר את ההסחות מהרקע ומוריד להן ציון'),
    'FM': ('תנועה מהירה', 52, 'הרחפן זז יותר מ-60 פיקסלים בין שני פריימים, ולפעמים מטושטש.',
           'מחפש בכל הפריים, לא רק ליד המיקום הקודם'),
    'OV': ('יציאה מהפריים', 31, 'הרחפן יוצא מהתמונה וחוזר אחר כך במקום אחר.',
           'מחפש מחדש בכל פריים, ולכן מוצא אותו כשהוא חוזר'),
    'SV': ('שינוי גודל', 27, 'הרחפן מתקרב או מתרחק, והגודל שלו משתנה ביותר מפי 1.5.',
           'מתקן את המלבן לכל מועמד, ומעדכן את התבנית בזהירות'),
    'OC': ('הסתרה', 12, 'עץ או בניין מסתירים חלק מהרחפן, או את כולו.',
           'לא מעדכן את התבנית כשהוא לא בטוח, כדי לא ללמוד את המסתיר'),
}


def chal_slide(n, title, codes, notes):
    s = new_slide(f'הבעיה · למה זה קשה · {n}/3', title)
    for i, code in enumerate(codes):
        name, cnt, what, how = CHAL[code]
        y = 1.38 + i * 1.62
        box(s, 0.5, y, 9.0, 1.5, 'beige')
        pic_fit(s, strip(code), 0.62, y + 0.1, 5.45, 1.3)
        text(s, 6.3, y + 0.1, 3.05, 1.3, [
            {'runs': [(name, 16, True, 'or')], 'after': 0},
            {'runs': [(f'{cnt} מתוך 120 סרטוני בדיקה', 9.5, False, 'tx2')], 'after': 5},
            {'runs': [(what, 11, False, 'tx1')], 'after': 5},
            {'runs': [('SiamDT: ', 10.5, True, 'tx1'), (how, 10.5, False, 'tx1')]},
        ], anchor='m')
    text(s, 0.5, 4.68, 9.0, 0.3, [[('איור 6 מהמאמר, שלושה פריימים מאותו סרטון.  ירוק: המיקום האמיתי · אדום: SiamDT · שאר הצבעים: עוקבים אחרים', 9, False, 'tx2')]], align='ctr')
    set_notes(s, notes)
    return s


ch1 = chal_slide(1, 'הרחפן נבלע ברקע', ['TC', 'DBC'],
    'אלה פריימים אמיתיים מהמאמר, איור 6. הירוק הוא המיקום האמיתי, האדום הוא SiamDT. '
    'האתגר הכי נפוץ: חצייה תרמית, ב-81 מתוך 120 סרטוני הבדיקה. הרחפן כמעט באותה טמפרטורה כמו הבניינים מאחוריו, ולכן הוא כמעט לא בולט. '
    'רקע עמוס, ב-21 סרטונים: הרקע מלא בכתמים חמים שנראים כמו רחפן, ועוקבים קופצים אליהם. '
    'ועל כל זה, הרחפן זעיר: בסרטון שראינו 11 על 9 פיקסלים, 0.03% מהתמונה. '
    'איך SiamDT מתמודד: הוא שואל על כל מועמד גם "האם זה רחפן בכלל", וזוכר את ההסחות מהרקע. נראה את זה בארכיטקטורה.')
ch2 = chal_slide(2, 'הרחפן בורח מחלון החיפוש', ['FM', 'OV'],
    'תנועה מהירה, ב-52 סרטונים: לפי ההגדרה במאמר, יותר מ-60 פיקסלים בין שני פריימים. בעמודה הזאת רואים שהתמונה ממש מטושטשת. '
    'יציאה מהפריים, ב-31 סרטונים: הרחפן יוצא מהתמונה וחוזר במקום אחר. '
    'שני האתגרים האלה שוברים את ההנחה של רוב העוקבים, שהמטרה תהיה קרוב למקום שבו הייתה. '
    'SiamDT מחפש בכל הפריים מחדש, ולכן לא משנה לאן הרחפן קפץ. זה מה שראינו בסרטון הפתיחה.')
ch3 = chal_slide(3, 'המראה של הרחפן משתנה', ['SV', 'OC'],
    'שינוי גודל, ב-27 סרטונים: הרחפן מתקרב או מתרחק, והגודל שלו משתנה ביותר מפי 1.5 לעומת הפריים הראשון. '
    'הסתרה, ב-12 סרטונים: עץ או בניין מסתירים את הרחפן, חלקית או לגמרי. '
    'הסכנה בשניהם: העוקב "ילמד" מראה שגוי, למשל את העץ, ויתחיל לעקוב אחריו. '
    'SiamDT מעדכן את התבנית רק כשהוא בטוח מאוד, ורק מעט בכל פעם, ולכן לא לומד את המסתיר. '
    'ואחרי ההסתרה הוא מוצא את הרחפן מחדש, כי הוא מחפש בכל הפריים.')

# ------------------------------------------------------------------ 2. architecture: one slide per part
arch = Image.open(io.BytesIO(blob_of(s_arch, 26))).convert('RGB')
ax, ay = arch.size[0] / (1237 - 23), arch.size[1] / (592 - 140)   # render -> image


def acrop(x0, y0, x1, y1):
    return tuple(int(v) for v in ((x0 - 23) * ax, max(0, (y0 - 140) * ay), (x1 - 23) * ax, min(arch.size[1], (y1 - 140) * ay)))


PARTS = [acrop(28, 142, 332, 592), acrop(322, 165, 488, 592), acrop(488, 312, 775, 592), acrop(383, 142, 1000, 320)]


def thumb(i):
    t = arch.copy()
    d = ImageDraw.Draw(t)
    d.rectangle(PARTS[i], outline=ORANGE, width=14)
    return t


def part_slide(i, title, terms, new, code, notes):
    s = new_slide(f'הארכיטקטורה · חלק {i + 1} מתוך 4', title)
    pic_fit(s, thumb(i), 0.5, 0.28, 2.1, 0.8)
    # big zoom (left)
    box(s, 0.5, 1.38, 4.9, 3.7, 'bg', line='gray')
    pic_fit(s, arch.crop(PARTS[i]), 0.6, 1.45, 4.7, 3.56)
    # right: three short boxes
    x, w = 5.6, 3.9
    y = 1.38
    h1 = 0.36 + 0.56 * len(terms)
    box(s, x, y, w, h1, 'peach')
    paras = [{'runs': [('מושגים', 12, True, 'or')], 'after': 2}]
    for term, d in terms:
        paras.append({'runs': [(term + ': ', 10.5, True, 'tx1'), (d, 10.5, False, 'tx1')], 'after': 4})
    text(s, x + 0.15, y + 0.08, w - 0.3, h1 - 0.12, paras)
    y += h1 + 0.12
    h2 = 1.0
    box(s, x, y, w, h2, 'beige')
    text(s, x + 0.15, y + 0.08, w - 0.3, h2 - 0.12, [{'runs': [('מה חדש', 12, True, 'or')], 'after': 2},
                                                     [(new, 10.5, False, 'tx1')]])
    y += h2 + 0.12
    h3 = 5.08 - y
    box(s, x, y, w, h3, None, line='gray')
    text(s, x + 0.15, y + 0.08, w - 0.3, h3 - 0.12, [{'runs': [('מה קורה בקוד', 12, True, 'tx1')], 'after': 2},
                                                     [(code, 10.5, False, 'tx1')]])
    set_notes(s, notes)
    return s


p1 = part_slide(0, 'רשת בסיס משותפת',
    [('Siamese', 'התבנית והפריים עוברים באותה רשת, עם אותם משקלות. כך אפשר להשוות ביניהם.'),
     ('Swin Transformer', 'רשת שמסתכלת על התמונה בחלונות קטנים, ומקשרת בין חלונות שכנים.')],
    'לא חדש: זה המבנה של רוב העוקבים. הבחירה ב-Swin שווה כ-1.3 נקודות לעומת רשת ResNet (טבלה VII).',
    'המאפיינים של הרחפן מפריים 1 נשמרים כ"תבנית". הם מתעדכנים רק כשהעוקב בטוח מאוד, ורק ב-1% בכל פעם.',
    'החלק הראשון הוא רשת הבסיס, והוא לא החידוש. שני מושגים: Siamese, כלומר התבנית, הרחפן מהפריים הראשון, והפריים הנוכחי עוברים באותה רשת עם אותם משקלות, ולכן המאפיינים שלהם ניתנים להשוואה. '
    'Swin Transformer היא הרשת עצמה: טרנספורמר לתמונות שמסתכל על חלונות קטנים ומקשר בין חלונות שכנים. '
    'זה מבנה מוכר. מה שכן נבדק במאמר: Swin נותן 68.2, ו-ResNet50 נותן 66.9, טבלה VII. '
    'בקוד: התבנית לא מוחלפת. היא מתעדכנת רק כשהעוקב בטוח מאוד, ורק ב-1% בכל פעם (siamdt_rcnn.py, learning_rate 0.01).')
p2 = part_slide(1, 'DS-RPN: מועמדים מכל הפריים',
    [('RPN', 'רשת שמציעה מלבנים שבהם "אולי יש עצם". היא לא מחליטה, רק מציעה.'),
     ('RoI Align', 'חותך את המאפיינים של כל מלבן ומביא את כולם לאותו גודל.')],
    'ה-RPN רץ על כל הפריים ולא רק בחלון קטן. והוא מקבל שתי מפות: דמיון לתבנית, ו"יש פה עצם".',
    'כאלף מועמדים בכל פריים. שתי המפות מחוברות בחיבור (במאמר: שרשור). בלי החיפוש בכל הפריים, הציון יורד מ-68.2 ל-55.7.',
    'החלק השני, וזה החידוש הכי חשוב. שני מושגים: RPN, Region Proposal Network, היא רשת שמציעה מלבנים שאולי יש בהם עצם. היא לא מחליטה מה הרחפן, רק מציעה. '
    'RoI Align חותך מהמאפיינים את האזור של כל מלבן, ומביא את כולם לאותו גודל, כדי שאפשר יהיה להשוות אותם לתבנית. '
    'מה חדש: עוקבים רגילים מחפשים בחלון קטן סביב המיקום הקודם. כאן ה-RPN רץ על כל הפריים. '
    'ו"Dual-semantic" כי הוא מקבל שתי מפות: כמה כל מקום דומה לתבנית, וכמה נראה שיש שם עצם בכלל. ברחפן של כמה פיקסלים הדמיון לתבנית חלש, והמפה השנייה משלימה. '
    'בקוד: כאלף מועמדים בכל פריים. במאמר המפות משורשרות, בקוד הן מחוברות (שורה 440). וזה הרכיב ששווה הכי הרבה: בלעדיו הציון יורד מ-68.2 ל-55.7.')
p3 = part_slide(2, 'VR-CNN: שתי שאלות לכל מועמד',
    [('ראש R-CNN', 'מקבל מועמד אחד, ונותן לו ציון ומלבן מדויק יותר.'),
     ('Query Convolution', 'משלב את התבנית בתוך המועמד, כדי לשאול אם הוא דומה לרחפן שלי.')],
    'אותו ראש רץ פעמיים: עם התבנית ("הרחפן שלי?") ובלעדיה ("רחפן בכלל?"). שני ציונים נפרדים, אז טעות באחד לא מפילה את המעקב.',
    'לוקחים את 5 המועמדים המובילים משתי השאלות יחד. שתי השאלות יחד: 64.2. רק הראשונה: 63.3, רק השנייה: 62.9.',
    'החלק השלישי: VR-CNN. שני מושגים: ראש R-CNN הוא השלב השני של גלאי, הוא מקבל מועמד אחד ונותן לו ציון ומלבן מדויק יותר. '
    'Query Convolution משלב את המאפיינים של התבנית בתוך המועמד, בכפל איבר-איבר, כדי לשאול "האם זה דומה לרחפן שלי". '
    'מה חדש: אותו ראש, עם אותם משקלות, רץ על כל מועמד פעמיים. פעם עם התבנית: "הרחפן שלי?". ופעם בלי: "רחפן בכלל?". '
    'שני ציונים נפרדים ולא ציון אחד משולב. לפי המאמר, כך טעות באחד לא מפילה את כל המעקב. '
    'בקוד: לוקחים את 5 המועמדים המובילים משתי השאלות יחד, ומהם בוחרים. בניסוי ההסרה: שתיהן יחד 64.2, רק הראשונה 63.3, רק השנייה 62.9.')
p4 = part_slide(3, 'סינון הסחות מהרקע',
    [('הסחה', 'כתם ברקע שנראה כמו רחפן, למשל חלון חם בבניין.'),
     ('זיכרון הסחות', 'רשימת ההסחות שנשמרת מהפריים הראשון.')],
    'העוקב זוכר גם מה איננו המטרה. מועמד שדומה להסחה מקבל ציון נמוך יותר.',
    'נשמרות 11 הסחות (במאמר: עד 50). מכל מועמד מורידים את הדמיון הגבוה ביותר להסחה. זה מוסיף 1.6 עד 4 נקודות.',
    'החלק הרביעי: סינון הסחות. הסחה היא כתם ברקע שנראה כמו רחפן, למשל חלון חם בבניין. בתרשים אלה הקוביות הסגולות. '
    'בפריים הראשון מריצים את ה-RPN גם על פריים התבנית. מועמדים עם ציון גבוה שלא חופפים לרחפן נשמרים כזיכרון הסחות. '
    'מה חדש: עוקב רגיל זוכר רק איך נראית המטרה. כאן הוא זוכר גם מה איננו המטרה. בכל פריים משווים את המועמדים המובילים להסחות, ומורידים מהציון את הדמיון הגבוה ביותר. '
    'בקוד: נשמרות 11 הסחות, במאמר כתוב עד 50 (siamdt_rcnn.py שורה 382). הזיכרון מתעדכן רק כשהעוקב בטוח מאוד. '
    'כמה זה שווה: 1.6 נקודות מעל השוואה לתבנית בלבד, ו-4 נקודות מעל שתי השאלות, מ-64.2 ל-68.2.')

# ------------------------------------------------------------------ 3. order, delete, renumber
sld = prs.slides._sldIdLst
ids = {s.part: el for s in prs.slides for el in sld if int(el.get('id')) == s.slide_id}
order = [s_title, s_video, s_task, ch1, ch2, ch3, s_arch, p1, p2, p3, p4, s_dec, s_sa, s_res, s_abl, s_run, s_crit, s_hota]
els = [ids[s.part] for s in order]
for gone in (s_chal, s_data):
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

prs.save(DST)
print('saved', len(order), 'slides')
