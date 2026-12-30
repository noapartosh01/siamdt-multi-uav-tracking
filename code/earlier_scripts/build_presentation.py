# SiamDT seminar deck v2: one idea per slide.
# Starts from the original "why" deck (theme, layouts, images), removes its slides and
# rebuilds: title -> [video inserted later by PowerPoint] -> problem -> method -> results.
import copy, re, sys, os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_THEME_COLOR as T, MSO_LINE
from pptx.enum.text import MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree

SRC, OUT, MEDIA, REAL = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
prs = Presentation(SRC)
BLANK, CONTENT = prs.slide_layouts[0], prs.slide_layouts[2]
SLDNUM = copy.deepcopy([s for s in prs.slides[3].shapes if s.name.startswith('Slide Number')][0]._element)

# remove the original slides (theme, layouts and media files stay)
sldIdLst = prs.slides._sldIdLst
for sldId in list(sldIdLst):
    prs.part.drop_rel(sldId.rId)
    sldIdLst.remove(sldId)

ACC, GRAY, PEACH, BEIGE, DARK = T.ACCENT_1, T.ACCENT_2, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5
INK, MUTED, CREAM = T.TEXT_1, T.TEXT_2, T.BACKGROUND_1

# ---------- helpers ----------
# PowerPoint flips "new10" -> "10new" when Latin+digits sit in a he-IL run, so
# Latin/digit chunks get their own en-US run.
_TOK = r"[A-Za-z0-9+](?:[A-Za-z0-9.\-_×/%:,+<>]*[A-Za-z0-9%])?"
LATIN = re.compile(_TOK + r"(?:,? +" + _TOK + r")*")

def _runs(text):
    out, pos = [], 0
    for m in LATIN.finditer(text):
        if m.start() > pos: out.append((text[pos:m.start()], 'he-IL'))
        out.append((m.group(), 'en-US'))
        pos = m.end()
    if pos < len(text): out.append((text[pos:], 'he-IL'))
    return out

def _fill_para(p, text, size, color, bold, align, rtl, head=False):
    pPr = p._p.get_or_add_pPr()
    pPr.set('algn', align)
    pPr.set('rtl', '1' if rtl else '0')
    for chunk, lang in (_runs(text) if rtl else [(text, 'en-US')]):
        r = p.add_run(); r.text = chunk
        f = r.font; f.size = Pt(size); f.bold = bold; f.color.theme_color = color
        rPr = r._r.get_or_add_rPr(); rPr.set('lang', lang)
        if head:   # theme heading font, like the slide titles
            f.name = '+mj-lt'
            etree.SubElement(rPr, qn('a:cs')).set('typeface', '+mj-cs')

def text(slide, x, y, w, h, paras, size=14, color=MUTED, bold=False, align='r',
         anchor='t', rtl=True, space=0, head=False, name=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name: tb.name = name
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'ctr': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras, str): paras = [paras]
    for i, para in enumerate(paras):
        t, o = (para, {}) if isinstance(para, str) else para
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if space and i: p.space_before = Pt(space)
        _fill_para(p, t, o.get('size', size), o.get('color', color), o.get('bold', bold),
                   o.get('align', align), o.get('rtl', rtl), o.get('head', head))
    return tb

def box(slide, x, y, w, h, fill=BEIGE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.07,
        line=None, dash=False, line_w=1.5):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE: s.adjustments[0] = radius
    if fill is None: s.fill.background()
    else: s.fill.solid(); s.fill.fore_color.theme_color = fill
    if line is None: s.line.fill.background()
    else:
        s.line.color.theme_color = line; s.line.width = Pt(line_w)
        if dash: s.line.dash_style = MSO_LINE.DASH
    s.shadow.inherit = False
    return s

def badge(slide, x, y, label, d=0.36, fill=ACC, size=14):
    c = box(slide, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL)
    tf = c.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    _fill_para(tf.paragraphs[0], label, size, CREAM, True, 'ctr', False)

def arrow_left(slide, x, y, w=0.26, h=0.24):
    box(slide, x, y, w, h, fill=GRAY, shape=MSO_SHAPE.LEFT_ARROW)

def pic(slide, name, x, y, w=None, h=None, alt=''):
    p = slide.shapes.add_picture(os.path.join(MEDIA, name), Inches(x), Inches(y),
                                 Inches(w) if w else None, Inches(h) if h else None)
    p._element.nvPicPr.cNvPr.set('descr', alt)
    return p

def new_slide(eyebrow, title, notes):
    s = prs.slides.add_slide(CONTENT)
    for ph in s.placeholders:
        idx = ph.placeholder_format.idx
        if idx in (100, 101):
            ph.left, ph.width = Inches(0.5), Inches(9.0)
            ph.top, ph.height = (Inches(0.3), Inches(0.3)) if idx == 100 else (Inches(0.6), Inches(0.65))
            _fill_para(ph.text_frame.paragraphs[0], eyebrow if idx == 100 else title,
                       12 if idx == 100 else 28, ACC if idx == 100 else INK, True, 'r', True)
    s.shapes._spTree.append(copy.deepcopy(SLDNUM))
    s.notes_slide.notes_text_frame.text = notes
    return s

def thermal_frame(slide, x, y, w, h):
    box(slide, x, y, w, h, fill=DARK, radius=0.03)
    ff = slide.shapes.build_freeform(Inches(x), Inches(y + h * 0.72))
    pts = [(0.18, 0.60), (0.36, 0.68), (0.55, 0.55), (0.74, 0.66), (1.0, 0.58), (1.0, 1.0), (0, 1.0)]
    ff.add_line_segments([(Inches(x + w * px), Inches(y + h * py)) for px, py in pts])
    hs = ff.convert_to_shape()
    hs.fill.solid(); hs.fill.fore_color.theme_color = INK
    hs.line.fill.background()

def hot_dot(slide, cx, cy, d=0.09, fill=PEACH):
    box(slide, cx - d / 2, cy - d / 2, d, d, fill=fill, shape=MSO_SHAPE.OVAL)

def solves(slide, x, y, w, what):
    """small peach tag: which challenge this part solves"""
    box(slide, x, y, w, 0.5, fill=PEACH)
    text(slide, x + 0.2, y, w - 0.4, 0.5, 'פותר: ' + what, size=13, color=ACC, bold=True, anchor='ctr')

# =====================================================================
# 1. title
s = prs.slides.add_slide(BLANK)
pic(s, 'image-1-1.png', 0.5, 1.1, w=3.6, alt='פריים תרמי בהגדלה: רחפן זעיר מסומן בעיגול')
text(s, 0.5, 3.88, 3.6, 0.25, 'רחפן אמיתי מהדאטהסט, בהגדלה פי 4', size=10, color=MUTED)
text(s, 4.6, 1.1, 4.9, 0.3, 'סמינר: מעקב אחר אובייקטים בווידאו', size=12, color=ACC, bold=True)
text(s, 4.6, 1.5, 4.9, 1.3, 'מעקב אחרי רחפן זעיר בווידאו תרמי', size=36, color=INK, bold=True, head=True)
text(s, 4.6, 2.95, 4.9, 0.75,
     ['Anti-UAV410: A Thermal Infrared Benchmark and Customized Scheme for Tracking Drones in the Wild',
      ('Huang et al., IEEE TPAMI 2024', {'color': ACC, 'bold': True, 'size': 11})],
     size=12, color=MUTED, align='r', rtl=False, space=4)
text(s, 4.6, 4.0, 4.9, 0.4, 'מציגה: נועה לוי', size=18, color=INK, bold=True)
s.notes_slide.notes_text_frame.text = (
    'שלום, אני נועה. אציג את המאמר Anti-UAV410, שפורסם ב-IEEE TPAMI ב-2024. '
    'יש בו שתי תרומות: דאטהסט של 410 סרטונים תרמיים של רחפנים, ועוקב חדש בשם SiamDT. '
    'אני אתמקד בעוקב: איזו בעיה הוא פותר, איך הוא עובד, ולמה הוא טוב. נתחיל בסרטון.')

# 3. the drone is tiny
s = new_slide('הבעיה', 'הרחפן כמעט לא נראה בתמונה',
    'בסרטון ראיתם כמה הרחפן קטן. 11 על 9 פיקסלים, 0.03% מהפריים. '
    'ובמצלמה תרמית אין צבע ואין מרקם, רק כתם חם, אז כל פרט ברקע יכול להיראות בדיוק כמו הרחפן. '
    'בתמונות מהמאמר: הרחפן בריבוע הירוק, ובפינה בהגדלה, כתם מטושטש.')
pic(s, 'image-3-1.png', 0.5, 1.45, w=4.3, alt='ארבעה פריימים תרמיים מאיור 1 במאמר, הרחפן בריבוע ירוק קטן')
text(s, 0.5, 5.0, 4.3, 0.22, 'איור 1 מהמאמר: הרחפן בריבוע הירוק, ובפינה בהגדלה', size=10, color=MUTED)
text(s, 5.3, 1.65, 4.2, 1.2, '0.03%', size=72, color=ACC, bold=True, align='r', rtl=False)
text(s, 5.3, 2.95, 4.2, 0.4, 'מהפריים: זה גודל הרחפן בסרטון שראינו', size=16, color=INK, bold=True)
text(s, 5.3, 3.45, 4.2, 0.9, ['11×9 פיקסלים מתוך 640×512.', 'בתרמי אין צבע ואין מרקם, רק כתם חם.'],
     size=14, color=MUTED, space=6)

# 4. four challenges
s = new_slide('הבעיה', 'ארבעה אתגרים שחוזרים שוב ושוב',
    'המאמר מתייג כל סרטון לפי האתגרים שמופיעים בו. המספרים: בכמה מתוך 120 סרטוני הבדיקה מופיע כל אתגר. '
    'הכי נפוץ: חציה תרמית, בשני שלישים מהסרטונים הרחפן כמעט באותה טמפרטורה כמו הרקע. '
    'שני האתגרים האמצעיים, תנועה מהירה ויציאה מהפריים, הם מה שהורס את העוקבים הקודמים, כמו שנראה בשקף הבא.')
cards = [('81', 'חציה תרמית', 'הרחפן בטמפרטורה של הרקע'),
         ('52', 'תנועה מהירה', 'קופץ רחוק בין פריימים'),
         ('31', 'יציאה מהפריים', 'נעלם וחוזר במקום אחר'),
         ('21', 'רקע עמוס', 'כתמים חמים שנראים כמו רחפן')]
cw, cg = 2.025, 0.3
for i, (n, h, b) in enumerate(cards):
    x = 9.5 - cw - i * (cw + cg)
    box(s, x, 1.6, cw, 2.9, fill=BEIGE)
    text(s, x + 0.2, 1.85, cw - 0.4, 0.9, n, size=48, color=ACC, bold=True, align='r', rtl=False)
    text(s, x + 0.2, 2.85, cw - 0.4, 0.4, h, size=17, color=INK, bold=True)
    text(s, x + 0.2, 3.3, cw - 0.4, 0.9, b, size=13, color=MUTED)
text(s, 0.5, 4.7, 9.0, 0.3, 'בכמה סרטונים מתוך 120 סרטוני הבדיקה מופיע האתגר (תיוגי הדאטהסט)', size=11, color=MUTED)

# 5. local search fails
s = new_slide('למה שיטות קודמות נכשלות', 'הן מחפשות רק ליד המיקום הקודם',
    'רוב העוקבים המודרניים מניחים שהמטרה זזה מעט בין פריימים, ולכן מחפשים רק בחלון קטן סביב המיקום האחרון. '
    'רחפן קטן ומהיר, או רחפן שיצא מהפריים, נשאר מחוץ לחלון, והעוקב ממשיך לעקוב אחרי משהו אחר. '
    'בתמונה, פריים 52 בסרטון: DropTrack בשמיים, הרחפן האמיתי (מלבן לבן) למטה, SiamDT עליו. '
    'הציון בסרטון: שלושת העוקבים האחרים 0.01, SiamDT 0.76.')
pic(s, 'image-4-1.png', 0.5, 1.45, h=3.35, alt='DropTrack: המלבן שלו בשמיים, הרחפן האמיתי למטה. אבד.')
pic(s, 'image-4-2.png', 2.65, 1.45, h=3.35, alt='SiamDT: המלבן על הרחפן.')
text(s, 0.5, 4.9, 4.1, 0.25, 'פריים 52 בסרטון. מלבן לבן = איפה הרחפן באמת.', size=10, color=MUTED)
text(s, 5.2, 1.5, 4.3, 1.0, 'רחפן שקפץ החוצה מהחלון כבר לא יימצא, והעוקב ממשיך לעקוב אחרי משהו אחר.',
     size=16, color=INK)
box(s, 5.2, 2.8, 4.3, 2.0, fill=PEACH)
for x, v, l, c in [(7.45, '0.01', 'שלושת האחרים', GRAY), (5.4, '0.76', 'SiamDT', ACC)]:
    text(s, x, 2.95, 1.85, 0.9, v, size=44, color=c, bold=True, align='ctr', rtl=False)
    text(s, x, 3.85, 1.85, 0.3, l, size=14, color=INK, bold=True, align='ctr')
text(s, 5.4, 4.3, 3.9, 0.3, 'ציון SA בסרטון שראינו (מ-0 עד 1)', size=11, color=MUTED, align='ctr')

# 6. how it works: four steps per frame
s = new_slide('איך SiamDT עובד', 'ארבעה שלבים, בכל פריים מחדש',
    'כך SiamDT עובד בכל פריים, מימין לשמאל. '
    'שלב 1, קלט: הרחפן שסימנו בפריים הראשון, והפריים הנוכחי כולו. אותה רשת, Swin Transformer, מעבדת את שניהם. זה מה שנקרא Siamese: שני ענפים עם אותם משקלות, כדי שאפשר יהיה להשוות. '
    'שלב 2, מחפשים בכל הפריים: הרשת (DS-RPN) מסמנת כל מקום שעשוי להיות רחפן, בכל התמונה, לא רק ליד המיקום הקודם. זה הרכיב הכי חשוב. '
    'שלב 3, בדיקה כפולה: כל מועמד נבדק בשתי שאלות נפרדות (VR-CNN). האם הוא דומה לרחפן שסימנו בהתחלה, והאם הוא נראה כמו רחפן בכלל. '
    'הן נפרדות בכוונה: רחפן של 11 על 9 פיקסלים כמעט בלי פרטים, אז אם השוואה לתבנית טועה, השאלה השנייה עדיין מחזיקה. '
    'שלב 4, סינון הסחות: כבר בפריים הראשון הרשת זוכרת כתמים חמים ברקע שנראים כמו רחפן, עד 50. מועמד שדומה להם מקבל ניקוד נמוך. ואז בוחרים את המועמד הטוב ביותר. '
    'פרט מהקוד (siamdt_rcnn.py): לוקחים 5 מועמדים מובילים, מורידים מכל אחד את הדמיון הגבוה ביותר להסחה, ומועמד ששתי הבדיקות מסכימות עליו מקבל תוספת. '
    'התבנית מתעדכנת רק כשהרשת בטוחה מאוד. בשקף הבא נראה את זה על הסרטון האמיתי.')
steps = [('1', 'קלט', 'הרחפן שסימנו בפריים הראשון, והפריים הנוכחי כולו', 'Swin Transformer'),
         ('2', 'מחפשים בכל הפריים', 'מסמנים כל מקום שעשוי להיות רחפן, לא רק ליד המיקום הקודם', 'DS-RPN'),
         ('3', 'בדיקה כפולה', 'כל מועמד נבדק: דומה לרחפן שסימנו? נראה כמו רחפן בכלל?', 'VR-CNN'),
         ('4', 'מסננים ובוחרים', 'כתם שכבר זוהה כרקע מטעה מקבל ניקוד נמוך. נבחר הטוב ביותר', 'BDS')]
bw, gap = 2.0, 0.33
for i, (n, h, b, tech) in enumerate(steps):
    x = 9.5 - bw - i * (bw + gap)
    box(s, x, 1.5, bw, 3.2, fill=PEACH if i == 1 else BEIGE)
    badge(s, x + bw - 0.6, 1.7, n, d=0.44, size=17)
    text(s, x + 0.2, 2.3, bw - 0.4, 0.75, h, size=17, color=INK, bold=True)
    text(s, x + 0.2, 3.05, bw - 0.4, 1.2, b, size=13, color=MUTED)
    text(s, x + 0.2, 4.28, bw - 0.4, 0.28, tech, size=10, color=ACC, bold=True, align='r', rtl=False)
    if i < 3: arrow_left(s, x - gap + 0.05, 2.95, w=0.24, h=0.22)
text(s, 0.5, 4.9, 9.0, 0.28, 'השלב המודגש, חיפוש בכל הפריים, הוא מה שמבדיל את SiamDT מהעוקבים שנכשלו.', size=12, color=ACC, bold=True)

# 7. the same steps on the real video
s = new_slide('דוגמה אמיתית: הסרטון שראינו', 'כך זה נראה, פריים אחרי פריים',
    'אלה פריימים אמיתיים מהסרטון, עם המלבנים האמיתיים שהעוקבים החזירו. '
    'פריים 1: מסמנים לעוקב את הרחפן. זה הקלט, שלב 1, והוא כל המידע שיש לו. '
    'בפריימים 1 עד 18 הרחפן כמעט עומד: זז בערך חצי פיקסל לפריים. '
    'ואז, בין פריים 19 לפריים 22, הוא קופץ כ-200 פיקסלים ימינה בשלושה פריימים, עד 77 פיקסלים בפריים אחד. '
    'לפי התיוג, התזוזה אופקית בלבד והמלבן נמתח לרוחב, כלומר טשטוש תנועה. כנראה המצלמה הסתובבה מהר, ונתוני הכיוון על המסך משתנים. זה לא ניסוי, זו הקלטה אמיתית מהדאטהסט. '
    'פריים 20: כל ארבעת העוקבים מאבדים את הרחפן, גם SiamDT. המלבן הלבן הוא איפה שהרחפן באמת. '
    'שני פריימים אחר כך SiamDT שוב עליו, כי בכל פריים הוא מחפש מחדש בכל התמונה (שלב 2) ובודק כל מועמד (שלבים 3 ו-4). '
    'DropTrack באותו פריים נשאר ליד המקום הישן. הוא מחפש רק בחלון סביב המיקום הקודם, והרחפן כבר לא שם, אז הוא לא חוזר עד סוף הסרטון. '
    'זה ההבדל כולו: חיפוש מקומי לא מתאושש מקפיצה, חיפוש בכל הפריים כן. '
    'למקרה שישאלו: המועמדים והציונים הפנימיים לא מוצגים, כי לשם כך צריך להריץ שוב את הרשת. כאן רואים את הקלט והפלט האמיתיים.')
frames = [('1', 'פריים 1: הקלט', 'מסמנים את הרחפן, כאן בהגדלה פי 4. זה כל מה שהעוקב יודע.', 'r1_template.png', INK),
          ('2', 'פריים 20: קפיצה', 'הרחפן קפץ 77 פיקסלים בפריים אחד. כולם איבדו אותו.', 'r2_all_lost_siamdt.png', INK),
          ('3', 'אחר כך: SiamDT חוזר', 'מחפש בכל הפריים, ומוצא את הרחפן במקום החדש.', 'r3_siamdt_found.png', ACC),
          ('4', 'DropTrack: נשאר מאחור', 'מחפש רק ליד המקום הישן, והרחפן כבר לא שם.', 'r4_droptrack_stuck.png', INK)]
fw, fg = 2.1, 0.2
for i, (n, h, b, img, hc) in enumerate(frames):
    x = 9.5 - fw - i * (fw + fg)
    badge(s, x + fw - 0.34, 1.45, n, d=0.32, fill=ACC if i == 2 else GRAY, size=12)
    text(s, x, 1.45, fw - 0.42, 0.32, h, size=12, color=hc, bold=True, anchor='ctr')
    pic(s, os.path.join(REAL, img), x, 1.9, w=fw, alt=h)
    text(s, x, 3.75, fw, 0.75, b, size=12, color=MUTED)
box(s, 0.5, 4.55, 9.0, 0.5, fill=PEACH)
text(s, 0.7, 4.55, 8.6, 0.5, 'חיפוש מקומי לא מתאושש מקפיצה. חיפוש בכל הפריים כן.', size=14, color=ACC, bold=True, anchor='ctr')

# 11. challenge -> component
s = new_slide('איזו בעיה SiamDT פותר', 'כל אתגר, והרכיב שמטפל בו',
    'כאן מתחבר הכל. מימין האתגרים מתחילת המצגת, באמצע הרכיב שמטפל בכל אחד, ומשמאל כמה הוא שווה בניסוי ההסרה של המאמר. '
    'בניסוי ההסרה הכותבים מורידים כל רכיב בנפרד ובודקים כמה הציון יורד. '
    'הכי חשוב בהפרש גדול: החיפוש בכל הפריים, 12.5 נקודות. שני האחרים מוסיפים כל אחד בערך נקודה וחצי. '
    'החישוב מטבלה VI: 12.5 = SiamDT מול SiamNGS. 0.9 ו-1.3 = SiamDS מול SiamMS ומול SiamFS. 1.6 = SiamBDS מול SiamMS.')
for xr, w, h in [(9.5, 3.3, 'האתגר'), (5.95, 2.9, 'הרכיב'), (2.55, 2.05, 'תוספת לציון')]:
    text(s, xr - w, 1.4, w, 0.25, h, size=11, color=MUTED, bold=True)
rows = [('תנועה מהירה, יציאה מהפריים', 'חיפוש בכל הפריים', 'שלב 2', '+12.5', ACC),
        ('רחפן זעיר, בלי פרטים', 'בדיקה כפולה לכל מועמד', 'שלב 3', '+0.9 / +1.3', INK),
        ('רקע עמוס, חציה תרמית', 'סינון הסחות רקע', 'שלב 4', '+1.6', INK)]
for i, (ch, comp, st_, gain, gc) in enumerate(rows):
    y = 1.75 + i * 1.05
    box(s, 0.5, y, 9.0, 0.9, fill=PEACH if i == 0 else BEIGE)
    text(s, 6.3, y, 3.0, 0.9, ch, size=16, color=INK, bold=True, anchor='ctr')
    arrow_left(s, 5.75, y + 0.34, w=0.3, h=0.22)
    text(s, 2.8, y + 0.14, 2.8, 0.35, comp, size=16, color=INK, bold=True)
    text(s, 2.8, y + 0.52, 2.8, 0.3, st_, size=11, color=MUTED)
    text(s, 0.7, y, 1.9, 0.9, gain, size=24 if i == 0 else 20, color=gc, bold=True, align='ctr', anchor='ctr', rtl=False)
text(s, 0.5, 4.95, 9.0, 0.22, 'מקור: ניסוי ההסרה במאמר, Table VI. ציון SA על 120 סרטוני הבדיקה.', size=10, color=MUTED)

# 12. results
s = new_slide('למה השיטה טובה', 'מקום ראשון על 120 סרטוני הבדיקה',
    'זה ציון SA על כל 120 סרטוני הבדיקה. SA מודד כמה המלבן חופף לרחפן, וכשהרחפן לא נראה, נותן נקודה רק אם העוקב דיווח שאין מטרה. '
    'SiamDT ראשון מתוך 26 עוקבים במאמר, עם 68.2. במקום השני GlobalTrack, שגם הוא מחפש בכל הפריים. '
    'הפער ביניהם קטן, 1.7 נקודות, והמאמר עצמו קורא לזה שיפור קל. הפער הגדול, כ-8 נקודות, הוא מול העוקבים שמחפשים בחלון קטן. '
    'את המספרים חישבנו בעצמנו מקבצי התוצאות של הכותבים, והם תואמים לטבלה IV במאמר.')
cd = CategoryChartData()
names = ['AiATrack', 'MixFormerV2', 'DropTrack', 'GlobalTrack', 'SiamDT']
vals = [59.5, 59.6, 60.1, 66.4, 68.2]
cd.categories = names; cd.add_series('SA', vals)
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.4), Inches(1.45), Inches(5.3), Inches(3.2), cd)
ch = gf.chart
ch.has_legend = False; ch.has_title = False
pl = ch.plots[0]; pl.gap_width = 45
pl.has_data_labels = True
dl = pl.data_labels; dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END
dl.font.size = Pt(12); dl.font.bold = True; dl.font.color.theme_color = INK
for i, v in enumerate(vals):
    pt = pl.series[0].points[i]
    pt.format.fill.solid(); pt.format.fill.fore_color.theme_color = ACC if i >= 3 else GRAY
va = ch.value_axis; va.minimum_scale = 0; va.maximum_scale = 80
va.visible = False; va.has_major_gridlines = False
ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.color.theme_color = INK
ca.format.line.fill.background()
for x, c, l in [(3.9, ACC, 'מחפש בכל הפריים'), (2.0, GRAY, 'מחפש בחלון קטן')]:
    box(s, x + 1.45, 4.8, 0.16, 0.16, fill=c, shape=MSO_SHAPE.OVAL)
    text(s, x, 4.74, 1.38, 0.28, l, size=11, color=MUTED)
box(s, 6.1, 1.45, 3.4, 3.2, fill=PEACH)
text(s, 6.35, 1.65, 2.9, 1.0, '68.2', size=54, color=ACC, bold=True, align='r', rtl=False)
text(s, 6.35, 2.7, 2.9, 0.4, 'מקום ראשון מתוך 26 עוקבים', size=16, color=INK, bold=True)
text(s, 6.35, 3.2, 2.9, 1.2, 'שני המובילים מחפשים בכל הפריים. הרעיון המרכזי הוא שעושה את ההבדל.', size=13, color=MUTED)

# 13. our reproduction
s = new_slide('הרצנו את הקוד בעצמנו', 'התוצאה שלנו כמעט זהה לתוצאה הרשמית',
    'הרצנו את הקוד של SiamDT עם המשקולות של הכותבים במחשב המעבדה, על 15 סרטוני בדיקה שבחרנו בפיזור אחיד מתוך 120. '
    'יצא 62.88. התוצאות שהכותבים פרסמו לאותם 15 סרטונים נותנות 63.29. הפרש של 0.42 נקודות. '
    'לא משווים ל-68.19 של המאמר, כי הוא ממוצע על כל 120 הסרטונים. '
    'אם ישאלו מה היה קשה: הקוד דורש סביבה ישנה (Python 3.8, torch 1.8), ה-mmcv המוכן לא תומך בכרטיס RTX A4000, '
    'אז כתבנו תחליף ל-nms ול-RoIAlign עם torchvision ובדקנו שההפרש זניח (4e-6). Google Drive חסם את ההורדה, והורדנו מעותק. '
    'הריצה לקחה 39 דקות, כ-0.13 שניות לפריים.')
stats = [('62.88', 'ההרצה שלנו', ACC, PEACH), ('63.29', 'התוצאות של הכותבים', INK, BEIGE), ('-0.42', 'הפרש', MUTED, BEIGE)]
for i, (v, l, c, f) in enumerate(stats):
    x = 9.5 - 2.8 - i * 3.1
    box(s, x, 1.6, 2.8, 2.3, fill=f)
    text(s, x, 1.85, 2.8, 1.1, v, size=48, color=c, bold=True, align='ctr', anchor='ctr', rtl=False)
    text(s, x + 0.2, 3.1, 2.4, 0.4, l, size=16, color=INK, bold=True, align='ctr')
text(s, 0.5, 4.2, 9.0, 0.35, 'על אותם 15 סרטוני בדיקה, עם הקוד והמשקולות שהכותבים פרסמו.', size=15, color=INK)
text(s, 0.5, 4.65, 9.0, 0.3, 'המספר במאמר, 68.19, מחושב על כל 120 הסרטונים, ולכן לא משווים אליו.', size=11, color=MUTED)

# 14. summary
s = new_slide('סיכום', 'מה לקחת מהמאמר',
    'חוזקות: הרעיון המרכזי פשוט ועובד, לחפש בכל הפריים, וזה מה שמחזיר רחפן שאבד. מקום ראשון בדאטהסט. והקוד רץ והתוצאה משתחזרת. '
    'מגבלות: היתרון על GlobalTrack הוא רק 1.7 נקודות. הוא איטי, אצלנו כ-8 פריימים בשנייה, והווידאו מצולם ב-25. '
    'והוא אף פעם לא מדווח שאין מטרה: בדקנו, בכל 16,227 הפריימים שהרצנו הוא החזיר מלבן, ולכן מפסיד נקודות SA כשהרחפן לא נראה. '
    'תודה, אשמח לשאלות.')
cols = [('חוזקות', PEACH, ACC, ['חיפוש בכל הפריים מחזיר רחפן שאבד',
                                'מקום ראשון מתוך 26 עוקבים',
                                'הקוד רץ, והתוצאה משתחזרת']),
        ('מגבלות', BEIGE, MUTED, ['יתרון קטן על GlobalTrack: 1.7 נקודות',
                                 'איטי: כ-8 פריימים בשנייה',
                                 'אף פעם לא אומר "אין מטרה"'])]
for i, (h, fill, hc, items) in enumerate(cols):
    x = 9.5 - 4.35 - i * 4.65
    box(s, x, 1.5, 4.35, 3.3, fill=fill)
    text(s, x + 0.3, 1.72, 3.75, 0.45, h, size=22, color=hc, bold=True)
    for j, it in enumerate(items):
        y = 2.5 + j * 0.72
        box(s, x + 4.35 - 0.44, y + 0.1, 0.14, 0.14, fill=hc, shape=MSO_SHAPE.OVAL)
        text(s, x + 0.3, y, 3.5, 0.6, it, size=15, color=INK)

prs.save(OUT)
print('saved', len(prs.slides), 'slides')
