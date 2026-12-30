# Improved SiamDT deck (Dec 2026): starts from the 29.11 deck, keeps all its slides
# (incl. the hook video and manual edits) and adds: agenda, task definition (SOT vs MOT),
# dataset, concepts, architecture figure, method internals, training, metrics, HOTA,
# per-attribute / per-size results, limitations, improvements, conclusions.
# Usage: python improve_presentation.py <in.pptx> <out.pptx> <media dir with fig3.png>
# All numbers come from the paper (Tables I-VIII, Figs 2-5) or from our own runs (notes.txt).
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

SRC, OUT, MEDIA = sys.argv[1], sys.argv[2], sys.argv[3]
prs = Presentation(SRC)
CONTENT = prs.slide_layouts[2]
SLDNUM = copy.deepcopy([s for s in prs.slides[2].shapes if s.name.startswith('Slide Number')][0]._element)
OLD = list(prs.slides._sldIdLst)          # the 11 slides of the 29.11 deck
NOTES_BODY = copy.deepcopy(prs.slides[2].notes_slide.notes_placeholder._element)

ACC, GRAY, PEACH, BEIGE, DARK = T.ACCENT_1, T.ACCENT_2, T.ACCENT_3, T.ACCENT_4, T.ACCENT_5
INK, MUTED, CREAM = T.TEXT_1, T.TEXT_2, T.BACKGROUND_1

# ---------- helpers (same as build_presentation.py) ----------
_TOK = r"[A-Za-z0-9+φΨ](?:[A-Za-z0-9.\-_×/%:,+<>φΨ]*[A-Za-z0-9%])?"
LATIN = re.compile(_TOK + r"(?:,? +" + _TOK + r")*")
HEB = re.compile('[֐-׿]')

def _runs(text):
    out, pos = [], 0
    for m in LATIN.finditer(text):
        if m.start() > pos: out.append((text[pos:m.start()], 'he-IL'))
        out.append((m.group(), 'en-US'))
        pos = m.end()
    if pos < len(text): out.append((text[pos:], 'he-IL'))
    return out

def _fill_para(p, text, size, color, bold, align, rtl, head=False):
    if rtl and not HEB.search(text): rtl = False    # pure Latin / formula line: one LTR run
    pPr = p._p.get_or_add_pPr()
    pPr.set('algn', align)
    pPr.set('rtl', '1' if rtl else '0')
    for chunk, lang in (_runs(text) if rtl else [(text, 'en-US')]):
        r = p.add_run(); r.text = chunk
        f = r.font; f.size = Pt(size); f.bold = bold; f.color.theme_color = color
        rPr = r._r.get_or_add_rPr(); rPr.set('lang', lang)
        if head:
            f.name = '+mj-lt'
            etree.SubElement(rPr, qn('a:cs')).set('typeface', '+mj-cs')

def text(slide, x, y, w, h, paras, size=14, color=MUTED, bold=False, align='r',
         anchor='t', rtl=True, space=0, head=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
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

def arrow(slide, x, y, w=0.26, h=0.24, kind=MSO_SHAPE.LEFT_ARROW, fill=GRAY):
    box(slide, x, y, w, h, fill=fill, shape=kind)

def pic(slide, path, x, y, w=None, h=None, alt=''):
    p = slide.shapes.add_picture(path, Inches(x), Inches(y),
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
    ns = s.notes_slide
    if ns.notes_text_frame is None:   # this deck's notes master has no body placeholder: copy one
        ns.shapes._spTree.append(copy.deepcopy(NOTES_BODY))
    ns.notes_text_frame.text = notes
    return s

def source(slide, t, y=5.08):
    text(slide, 0.9, y, 8.6, 0.22, t, size=9, color=MUTED)

def card(slide, x, y, w, h, title, body, fill=BEIGE, tcolor=INK, tsize=14, bsize=11, en=None):
    box(slide, x, y, w, h, fill=fill)
    yy = y + 0.12
    if en:
        text(slide, x + 0.15, yy, w - 0.3, 0.26, en, size=12, color=ACC, bold=True, align='r', rtl=False)
        yy += 0.27
    if title:
        text(slide, x + 0.15, yy, w - 0.3, 0.3, title, size=tsize, color=tcolor, bold=True)
        yy += 0.33
    text(slide, x + 0.15, yy, w - 0.3, h - (yy - y) - 0.08, body, size=bsize, color=MUTED, space=3)

def bar_chart(slide, x, y, w, h, cats, series, colors, fmt='0.00', maxv=None, label_size=9, cat_size=10):
    cd = CategoryChartData(); cd.categories = cats
    for name, vals in series: cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart; ch.has_legend = False; ch.has_title = False
    pl = ch.plots[0]; pl.gap_width = 60; pl.overlap = -5
    pl.has_data_labels = True
    dl = pl.data_labels; dl.number_format = fmt; dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size = Pt(label_size); dl.font.color.theme_color = INK
    for sr, c in zip(pl.series, colors):
        sr.format.fill.solid(); sr.format.fill.fore_color.theme_color = c
    va = ch.value_axis; va.minimum_scale = 0
    if maxv: va.maximum_scale = maxv
    va.visible = False; va.has_major_gridlines = False
    ca = ch.category_axis; ca.tick_labels.font.size = Pt(cat_size); ca.tick_labels.font.color.theme_color = INK
    ca.format.line.color.theme_color = GRAY
    return ch

def legend(slide, items, x_right, y, size=10):
    """items right-to-left: (label, color)"""
    x = x_right
    for lab, c in items:
        w = 0.12 + 0.09 * len(lab)
        box(slide, x - 0.14, y + 0.05, 0.13, 0.13, fill=c, shape=MSO_SHAPE.OVAL)
        text(slide, x - 0.2 - w, y, w, 0.24, lab, size=size, color=MUTED, align='r')
        x -= w + 0.4

NEW = {}

# =====================================================================
# agenda
s = new_slide('מה נראה היום', 'מהבעיה, דרך השיטה, אל התוצאות',
    'זה המבנה של המצגת. קודם נבין בדיוק מה המשימה ולמה היא קשה, ונכיר את הדאטהסט. '
    'אחר כך נבין איך SiamDT עובד, שלב אחרי שלב, עם כל המושגים, ואיך אימנו אותו. '
    'אחר כך נגדיר איך מודדים: SA, Precision, Success, וגם HOTA שמוכר לנו מ-MOT. '
    'ואז התוצאות, ניסוי ההסרה וההרצה שלנו, ובסוף חסרונות, מה אפשר לשפר ומסקנות. '
    'שאלה אחת מובילה את כל המצגת: איך SiamDT מוצא מחדש רחפן שאבד?')
steps = [('1', 'הבעיה', 'משימה ואתגרים'), ('2', 'הדאטהסט', 'Anti-UAV410'),
         ('3', 'השיטה', 'שלב אחר שלב'), ('4', 'מדדים', 'SA, AUC, HOTA'),
         ('5', 'תוצאות', 'מאמר + הרצה שלנו'), ('6', 'ביקורת', 'חסרונות ושיפורים'),
         ('7', 'מסקנות', 'מה לקחת הביתה')]
sw = 9.0 / 7
box(s, 0.75, 2.28, 8.5, 0.06, fill=BEIGE, shape=MSO_SHAPE.RECTANGLE)
for i, (n, h, b) in enumerate(steps):
    cx = 9.5 - sw * i - sw / 2
    hl = i in (2, 4)
    badge(s, cx - 0.32, 1.99, n, d=0.64, fill=ACC if hl else GRAY, size=20)
    text(s, cx - sw / 2 + 0.05, 2.8, sw - 0.1, 0.35, h, size=16, color=ACC if hl else INK, bold=True, align='ctr')
    text(s, cx - sw / 2 + 0.05, 3.18, sw - 0.1, 0.5, b, size=11, color=MUTED, align='ctr')
box(s, 0.5, 4.15, 9.0, 0.7, fill=PEACH)
text(s, 0.7, 4.15, 8.6, 0.7, 'השאלה שמובילה את כל המצגת: איך SiamDT מוצא מחדש רחפן שכל השאר איבדו?',
     size=16, color=ACC, bold=True, anchor='ctr', align='ctr')
NEW['agenda'] = s

# =====================================================================
# task definition
s = new_slide('הבעיה', 'מה בדיוק המשימה?',
    'לפני שמדברים על שיטה, צריך להגדיר את המשימה. זו משימת Single Object Tracking: מעקב אחרי אובייקט אחד. '
    'הקלט: הפריים הראשון ומלבן סביב הרחפן. זה כל המידע שהעוקב מקבל. '
    'הפלט: בכל פריים מלבן, x y רוחב גובה, או הצהרה "אין מטרה" כשהרחפן לא נראה, למשל יצא מהפריים. '
    'שימו לב להבדל מהנושא של הסמינר, Multi-Object Tracking: שם יש הרבה מטרות שהמערכת צריכה לגלות לבד, ולשמור לכל אחת זהות. '
    'לכן שם מודדים ב-HOTA, MOTA ו-IDF1, וכאן ב-SA, Precision ו-Success. נחזור לזה בשקף המדדים. '
    'ועוד הבחנה מהמאמר: Anti-UAV זה לא צילום מרחפן. המצלמה על הקרקע, והרחפן הוא המטרה.')
# right: pipeline
px, pw = 5.4, 4.1
flow = [('קלט', 'הפריים הראשון + מלבן סביב הרחפן. זה כל המידע שהעוקב מקבל.', BEIGE),
        ('העוקב, בכל פריים', 'איפה הרחפן עכשיו? והאם הוא בכלל נראה?', PEACH),
        ('פלט', 'מלבן [x, y, w, h], או "אין מטרה" כשהרחפן לא נראה', BEIGE)]
for i, (h, b, f) in enumerate(flow):
    y = 1.45 + i * 1.2
    box(s, px, y, pw, 0.92, fill=f)
    text(s, px + 0.2, y + 0.1, pw - 0.4, 0.3, h, size=15, color=ACC if i == 1 else INK, bold=True)
    text(s, px + 0.2, y + 0.42, pw - 0.4, 0.45, b, size=12, color=MUTED)
    if i < 2: arrow(s, px + pw / 2 - 0.12, y + 0.95, w=0.24, h=0.22, kind=MSO_SHAPE.DOWN_ARROW)
# left: SOT vs MOT
cards = [('המאמר הזה', 'Single Object Tracking (SOT)',
          ['מטרה אחת, שסומנה בפריים הראשון', 'אין צורך לשייך זהויות', 'מדדים: SA, Precision, AUC'], PEACH, ACC),
         ('נושא הסמינר', 'Multi-Object Tracking (MOT)',
          ['הרבה מטרות, המערכת מגלה אותן לבד', 'צריך גם לזהות וגם לשמור זהות (ID)', 'מדדים: HOTA, MOTA, IDF1'], BEIGE, INK)]
for i, (tag, en, items, f, c) in enumerate(cards):
    y = 1.45 + i * 1.82
    box(s, 0.5, y, 4.6, 1.65, fill=f)
    text(s, 0.65, y + 0.1, 4.3, 0.25, tag, size=11, color=c, bold=True)
    text(s, 0.65, y + 0.36, 4.3, 0.3, en, size=14, color=INK, bold=True, align='r', rtl=False)
    text(s, 0.65, y + 0.72, 4.3, 0.9, ['• ' + t for t in items], size=12, color=MUTED, space=2)
source(s, 'ב-Anti-UAV המצלמה על הקרקע והרחפן הוא המטרה. זה שונה מ-aerial tracking, שבו המצלמה יושבת על הרחפן. מקור: המאמר, פרק II-A.', y=5.12)
NEW['task'] = s

# =====================================================================
# dataset
s = new_slide('הדאטהסט Anti-UAV410', 'הדאטהסט: 410 סרטונים תרמיים של רחפנים',
    'התרומה הראשונה של המאמר היא הדאטהסט. 410 סרטונים באינפרא-אדום, יותר מ-438 אלף מלבנים שסומנו ביד, פריים אחרי פריים. '
    'רזולוציה 640 על 512, 25 פריימים בשנייה, ובממוצע 1,069 פריימים לסרטון, כלומר סרטונים ארוכים שבהם העוקב חייב לדעת למצוא מחדש. '
    'החלוקה: 200 לאימון, 90 לולידציה, 120 לבדיקה. סרטוני הבדיקה מהקלטות נפרדות לגמרי. כל הציונים במצגת הם על 120 סרטוני הבדיקה. '
    'מה מייחד אותו: רחפנים קטנים. 17 אלף פריימים עם רחפן זעיר, פחות מ-10 פיקסלים באלכסון. בדאטהסטים תרמיים אחרים, כמו LSOTB-TIR, אין אף פריים כזה. '
    'והרקעים מגוונים: בניינים, עיר, הרים, עננים, יערות ומים, ביום ובלילה. '
    'בדקתי בעצמי בתיוגים: בכ-2% מהפריימים של סט הבדיקה אין רחפן בכלל, והתיוג שם ריק.')
stats = [('410', 'סרטונים'), ('438K', 'מלבנים מסומנים ביד'), ('640×512', '25 פריימים בשנייה, MWIR'), ('1,069', 'פריימים בממוצע לסרטון')]
tw, tg = 2.1, 0.2
for i, (v, l) in enumerate(stats):
    x = 9.5 - tw - i * (tw + tg)
    box(s, x, 1.42, tw, 1.0, fill=PEACH if i == 0 else BEIGE)
    text(s, x, 1.47, tw, 0.55, v, size=26, color=ACC, bold=True, align='ctr', rtl=False)
    text(s, x + 0.1, 2.02, tw - 0.2, 0.3, l, size=11, color=INK, align='ctr')
# split bar (right half)
text(s, 5.1, 2.62, 4.4, 0.28, 'חלוקה לפי מאפיינים, באופן מאוזן', size=13, color=INK, bold=True)
tot, bx, bw = 410, 5.1, 4.4
x = bx + bw
for n, lab, f in [(200, 'train 200', GRAY), (90, 'val 90', BEIGE), (120, 'test 120', ACC)]:
    w = bw * n / tot; x -= w
    b = box(s, x, 2.98, w - 0.04, 0.42, fill=f, shape=MSO_SHAPE.RECTANGLE)
    text(s, x, 2.98, w - 0.04, 0.42, lab, size=12, color=CREAM if f != BEIGE else INK, bold=True, align='ctr', anchor='ctr', rtl=False)
text(s, 5.1, 3.5, 4.4, 0.85, ['train ו-val: קטעים שלא חופפים מאותן הקלטות.',
                               'test: הקלטות נפרדות לגמרי. כל הציונים במצגת הם עליו.',
                               'כל סרטון מתויג ב-6 אתגרים (TC, FM, OV, OC, SV, DBC).'], size=11, color=MUTED, space=2)
# tiny-target comparison (left half)
text(s, 0.5, 2.62, 4.3, 0.28, 'פריימים עם רחפן זעיר (אלכסון קטן מ-10 פיקסלים)', size=13, color=INK, bold=True)
rows = [('Anti-UAV410', 17071, ACC), ('Anti-UAV', 858, GRAY), ('VOT-RGBT2019', 283, GRAY), ('LSOTB-TIR', 0, GRAY)]
for i, (nm, v, c) in enumerate(rows):
    y = 3.0 + i * 0.36
    text(s, 3.45, y, 1.35, 0.3, nm, size=11, color=INK, bold=(i == 0), align='l', rtl=False, anchor='ctr')
    w = max(0.03, 1.9 * v / 17071)
    box(s, 3.4 - w, y + 0.05, w, 0.2, fill=c, shape=MSO_SHAPE.RECTANGLE)
    text(s, 0.5, y, 3.4 - w - 0.08 - 0.5, 0.3, f'{v:,}', size=11, color=c if i == 0 else MUTED, bold=(i == 0),
         align='r', rtl=False, anchor='ctr')
source(s, 'רקעים: בניינים 30% · עירוני 30% · הרים 20% · עננים 10% · יערות 5% · מים 3%. יום ולילה, סתיו וחורף. מקור: פרק III, טבלה II, איור 2.', y=4.62)
NEW['dataset'] = s

# =====================================================================
# concepts
s = new_slide('השיטה: מושגי יסוד', 'שישה מושגים שצריך להכיר כדי להבין את SiamDT',
    'לפני שנכנסים לשיטה, שישה מושגים. '
    'רשת סיאמית: שני ענפים עם אותם משקלות. אחד מעבד את התבנית, הרחפן מהפריים הראשון, והשני את הפריים הנוכחי. כיוון שהמשקלות זהים, המאפיינים ניתנים להשוואה. '
    'Backbone: הרשת שהופכת תמונה למפת מאפיינים. כאן Swin Transformer, טרנספורמר שמחשב attention בתוך חלונות קטנים שמוזזים משכבה לשכבה. '
    'RPN: רשת שמציעה מלבנים מועמדים, "אולי יש כאן משהו". זה בא מ-Faster R-CNN, עולם הגילוי. '
    'RoI Align: חותך לכל מועמד מפת מאפיינים בגודל קבוע, כך שאפשר להשוות כל מועמד לתבנית. '
    'ראש R-CNN: השלב השני. נותן לכל מועמד ציון ומדייק את המלבן. גלאים דו-שלביים, הצעה ואז בדיקה, מדויקים יותר. '
    'והסחה, distractor: משהו ברקע שנראה כמו המטרה. בתרמי זה כתם חם, ציפור, פינה של בניין. זו הסיבה העיקרית שעוקב קופץ למטרה לא נכונה.')
concepts = [('Siamese Network', 'שני ענפים עם אותם משקלות: אחד מעבד את התבנית (הרחפן מהפריים הראשון), השני את הפריים הנוכחי. אז אפשר להשוות ביניהם.'),
            ('Backbone: Swin Transformer', 'הרשת שהופכת תמונה למפת מאפיינים. טרנספורמר עם attention בתוך חלונות מוזזים. כאן Swin-Tiny.'),
            ('RPN: Region Proposal Network', 'מציעה מלבנים מועמדים: "אולי יש כאן עצם". ב-SiamDT כ-1,000 מועמדים מכל התמונה.'),
            ('RoI Align', 'חותך לכל מועמד מפת מאפיינים בגודל קבוע (k×k), כדי שאפשר יהיה להשוות כל מועמד לתבנית.'),
            ('R-CNN Head (Two-Stage)', 'שלב שני: מקבל כל מועמד, נותן לו ציון ומדייק את המלבן. הצעה ואז בדיקה, מדויק יותר משלב אחד.'),
            ('Distractor', 'הסחה: עצם ברקע שנראה כמו המטרה (כתם חם, ציפור, פינת בניין). הסיבה העיקרית לקפיצה למטרה הלא נכונה.')]
cw, ch_, gx, gy = 2.85, 1.68, 0.225, 0.2
for i, (en, b) in enumerate(concepts):
    r, c = divmod(i, 3)
    x = 9.5 - cw - c * (cw + gx); y = 1.42 + r * (ch_ + gy)
    card(s, x, y, cw, ch_, None, b, fill=PEACH if i == 5 else BEIGE, en=en, bsize=12)
NEW['concepts'] = s

# =====================================================================
# architecture figure
s = new_slide('איך SiamDT עובד', 'הארכיטקטורה המלאה, כפי שהיא במאמר',
    'זה איור 3 מהמאמר, הארכיטקטורה המלאה. משמאל שני פריימים: למעלה פריים T עם הרחפן המסומן, התבנית; למטה הפריים הבא, החיפוש. '
    'שניהם עוברים באותו Swin Transformer, shared weights, זה החלק הסיאמי. '
    'בכל ענף DS-RPN מציע כ-1,000 מועמדים מכל התמונה. בענף התבנית, מועמדים שלא חופפים לרחפן הם ההסחות, הקוביות הסגולות. '
    'מימין שלוש שורות, שלושה ענפי החלטה: '
    'השורה העליונה בודקת כמה כל מועמד דומה להסחות, וזה מוריד ציון, סימן מינוס. '
    'השורה האמצעית בודקת התאמה לתבנית, ומעלה ציון. '
    'השורה התחתונה שואלת "האם זה רחפן בכלל", בלי קשר לתבנית, ובודקת חפיפה, IoU, עם המועמדים של השורה האמצעית. '
    'שלושת הציונים מצורפים לינארית, והמועמד עם הציון הגבוה ביותר הוא התחזית. עכשיו נפרק את זה.')
fp = os.path.join(MEDIA, 'fig3.png')
pic(s, fp, 0.5, 1.33, w=9.0, alt='איור 3 מהמאמר: הארכיטקטורה של SiamDT')
leg = [('−', 'שורה עליונה: דמיון להסחות, מוריד ציון'), ('+', 'אמצע: התאמה לתבנית, "זה הרחפן שלי?"'),
       ('+', 'תחתונה: "זה רחפן בכלל?"')]
lw = 3.0
for i, (sg, l) in enumerate(leg):
    x = 9.5 - lw * (i + 1)
    badge(s, x + lw - 0.32, 4.78, sg, d=0.28, fill=GRAY if sg == '−' else ACC, size=13)
    text(s, x, 4.78, lw - 0.4, 0.28, l, size=11, color=INK, anchor='ctr')
source(s, 'איור 3 מהמאמר. החיצים המקווקווים = משקלות משותפים (shared weights).', y=5.12)
NEW['arch'] = s

# =====================================================================
# internals
s = new_slide('איך SiamDT עובד: לעומק', 'שתי שאלות נפרדות, ושלושה ציונים להחלטה',
    'עכשיו לעומק. שלב 2, DS-RPN: ל-RPN נכנסות שתי מפות. מפת התאמה, phi-corr, היא קורלציה בין התבנית לבין כל מקום בתמונה, "איפה זה דומה לרחפן שלי". '
    'ומפת חזית, phi של x, היא המאפיינים של התמונה עצמה, "איפה יש עצם בכלל". משרשרים את שתיהן ומוציאים 1,000 מועמדים מכל התמונה. בגלל זה נקרא dual-semantic. '
    'שלב 3, VR-CNN: אותו ראש R-CNN, עם אותם משקלות, רץ פעמיים על כל מועמד. פעם על המאפיינים המשולבים עם התבנית, וזה ציון ההתאמה. '
    'ופעם על המאפיינים של המועמד לבד, וזה ציון החזית. המאמר אומר במפורש למה נפרד: כדי שטעות בסמנטיקה אחת לא תגרום לכישלון מלא של המעקב. '
    'שלב 4, ההחלטה: הציון הסופי הוא צירוף לינארי. פלוס ציון ההתאמה, פלוס החפיפה עם מועמדי החזית, מינוס הדמיון להסחות. '
    'ההסחות נאספות בפריים הראשון, עד 50, ונשמרות בזיכרון. '
    'ומתי מעדכנים את התבנית ואת ההסחות? רק כשהרשת בטוחה מאוד: כששני המלבנים המובילים חופפים ביותר מ-0.8, וסכום הציונים שלהם מעל 1.9. כך לא "מזהמים" את התבנית בטעות.')
cols = [('2', 'DS-RPN: מועמדים מכל הפריים',
         ['שתי מפות נכנסות ל-RPN:',
          'מפת התאמה: קורלציה בין התבנית לכל מקום בתמונה',
          'מפת חזית: המאפיינים של התמונה עצמה, "יש פה עצם בכלל?"',
          'יוצאים כ-1,000 מועמדים מכל הפריים'],
         'RPNHead(concat(φcorr, φ(x)))'),
        ('3', 'VR-CNN: שני ציונים נפרדים',
         ['אותו ראש R-CNN, עם משקלות משותפים, רץ פעמיים על כל מועמד:',
          'עם התבנית: ציון התאמה, "זה הרחפן שלי?"',
          'בלי התבנית: ציון חזית, "זה רחפן בכלל?"',
          'נפרדים בכוונה: טעות באחד לא מפילה את המעקב'],
         'L = L(Ψcorr) + L(Ψ(x))'),
        ('4', 'החלטה ועדכון',
         ['ציון סופי = צירוף לינארי של:',
          '+ ציון ההתאמה של N המועמדים המובילים',
          '+ חפיפת IoU עם M מועמדי ה"חזית" המובילים',
          '− דמיון להסחות (עד 50, מהפריים הראשון)'],
         'update if IoU(b1,b2) > 0.8 and S1+S2 > 1.9')]
cw = 2.85
for i, (n, h, items, f) in enumerate(cols):
    x = 9.5 - cw - i * (cw + 0.225)
    box(s, x, 1.42, cw, 3.25, fill=PEACH if i == 0 else BEIGE)
    badge(s, x + cw - 0.5, 1.55, n, d=0.36, size=14)
    text(s, x + 0.15, 1.57, cw - 0.7, 0.36, h, size=12, color=INK, bold=True, anchor='ctr')
    text(s, x + 0.15, 2.05, cw - 0.3, 1.95, items, size=12, color=MUTED, space=4)
    box(s, x + 0.12, 4.08, cw - 0.24, 0.48, fill=CREAM)
    text(s, x + 0.18, 4.08, cw - 0.36, 0.48, f, size=9, color=ACC, bold=True, align='ctr', anchor='ctr', rtl=False)
text(s, 0.5, 4.78, 9.0, 0.28, 'עדכון התבנית וההסחות רק כשהרשת בטוחה מאוד, כדי לא "לזהם" את התבנית בטעות.', size=12, color=ACC, bold=True)
source(s, 'מקור: המאמר, פרקים IV-B עד IV-D, משוואות 1-7, Remark 1, ופרק V-A.', y=5.12)
NEW['inside'] = s

# =====================================================================
# training
s = new_slide('איך אימנו', 'על מה ואיך SiamDT אומן',
    'על מה אימנו? SiamDT אומן רק על 200 סרטוני האימון של Anti-UAV410. סט הולידציה, 90 סרטונים, לכיוונון, וסט הבדיקה, 120, רק להערכה. '
    'רשת הבסיס היא Swin-Tiny, שאותחלה ממשקלות שאומנו מראש על COCO, דאטהסט תמונות רגיל. '
    '12 epochs. הפסד הסיווג הוא Binary Cross-Entropy, והפסד המלבן הוא Smooth L1. '
    'ויש טריק: אימון דו-כיווני. מכניסים את התבנית ואז את החיפוש, ואחר כך הפוך, וסוכמים את שני ההפסדים. '
    'חשוב להשוואה הוגנת: הכותבים אימנו מחדש 16 עוקבים אחרים על אותו סט אימון, בהגדרות ברירת המחדל שלהם, זה טבלה IV. '
    'ויוצא מזה ממצא מעניין בפני עצמו: האימון על Anti-UAV410 שיפר את כולם. שישה עוקבים השתפרו ביותר מ-10% בבדיקה ובולידציה. SiamBAN, למשל, עלה מ-36.7 ל-47.3. '
    'כלומר הדאטהסט עצמו הוא תרומה. וזה גם מראה שהפער של SiamDT לא נובע רק מנתוני אימון טובים יותר.')
rows = [('דאטה', 'אימון: 200 סרטוני train של Anti-UAV410. כיוונון: 90 סרטוני val. הערכה בלבד: 120 סרטוני test.'),
        ('רשת בסיס', 'Swin-Tiny עם 96 ערוצים, עומק השלבים 2, 2, 6, 2 וחלון 7. אותחלה ממשקלות שאומנו על COCO.'),
        ('אימון', '12 epochs. הפסד סיווג Binary Cross-Entropy, והפסד מלבן Smooth L1.'),
        ('הפסד', 'סכום ההפסדים של DS-RPN ושל VR-CNN. אימון דו-כיווני: התבנית והחיפוש מוחלפים, ושני ההפסדים נסכמים.')]
for i, (h, b) in enumerate(rows):
    y = 1.42 + i * 0.84
    box(s, 4.3, y, 5.2, 0.74, fill=BEIGE)
    text(s, 8.0, y, 1.35, 0.74, h, size=14, color=ACC, bold=True, anchor='ctr')
    text(s, 4.45, y, 3.5, 0.74, b, size=11, color=INK, anchor='ctr')
box(s, 0.5, 1.42, 3.55, 3.26, fill=PEACH)
text(s, 0.7, 1.55, 3.15, 0.3, 'השוואה הוגנת (טבלה IV)', size=14, color=ACC, bold=True)
text(s, 0.7, 1.9, 3.15, 0.6, '16 עוקבים אחרים אומנו מחדש על אותו train, בהגדרות ברירת המחדל שלהם.', size=11, color=INK)
text(s, 0.7, 2.55, 3.15, 0.6, '36.7 → 47.3', size=26, color=ACC, bold=True, align='r', rtl=False)
text(s, 0.7, 3.15, 3.15, 0.3, 'SiamBAN אחרי אימון על Anti-UAV410', size=11, color=INK)
text(s, 0.7, 3.55, 3.15, 1.0, ['6 עוקבים השתפרו ביותר מ-10%.', 'גם הדאטהסט עצמו הוא תרומה.'], size=12, color=INK, bold=True, space=3)
source(s, 'מקור: המאמר, פרק V-A ו-V-B, טבלה IV.', y=5.12)
NEW['train'] = s

# =====================================================================
# metrics
s = new_slide('איך מודדים', 'שלושה מדדים: SA, Precision ו-Success',
    'איך מודדים? הכל מתחיל מ-IoU: שטח החיתוך בין המלבן של העוקב למלבן האמיתי, חלקי שטח האיחוד. 1 זה התאמה מושלמת, 0 זה בכלל לא חופף. '
    'המדד הראשי במאמר הוא SA, State Accuracy. בכל פריים: אם הרחפן נראה, מקבלים את ה-IoU. אם הרחפן לא נראה, מקבלים 1 רק אם העוקב אמר "אין מטרה", אחרת 0. '
    'עושים ממוצע על כל הפריימים בסרטון, ואז ממוצע על כל הסרטונים, וכופלים ב-100. כך בדיוק זה ממומש בקוד ההערכה של הכותבים, Evaluation_for_SA.py, שהרצנו. '
    'שני מדדים נוספים: Precision, אחוז הפריימים שבהם מרכז המלבן במרחק של עד 20 פיקסלים מהמרכז האמיתי. '
    'ו-Success: לכל סף IoU בין 0 ל-1 בודקים איזה אחוז מהפריימים מעל הסף, ומסכמים בשטח מתחת לעקומה, AUC. '
    'וכל ההערכה היא OPE, One-Pass Evaluation: מאתחלים פעם אחת בפריים הראשון ורצים עד הסוף, בלי אתחול מחדש. לכן עוקב שאיבד את הרחפן חייב להתאושש לבד.')
# IoU diagram (left)
box(s, 0.5, 1.42, 3.9, 3.26, fill=BEIGE)
text(s, 0.7, 1.52, 3.5, 0.3, 'IoU: Intersection over Union', size=13, color=INK, bold=True, align='r', rtl=False)
box(s, 0.95, 2.0, 1.6, 1.1, fill=None, line=INK, shape=MSO_SHAPE.RECTANGLE, line_w=2)
box(s, 1.75, 2.45, 1.6, 1.1, fill=None, line=ACC, shape=MSO_SHAPE.RECTANGLE, line_w=2)
box(s, 1.77, 2.47, 0.76, 0.61, fill=PEACH, shape=MSO_SHAPE.RECTANGLE)
text(s, 0.95, 3.62, 1.5, 0.22, 'האמת', size=10, color=INK, bold=True, align='l')
text(s, 2.4, 3.62, 1.0, 0.22, 'העוקב', size=10, color=ACC, bold=True, align='r')
text(s, 3.4, 2.1, 0.9, 0.25, 'IoU =', size=12, color=INK, bold=True, align='ctr')
text(s, 3.4, 2.4, 0.9, 0.25, 'חיתוך', size=12, color=ACC, bold=True, align='ctr')
box(s, 3.5, 2.7, 0.7, 0.025, fill=INK, shape=MSO_SHAPE.RECTANGLE)
text(s, 3.4, 2.76, 0.9, 0.25, 'איחוד', size=12, color=INK, bold=True, align='ctr')
text(s, 0.7, 3.95, 3.5, 0.65, 'OPE: אתחול אחד בפריים הראשון ורצים עד הסוף, בלי אתחול מחדש. מי שאיבד חייב להתאושש לבד.', size=10, color=MUTED)
# metric cards (right)
mets = [('SA: State Accuracy (המדד הראשי)',
         'רחפן נראה: IoU. רחפן לא נראה: 1 אם העוקב אמר "אין מטרה", אחרת 0. ממוצע על פריימים, ואז על סרטונים, ×100.', PEACH),
        ('Precision@20px', 'אחוז הפריימים שבהם מרכז המלבן במרחק של עד 20 פיקסלים מהמרכז האמיתי.', BEIGE),
        ('Success (AUC)', 'לכל סף IoU בין 0 ל-1: אחוז הפריימים מעל הסף. AUC = השטח מתחת לעקומה.', BEIGE)]
for i, (h, b, f) in enumerate(mets):
    y = 1.42 + i * 1.11
    box(s, 4.6, y, 4.9, 1.0, fill=f)
    text(s, 4.75, y + 0.08, 4.6, 0.3, h, size=13, color=ACC if i == 0 else INK, bold=True)
    text(s, 4.75, y + 0.4, 4.6, 0.58, b, size=11, color=MUTED)
source(s, 'מקור: המאמר, פרק V-A. ההגדרה של SA לקוחה מהמאמר Anti-UAV של Jiang et al, והמימוש מהקובץ Evaluation_for_SA.py שהרצנו.', y=5.12)
NEW['metrics'] = s

# =====================================================================
# HOTA
s = new_slide('איך מודדים: הקשר לסמינר', 'HOTA, MOTA, IDF1: המדדים של MOT, ולמה לא כאן',
    'בסמינר אנחנו עוסקים ב-MOT, ושם המדד המרכזי הוא HOTA, Higher Order Tracking Accuracy. '
    'HOTA לסף α הוא שורש של מכפלת שני רכיבים: DetA, דיוק הגילוי, כמה מהאובייקטים זוהו נכון, TP חלקי TP ועוד FN ועוד FP. '
    'ו-AssA, דיוק השיוך: לכל התאמה נכונה בודקים כמה מהמסלול שלה לאורך הזמן משויך לזהות הנכונה. '
    'השורש מאזן בין השניים: אי אפשר לקבל HOTA גבוה עם גילוי מצוין ושיוך גרוע, או להפך. '
    'מחשבים ל-19 ספי IoU, מ-0.05 עד 0.95, ועושים ממוצע. '
    'שני מדדים ותיקים יותר: MOTA סופר שגיאות: פספוסים, התראות שווא והחלפות זהות, יחסית למספר האובייקטים האמיתיים. IDF1 מודד כמה מהזמן כל אובייקט מקבל את הזהות הנכונה. '
    'למה לא במאמר? כי יש רחפן אחד, שהזהות שלו ידועה מהפריים הראשון. אין שיוך זהויות, ולכן AssA ו-IDF1 לא אומרים הרבה. '
    'SA הוא בעצם "דיוק גילוי" לעוקב של מטרה אחת, עם תוספת חשובה: הוא מתגמל עוקב שאומר "אין מטרה" כשהרחפן לא נראה. '
    'אם מרחיבים את SiamDT לכמה רחפנים, למשל בבנצ\'מרק Multi-UAV Tracking, שם נמדוד ב-HOTA.')
box(s, 4.6, 1.42, 4.9, 3.0, fill=PEACH)
text(s, 4.8, 1.52, 4.5, 0.3, 'HOTA: Higher Order Tracking Accuracy', size=13, color=ACC, bold=True, align='r', rtl=False)
text(s, 4.8, 1.88, 4.5, 0.45, 'HOTA_α = √( DetA_α · AssA_α )', size=20, color=INK, bold=True, align='ctr', rtl=False)
hrows = [('דיוק גילוי: כמה מהאובייקטים זוהו נכון', 'DetA = TP / (TP + FN + FP)'),
         ('דיוק שיוך: לכל התאמה נכונה, כמה מהמסלול שלה קיבל את הזהות הנכונה', 'AssA = mean over TP of  TPA / (TPA + FNA + FPA)'),
         ('ממוצע על 19 ספי IoU, מ-0.05 עד 0.95', 'HOTA = mean over α of HOTA_α')]
for i, (he, f) in enumerate(hrows):
    y = 2.42 + i * 0.66
    text(s, 4.8, y, 4.5, 0.3, he, size=11, color=INK)
    text(s, 4.8, y + 0.3, 4.5, 0.28, f, size=11, color=ACC, bold=True, align='r')
for i, (h, f, b) in enumerate([('MOTA', '1 − (FN + FP + IDSW) / GT', 'סופר שגיאות: פספוס, התראת שווא, החלפת זהות'),
                               ('IDF1', '2·IDTP / (2·IDTP + IDFP + IDFN)', 'כמה מהזמן כל אובייקט מקבל את הזהות הנכונה')]):
    y = 1.42 + i * 1.55
    box(s, 0.5, y, 3.9, 1.42, fill=BEIGE)
    text(s, 0.7, y + 0.1, 3.5, 0.3, h, size=15, color=INK, bold=True, align='r', rtl=False)
    text(s, 0.7, y + 0.48, 3.5, 0.35, f, size=13, color=ACC, bold=True, align='ctr', rtl=False)
    text(s, 0.7, y + 0.9, 3.5, 0.45, b, size=11, color=MUTED)
box(s, 0.5, 4.55, 9.0, 0.5, fill=DARK)
text(s, 0.7, 4.55, 8.6, 0.5, 'כאן יש רחפן אחד שהזהות שלו ידועה, ולכן אין מה לשייך. לכן SA. בהרחבה לכמה רחפנים (MOT) נמדוד ב-HOTA.',
     size=12, color=CREAM, bold=True, anchor='ctr', align='ctr')
NEW['hota'] = s

# =====================================================================
# per attribute / size
s = new_slide('תוצאות לפי אתגר ולפי גודל', 'ראשון בכל האתגרים, והפער גדל ככל שהרחפן קטן',
    'עכשיו לפי אתגר ולפי גודל. המדד כאן הוא Success AUC, מאיורים 4 ו-5 במאמר. '
    'מימין, ששת האתגרים: SiamDT, באדום, ראשון בכולם. השני הכי טוב הוא AiATrack, ובהסתרה KeepTrack. '
    'הפער הכי גדול בהסתרה, 0.42 מול 0.27, ובתנועה מהירה, 0.63 מול 0.50. בדיוק האתגרים שבהם עוקב מקומי מאבד את המטרה. '
    'משמאל, לפי גודל הרחפן: כשהרחפן רגיל הפער 0.04 בלבד. כשהוא זעיר, הפער 0.11. ככל שהרחפן קטן יותר, היתרון גדל. '
    'הערה ביקורתית: בגרפים האלה המאמר משווה רק לשישה עוקבים, ו-GlobalTrack, המתחרה הכי חזק בטבלה הראשית, לא נכלל בהם. '
    'לכן לא ידוע אם היתרון לפי אתגר נשמר גם מולו.')
attr = [('חציה תרמית', .626, .545), ('תנועה מהירה', .626, .498), ('יציאה מהפריים', .573, .448),
        ('שינוי גודל', .594, .504), ('רקע עמוס', .516, .430), ('הסתרה', .416, .266)]
size = [('רגיל', .717, .675), ('בינוני', .694, .627), ('קטן', .626, .527), ('זעיר', .544, .431)]
text(s, 4.9, 1.38, 4.6, 0.28, 'לפי אתגר (Success AUC)', size=13, color=INK, bold=True)
bar_chart(s, 4.8, 1.62, 4.75, 2.85, [a[0] for a in attr], [('SiamDT', [a[1] for a in attr]), ('השני הכי טוב', [a[2] for a in attr])],
          [ACC, GRAY], maxv=0.75, label_size=8, cat_size=9)
text(s, 0.5, 1.38, 4.1, 0.28, 'לפי גודל הרחפן (Success AUC)', size=13, color=INK, bold=True)
bar_chart(s, 0.45, 1.62, 3.0, 2.85, [a[0] for a in size], [('SiamDT', [a[1] for a in size]), ('השני הכי טוב', [a[2] for a in size])],
          [ACC, GRAY], maxv=0.8, label_size=8, cat_size=10)
box(s, 3.5, 1.75, 1.15, 2.5, fill=PEACH)
text(s, 3.55, 1.85, 1.05, 0.25, 'הפער', size=11, color=INK, bold=True, align='ctr')
for i, (lab, g) in enumerate([('רגיל', '+0.04'), ('בינוני', '+0.07'), ('קטן', '+0.10'), ('זעיר', '+0.11')]):
    text(s, 3.55, 2.15 + i * 0.5, 1.05, 0.25, g, size=15 if i == 3 else 13, color=ACC, bold=True, align='ctr', rtl=False)
    text(s, 3.55, 2.38 + i * 0.5, 1.05, 0.2, lab, size=9, color=MUTED, align='ctr')
legend(s, [('SiamDT', ACC), ('השני הכי טוב: AiATrack, ובהסתרה KeepTrack', GRAY)], 9.5, 4.55)
source(s, 'מקור: איורים 4 ו-5 במאמר. ביקורת: GlobalTrack, המתחרה החזק ביותר ב-SA, לא נכלל בגרפים האלה.', y=5.02)
NEW['attr'] = s

# =====================================================================
# limitations
s = new_slide('ביקורת', 'חסרונות ומגבלות',
    'עכשיו ביקורת. שש מגבלות. '
    'אחת: היתרון על GlobalTrack קטן, 1.7 נקודות, והמאמר עצמו קורא לזה slight gain. בדקנו סרטון-סרטון: SiamDT טוב יותר ב-66 סרטונים, גרוע יותר ב-20, ותיקו ב-34. '
    'שתיים: מהירות. אצלנו 0.13 שניות לפריים, בערך 8 פריימים בשנייה, כשהווידאו מצולם ב-25. זה לא זמן אמת, והמאמר בכלל לא מדווח מהירות. '
    'שלוש: הוא אף פעם לא אומר "אין מטרה". בכל 16,227 הפריימים שהרצנו הוא החזיר מלבן. בציון זה עולה מעט, כי רק בכ-2% מהפריימים אין רחפן, אבל במערכת אמיתית זו התראת שווא. '
    'ארבע: לא מכליל. על LaSOT, דאטהסט של מטרות כלליות, הוא מקבל AUC של 57.7 מול 71.3 של SwinTrack. המאמר מודה שהוא מותאם לרחפנים. '
    'חמש: אין מודל תנועה. כל פריים מוחלט כמעט בנפרד, בלי לנבא לאן הרחפן זז, אז הוא עלול לקפוץ להסחה דומה רחוקה. '
    'שש: הניתוח לפי אתגר לא כולל את GlobalTrack, והקוד דורש סביבה ישנה. נדרש תחליף ל-nms ול-RoIAlign כדי שירוץ על הכרטיס במעבדה.')
lims = [('יתרון קטן על GlobalTrack', '68.2 מול 66.4, פער של 1.7. המאמר עצמו קורא לזה slight gain. סרטון-סרטון: טוב יותר ב-66, גרוע ב-20, תיקו ב-34.'),
        ('איטי, לא זמן אמת', 'אצלנו 0.13 שניות לפריים, כ-8 פריימים בשנייה, מול וידאו של 25. המאמר לא מדווח מהירות.'),
        ('אף פעם לא אומר "אין מטרה"', 'החזיר מלבן בכל 16,227 הפריימים שהרצנו. עולה עד כ-2 נקודות SA, אבל במערכת אמיתית זו התראת שווא.'),
        ('לא מכליל למטרות כלליות', 'ב-LaSOT ציון AUC של 57.7, מול 71.3 של SwinTrack-B. ב-GOT-10k ציון AO של 64.2, מול 72.4. מותאם לרחפנים.'),
        ('אין מודל תנועה', 'כל פריים מוחלט כמעט בנפרד, בלי ניבוי מסלול. עלול לקפוץ להסחה דומה רחוקה.'),
        ('ניתוח חלקי, קוד ישן', 'גרפי האתגרים בלי GlobalTrack. Python 3.7, torch 1.8 ו-mmcv ישן. נדרש תחליף ל-nms ול-RoIAlign.')]
cw, ch_ = 2.85, 1.6
for i, (h, b) in enumerate(lims):
    r, c = divmod(i, 3)
    x = 9.5 - cw - c * (cw + 0.225); y = 1.42 + r * (ch_ + 0.18)
    box(s, x, y, cw, ch_, fill=BEIGE)
    badge(s, x + cw - 0.45, y + 0.13, str(i + 1), d=0.32, fill=GRAY, size=12)
    text(s, x + 0.15, y + 0.13, cw - 0.65, 0.32, h, size=13, color=INK, bold=True, anchor='ctr')
    text(s, x + 0.15, y + 0.55, cw - 0.3, 1.0, b, size=12, color=MUTED)
source(s, 'מקורות: טבלאות IV ו-V במאמר; ההרצה שלנו (15 סרטונים, 16,227 פריימים); תיוגי סט הבדיקה (2.0% פריימים בלי רחפן).', y=5.12)
NEW['limits'] = s

# =====================================================================
# improvements
s = new_slide('ביקורת', 'מה אפשר לשפר',
    'מה אפשר לשפר? לכל מגבלה הצעה. '
    'מהירות: חיפוש היברידי. כל עוד העוקב בטוח, מחפשים רק בחלון מקומי, שזה זול, ועוברים לחיפוש בכל הפריים רק כשהביטחון יורד. כך משלמים על החיפוש הגלובלי רק כשצריך. '
    '"אין מטרה": כבר יש ענף שאומר "זה רחפן בכלל?". אם הציון שלו נמוך מסף, מחזירים "אין מטרה". זה ישפר את SA ויוריד התראות שווא. '
    'מודל תנועה: מסנן קלמן או מודל תנועה דומה, יחד עם נתוני המצלמה, אזימוט והגבהה. זו בדיוק העבודה העתידית שהכותבים עצמם מציעים. '
    'הסחות: היום רשימת ההסחות נבנית בפריים הראשון ומתעדכנת רק כשהרשת בטוחה מאוד. אפשר זיכרון שמתעדכן באופן רציף יותר. '
    'והכי קשור לסמינר: הרחבה ל-MOT. במציאות יש לפעמים כמה רחפנים. גילוי של כולם, שיוך זהויות, והערכה ב-HOTA על בנצ\'מרק כמו Multi-UAV Tracking.')
imps = [('איטי', 'חיפוש היברידי: חלון מקומי כשהעוקב בטוח, חיפוש בכל הפריים רק כשהביטחון יורד. ורשת קלה יותר.'),
        ('לא אומר "אין מטרה"', 'סף על ציון ה"חזית" (זה רחפן בכלל?): מתחת לסף מחזירים "אין מטרה". ישפר SA ויוריד התראות שווא.'),
        ('אין מודל תנועה', 'מסנן קלמן / מודל תנועה + נתוני מצלמה (אזימוט, הגבהה). זו גם העבודה העתידית שהכותבים מציעים.'),
        ('הסחות קבועות', 'זיכרון הסחות שמתעדכן באופן רציף, במקום רשימה מהפריים הראשון שמתעדכנת רק בביטחון גבוה.'),
        ('רחפן אחד בלבד', 'הרחבה ל-MOT: כמה רחפנים, שיוך זהויות, הערכה ב-HOTA על Multi-UAV Tracking.')]
text(s, 6.9, 1.35, 2.6, 0.25, 'המגבלה', size=11, color=MUTED, bold=True)
text(s, 0.5, 1.35, 5.9, 0.25, 'ההצעה', size=11, color=MUTED, bold=True)
for i, (w, b) in enumerate(imps):
    y = 1.62 + i * 0.68
    hl = i == 4
    box(s, 0.5, y, 9.0, 0.6, fill=PEACH if hl else BEIGE)
    text(s, 6.9, y, 2.45, 0.6, w, size=14, color=ACC if hl else INK, bold=True, anchor='ctr')
    arrow(s, 6.5, y + 0.19, w=0.3, h=0.22)
    text(s, 0.65, y, 5.75, 0.6, b, size=11, color=INK, anchor='ctr')
source(s, 'ההצעה השלישית מבוססת על "future work" במאמר (פרק VI). השאר הן הצעות שלנו.', y=5.12)
NEW['improve'] = s

# =====================================================================
# conclusions
s = new_slide('מסקנות', 'מה לקחת מהמאמר',
    'לסיכום, חמש מסקנות. '
    'הבעיה: רחפן זעיר שזז מהר, ועוקבים שמחפשים רק בחלון מקומי מאבדים אותו ולא חוזרים. '
    'הפתרון: לחפש בכל הפריים, זה שווה 12.5 נקודות, ולבדוק כל מועמד בשתי שאלות נפרדות ולסנן הסחות. '
    'התוצאה: 68.2 SA, מקום ראשון מתוך 26 עוקבים, והיתרון גדל ככל שהרחפן קטן יותר. '
    'הדאטהסט: תרומה בפני עצמה. אימון עליו שיפר שישה עוקבים ביותר מ-10%. '
    'והשחזור שלנו: 62.88 מול 63.29 על אותם 15 סרטונים, אז התוצאה אמינה. '
    'השורה התחתונה: חיפוש גלובלי הוא מה שעושה את ההבדל, והמחיר הוא מהירות. תודה.')
concl = [('הבעיה', 'רחפן זעיר ומהיר: עוקבים שמחפשים בחלון מקומי מאבדים אותו ולא חוזרים.', '0.03%'),
         ('הפתרון', 'חיפוש בכל הפריים (שווה 12.5 נקודות), בדיקה כפולה לכל מועמד, וסינון הסחות.', '+12.5'),
         ('התוצאה', 'ציון SA של 68.2, מקום ראשון מתוך 26, והיתרון גדל ככל שהרחפן קטן.', '68.2'),
         ('הדאטהסט', '410 סרטונים. תרומה בפני עצמה: אימון עליו שיפר 6 עוקבים ביותר מ-10%.', '410'),
         ('השחזור שלנו', '62.88 מול 63.29 של הכותבים על אותם 15 סרטונים. התוצאה אמינה.', '62.88')]
for i, (h, b, v) in enumerate(concl):
    y = 1.4 + i * 0.62
    badge(s, 9.12, y + 0.1, str(i + 1), d=0.36, fill=ACC, size=13)
    text(s, 7.3, y + 0.06, 1.7, 0.45, h, size=15, color=INK, bold=True, anchor='ctr')
    text(s, 2.0, y + 0.06, 5.25, 0.45, b, size=12, color=MUTED, anchor='ctr')
    if v: text(s, 0.5, y + 0.02, 1.4, 0.5, v, size=20, color=ACC, bold=True, align='l', rtl=False, anchor='ctr')
box(s, 0.5, 4.55, 9.0, 0.55, fill=DARK)
text(s, 0.7, 4.55, 8.6, 0.55, 'חיפוש בכל הפריים הוא מה שעושה את ההבדל. המחיר: מהירות.',
     size=16, color=CREAM, bold=True, anchor='ctr', align='ctr')
NEW['concl'] = s

# =====================================================================
# order
ids = list(prs.slides._sldIdLst)
new_ids = {k: ids[len(OLD) + i] for i, k in enumerate(NEW)}
o = OLD
order = [o[0], o[1], new_ids['agenda'], new_ids['task'], o[2], o[3], o[4],
         new_ids['dataset'], new_ids['concepts'], o[5], new_ids['arch'], new_ids['inside'], new_ids['train'], o[6],
         new_ids['metrics'], new_ids['hota'], o[8], new_ids['attr'], o[7], o[9],
         new_ids['limits'], new_ids['improve'], new_ids['concl'], o[10]]
assert len(order) == len(ids) == len(set(map(id, order)))
lst = prs.slides._sldIdLst
for el in ids: lst.remove(el)
for el in order: lst.append(el)

prs.save(OUT)
print('saved', len(prs.slides), 'slides ->', OUT)
