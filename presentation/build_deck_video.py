# -*- coding: utf-8 -*-
"""Builds the final deck FROM the 13.12 deck (same theme, colours, fonts). The original file is never changed.
  python -I -X utf8 build_final_deck.py <pylib dir> <media dir> <out.pptx> <script.docx>
"""
import copy
import io
import json
import re
import sys

sys.path.insert(0, sys.argv[1])
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR as C
from pptx.enum.shapes import MSO_SHAPE as SH
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

MEDIA, OUT, DOCX = sys.argv[2:5]
prs = Presentation('F:\\seminar\\מצגת 13.12.pptx')
OLD = list(prs.slides)
LAY = next(l for l in prs.slide_layouts if l.name == 'CONTENT')
ACC, INK, MUT, PEACH, BG, SAND = C.ACCENT_1, C.TEXT_1, C.TEXT_2, C.ACCENT_3, C.BACKGROUND_1, C.BACKGROUND_2
DARK = RGBColor(0x1C, 0x19, 0x17)
GRAY = RGBColor(0xB0, 0xA7, 0x9C)
WHITE = RGBColor(255, 255, 255)


def col(fmt, c):
    if isinstance(c, RGBColor):
        fmt.rgb = c
    else:
        fmt.theme_color = c


LTR = re.compile(r"[A-Za-z][A-Za-z0-9ₜ_\-.]*(?: [A-Za-z][A-Za-z0-9\-.]*)*|[+−]\d[\d.]*")


def runs(p, t, rtl):
    """add t to paragraph p; returns the runs"""
    out, i = [], 0
    for m in (LTR.finditer(t) if rtl else ()):
        out += [(t[i:m.start()], 'he-IL'), ('\u200e' + m.group() + '\u200e', 'en-US')]
        i = m.end()
    R = []
    for a, l in out + [(t[i:], 'he-IL' if rtl else 'en-US')]:
        if a:
            r = p.add_run()
            r.text = a
            r._r.get_or_add_rPr().set('lang', l)
            R.append(r)
    return R


def text(s, x, y, w, h, lines, size=16, color=INK, bold=False, align='r', anchor='m', rtl=True):
    """lines: str or list; an item may be (text, size, color, bold)"""
    b = s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    f = b.text_frame
    f.word_wrap = True
    f.margin_left = f.margin_right = f.margin_top = f.margin_bottom = 0
    f.vertical_anchor = {'m': MSO_ANCHOR.MIDDLE, 't': MSO_ANCHOR.TOP}[anchor]
    for i, l in enumerate([lines] if isinstance(lines, (str, tuple)) else lines):
        t, z, c, bo = l if isinstance(l, tuple) else (l, size, color, bold)
        p = f.paragraphs[0] if i == 0 else f.add_paragraph()
        p.alignment = {'r': PP_ALIGN.RIGHT, 'c': PP_ALIGN.CENTER, 'l': PP_ALIGN.LEFT}[align]
        p._p.get_or_add_pPr().set('rtl', '1' if rtl else '0')
        p.space_after = Pt(3)
        for r in runs(p, t, rtl):
            r.font.size, r.font.bold = Pt(z), bo
            col(r.font.color, c)
    return b


def box(s, x, y, w, h, fill=PEACH, line=None, shape=SH.ROUNDED_RECTANGLE, lw=1.25, dash=False):
    b = s.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
    if shape == SH.ROUNDED_RECTANGLE:
        b.adjustments[0] = min(.07, 8 / min(w, h))
    if fill is None:
        b.fill.background()
    else:
        b.fill.solid()
        col(b.fill.fore_color, fill)
    if line is None:
        b.line.fill.background()
    else:
        col(b.line.color, line)
        b.line.width = Pt(lw)
        if dash:
            b.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    b._element.spPr.append(etree.SubElement(b._element.spPr, '{http://schemas.openxmlformats.org/drawingml/2006/main}effectLst'))
    return b


def card(s, x, y, w, h, lines, fill=PEACH, align='c', **k):
    box(s, x, y, w, h, fill, k.pop('line', None))
    return text(s, x + 10, y + 4, w - 20, h - 8, lines, align=align, **k)


def arrow(s, x, y, w=22, h=18, shape=SH.LEFT_ARROW):
    return box(s, x, y, w, h, GRAY, shape=shape)


def pic(s, f, x, y, w, line=None):
    p = s.shapes.add_picture(f, Pt(x), Pt(y), width=Pt(w))
    if line is not None:
        col(p.line.color, line)
        p.line.width = Pt(1.5)
    return p


def new(kicker, title):
    s = prs.slides.add_slide(LAY)
    for ph in list(s.placeholders):
        i = ph.placeholder_format.idx
        if i not in (100, 101):
            ph._element.getparent().remove(ph._element)
            continue
        y, h, t, z, c = (21.6, 21.6, kicker, 12, ACC) if i == 100 else (43.2, 46.8, title, 26, INK)
        ph.left, ph.top, ph.width, ph.height = Pt(36), Pt(y), Pt(648), Pt(h)
        p = ph.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        p._p.get_or_add_pPr().set('rtl', '1')
        for r in runs(p, t, True):
            r.font.size, r.font.bold = Pt(z), True
            col(r.font.color, c)
    return s


def by_id(s, i):
    return next(h for h in s.shapes if h.shape_id == i)


def kill(s, *ids):
    for i in ids:
        e = by_id(s, i)._element
        e.getparent().remove(e)


def retext(s, i, *paras):
    """replace text, keep the first run's formatting of each paragraph"""
    for p, t in zip(by_id(s, i).text_frame.paragraphs, paras):
        p.runs[0].text = t
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)


DECK = []


def add(s, sec, say, src, fig, gloss=None, ask=None, hidden=False):
    if gloss:
        text(s, 60, 373, 600, 18, gloss, size=10.5, color=MUT, align='c')
    if not hidden:
        sec = max(round(len(say.split()) / 2 + 2), {40: 36, 26: 24}.get(sec, 0))
    DECK.append(dict(s=s, sec=sec, say=say, src=src, fig=fig, ask=ask, hidden=hidden))


# ============================ WHY =================================================
s = OLD[0]
add(s, 15, 'שלום, אני נועה. היום אני אספר לכם איך מוצאים נקודה קטנטנה בתוך וידאו, ולא מאבדים אותה. המאמר נקרא Anti-UAV410, והשיטה שבו נקראת SiamDT.',
    'Huang et al., IEEE TPAMI 2024', 'רחפן אמיתי מהדאטהסט, בהגדלה')
s = OLD[1]
add(s, 40, 'לפני שאני מסבירה משהו, בואו נסתכל. ארבעה עוקבים מקבלים את אותו סרטון. מסגרת ירוקה: העוקב על הרחפן. מסגרת אדומה: הוא איבד אותו. שימו לב מה קורה אחרי פחות משנייה: כולם מאבדים אותו. ועכשיו תראו מי היחיד מבין הארבעה שמוצא אותו שוב.',
    'סרטון new10_train_newfix; קובצי התוצאות הרשמיים של הכותבים', 'סרטון מעקב לאורך זמן, 4 עוקבים',
    ask='האם רק SiamDT חוזר? רק מבין הארבעה שבסרטון. גם GlobalTrack, שמחפש בכל הפריים, מוצא אותו שוב.')

s = new('הבעיה · למה זה מעניין', 'רחפן קטן, סיכון גדול')
pic(s, MEDIA + '/p1_2.png', 36, 104, 300, ACC)
text(s, 36, 334, 300, 20, 'רחפן אמיתי מהדאטהסט, בהגדלה', size=12, color=MUT, align='c')
text(s, 366, 112, 318, 90, [('11 × 9', 48, ACC, True)], align='c', rtl=False)
text(s, 366, 196, 318, 26, 'פיקסלים. זה כל הרחפן.', size=18, bold=True, align='c')
card(s, 366, 250, 318, 72, 'כדי להגן על הציבור, צריך לדעת איפה הוא בכל רגע', size=17, bold=True)
add(s, 25, 'למה זה בכלל מעניין? רחפנים נמצאים היום בכל מקום, והמאמר מזכיר שהם גם יכולים לסכן את הציבור. כדי להתמודד איתם צריך לדעת איפה הם בכל רגע. הבעיה: בסרטון שראינו, הרחפן כולו הוא 11 על 9 פיקסלים. יש אייקונים בטלפון שגדולים ממנו בהרבה.',
    'מבוא המאמר (איום על בטיחות הציבור); גודל הרחפן נמדד בסרטון new10_train_newfix', 'רחפן מהדאטהסט',
    'UAV = כלי טיס בלתי מאויש (רחפן)')

s = OLD[2]
retext(s, 36, 'SOT: מטרה אחת שסומנה מראש')
add(s, 25, 'אז מה המשימה? מימין, מישהו מסמן לנו את הרחפן בפריים הראשון. זהו, יותר עזרה לא נקבל. מכאן, בכל פריים, המערכת צריכה להחזיר מלבן סביב הרחפן, או להגיד: אין מטרה. שימו לב, יש כאן רחפן אחד בלבד. זה יהיה חשוב מאוד בסוף, כשנגיע לתחרות.',
    'המאמר, הגדרת המשימה; הפלט משמאל הוא פלט אמיתי של SiamDT', 'קלט, מערכת, פלט',
    'SOT = Single Object Tracking, מעקב אחרי מטרה אחת')

CH = [
    (4, 4, 'הרחפן באותו חום כמו הרקע', 'חצייה תרמית', 81,
     'קושי ראשון, והכי נפוץ. המצלמה רואה חום, לא צבע. כשהרחפן והבניין באותו חום, הוא פשוט נעלם. תנסו למצוא אותו בתמונות בלי להסתכל על המלבנים.'),
    (4, 9, 'הרקע מלא כתמים שנראים כמו רחפן', 'רקע עמוס', 21,
     'קושי שני: רקע עמוס. כאן יש המון נקודות חמות שנראות בדיוק כמו רחפן. המלבנים הצבעוניים שמפוזרים בתמונה הם עוקבים שקפצו לנקודה הלא נכונה.'),
    (5, 4, 'הרחפן קופץ, והתמונה נמרחת', 'תנועה מהירה', 52,
     'קושי שלישי: תנועה מהירה. בין פריים לפריים הרחפן קופץ יותר מ-60 פיקסלים. מי שמחפש אותו איפה שהיה קודם, כבר לא ימצא אותו.'),
    (5, 9, 'הרחפן יוצא מהתמונה וחוזר במקום אחר', 'יציאה מהפריים', 31,
     'קושי רביעי: הרחפן יוצא מהתמונה, ואחר כך חוזר, אבל ממקום אחר לגמרי.'),
    (6, 4, 'הרחפן גדל וקטן מול המצלמה', 'שינוי גודל', 27,
     'קושי חמישי: הרחפן מתקרב ומתרחק, והגודל שלו משתנה. אז גם אם מצאנו אותו, צריך להתאים את המלבן כל הזמן.'),
    (6, 9, 'משהו מסתיר את הרחפן', 'הסתרה', 12,
     'וקושי אחרון: הסתרה. כאן עץ מסתיר את הרחפן. הסכנה היא שהמערכת תתחיל בטעות לעקוב אחרי העץ.')]
for k, (o, pid, title, name, n, say) in enumerate(CH, 1):
    s = new('הבעיה · למה זה קשה · %d מתוך 6' % k, title)
    im = Image.open(MEDIA + '/p%d_%d.png' % (o, pid))
    for j, (a, b) in enumerate(((0, 200), (211, 411), (421, 621))):
        f = io.BytesIO()
        im.crop((0, a, im.width, b)).save(f, 'PNG')
        f.seek(0)
        pic(s, f, 475 - 219.5 * j, 116, 209)
        if j:
            arrow(s, 475 - 219.5 * j + 208, 172, 13, 14)
    card(s, 475, 278, 209, 58, [(name, 20, ACC, True)])
    card(s, 36, 278, 428.5, 58, [('%d מתוך 120 סרטוני הבדיקה' % n, 18, INK, True)], fill=SAND)
    add(s, 14 if k > 1 else 18, say, 'איור 6 במאמר; מספר הסרטונים לפי מאפייני הדאטהסט', 'שלושה פריימים מהמאמר לאורך זמן',
        'איור 6 מהמאמר · מלבן ירוק: המיקום האמיתי · אדום: SiamDT · צבעים אחרים: עוקבים אחרים')

s = new('הבעיה · מה חסר', 'רוב העוקבים מחפשים רק ליד המקום הקודם')
box(s, 36, 104, 400, 232, DARK, shape=SH.RECTANGLE)
box(s, 70, 206, 120, 100, None, WHITE, SH.RECTANGLE, 2, True)
text(s, 70, 240, 120, 32, 'חלון החיפוש ריק', size=14, color=WHITE, bold=True, align='c')
box(s, 360, 140, 16, 11, WHITE, shape=SH.OVAL)
box(s, 351, 133, 34, 25, None, ACC, SH.RECTANGLE, 2)
text(s, 300, 162, 130, 20, 'הרחפן כאן', size=13, color=WHITE, bold=True, align='c')
b = s.shapes.add_connector(2 - 1, Pt(196), Pt(224), Pt(344), Pt(154))
b.line.color.rgb, b.line.width, b.line.dash_style = GRAY, Pt(1.5), MSO_LINE_DASH_STYLE.DASH
card(s, 460, 104, 224, 108, [('חיפוש מקומי', 20, ACC, True), ('חלון קטן סביב המיקום הקודם', 15, INK, False)])
card(s, 460, 228, 224, 108, [('הרחפן קפץ?', 18, INK, True), ('החלון ריק, וקשה לחזור אליו', 15, INK, False)], fill=SAND)
add(s, 25, 'אז למה עוקבים אחרים נכשלים? רובם מניחים שהמטרה לא זזה הרבה, ולכן מחפשים רק בחלון קטן ליד המקום הקודם. זה חוסך עבודה, אבל אם הרחפן קפץ, או יצא וחזר, החלון ריק. והעוקב ממשיך לחפש במקום הלא נכון. זה בדיוק מה שראינו בסרטון.',
    'המאמר, דיון על שיטות חיפוש מקומי מול גלובלי', 'שרטוט להמחשה (לא פריים אמיתי)', 'שרטוט להמחשה')

s = new('הבעיה · מה המאמר מוסיף', 'שתי תרומות: דאטהסט ושיטה')
card(s, 370, 108, 314, 224, [('Anti-UAV410', 20, ACC, True), ('410', 60, INK, True), ('סרטונים תרמיים', 18, INK, True), ('מעל 438 אלף מלבנים מסומנים', 14, MUT, False)])
card(s, 36, 108, 314, 224, [('SiamDT', 20, ACC, True), ('מחפש בכל הפריים', 24, INK, True), ('וזוכר גם מה לא רחפן', 18, INK, True)], fill=SAND)
add(s, 20, 'המאמר נותן שני דברים. הראשון הוא דאטהסט: 410 סרטונים תרמיים של רחפנים, עם יותר מ-438 אלף מלבנים שסומנו ידנית. השני הוא עוקב חדש, SiamDT, שמחפש בכל התמונה וזוכר גם איך נראות ההסחות. עכשיו נראה איך הוא עובד.',
    'תקציר המאמר', 'שני כרטיסים', 'Anti-UAV410 = מאגר הסרטונים · SiamDT = Siamese Drone Tracker, העוקב')

# ============================ HOW =================================================
s = OLD[6]
add(s, 25, 'זה התרשים המלא מהמאמר. לא להיבהל, נפרק אותו לחמישה חלקים. משמאל נכנסות שתי תמונות: למעלה הפריים הראשון עם הסימון, למטה הפריים הנוכחי. מימין יוצא מלבן אחד: הרחפן. בכל שקף תראו למעלה תרשים קטן עם מסגרת, שמראה איפה אנחנו.',
    'תרשים הארכיטקטורה המקורי מהמאמר', 'תרשים הארכיטקטורה המלא', 'Proposal = מלבן מועמד · R-CNN = רשת שנותנת ציון לכל מועמד · Swin = הרשת שקוראת את התמונה')


def chip(s, t):
    card(s, 403, 341, 281, 26, [(t, 12.5, ACC, True)], fill=BG, line=ACC)


s = OLD[7]
chip(s, 'Ablation: רשת ResNet במקום Swin, רק 66.9')
add(s, 20, 'חלק ראשון: שתי התמונות עוברות באותה רשת בדיוק, Swin. בגלל זה קוראים לזה Siamese, כמו תאומות סיאמיות. כל תמונה הופכת לרשימת תכונות, ואפשר להשוות ביניהן. זה לא החידוש, כך עובדים עוקבים רבים.',
    'המאמר, חלק השיטה; טבלה VII', 'הגדלה של חלק 1 בתרשים', 'Siamese = אותה רשת לשתי התמונות · Swin, ResNet = סוגי רשתות לקריאת תמונה · Ablation = ניסוי הסרה')
s = OLD[8]
by_id(s, 12).top = by_id(s, 11).top
chip(s, 'Ablation: בלי חיפוש בכל הפריים יורדים ל-55.7')
add(s, 35, 'חלק שני, והכי חשוב. מהפריים הראשון שומרים את הרחפן עצמו, זו התבנית, וגם כתמים שדומים לו, אלה ההסחות. בפריים הנוכחי הרשת מציעה בערך אלף מקומות שאולי יש בהם רחפן. והחידוש: היא מחפשת בכל התמונה, לא בחלון קטן. לכן גם אם הרחפן קפץ, יש סיכוי למצוא אותו.',
    'המאמר, DS-RPN; טבלה VI; קוד: siamdt_rcnn.py', 'הגדלה של חלק 2 בתרשים', 'DS-RPN = Dual-Semantic Region Proposal Network, הרשת שמציעה מועמדים',
    'במאמר המפות משורשרות, ובקוד הן מחוברות (siamdt_rcnn.py שורה 440).')
s = OLD[9]
chip(s, 'Ablation: שתי שאלות 64.2, אחת עד 63.3')
add(s, 35, 'חלק שלישי: יש לנו אלף מועמדים, וצריך לתת להם ציון. SiamDT שואל על כל אחד שתי שאלות. אחת: זה הרחפן שלי? כלומר, הוא דומה לתבנית? והשנייה: זה רחפן בכלל? אם הרחפן הסתובב ולא דומה לתבנית, השאלה השנייה עוד יכולה להציל אותנו. תזכרו את השאלה השנייה, עליה בניתי את הניסוי שלי.',
    'המאמר, Versatile R-CNN; טבלה VI', 'הגדלה של חלק 3 בתרשים', 'VR-CNN = Versatile R-CNN, אותו ראש רשת שעונה על שתי השאלות',
    'למה שני הענפים מועילים? כל אחד לבד נותן 63.3 או 62.9, ויחד 64.2.')
s = OLD[10]
by_id(s, 11).left, by_id(s, 11).top, by_id(s, 12).top = by_id(s, 9).left, Pt(247), Pt(247)
chip(s, 'Ablation: סינון הסחות מעלה מ-63.3 ל-64.9')
add(s, 30, 'חלק רביעי: זוכרים את ההסחות ששמרנו? עכשיו משתמשים בהן. כל מועמד מוביל מושווה גם אליהן. אם הוא נראה כמו חלון חם שכבר הכרנו, הציון שלו יורד. עוקב רגיל זוכר רק איך נראית המטרה. זה זוכר גם מה היא לא.',
    'המאמר, Background Distractor Suppression; טבלה VI', 'הגדלה של חלק 4 בתרשים', 'BDS = Background Distractor Suppression, סינון הסחות מהרקע',
    'במאמר עד 50 הסחות, ובקוד נשמרות 11 (siamdt_rcnn.py שורה 382).')
s = OLD[11]
add(s, 30, 'חלק אחרון: מחברים הכול. לכל מועמד יש ציון מהשאלות. דומה להסחה? מורידים. שתי השאלות מצביעות על אותו מקום? מוסיפים בונוס. ומי שקיבל הכי הרבה, הוא הרחפן. שימו לב: תמיד יש מישהו עם הציון הכי גבוה, גם כשאין רחפן בתמונה. לזה עוד נחזור.',
    'המאמר; קוד: siamdt_rcnn.py שורות 455–497, siamdt_tracking.py שורה 82', 'שלבי ההחלטה',
    ask='הבונוס בקוד: ציון השכן כפול החפיפה, כשהחפיפה מעל 0.8. התבנית מתעדכנת ב-1% כשסכום הציונים מעל 1.9.')

s = new('איך מודדים במאמר · שלב 1', 'IoU: כמה המלבנים חופפים')
box(s, 60, 118, 190, 130, None, DARK, SH.RECTANGLE, 3)
box(s, 150, 170, 98.5, 76.5, C.ACCENT_1, None, SH.RECTANGLE)
box(s, 150, 170, 190, 130, None, ACC, SH.RECTANGLE, 3)
text(s, 60, 252, 86, 20, 'האמת', size=15, bold=True, align='c')
text(s, 254, 304, 86, 20, 'העוקב', size=15, bold=True, color=ACC, align='c')
text(s, 152, 196, 94, 24, 'חיתוך', size=15, bold=True, color=WHITE, align='c')
card(s, 396, 108, 288, 92, [('IoU = חיתוך / איחוד', 23, INK, True)])
card(s, 396, 214, 138, 100, [('0', 36, INK, True), ('לא נוגעים', 15, MUT, False)], fill=SAND)
card(s, 546, 214, 138, 100, [('1', 36, ACC, True), ('חופפים בדיוק', 15, MUT, False)], fill=SAND)
add(s, 20, 'איך יודעים אם עוקב טוב? מתחילים במדד פשוט. המלבן השחור הוא איפה שהרחפן באמת נמצא, הכתום הוא מה שהעוקב אמר. לוקחים את השטח המשותף ומחלקים בשטח הכולל של שניהם. אפס זה פספוס, אחת זה מושלם.',
    'הגדרה מקובלת, בשימוש במאמר', 'שני מלבנים חופפים', 'IoU = Intersection over Union, חיתוך חלקי איחוד',
    'למה הציונים לא קרובים ל-1? ברחפן של 11 על 9 פיקסלים, טעות של 3 פיקסלים הצידה כבר מורידה ל-0.57.')
s = OLD[12]
kill(s, *range(26, 36))
retext(s, 3, 'SA: המדד הראשי של המאמר')
card(s, 36, 101, 270, 66, [('SA = ממוצע של הציון בכל פריים', 16, INK, True)])
box(s, 36, 178, 270, 156, SAND)
text(s, 46, 184, 250, 144, [('הציון בפריים אחד', 14, ACC, True)], align='c', anchor='t')
text(s, 46, 206, 250, 28, [('vₜ · IoUₜ + (1 − vₜ) · pₜ', 18, INK, True)], align='c', rtl=False)
text(s, 46, 240, 250, 90, [('vₜ: אם הרחפן נראה 1, אחרת 0', 13.5, INK, False), ('IoUₜ: החפיפה בפריים הזה', 13.5, INK, False),
                           ('pₜ: אם העוקב אמר "אין מטרה" 1, אחרת 0', 13.5, INK, False)], anchor='t')
kill(s, 53, 54)
card(s, 36, 342, 648, 26, [('ממוצע על הפריימים בסרטון, ואז על כל הסרטונים. גבוה יותר = טוב יותר', 14, INK, True)])
add(s, 35, 'המדד של המאמר הוא SA, והוא פשוט שאלה בכל פריים. הרחפן נראה? אם כן, הציון הוא ה-IoU. אם לא, מצפים מהעוקב להגיד: אין מטרה. אמר, קיבל 1. סימן מלבן בכל זאת, קיבל 0. בסוף עושים ממוצע. ותראו את הכתום למטה: SiamDT אף פעם לא אומר "אין מטרה", אז כשהרחפן נעלם הוא תמיד מקבל 0.',
    'הגדרת SA ממאמר Anti-UAV, המשמשת במאמר; קוד: Evaluation_for_SA.py', 'עץ החלטה ונוסחה', 'SA = State Accuracy, דיוק המצב')

s = OLD[13]
ch = next(h for h in s.shapes if h.has_chart).chart
cd = CategoryChartData()
cd.categories = ['AiATrack', 'MixFormerV2', 'DropTrack', 'Siam R-CNN', 'GlobalTrack', 'SiamDT']
cd.add_series('SA', (59.5, 59.6, 60.1, 63.0, 66.4, 68.2))
ch.replace_data(cd)
for i in range(6):
    f = ch.plots[0].series[0].points[i].format.fill
    f.solid()
    col(f.fore_color, ACC if i > 2 else GRAY)
retext(s, 3, 'SiamDT במקום הראשון')
retext(s, 33, 'SA על 120 סרטוני הבדיקה')
retext(s, 34, 'שלושת המובילים מחפשים בכל הפריים')
add(s, 25, 'והתוצאה: SiamDT ראשון, עם 68.2. אבל תסתכלו על הצבעים. שלושת הראשונים, בכתום, מחפשים כולם בכל התמונה. האפורים מחפשים בחלון קטן. ולהגיד ביושר: הפער מהמקום השני הוא פחות מ-2 נקודות, והמאמר עצמו קורא לזה שיפור קל.',
    'טבלה IV במאמר (עוקבים שאומנו מחדש על Anti-UAV410)', 'גרף עמודות', 'SA = דיוק המצב, באחוזים · מוצגים 6 עוקבים מתוך הטבלה במאמר')

s = OLD[14]
ch = next(h for h in s.shapes if h.has_chart).chart
cd = CategoryChartData()
cd.categories = ['בלי חיפוש גלובלי (חלק 2)', 'רק "רחפן בכלל?" (חלק 3)', 'רק "הרחפן שלי?" (חלק 3)', 'שתי השאלות (חלק 3)', '"הרחפן שלי?" + סינון (חלק 4)', 'הכול יחד']
cd.add_series('SA', (55.7, 62.9, 63.3, 64.2, 64.9, 68.2))
ch.replace_data(cd)
ch.value_axis.minimum_scale, ch.value_axis.maximum_scale = 0, 80
retext(s, 2, 'מה עושה את ההבדל · Ablation')
retext(s, 3, 'מורידים חלק, ורואים כמה נפגעים')
retext(s, 30, 'גם שתי השאלות וגם סינון ההסחות תורמים')
add(s, 40, 'איך יודעים שכל חלק באמת נחוץ? מורידים אותו ומודדים שוב. זה נקרא Ablation. השורה השחורה היא חלק 2: בלי חיפוש בכל הפריים נופלים מ-68.2 ל-55.7. זה הרכיב הכי חשוב. חלק 3: שתי שאלות טובות מאחת. חלק 4: סינון ההסחות מוסיף עוד 1.6 נקודות. ושימו לב, אי אפשר פשוט לחבר את התרומות.',
    'טבלה VI במאמר', 'גרף עמודות, כל שורה מקושרת לחלק בתרשים', 'Ablation = ניסוי הסרה · המספרים הם SA · חלק = מספר החלק בתרשים הארכיטקטורה',
    'סינון ההסחות: 63.3 בלי ו-64.9 עם, כשמשתמשים רק בשאלה "הרחפן שלי?".')

# ============================ SO WHAT =============================================
s = OLD[15]
retext(s, 3, 'הקוד רץ גם אצלנו: 15 סרטונים')
for i in (4, 5):
    for p in by_id(s, i).text_frame.paragraphs:
        for r in p.runs:
            r.font.size = Pt(14)
next(h for h in s.shapes if h.has_chart).height = Pt(250)
by_id(s, 4).top, by_id(s, 4).left = Pt(340), Pt(170)
add(s, 20, 'עד כאן המאמר. עכשיו אני. קודם בדקתי שהקוד באמת עובד, והרצתי אותו במחשב המעבדה על 15 סרטונים. כל נקודה היא סרטון, וכולן קרובות לאלכסון, כלומר קיבלתי כמעט אותו דבר: 62.88 מול 63.29. זה לא 68.2, כי זה רק חלק מהסרטונים.',
    'results/siamdt_ours_vs_official_15.txt; אותם 15 סרטונים בשני הצדדים', 'גרף פיזור', 'כל נקודה היא סרטון · המספרים הם SA · שחזור בלבד, לא תחרות')

s = OLD[16]
kill(s, 8, 9, 10, 11, 12)
retext(s, 2, 'מה לא עבד · מה מצאתי')
retext(s, 3, 'אין רחפן, ובכל זאת יש מלבן')
by_id(s, 7).top = by_id(s, 6).top
card(s, 403, 196, 281, 150, [('0 מתוך 289', 38, ACC, True), ('פעמים שהמערכת אמרה "אין מטרה"', 15, INK, True), ('כשהרחפן באמת לא היה בפריים', 15, INK, False)], fill=SAND)
add(s, 25, 'ובהרצה הזאת מצאתי בעיה. בתמונה מהמאמר אין רחפן, ובכל זאת כל העוקבים מסמנים משהו. בדקתי אצלי: ב-289 פריימים הרחפן לא היה בתמונה, ואף פעם SiamDT לא אמר "אין מטרה". אפס מתוך 289. הוא תמיד בחר את הכי טוב, גם כשכולם גרועים. מזה נולד הניסוי שלי.',
    'איור מהמאמר; ההרצה שלנו על 15 סרטונים, 16,227 פריימים', 'פריים מהמאמר שבו אין רחפן')

s = new('התחרות', 'LTS-P: לעקוב אחרי הרבה רחפנים יחד')
pic(s, MEDIA + '/many.png', 36, 102, 312)
text(s, 36, 353, 312, 16, '41 רחפנים בפריים אחד', size=12, color=MUT, align='c')
card(s, 372, 102, 312, 84, [('Beyond Strong Baseline', 18, ACC, True), ('Multi-UAV Tracking · Codabench', 13, INK, False)])
card(s, 372, 196, 150, 76, [('98', 30, INK, True), ('סרטוני בדיקה', 14, MUT, False)], fill=SAND)
card(s, 534, 196, 150, 76, [('102', 30, INK, True), ('סרטוני אימון', 14, MUT, False)], fill=SAND)
card(s, 372, 282, 312, 66, [('חוק חשוב: מאמנים מאפס', 17, INK, True), ('רק על הדאטה של התחרות', 14, INK, False)])
add(s, 25, 'התחרות נקראת Beyond Strong Baseline, גרסת LTS-P, באתר Codabench. גם כאן רחפנים קטנים בווידאו תרמי, אז הקשר למאמר ברור. אבל תראו את התמונה: 41 רחפנים בפריים אחד! ויש חוק: אסור להשתמש במודל מוכן. מאמנים מאפס, רק על הסרטונים שלהם.',
    'אתר התחרות ב-Codabench; פריים מסרטון L_07', 'פריים אמיתי מהתחרות עם הסימון הנכון', 'LTS-P = שם גרסת התחרות · Codabench = אתר לתחרויות מחקר')

s = new('התחרות · התאמות', 'מרחפן אחד להרבה רחפנים')
for x, h, f, c in ((370, 'במאמר', SAND, INK), (36, 'בתחרות', PEACH, ACC)):
    box(s, x, 102, 314, 150, f)
    text(s, x + 10, 106, 294, 28, h, size=18, bold=True, color=c, align='c')
text(s, 380, 138, 294, 108, ['רחפן אחד', 'מסומן מראש', 'צריך: איפה הוא?'], size=17, align='c')
text(s, 46, 138, 294, 108, ['כ-21 רחפנים בפריים', 'חדשים נכנסים באמצע', 'צריך: איפה, ומי זה מי?'], size=17, align='c')
for i, t in enumerate(('תבנית לכל רחפן', 'שיוך בין פריימים', 'גם רחפנים מתחת ל-10 פיקסלים', 'כל פריים רביעי, והשלמה ביניהם')):
    card(s, 528 - 164 * i, 288, 156, 62, [(t, 14, INK, True)], fill=BG, line=ACC)
text(s, 36, 260, 648, 22, 'מה הוספנו כדי להשתתף (לא חלק מהמאמר)', size=14, color=ACC, bold=True, align='c')
add(s, 30, 'SiamDT נבנה לרחפן אחד, ובתחרות יש בממוצע 21 בפריים. אז היה צריך להתאים אותו. נתנו לכל רחפן תבנית משלו, הוספנו שיוך, כלומר מי זה מי בפריים הבא, ואפשרנו גם רחפנים ממש קטנים. ובגלל הזמן עיבדנו כל פריים רביעי והשלמנו את השאר בקו ישר. חשוב להגיד: ההתאמות האלה הן שלנו, לא של המאמר.',
    'הקוד המותאם: code/SiamDT_MOT; ממוצע הרחפנים מתיוגי האימון', 'השוואה בין המשימות', 'MOT = Multi Object Tracking, מעקב אחרי הרבה מטרות',
    'שוני נוסף מהמאמר: ההסחות נשמרות מהפריים הראשון בלבד, ובונוס ההסכמה הוא על אותו מלבן ולא על שכן.')

s = new('איך מודדים בתחרות', 'שתי שאלות שונות: מצאת? זיהית מי זה?')
box(s, 366, 104, 318, 178, DARK, shape=SH.RECTANGLE)
for x, y, m, b in ((410, 130, 1, 1), (610, 142, 1, 1), (430, 222, 1, 1), (530, 176, 1, 0), (606, 224, 0, 1)):
    if m:
        box(s, x, y, 18, 12, WHITE, shape=SH.OVAL)
    if b:
        box(s, x - 8, y - 7, 34, 26, None, ACC, SH.RECTANGLE, 2.25)
text(s, 494, 192, 90, 18, 'פספוס (FN)', size=12.5, color=WHITE, bold=True, align='c')
text(s, 566, 248, 114, 18, 'מלבן מיותר (FP)', size=12.5, color=WHITE, bold=True, align='c')
for i, (n, c) in enumerate((('1', WHITE), ('1', WHITE), ('2', ACC))):
    x = 250 - 107 * i
    box(s, x, 104, 104, 178, DARK, shape=SH.RECTANGLE)
    box(s, x + 58 - 12 * i, 150 + 26 * i, 18, 12, WHITE, shape=SH.OVAL)
    box(s, x + 50 - 12 * i, 143 + 26 * i, 34, 26, None, c, SH.RECTANGLE, 2.25)
    text(s, x + 50 - 12 * i, 122 + 26 * i, 34, 20, n, size=15, color=c, bold=True, align='c', rtl=False)
card(s, 366, 292, 318, 66, [('זיהוי', 20, ACC, True), ('יש מלבן על כל רחפן?', 15, INK, False)])
card(s, 36, 292, 318, 66, [('שיוך', 20, ACC, True), ('אותו רחפן שומר על אותו מספר?', 15, INK, False)], fill=SAND)
add(s, 25, 'כשיש הרבה רחפנים, צריך לבדוק שני דברים שונים. מימין, זיהוי: האם יש מלבן על כל רחפן? כאן פספסנו אחד, וסימנו אחד מיותר. משמאל, שיוך: אותו רחפן, שלושה פריימים, ופתאום המספר שלו קפץ מ-1 ל-2. המלבן מושלם, אבל המערכת חושבת שזה רחפן אחר.',
    'שרטוט להמחשה, לפי הגדרות HOTA', 'שרטוט: זיהוי מול שיוך', 'שרטוט להמחשה · TP = זוהה נכון · FP = מלבן מיותר · FN = רחפן שפוספס')

s = new('איך מודדים בתחרות · המדד הקובע', 'HOTA: גם לזהות וגם לשייך')
card(s, 150, 100, 420, 52, [('HOTA = √( DetA × AssA )', 26, INK, True)], rtl=False)
for x, f, a, b, q in ((370, PEACH, 'DetA · זיהוי', 'TP / (TP + FP + FN)', ('TP: רחפן שנמצא', 'FP: מלבן מיותר', 'FN: רחפן שפוספס')),
                      (36, SAND, 'AssA · שיוך', 'TPA / (TPA + FPA + FNA)', ('TPA: פריימים עם המספר הנכון', 'FPA: המספר הזה על רחפן אחר', 'FNA: הרחפן הזה בלי המספר הזה'))):
    box(s, x, 162, 314, 152, f)
    text(s, x + 10, 166, 294, 26, a, size=18, bold=True, color=ACC, align='c')
    text(s, x + 10, 194, 294, 28, b, size=17, bold=True, align='c', rtl=False)
    text(s, x + 10, 226, 294, 84, list(q), size=14, align='c')
card(s, 36, 324, 648, 40, [('מספיק שאחד מהם נמוך, והציון כולו יורד', 17, INK, True)], fill=BG, line=ACC)
add(s, 35, 'המדד שקובע את הדירוג הוא HOTA, והוא מחבר את שתי השאלות. DetA אומר כמה טוב מצאנו: רחפנים שנמצאו, חלקי הכול, כולל מלבנים מיותרים ופספוסים. AssA אומר כמה טוב שמרנו על המספר של כל רחפן. מכפילים ומוציאים שורש. לכן אי אפשר להסתדר רק עם אחד מהם. כל המדדים כאן בין 0 ל-1, וגבוה זה טוב.',
    'Luiten et al., HOTA, IJCV 2021; דף ה-Evaluation של התחרות', 'נוסחה ושני כרטיסים', 'HOTA = Higher Order Tracking Accuracy · DetA = Detection Accuracy · AssA = Association Accuracy',
    'בפועל מחשבים את HOTA ב-19 ספי IoU, מ-0.05 עד 0.95, ועושים ממוצע. AssA הוא ממוצע על כל הזיהויים הנכונים.')

s = new('איך מודדים בתחרות · מדדים משלימים', 'MOTA סופר טעויות, IDF1 בודק זהות')
for x, f, a, b, q in ((370, PEACH, 'MOTA', '1 − (FN + FP + IDSW) / GT', ('FN: פספוסים   FP: מיותרים', 'IDSW: החלפות מספר', 'GT: כל הרחפנים האמיתיים')),
                      (36, SAND, 'IDF1', '2·IDTP / (2·IDTP + IDFP + IDFN)', ('IDTP: זיהוי עם הזהות הנכונה', 'IDFP: זיהוי עם זהות שגויה', 'IDFN: רחפן בלי הזהות שלו'))):
    box(s, x, 104, 314, 178, f)
    text(s, x + 8, 110, 298, 30, a, size=22, bold=True, color=ACC, align='c', rtl=False)
    text(s, x + 8, 144, 298, 30, b, size=16, bold=True, align='c', rtl=False)
    text(s, x + 8, 184, 298, 92, list(q), size=14.5, align='c')
card(s, 370, 294, 314, 56, [('רגיש בעיקר לזיהוי. יכול לרדת מתחת ל-0', 14.5, INK, True)], fill=BG, line=ACC)
card(s, 36, 294, 314, 56, [('כמה מהזמן כל רחפן קיבל את הזהות שלו', 14.5, INK, True)], fill=BG, line=ACC)
add(s, 25, 'עוד שני מדדים, בקצרה. MOTA סופר טעויות: פספוסים, מלבנים מיותרים והחלפות מספר, ומוריד אותן מ-1. אם יש יותר טעויות מרחפנים, הוא אפילו שלילי. IDF1 מתעניין בזהות: כמה מהזמן כל רחפן קיבל את המספר הנכון שלו.',
    'הגדרות CLEAR MOT ו-Identity metrics; דף ה-Evaluation של התחרות', 'שתי נוסחאות עם הסבר לכל סימן', 'MOTA = Multi Object Tracking Accuracy · IDF1 = ציון F1 של הזהויות')

s = new('הניסוי שלי · מה שיניתי', 'שינוי אחד: סף ביטחון')
card(s, 510, 150, 174, 92, [('מלבן מועמד', 18, INK, True)], fill=SAND)
arrow(s, 484, 186)
card(s, 282, 130, 196, 132, [('כמה בטוח', 18, INK, True), ('שזה רחפן בכלל?', 18, INK, True), ('0 עד 1', 14, MUT, False)])
arrow(s, 256, 152)
arrow(s, 256, 222)
card(s, 36, 128, 214, 62, [('0.6 ומעלה: מדווחים', 17, WHITE, True)], fill=DARK)
card(s, 36, 202, 214, 62, [('מתחת ל-0.6: שותקים', 17, ACC, True)], fill=BG, line=ACC)
card(s, 36, 296, 648, 50, [('אותו מודל, אותה הרצה. רק הסף שונה', 18, INK, True)])
add(s, 25, 'זוכרים שהמערכת תמיד מסמנת משהו? אז הוספתי כלל אחד. לכל מלבן יש ציון לשאלה "זה רחפן בכלל?". אם הציון 0.6 ומעלה, מדווחים. אם פחות, שותקים. זה הכול. המודל זהה, ההרצה זהה, ולכן כל הבדל בתוצאה נובע רק מהסף.',
    'code/SiamDT_MOT/make_submission.py, הפרמטר tau', 'תרשים זרימה של הסף', 'סף ביטחון (Confidence Threshold) = הציון המינימלי שמעליו מדווחים',
    'איך נבחר 0.6? נבדקו 0.1 עד 0.7 על 20 סרטונים שלא היו באימון, ונלקח ה-HOTA הגבוה ביותר. לא לפי ציוני התחרות.')

s = new('הניסוי שלי · מה ציפיתי', 'התחזית, לפני שהפעלתי את הסף')
for x, a, b, f in ((472, 'HOTA', '+0.03 עד +0.12', PEACH), (254, 'DetA', '+0.07 עד +0.20', SAND), (36, 'DetRe', '−0.07 עד −0.01', SAND)):
    box(s, x, 104, 212, 140, f)
    text(s, x + 8, 112, 196, 30, a, size=20, bold=True, color=ACC, align='c', rtl=False)
    text(s, x + 8, 146, 196, 40, b, size=19, bold=True, align='c')
for x, t in ((472, 'הציון הכולל יעלה'), (254, 'פחות מלבנים מיותרים'), (36, 'נפספס כמה רחפנים אמיתיים')):
    text(s, x + 8, 194, 196, 40, t, size=14, align='c')
card(s, 36, 258, 648, 46, [('ננעלה ביומן ב-30.12.2026 בשעה 18:18, לפני הניסוי', 17, INK, True)], fill=BG, line=ACC)
text(s, 36, 316, 648, 44, 'ההנחה: הסף ימחק 60 עד 95 אחוז מהמלבנים המיותרים, ו-2 עד 10 אחוז מהנכונים', size=15, align='c')
add(s, 30, 'לפני שהפעלתי את הסף כתבתי תחזית ביומן, עם תאריך ושעה. ציפיתי שהציון הכולל יעלה, כי יהיו פחות מלבנים מיותרים. וציפיתי גם למחיר: נפספס כמה רחפנים אמיתיים שהמערכת לא הייתה בטוחה לגביהם. ולגמרי ביושר: לפני התחזית כבר ראיתי את תוצאות הבסיס, ואת הציונים בפריים אחד.',
    'WORKLOG_competition.md, רישום מ-30/12/2026 18:18:12', 'שלושה כרטיסי תחזית', 'DetRe = Detection Recall, איזה חלק מהרחפנים האמיתיים נמצא')

s = new('הניסוי שלי · מה רואים', 'לפני הסף ואחריו, באותו סרטון')
s.shapes.add_movie(MEDIA + '/before_after.mp4', Pt(65), Pt(110), Pt(590), Pt(590 * 572 / 1300), MEDIA + '/poster.png', 'video/mp4')
text(s, 65, 91, 290, 18, 'בלי סף (Baseline)', size=14, bold=True, color=MUT, align='c')
text(s, 365, 91, 290, 18, 'עם סף 0.6', size=14, bold=True, color=ACC, align='c')
add(s, 26, 'בואו נראה את זה בפעולה. משמאל לפני הסף, מימין אחרי. למעלה כתוב כמה מלבנים המערכת סימנה וכמה רחפנים יש באמת. בפריים הפותח יש 15 רחפנים. לפני הסף: 37 מלבנים, הרבה מהם כפולים על אותו רחפן, וחלק על רקע ריק. אחרי הסף: בדיוק 15.',
    'סרטון L_02, אחד מ-20 הסרטונים ששמרנו בצד; פריימים 61–360', 'סרטון מעקב לאורך זמן (לחיצה מפעילה, 12 שניות)', 'boxes = מלבנים שהמערכת סימנה · drones = רחפנים שבאמת נמצאים בפריים · Baseline = הבסיס להשוואה',
    'זה סרטון אחד שבו הסף עובד יפה. התוצאה הכוללת בשקף הבא.')

s = new('הניסוי שלי · מה יצא', 'הזיהוי קפץ, השיוך כמעט לא זז')
cd = CategoryChartData()
cd.categories = ['HOTA', 'DetA', 'AssA', 'MOTA']
cd.add_series('Baseline', (.3966, .4115, .3846, .1626))
cd.add_series('עם סף 0.6', (.4980, .6270, .3975, .7484))
g = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(36), Pt(98), Pt(430), Pt(264), cd).chart
g.has_legend, g.legend.position, g.legend.include_in_layout = True, XL_LEGEND_POSITION.TOP, False
g.legend.font.size = Pt(14)
g.value_axis.visible = g.value_axis.has_major_gridlines = False
g.value_axis.minimum_scale, g.value_axis.maximum_scale = 0, .85
g.category_axis.tick_labels.font.size, g.category_axis.tick_labels.font.bold = Pt(15), True
g.category_axis.format.line.color.rgb = GRAY
pl = g.plots[0]
pl.gap_width, pl.overlap, pl.has_data_labels = 55, -6, True
pl.data_labels.number_format, pl.data_labels.number_format_is_linked = '0.000', False
pl.data_labels.font.size, pl.data_labels.position = Pt(13), XL_LABEL_POSITION.OUTSIDE_END
for q, c in zip(pl.series, (GRAY, ACC)):
    q.format.fill.solid()
    col(q.format.fill.fore_color, c)
card(s, 482, 102, 202, 96, [('+0.101', 32, ACC, True), ('HOTA, בתוך התחזית', 14.5, INK, True)])
card(s, 482, 206, 202, 74, [('90% פחות', 21, INK, True), ('מלבנים מיותרים', 14, INK, False)], fill=SAND)
card(s, 482, 288, 202, 74, [('7% פחות', 21, INK, True), ('זיהויים נכונים', 14, INK, False)], fill=SAND)
add(s, 35, 'והתוצאה על 20 סרטונים: HOTA עלה מ-0.397 ל-0.498, בתוך הטווח שחזיתי. רוב השיפור בא מהזיהוי, DetA, שעלה אפילו קצת יותר ממה שחזיתי. נעלמו 90 אחוז מהמלבנים המיותרים, והמחיר היה 7 אחוז מהזיהויים הנכונים. אבל תראו את AssA: כמעט לא זז. הסף מוחק מלבנים, הוא לא מתקן מספרים.',
    'local_threshold.csv; חישוב עם TrackEval על 20 סרטוני Validation', 'גרף עמודות לפני ואחרי', 'מדידה מקומית על 20 סרטונים שלא היו באימון. לא ציון רשמי של התחרות',
    'הסף נבחר על אותם 20 סרטונים, לכן ייתכן שהשיפור המקומי מעט אופטימי. DetA עלה ב-0.216, מול תחזית של עד 0.20. DetRe ירד ב-0.039, בתוך התחזית.')

s = new('התחרות · התוצאה הרשמית', 'שתי הגשות: עם הסף ובלעדיו')
X = (504, 414, 324, 234, 144, 36)
W = (180, 84, 84, 84, 84, 102)
for r, row in enumerate((('הגשה', 'HOTA', 'DetA', 'AssA', 'MOTA', 'מקום'), ('Baseline', '—', '—', '—', '—', '—'), ('עם סף 0.6', '—', '—', '—', '—', '—'))):
    for c, t in enumerate(row):
        y = 112 + (0, 44, 110)[r]
        b = card(s, X[c], y, W[c], 38 if r == 0 else 60, [(t, 15 if r == 0 else 18, ACC if r == 0 else INK, True)], fill=(BG, SAND, PEACH)[r])
        b.name = 'official_%d_%d' % (r, c)
b = card(s, 36, 304, 648, 48, [('להשלמה: ממתין לציונים מ-Codabench', 17, ACC, True)], fill=BG, line=ACC)
b.name = 'official_note'
add(s, 25, '[להשלים אחרי קבלת הציונים.] הגשתי לתחרות פעמיים: פעם בלי הסף ופעם איתו, על כל 98 סרטוני הבדיקה. הציון הרשמי שלי הוא ___, והמקום הוא ___. הסף שינה את הציון ב-___.',
    'Codabench, תחרות 17900 (להשלמה: תאריך ומספר הגשה)', 'טבלת תוצאות רשמיות (להשלמה)', 'תוצאות על 98 סרטוני הבדיקה של התחרות')

s = new('מה לא עבד', 'אותו רחפן, פתאום מספר אחר')
pic(s, MEDIA + '/sw0.png', 444, 104, 240)
pic(s, MEDIA + '/sw1.png', 172, 104, 240)
arrow(s, 417, 191)
text(s, 444, 300, 240, 20, 'פריים 689', size=13, color=MUT, align='c')
text(s, 172, 300, 240, 20, 'פריים 693', size=13, color=MUT, align='c')
card(s, 36, 104, 124, 92, [('0.627', 25, INK, True), ('זיהוי (DetA)', 13, MUT, False)], fill=SAND)
card(s, 36, 204, 124, 92, [('0.398', 25, ACC, True), ('שיוך (AssA)', 13, MUT, False)])
card(s, 36, 326, 648, 38, [('הבעיה העיקרית שנשארה היא השיוך, לא הזיהוי', 17, INK, True)], fill=BG, line=ACC)
add(s, 25, 'אז מה עדיין לא עובד? הנה דוגמה אמיתית מההרצה שלי. אותו רחפן, הפרש של ארבעה פריימים, הוא בכלל כמעט לא זז. המלבן מושלם, אבל המספר התחלף מ-175 ל-173. זה בדיוק מה ש-AssA מודד. וזה גם הגיוני: SiamDT נבנה לרחפן אחד, אז הוא מעולם לא היה צריך להבדיל בין רחפנים זהים.',
    'סרטון L_02, פריימים 689 ו-693, פלט המערכת עם הסף; local_threshold.csv', 'שני פריימים אמיתיים, החלפת זהות', 'ID = המספר שהמערכת נתנה לרחפן · המספרים ממדידה מקומית',
    'היו 6,708 החלפות זהות ב-20 הסרטונים, גם אחרי הסף.')

s = new('הסבר הפער', 'למה התוצאה שונה מהמאמר?')
for i, (a, b, f) in enumerate((('21 במקום 1', 'רחפנים בפריים, בממוצע', PEACH), ('8 פיקסלים', 'צלע חציונית של רחפן בתחרות', SAND),
                               ('36 דקות', 'אימון, מאפס. במאמר: מ-COCO', SAND), ('1 מכל 4', 'פריימים עובדו, השאר הושלמו', PEACH))):
    x, y = (370, 36)[i % 2], (104, 206)[i // 2]
    card(s, x, y, 314, 92, [(a, 27, ACC, True), (b, 15, INK, False)], fill=f)
card(s, 36, 312, 648, 48, [('SA ו-HOTA מודדים דברים שונים, ולכן לא משווים את המספרים', 17, WHITE, True)], fill=DARK)
add(s, 35, 'אז למה זה לא נראה כמו במאמר? קודם כול, אסור להשוות את המספרים ישירות: SA ו-HOTA הם מדדים שונים. אבל אפשר להסביר את הקושי. יש 21 רחפנים במקום אחד. הם קטנטנים, 8 פיקסלים. האימון היה קצר ומאפס, כשהכותבים התחילו ממודל שכבר ראה המון תמונות. ועיבדנו רק פריים אחד מכל ארבעה. לא מדדתי כמה כל גורם תרם לבד.',
    'תיוגי האימון של התחרות; WORKLOG_competition.md; פרטי האימון במאמר', 'ארבעה גורמים במספרים', 'Domain Gap = הבדל בין הדאטה של המאמר לדאטה של התחרות · COCO = מאגר תמונות גדול לאימון מקדים',
    'בדיקה על 2 סרטונים: גם תשובה מושלמת עם דילוג על פריימים מקבלת HOTA של 0.89 ולא 1.')

s = new('אז מה', 'שלושה דברים לקחת הביתה')
for i, (n, a, b) in enumerate((('1', 'לחפש בכל הפריים', 'הרכיב הכי חשוב במאמר: בלעדיו יורדים מ-68.2 ל-55.7'),
                               ('2', 'לדעת לשתוק', 'במדידה המקומית, סף פשוט העלה את HOTA מ-0.397 ל-0.498'),
                               ('3', 'למצוא זה לא מספיק', 'עם הרבה רחפנים, הקושי הוא לזכור מי זה מי'))):
    y = 104 + 86 * i
    box(s, 36, y, 648, 76, PEACH if i % 2 == 0 else SAND)
    text(s, 616, y, 56, 76, n, size=34, bold=True, color=ACC, align='c', rtl=False)
    text(s, 50, y + 6, 556, 64, [(a, 20, INK, True), (b, 15, INK, False)])
add(s, 30, 'שלושה דברים לקחת הביתה. אחד: כשהמטרה קטנה ומהירה, מחפשים בכל התמונה. שתיים: מערכת טובה צריכה לדעת גם לשתוק. סף אחד פשוט שיפר את התוצאה שלי. ושלוש: למצוא רחפן זה רק חצי מהעבודה. כשיש הרבה, הקושי האמיתי הוא לזכור מי זה מי. תודה רבה, אשמח לשאלות.',
    'טבלה VI במאמר; local_threshold.csv', 'שלוש מסקנות', 'HOTA כאן: מדידה מקומית על 20 סרטונים')

# backup
s = new('שקף גיבוי לשאלות', 'איך נבחר הסף 0.6')
cd = CategoryChartData()
cd.categories = ['0', '0.1', '0.2', '0.3', '0.4', '0.5', '0.6', '0.7']
cd.add_series('HOTA', (.3966, .4428, .4529, .4733, .4860, .4937, .4980, .4964))
g = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Pt(36), Pt(100), Pt(648), Pt(262), cd).chart
g.has_legend = g.has_title = False
g.value_axis.visible = g.value_axis.has_major_gridlines = False
g.value_axis.minimum_scale, g.value_axis.maximum_scale = .36, .52
g.category_axis.tick_labels.font.size = Pt(14)
q = g.plots[0].series[0]
q.smooth = False
col(q.format.line.color, ACC)
q.format.line.width = Pt(2.5)
q.marker.format.fill.solid()
col(q.marker.format.fill.fore_color, ACC)
g.plots[0].has_data_labels = True
dl = g.plots[0].data_labels
dl.number_format, dl.number_format_is_linked, dl.position, dl.font.size = '0.000', False, XL_LABEL_POSITION.ABOVE, Pt(13)
add(s, 0, 'לשאלות בלבד. נבדקו שמונה ערכים על 20 סרטוני ה-Validation. הציון עולה עד 0.6 ואז מתחיל לרדת, כי מתחילים למחוק יותר מדי רחפנים אמיתיים. הכלל נקבע מראש: לוקחים את ה-HOTA הגבוה ביותר.',
    'local_threshold.csv', 'גרף HOTA לפי סף', 'ציר אופקי: ערך הסף (0 = Baseline) · ציר אנכי: HOTA, מדידה מקומית. הציר לא מתחיל מ-0', hidden=True)

# ============================ 25-slide version ====================================
D0 = list(DECK)
DECK.clear()


def use(i, say=None, gloss=None, ask=None, **k):
    d = D0[i]
    if say:
        d['say'] = say
    if ask:
        d['ask'] = ask
    d.update(k)
    if gloss:
        wipe(d['s'], lambda x, y, h: 370 < y and x > 40)
        text(d['s'], 60, 373, 600, 18, gloss, size=10.5, color=MUT, align='c')
    if not d['hidden']:
        d['sec'] = max(round(len(d['say'].split()) / 2 + 2), {1: 36, 31: 24}.get(i, 0))
    DECK.append(d)
    return d['s']


def wipe(s, f):
    for h in list(s.shapes):
        if not h.is_placeholder and f(h.left / 12700, h.top / 12700, h):
            h._element.getparent().remove(h._element)


use(0)
use(1)
use(3, 'למה זה מעניין? רחפנים נמצאים היום בכל מקום, והמאמר מזכיר שהם גם יכולים לסכן את הציבור. אז צריך לדעת איפה הם בכל רגע. והרחפן שראינו הוא בסך הכול 11 על 9 פיקסלים. אז מה המשימה? מימין, מישהו מסמן לנו את הרחפן בפריים הראשון. זהו, יותר עזרה לא נקבל. מכאן, בכל פריים, המערכת צריכה להחזיר מלבן סביב הרחפן, או להגיד: אין מטרה. שימו לב, יש כאן רחפן אחד בלבד. זה יהיה חשוב כשנגיע לתחרות.')
CH3 = (('קשה לראות אותו', ((4, 4, 0, 'חצייה תרמית', 81), (4, 9, 1, 'רקע עמוס', 21), (6, 9, 2, 'הסתרה', 12)),
        'למה זה כל כך קשה? קודם כול, קשה לראות אותו. מימין, חצייה תרמית, הקושי הכי נפוץ: המצלמה רואה חום, לא צבע, וכשהרחפן והבניין באותו חום, הוא פשוט נעלם. באמצע, רקע עמוס: המון נקודות חמות שנראות כמו רחפן, והמלבנים הצבעוניים הם עוקבים שקפצו לנקודה הלא נכונה. ומשמאל, הסתרה: עץ מסתיר את הרחפן, והסכנה היא שנתחיל לעקוב אחרי העץ.'),
       ('קשה לנחש איפה הוא יהיה', ((5, 4, 1, 'תנועה מהירה', 52), (5, 9, 0, 'יציאה מהפריים', 31), (6, 4, 2, 'שינוי גודל', 27)),
        'וקשה גם לנחש איפה הוא יהיה. מימין, תנועה מהירה: הרחפן קופץ יותר מ-60 פיקסלים בין שני פריימים, והתמונה נמרחת. באמצע, הוא יוצא מהתמונה וחוזר ממקום אחר לגמרי. ומשמאל, הוא מתקרב ומתרחק, והגודל שלו משתנה.'))
for k, (title, items, say) in enumerate(CH3, 1):
    s = new('הבעיה · למה זה קשה · %d מתוך 2' % k, title)
    for j, (o, pid, fr, name, n) in enumerate(items):
        x = 475 - 219.5 * j
        im = Image.open(MEDIA + '/p%d_%d.png' % (o, pid))
        a, b = ((0, 200), (211, 411), (421, 621))[fr]
        f = io.BytesIO()
        im.crop((0, a, im.width, b)).save(f, 'PNG')
        f.seek(0)
        pic(s, f, x, 112, 209)
        card(s, x, 256, 209, 84, [(name, 21, ACC, True), ('%d מתוך 120 סרטונים' % n, 14, INK, False)], fill=(PEACH, SAND)[j % 2])
    add(s, 0, say, 'איור 6 במאמר; מספר הסרטונים לפי מאפייני הדאטהסט, 120 סרטוני הבדיקה', 'פריים אחד מהמאמר לכל קושי',
        'איור 6 מהמאמר · מלבן ירוק: המיקום האמיתי · אדום: SiamDT · צבעים אחרים: עוקבים אחרים')
s = use(10, 'אז למה עוקבים אחרים נכשלים? רובם מחפשים רק בחלון קטן ליד המקום הקודם. אם הרחפן קפץ, או יצא וחזר, החלון ריק. זה בדיוק מה שראינו בסרטון. והמאמר מוסיף שני דברים: מאגר של 410 סרטונים תרמיים, ועוקב חדש, SiamDT, שמחפש בכל התמונה. בואו נראה איך.',
        'שרטוט להמחשה · Anti-UAV410 = המאגר מהמאמר: 410 סרטונים, מעל 438 אלף מלבנים מסומנים', src='המאמר: תקציר, ודיון על חיפוש מקומי מול גלובלי')
wipe(s, lambda x, y, h: x > 450 and 220 < y < 360)
card(s, 460, 228, 224, 108, [('החידוש: SiamDT', 20, ACC, True), ('מחפש בכל הפריים', 16, INK, True)], fill=SAND)

s = use(12, 'זה התרשים המלא מהמאמר. לא להיבהל, נעבור עליו לאט. משמאל נכנסות שתי תמונות: למעלה הפריים הראשון עם הסימון, למטה הפריים הנוכחי. שתיהן עוברות באותה רשת, Swin, שהופכת כל תמונה לרשימת תכונות שאפשר להשוות. בגלל זה קוראים לזה Siamese, כמו תאומות סיאמיות. מימין יוצא מלבן אחד: הרחפן. את מה שבאמצע נפרק לארבעה חלקים, ובכל שקף מסגרת בתרשים הקטן תראה איפה אנחנו.',
        'Siamese = אותה רשת לשתי התמונות · Swin = הרשת שקוראת את התמונה · R-CNN = רשת שנותנת ציון לכל מועמד',
        'Swin תורמת 1.3 נקודות לעומת ResNet50 (68.2 מול 66.9, טבלה VII). זה לא החידוש של המאמר.')
for i, o in ((14, 8), (15, 9), (16, 10), (17, 11)):
    retext(OLD[o], 2, 'הארכיטקטורה · חלק %d מתוך 4' % (i - 13))
use(14, D0[14]['say'].replace('חלק שני, והכי חשוב', 'חלק ראשון, והכי חשוב'), 'DS-RPN = Dual-Semantic Region Proposal Network, הרשת שמציעה מועמדים · Ablation = ניסוי הסרה')
use(15, D0[15]['say'].replace('חלק שלישי', 'חלק שני'))
use(16, D0[16]['say'].replace('חלק רביעי', 'חלק שלישי'))
use(17)
s = use(19, 'איך יודעים אם עוקב טוב? המדד של המאמר הוא SA, והוא פשוט שאלה בכל פריים. הרחפן נראה? אם כן, הציון הוא IoU: כמה המלבן שלנו חופף למלבן האמיתי. השטח המשותף, חלקי השטח של שניהם יחד. אם הרחפן לא נראה, מצפים מהעוקב להגיד: אין מטרה. אמר, קיבל 1. סימן מלבן בכל זאת, קיבל 0. בסוף עושים ממוצע. ותראו את הכתום למטה: SiamDT אף פעם לא אומר "אין מטרה", אז כשהרחפן נעלם הוא תמיד מקבל 0.',
        'SA = State Accuracy, דיוק המצב · IoU = Intersection over Union, חיתוך חלקי איחוד', D0[18]['ask'])
for h in s.shapes:
    if h.has_text_frame:
        for p in h.text_frame.paragraphs:
            for r in p.runs:
                r.text = r.text.replace('החפיפה בפריים הזה', 'חיתוך חלקי איחוד של המלבנים')
use(20)
cd = CategoryChartData()
cd.categories = ['בלי חיפוש גלובלי (חלק 1)', 'רק "רחפן בכלל?" (חלק 2)', 'רק "הרחפן שלי?" (חלק 2)', 'שתי השאלות (חלק 2)', '"הרחפן שלי?" + סינון (חלק 3)', 'הכול יחד']
cd.add_series('SA', (55.7, 62.9, 63.3, 64.2, 64.9, 68.2))
next(h for h in OLD[14].shapes if h.has_chart).chart.replace_data(cd)
use(21, 'איך יודעים שכל חלק באמת נחוץ? מורידים אותו ומודדים שוב. זה נקרא Ablation. השורה השחורה היא חלק 1: בלי חיפוש בכל הפריים נופלים מ-68.2 ל-55.7. זה הרכיב הכי חשוב. חלק 2: שתי שאלות טובות מאחת. חלק 3: סינון ההסחות מוסיף עוד 1.6 נקודות. ושימו לב, אי אפשר פשוט לחבר את התרומות.')
use(23, 'עד כאן המאמר. עכשיו אני. הרצתי את הקוד במחשב המעבדה על 15 סרטונים, וקיבלתי 62.88, מול 63.29 של הכותבים על אותם סרטונים. כלומר, הקוד עובד. אבל מצאתי בעיה. בתמונה מהמאמר אין רחפן, ובכל זאת כל העוקבים מסמנים משהו. בדקתי אצלי: ב-289 פריימים הרחפן לא היה בתמונה, ואף פעם SiamDT לא אמר "אין מטרה". אפס מתוך 289. מזה נולד הניסוי שלי.',
    'ההרצה שלנו על 15 סרטונים: SA 62.88 · הכותבים על אותם 15 סרטונים: 63.29',
    'למה 62.88 ולא 68.2? כי 68.2 הוא על כל 120 הסרטונים, ואנחנו הרצנו 15. יש שקף גיבוי עם כל הסרטונים.')
s = use(24, 'התחרות נקראת Beyond Strong Baseline, גרסת LTS-P, באתר Codabench. גם כאן רחפנים קטנים בווידאו תרמי, אז הקשר למאמר ברור. אבל תראו את התמונה: 41 רחפנים בפריים אחד! ו-SiamDT נבנה לרחפן אחד. אז היה צריך להתאים אותו: נתנו לכל רחפן תבנית ומספר משלו, ובגלל הזמן עיבדנו כל פריים רביעי והשלמנו את השאר בקו ישר. ויש חוק: מאמנים מאפס, רק על הסרטונים שלהם. חשוב להגיד: ההתאמות האלה הן שלנו, לא של המאמר.',
        'LTS-P = גרסת התחרות · Codabench = אתר לתחרויות מחקר · מעקב אחרי הרבה מטרות נקרא MOT, Multi Object Tracking', D0[25]['ask'])
wipe(s, lambda x, y, h: x > 360 and 190 < y < 366)
card(s, 372, 196, 312, 58, [('98 סרטוני בדיקה', 18, INK, True), ('מאמנים מאפס, רק על הדאטה שלהם', 13.5, INK, False)], fill=SAND)
card(s, 372, 264, 312, 84, [('מה הוספנו כדי להשתתף', 15, ACC, True), ('תבנית ומספר לכל רחפן', 15, INK, False), ('כל פריים רביעי, והשלמה ביניהם', 15, INK, False)])
s = use(26, 'כשיש הרבה רחפנים, צריך לבדוק שני דברים שונים. מימין, זיהוי: האם יש מלבן על כל רחפן? בשרטוט פספסנו אחד, וסימנו אחד מיותר. משמאל, שיוך, ודוגמה אמיתית מההרצה שלי: אותו רחפן, הפרש של ארבעה פריימים, והוא כמעט לא זז. המלבן מושלם, אבל המספר התחלף מ-175 ל-173. המערכת חושבת שזה רחפן אחר.',
        'מימין: שרטוט · משמאל: פריימים אמיתיים מסרטון L_02 · FP = מלבן מיותר · FN = רחפן שפוספס', D0[34]['ask'],
        src='שרטוט לפי הגדרות HOTA; סרטון L_02, פריימים 689 ו-693, פלט המערכת עם הסף', fig='שרטוט זיהוי, ושני פריימים אמיתיים של החלפת זהות')
wipe(s, lambda x, y, h: x < 360 and 100 < y < 285)
pic(s, MEDIA + '/sw0.png', 199, 118, 155)
pic(s, MEDIA + '/sw1.png', 36, 118, 155)
text(s, 199, 248, 155, 18, 'פריים 689', size=13, color=MUT, align='c')
text(s, 36, 248, 155, 18, 'פריים 693', size=13, color=MUT, align='c')
use(27)
use(28)
s = new('הניסוי שלי', 'סף ביטחון: השינוי והתחזית')
card(s, 520, 102, 164, 74, [('מלבן מועמד', 18, INK, True)], fill=SAND)
arrow(s, 494, 130)
card(s, 292, 102, 196, 74, [('כמה בטוח שזה רחפן?', 17, INK, True), ('0 עד 1', 13, MUT, False)])
arrow(s, 266, 111)
arrow(s, 266, 149)
card(s, 36, 102, 224, 34, [('0.6 ומעלה: מדווחים', 15, WHITE, True)], fill=DARK)
card(s, 36, 142, 224, 34, [('מתחת ל-0.6: שותקים', 15, ACC, True)], fill=BG, line=ACC)
text(s, 36, 190, 648, 22, 'התחזית: ננעלה ביומן ב-30.12.2026 בשעה 18:18, לפני הניסוי', size=15, bold=True, color=ACC, align='c')
for x, a, b, c, f in ((472, 'HOTA', '+0.03 עד +0.12', 'הציון הכולל יעלה', PEACH), (254, 'DetA', '+0.07 עד +0.20', 'פחות מלבנים מיותרים', SAND), (36, 'DetRe', '−0.07 עד −0.01', 'נפספס כמה אמיתיים', SAND)):
    card(s, x, 218, 212, 92, [(a, 17, ACC, True), (b, 18, INK, True), (c, 13.5, INK, False)], fill=f)
card(s, 36, 322, 648, 40, [('אותו מודל, אותה הרצה. רק הסף שונה', 17, INK, True)], fill=BG, line=ACC)
add(s, 0, 'זוכרים שהמערכת תמיד מסמנת משהו? אז הוספתי כלל אחד. לכל מלבן יש ציון לשאלה "זה רחפן בכלל?". 0.6 ומעלה, מדווחים. פחות, שותקים. המודל זהה וההרצה זהה, ולכן כל הבדל נובע רק מהסף. לפני שהפעלתי אותו כתבתי תחזית ביומן, עם שעה. ציפיתי שהציון הכולל יעלה, כי יהיו פחות מלבנים מיותרים. וציפיתי גם למחיר: נפספס כמה רחפנים אמיתיים. וביושר: לפני התחזית כבר ראיתי את תוצאות הבסיס, ואת הציונים בפריים אחד.',
    'make_submission.py, הפרמטר tau; WORKLOG_competition.md, רישום מ-30/12/2026 18:18:12', 'תרשים הסף ושלושה כרטיסי תחזית',
    'DetRe = Detection Recall, איזה חלק מהרחפנים האמיתיים נמצא · הסבר על HOTA ו-DetA: בשקפים הקודמים', D0[29]['ask'])
use(31)
use(32)
use(33)
s = use(35, 'אז למה זה לא נראה כמו במאמר? קודם כול, אסור להשוות את המספרים ישירות: SA ו-HOTA הם מדדים שונים. אבל אפשר להסביר את הקושי. יש 21 רחפנים במקום אחד. הם קטנטנים, 8 פיקסלים. האימון היה קצר ומאפס, כשהכותבים התחילו ממודל שכבר ראה המון תמונות. ועיבדנו רק פריים אחד מכל ארבעה. ומה הכי חלש? השיוך. וזה הגיוני: SiamDT נבנה לרחפן אחד, אז הוא לא היה צריך להבדיל בין רחפנים זהים. לא מדדתי כמה כל גורם תרם לבד.',
        'לא משווים SA ל-HOTA, אלה מדדים שונים · Domain Gap = הבדל בין מאגרי הנתונים · COCO = מאגר תמונות לאימון מקדים')
wipe(s, lambda x, y, h: 305 < y < 366)
card(s, 36, 312, 648, 48, [('החלק החלש הוא השיוך: AssA 0.398 מול DetA 0.627, במדידה המקומית', 17, WHITE, True)], fill=DARK)
use(36)
use(37)
use(22, hidden=True)
retext(OLD[15], 2, 'שקף גיבוי לשאלות')

# ============================ 27 slides, 15 minutes: full speech + language pass ====
DECK.insert(2, D0[2])
DECK.insert(12, D0[18])


def title(n, t, idx=101):
    ph = next(h for h in DECK[n - 1]['s'].placeholders if h.placeholder_format.idx == idx)
    p = ph.text_frame.paragraphs[0]
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    for r in runs(p, t, True):
        r.font.size, r.font.bold = Pt(26 if idx == 101 else 12), True
        col(r.font.color, INK if idx == 101 else ACC)


def fix(n, a, b):
    """replace wording inside one slide (single run)"""
    hit = 0
    for h in DECK[n - 1]['s'].shapes:
        if h.has_text_frame:
            for p in h.text_frame.paragraphs:
                for r in p.runs:
                    if a in r.text:
                        r.text = r.text.replace(a, b)
                        hit += 1
    assert hit, (n, a)


title(4, 'המשימה: לעקוב אחרי רחפן אחד')
title(5, 'קשה לראות את הרחפן')
title(6, 'קשה לנחש איפה הרחפן יהיה')
title(14, 'איך מודדים במאמר · שלב 2', 100)
title(16, 'מסירים רכיב, ובודקים כמה הציון יורד')
title(17, 'החיסרון שמצאתי', 100)
title(19, 'שתי שאלות: איפה הרחפנים, ומי זה מי?')
title(24, 'הזיהוי השתפר מאוד, השיוך כמעט לא')
fix(4, 'מלבן או היעדר מטרה', 'מלבן, או "אין מטרה"')
fix(22, 'שותקים', 'לא מדווחים')
fix(22, 'נפספס כמה אמיתיים', 'נפספס כמה רחפנים')
fix(27, 'לדעת לשתוק', 'לדעת לא לדווח')

SAY = {
1: 'שלום לכולם, אני נועה. היום אספר לכם איך מוצאים נקודה קטנה מאוד בתוך סרטון, ואיך לא מאבדים אותה. המאמר שלי נקרא Anti-UAV410, הוא פורסם ב-2024 בכתב העת IEEE TPAMI, והשיטה שהוא מציע נקראת SiamDT.',
2: 'לפני שאני מסבירה, בואו נסתכל. ארבעה עוקבים מקבלים את אותו סרטון. למעלה רואים את התמונה המלאה, ולמטה את אותו מקום בהגדלה. מסגרת ירוקה אומרת שהעוקב נמצא על הרחפן, ומסגרת אדומה אומרת שהוא איבד אותו. שימו לב מה קורה אחרי פחות משנייה: כולם מאבדים אותו. ועכשיו חפשו מי מבין הארבעה מוצא אותו שוב. זה SiamDT.',
3: 'למה זה מעניין? רחפנים נמצאים היום בכל מקום: בצילום, בניטור הסביבה ועוד. אבל המאמר מזכיר שהם יכולים גם לסכן את הציבור. כדי להתמודד עם רחפן כזה, צריך לדעת איפה הוא נמצא בכל רגע. והבעיה היא שהוא רחוק מאוד מהמצלמה. בסרטון שראינו, הרחפן כולו הוא 11 על 9 פיקסלים. אין לו צבע, כי זו מצלמה תרמית, וכמעט אין לו צורה.',
4: 'אז מה בדיוק המשימה? מימין, מישהו מסמן לנו את הרחפן בפריים הראשון. זו כל העזרה שנקבל. מכאן, בכל פריים, המערכת צריכה להחזיר מלבן סביב הרחפן, או לומר: אין מטרה. משמאל רואים פלט אמיתי של SiamDT. למשימה הזאת קוראים Single Object Tracking, כי יש רק רחפן אחד, וידוע מראש מי הוא. תזכרו את זה, כי בתחרות המצב יהיה אחר לגמרי.',
5: 'למה זה כל כך קשה? קודם כול, קשה לראות את הרחפן. מימין, חצייה תרמית, הקושי הנפוץ ביותר, ב-81 מתוך 120 סרטוני הבדיקה. המצלמה רואה חום ולא צבע, ולכן כשהרחפן והבניין באותו חום, הרחפן כמעט נעלם. באמצע, רקע עמוס: יש המון נקודות חמות שנראות כמו רחפן, והמלבנים הצבעוניים הם עוקבים שקפצו לנקודה הלא נכונה. ומשמאל, הסתרה: עץ מסתיר את הרחפן, והסכנה היא שהעוקב יתחיל לעקוב אחרי העץ.',
6: 'וגם כשרואים את הרחפן, קשה לנחש איפה הוא יהיה ברגע הבא. מימין, תנועה מהירה: הרחפן קופץ יותר מ-60 פיקסלים בין פריים לפריים, והתמונה נמרחת. באמצע, הרחפן יוצא מהתמונה וחוזר במקום אחר. ומשמאל, הוא מתקרב ומתרחק, ולכן הגודל שלו משתנה, וצריך להתאים את המלבן כל הזמן.',
7: 'אז למה עוקבים אחרים נכשלים? רובם מניחים שהמטרה לא זזה הרבה, ולכן הם מחפשים רק בחלון קטן, סביב המקום הקודם. אבל אם הרחפן קפץ, או יצא וחזר, החלון ריק. העוקב ממשיך לחפש במקום הלא נכון, וזה מה שראינו בסרטון. המאמר מוסיף שני דברים: מאגר של 410 סרטונים תרמיים, עם יותר מ-438 אלף מלבנים מסומנים, ועוקב חדש, SiamDT, שמחפש בכל התמונה. בואו נראה איך הוא עובד.',
8: 'זה התרשים המלא מהמאמר. הוא נראה מסובך, אבל נעבור עליו לאט. משמאל נכנסות שתי תמונות: למעלה הפריים הראשון, עם הסימון, ולמטה הפריים הנוכחי. שתיהן עוברות באותה רשת, Swin, שהופכת כל תמונה למפת מאפיינים שאפשר להשוות. לכן קוראים לזה Siamese, כמו תאומים סיאמיים: שתי תמונות, רשת אחת. מימין יוצא מלבן אחד, הרחפן. את מה שבאמצע נפרק לארבעה חלקים, ובכל שקף תרשים קטן למעלה יראה לכם איפה אנחנו.',
9: 'חלק ראשון, והחשוב ביותר: מאיפה מגיעים המועמדים. מהפריים הראשון שומרים שני דברים: את הרחפן עצמו, זו התבנית, בירוק, וגם כתמים ברקע שדומים לו, אלה ההסחות, בסגול. בפריים הנוכחי הרשת מציעה בערך אלף מקומות שאולי יש בהם רחפן, בצהוב. היא עדיין לא מחליטה, רק מציעה. והחידוש: היא מחפשת בכל התמונה, ולא בחלון קטן. לכן גם אם הרחפן קפץ, יש סיכוי למצוא אותו.',
10: 'חלק שני: יש לנו אלף מועמדים, וצריך לתת להם ציון. SiamDT שואל על כל מועמד שתי שאלות. הראשונה: האם זה הרחפן שלי? כלומר, האם הוא דומה לתבנית. השנייה: האם זה רחפן בכלל? למה צריך שתיים? כי אם הרחפן הסתובב, הוא כבר לא דומה לתבנית, אבל הוא עדיין נראה כמו רחפן. כך טעות בשאלה אחת לא מפילה את כל המעקב. תזכרו את השאלה השנייה, כי עליה בניתי את הניסוי שלי.',
11: 'חלק שלישי: זוכרים את ההסחות ששמרנו? עכשיו משתמשים בהן. כל מועמד מוביל מושווה גם להסחות. אם הוא דומה לחלון חם שכבר הכרנו, הציון שלו יורד. זה החידוש: עוקב רגיל זוכר רק איך נראית המטרה, ו-SiamDT זוכר גם מה איננו המטרה. התרומה של החלק הזה היא 1.6 נקודות.',
12: 'והחלק הרביעי: מחברים הכול. לכל מועמד יש ציון מהשאלות. אם הוא דומה להסחה, מורידים לו. אם שתי השאלות מצביעות על אותו מקום, מוסיפים לו בונוס, כי שתי תשובות שמסכימות הן סימן טוב. המועמד עם הציון הגבוה ביותר הוא הרחפן. ואם המערכת בטוחה מאוד, היא גם מעדכנת מעט את התבנית. שימו לב לנקודה חשובה: תמיד יש מועמד עם הציון הגבוה ביותר, גם כשאין רחפן בתמונה. לזה נחזור.',
13: 'איך יודעים אם עוקב טוב? מתחילים במדד פשוט, IoU. המלבן השחור הוא המקום שבו הרחפן באמת נמצא, והכתום הוא מה שהעוקב סימן. לוקחים את השטח המשותף, ומחלקים בשטח הכולל של שניהם. 0 פירושו שהם לא נוגעים, ו-1 פירושו חפיפה מושלמת. ברחפן כל כך קטן, גם טעות של כמה פיקסלים מורידה מאוד את הציון.',
14: 'המדד הראשי של המאמר הוא SA. בכל פריים שואלים: האם הרחפן נראה? אם כן, הציון הוא ה-IoU שראינו. אם לא, העוקב צריך לומר: אין מטרה. אם אמר, הוא מקבל 1, ואם סימן מלבן בכל זאת, הוא מקבל 0. משמאל זו אותה שאלה, כתובה כנוסחה: v אומר אם הרחפן נראה, ו-p אומר אם העוקב הודיע שאין מטרה. בסוף עושים ממוצע. ושימו לב לכתום למטה: SiamDT אף פעם לא אומר "אין מטרה", ולכן כשהרחפן נעלם הוא תמיד מקבל 0.',
15: 'והתוצאה: SiamDT במקום הראשון, עם SA של 68.2 על 120 סרטוני הבדיקה. אבל הסתכלו על הצבעים. שלושת הראשונים, בכתום, מחפשים בכל התמונה, והאפורים מחפשים בחלון קטן. וביושר: הפער מהמקום השני הוא פחות מ-2 נקודות, והמאמר עצמו קורא לזה שיפור קל.',
16: 'איך יודעים שכל חלק באמת נחוץ? מסירים אותו ומודדים שוב. לזה קוראים Ablation. השורה השחורה היא חלק 1: בלי חיפוש בכל הפריים הציון יורד מ-68.2 ל-55.7. זו הירידה הגדולה ביותר, ולכן זה הרכיב החשוב ביותר. חלק 2: שתי השאלות יחד נותנות 64.2, יותר מכל אחת לבד. וחלק 3: סינון ההסחות מעלה מ-63.3 ל-64.9. אי אפשר פשוט לחבר את התרומות, כי הרכיבים משפיעים זה על זה.',
17: 'עד כאן המאמר, ומכאן העבודה שלי. הרצתי את הקוד במחשב המעבדה על 15 סרטונים, וקיבלתי 62.88, לעומת 63.29 של הכותבים על אותם סרטונים. כלומר, הצלחתי לשחזר. אבל מצאתי חיסרון. בתמונה הזאת מהמאמר אין רחפן, ובכל זאת כל העוקבים מסמנים משהו. בדקתי את זה בהרצה שלי: ב-289 פריימים הרחפן לא היה בתמונה, ו-SiamDT לא אמר "אין מטרה" אפילו פעם אחת. 0 מתוך 289. מכאן נולד הניסוי שלי.',
18: 'התחרות שבה השתתפתי נקראת Beyond Strong Baseline, בגרסת LTS-P, באתר Codabench. הקשר למאמר ברור: גם כאן יש רחפנים קטנים בסרטונים תרמיים. אבל הסתכלו על התמונה: 41 רחפנים בפריים אחד! ו-SiamDT נבנה לרחפן אחד. לכן התאמנו אותו: לכל רחפן יש תבנית ומספר משלו, ובגלל מגבלת זמן עיבדנו כל פריים רביעי, והשלמנו את השאר בקו ישר. לפי הכללים מאמנים את המודל מאפס, רק על הנתונים של התחרות. חשוב לי להדגיש שההתאמות האלה הן שלנו, ולא של המאמר.',
19: 'כשיש הרבה רחפנים, צריך לבדוק שני דברים שונים. מימין, זיהוי: האם יש מלבן על כל רחפן? בשרטוט פספסנו רחפן אחד, וסימנו מלבן אחד מיותר. משמאל, שיוך, עם דוגמה אמיתית מההרצה שלי: אותו רחפן, בהפרש של ארבעה פריימים, והוא כמעט לא זז. המלבן מדויק, אבל המספר שלו התחלף מ-175 ל-173. המערכת חושבת שזה רחפן אחר.',
20: 'המדד שקובע את הדירוג הוא HOTA, והוא מחבר את שתי השאלות. DetA בודק זיהוי: כמה רחפנים מצאנו, מתוך כל מה שמצאנו, סימנו לחינם או פספסנו. AssA בודק שיוך: בכמה מהפריימים כל רחפן שמר על המספר שלו. מכפילים את שניהם ומוציאים שורש. לכן אי אפשר להצליח רק באחד מהם: מערכת שמוצאת הכול אבל מבלבלת בין הרחפנים תקבל ציון נמוך. כל הערכים בין 0 ל-1, וגבוה יותר זה טוב יותר.',
21: 'יש עוד שני מדדים, בקצרה. MOTA סופר טעויות: פספוסים, מלבנים מיותרים והחלפות מספר. מחלקים במספר הרחפנים האמיתיים, ומורידים מ-1. אם יש יותר טעויות מרחפנים, הציון אפילו שלילי. IDF1 מתמקד בזהות: עד כמה כל רחפן קיבל לאורך הסרטון את המספר הנכון שלו.',
22: 'זוכרים שהמערכת תמיד מסמנת משהו? הוספתי כלל אחד, סף ביטחון. לכל מלבן יש ציון לשאלה "האם זה רחפן בכלל?". אם הציון הוא 0.6 ומעלה, מדווחים. אם הוא נמוך יותר, לא מדווחים. המודל זהה וההרצה זהה, ולכן כל הבדל נובע רק מהסף. לפני שהפעלתי אותו רשמתי תחזית ביומן, עם תאריך ושעה. ציפיתי שהציון הכולל יעלה, כי יהיו פחות מלבנים מיותרים. ציפיתי גם למחיר: נפספס כמה רחפנים אמיתיים. וביושר: כשכתבתי את התחזית כבר ראיתי את תוצאות הבסיס, ואת ציוני הביטחון בפריים אחד.',
23: 'בואו נראה את זה בפעולה, על אותו סרטון. משמאל בלי הסף, ומימין עם הסף. למעלה כתוב כמה מלבנים המערכת סימנה, וכמה רחפנים יש באמת. בתמונת הפתיחה יש 15 רחפנים. בלי הסף יש 37 מלבנים: חלקם כפולים על אותו רחפן, וחלקם, למטה, על רקע ריק. עם הסף נשארו 15 בלבד. זה סרטון שבו הסף עובד יפה. ומה קרה בתחרות?',
24: 'אלה התוצאות על 20 סרטונים ששמרנו בצד ולא השתמשנו בהם באימון. HOTA עלה מ-0.397 ל-0.498, בתוך הטווח שחזיתי. רוב השיפור הגיע מהזיהוי: DetA עלה מ-0.412 ל-0.627, קצת יותר ממה שציפיתי. נעלמו כ-90 אחוז מהמלבנים המיותרים, והמחיר היה כ-7 אחוז מהזיהויים הנכונים. לעומת זאת, AssA כמעט לא השתנה. וזה הגיוני: הסף מוחק מלבנים, אבל הוא לא מתקן מספרים שהתחלפו. חשוב לומר: זו מדידה שלי, ולא הציון הרשמי.',
26: 'אז למה התוצאה שונה מהמאמר? קודם כול, אסור להשוות את המספרים ישירות, כי SA ו-HOTA מודדים דברים שונים. אבל אפשר להסביר למה המשימה קשה יותר. בממוצע יש כ-21 רחפנים בפריים, במקום אחד. הם קטנים מאוד, עם צלע של כ-8 פיקסלים. האימון שלי היה קצר ומאפס, והכותבים התחילו ממודל שכבר אומן על מאגר תמונות גדול. ועיבדנו רק פריים אחד מכל ארבעה. החלק החלש הוא השיוך, וזה מתאים: SiamDT נבנה לרחפן אחד, ולא היה צריך להבדיל בין רחפנים דומים. לא מדדתי כמה כל גורם תרם בנפרד.',
27: 'שלושה דברים לקחת הביתה. ראשון: כשהמטרה קטנה ומהירה, כדאי לחפש בכל התמונה. זה הרכיב החשוב ביותר במאמר. שני: מערכת טובה צריכה גם לדעת מתי לא לדווח. במדידה שלי, סף אחד פשוט שיפר את הציון. ושלישי: למצוא רחפן זו רק חצי מהעבודה. כשיש הרבה רחפנים, הקושי הוא לזכור מי זה מי, ואת זה הייתי מנסה לשפר בהמשך. תודה רבה, אשמח לשאלות.',
}
for n, say in SAY.items():
    d = DECK[n - 1]
    assert not d['hidden'], n
    d['say'] = say
    d['sec'] = max(round(len(say.split()) / 2 + 2), {2: 42, 23: 30}.get(n, 0))
DECK[24]['sec'] = 25

# ============================ official results =====================================
s = DECK[24]['s']
title(25, 'הציון הרשמי: הסף שיפר את HOTA')
wipe(s, lambda x, y, h: True)
K, Y0 = 440, 334
box(s, 214, Y0 - .46948 * K, 146, .09 * K, PEACH, ACC, SH.RECTANGLE, 1, True)
box(s, 76, Y0 - .34948 * K, 96, .34948 * K, GRAY, None, SH.RECTANGLE)
box(s, 239, Y0 - .45655 * K, 96, .45655 * K, ACC, None, SH.RECTANGLE)
text(s, 76, Y0 - .34948 * K + 6, 96, 28, '0.349', size=21, bold=True, color=WHITE, align='c', rtl=False)
text(s, 239, Y0 - .45655 * K + 8, 96, 28, '0.457', size=21, bold=True, color=WHITE, align='c', rtl=False)
box(s, 50, Y0, 320, 1.2, GRAY, None, SH.RECTANGLE)
text(s, 64, Y0 + 5, 120, 22, 'Baseline', size=15, bold=True, align='c')
text(s, 227, Y0 + 5, 120, 22, 'עם סף 0.6', size=15, bold=True, align='c')
text(s, 364, Y0 - .46948 * K, 62, .09 * K, ['טווח', 'התחזית'], size=13, color=ACC, bold=True, align='c')
card(s, 440, 102, 244, 88, [('+0.107', 32, ACC, True), ('HOTA, בתוך התחזית', 15, INK, True)])
card(s, 440, 200, 244, 74, [('מקום 17 מתוך 19', 21, INK, True), ('הגשת ה-Baseline', 14, MUT, False)], fill=SAND)
b = card(s, 440, 284, 244, 74, [('עם הסף', 15, INK, True), ('הדירוג המעודכן יתווסף', 14, MUT, False)], fill=BG, line=ACC)
b.name = 'rank_experiment'
text(s, 60, 373, 600, 18, 'תוצאות רשמיות מ-Codabench על 98 סרטוני הבדיקה · הגשות 1210730 ו-1210735, 30.12.2026', size=10.5, color=MUT, align='c')
DECK[24].update(
    say='ועכשיו הציון הרשמי, על כל 98 סרטוני הבדיקה של התחרות. הגשתי פעמיים, פעם בלי הסף ופעם איתו. HOTA עלה מ-0.349 ל-0.457, עלייה של 0.107. האזור המסומן הוא הטווח שחזיתי מראש, והתוצאה נמצאת בתוכו. ההגשה הראשונה הגיעה למקום 17 מתוך 19. זה לא מקום גבוה, אבל המטרה הייתה לבדוק השערה. וחשוב: את הסף בחרתי על סרטונים אחרים, ובכל זאת השיפור כמעט זהה לזה שמדדתי בעצמי.',
    src='Codabench, תחרות 17900, משתמשת noalevi, הגשות 1210730 (18:45) ו-1210735 (18:50), 30/12/2026',
    fig='עמודות HOTA רשמי לפני ואחרי, עם טווח התחזית',
    ask='למה MOTA של ה-Baseline שלילי (-0.120)? כי היו יותר טעויות מרחפנים אמיתיים. המערכת סימנה כ-1.8 מלבנים על כל רחפן אמיתי. יש שקף גיבוי עם כל המדדים. האם הדירוג השתנה עם הסף? להשלים כשיתקבל.')
DECK[23]['say'] = 'אלה התוצאות שמדדתי בעצמי, על 20 סרטונים ששמרנו בצד ולא השתמשנו בהם באימון. HOTA עלה מ-0.397 ל-0.498, ורוב השיפור הגיע מהזיהוי, DetA. נעלמו כ-90 אחוז מהמלבנים המיותרים, והמחיר היה כ-7 אחוז מהזיהויים הנכונים. לעומת זאת, AssA כמעט לא השתנה. וזה הגיוני: הסף מוחק מלבנים, אבל הוא לא מתקן מספרים שהתחלפו. זו מדידה שלי. ומה אמרה התחרות?'
DECK[25]['ask'] = (DECK[25]['ask'] or '') + ' בציון הרשמי של ה-Baseline הזיהוי והשיוך חלשים כמעט באותה מידה: DetA 0.343, AssA 0.363. הסף מטפל בעיקר בזיהוי, ולכן אחריו השיוך נשאר החלק החלש, לפי המדידה המקומית.'
fix(27, 'במדידה המקומית, סף פשוט העלה את ', 'בתחרות, סף פשוט העלה את ')
fix(27, '0.397', '0.349')
fix(27, '0.498', '0.457')
wipe(DECK[26]['s'], lambda x, y, h: 370 < y)
text(DECK[26]['s'], 60, 373, 600, 18, 'HOTA = המדד הקובע בתחרות, ציונים רשמיים · 68.2 ו-55.7 = SA מהמאמר', size=10.5, color=MUT, align='c')
DECK[26]['say'] = DECK[26]['say'].replace('במדידה שלי, סף אחד פשוט שיפר את הציון.', 'סף אחד פשוט שיפר את הציון הרשמי בכ-30 אחוז.')
DECK[26]['src'] = 'טבלה VI במאמר; ציונים רשמיים מ-Codabench'
for i in (23, 24, 26):
    DECK[i]['sec'] = round(len(DECK[i]['say'].split()) / 2 + 2)
s = new('שקף גיבוי לשאלות', 'כל המדדים הרשמיים, ולמה MOTA שלילי')
rows = [('מדד', 'Baseline', 'עם סף 0.6'), ('HOTA', '0.349', '0.457'), ('DetA', '0.343', 'טרם'), ('AssA', '0.363', 'טרם'), ('MOTA', '−0.120', 'טרם'), ('IDF1', '0.371', 'טרם'), ('DetRe', '0.679', 'טרם'), ('DetPr', '0.375', 'טרם')]
for r, row in enumerate(rows):
    y = 98 + 33.5 * r
    if r:
        box(s, 372, y, 312, 30, SAND if r % 2 else PEACH, None, SH.RECTANGLE)
    for x, w, v in ((584, 100, row[0]), (478, 106, row[1]), (372, 106, row[2])):
        text(s, x, y, w, 30, v, size=14, bold=r == 0 or x == 584, color=ACC if r == 0 else (MUT if v == 'טרם' else INK), align='c', rtl=r == 0 or v == 'טרם')
card(s, 36, 102, 314, 116, [('1.8 מלבנים', 30, ACC, True), ('על כל רחפן אמיתי, ב-Baseline', 15, INK, True)])
card(s, 36, 230, 314, 132, [('יותר טעויות מרחפנים', 18, INK, True), ('לכן MOTA יורד מתחת ל-0', 15, INK, False), ('הסף מחק 51% מהשורות שהוגשו', 15, INK, False)], fill=SAND)
add(s, 0, 'לשאלות בלבד. MOTA הוא 1 פחות הטעויות חלקי מספר הרחפנים האמיתיים. ב-Baseline המערכת סימנה בערך 1.8 מלבנים על כל רחפן אמיתי, ולכן היו יותר טעויות מרחפנים, והציון שלילי. זה לא אומר שהיא לא מוצאת רחפנים: DetRe הוא 0.679. היא פשוט מסמנת יותר מדי.',
    'Codabench, הגשה 1210730. היחס 1.8 = DetRe חלקי DetPr (0.679 / 0.375). שורות: 2,722,741 לעומת 1,323,965', 'טבלת מדדים רשמיים', 'טרם = המדד עוד לא התקבל · DetPr = Detection Precision, איזה חלק מהמלבנים נכון · DetRe = איזה חלק מהרחפנים נמצא', hidden=True)

# ============================ full official results ================================
# prediction slide: all four locked predictions
s = DECK[21]['s']
wipe(s, lambda x, y, h: 212 < y < 315)
for i, (a, b, c, f) in enumerate((('HOTA', '+0.03 עד +0.12', 'הציון הכולל יעלה', PEACH), ('DetA', '+0.07 עד +0.20', 'פחות מיותרים', SAND),
                                  ('MOTA', '+0.35 עד +0.65', 'פחות טעויות', SAND), ('DetRe', '−0.07 עד −0.01', 'נפספס כמה רחפנים', SAND))):
    card(s, 528 - 164 * i, 218, 156, 92, [(a, 17, ACC, True), (b, 15.5, INK, True), (c, 13, INK, False)], fill=f)
# official slide first, then the official metrics; the local measurement becomes a backup slide
local, off = DECK[23], DECK[24]
s = off['s']
wipe(s, lambda x, y, h: x > 430 and 195 < y < 365)
card(s, 440, 200, 244, 74, [('עלייה של 30.6%', 21, INK, True), ('ביחס ל-Baseline', 14, MUT, False)], fill=SAND)
card(s, 440, 284, 244, 74, [('מקום 17 מתוך 19', 21, INK, True), ('בשתי ההגשות', 14, MUT, False)], fill=SAND)
off['say'] = 'זה הציון הרשמי, על כל 98 סרטוני הבדיקה של התחרות. הגשתי פעמיים, פעם בלי הסף ופעם איתו. HOTA עלה מ-0.349 ל-0.457, עלייה של כ-30 אחוז. האזור המסומן הוא הטווח שחזיתי מראש, והתוצאה נמצאת בתוכו. הדירוג נשאר מקום 17 מתוך 19: השיפור גדול, אבל הוא עוד לא מספיק כדי לעקוף את מי שמעליי. וחשוב: את הסף בחרתי על סרטונים אחרים, כך שהוא לא הותאם לסרטוני התחרות.'
off['ask'] = 'למה הדירוג לא השתנה? הפער מהמקומות שמעליי גדול יותר מהשיפור. בצילום של טבלת הדירוג מ-30.12 המשתתף שמעליי היה עם HOTA של 0.531. מה היה השיפור במדידה המקומית? 0.101, כמעט זהה. יש שקף גיבוי.'

s = new('הניסוי שלי · מה יצא', 'הזיהוי השתפר מאוד, השיוך כמעט לא')
cd = CategoryChartData()
cd.categories = ['HOTA', 'DetA', 'AssA', 'MOTA']
cd.add_series('Baseline', (.34948, .34347, .36254, -.11956))
cd.add_series('עם סף 0.6', (.45655, .55641, .38174, .63799))
g = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(36), Pt(98), Pt(400), Pt(264), cd).chart
g.has_legend, g.legend.position, g.legend.include_in_layout = True, XL_LEGEND_POSITION.TOP, False
g.legend.font.size = Pt(14)
g.value_axis.visible = g.value_axis.has_major_gridlines = False
g.value_axis.minimum_scale, g.value_axis.maximum_scale = -.2, .75
g.category_axis.tick_labels.font.size, g.category_axis.tick_labels.font.bold = Pt(15), True
g.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
g.category_axis.format.line.color.rgb = GRAY
pl = g.plots[0]
pl.gap_width, pl.overlap, pl.has_data_labels = 50, -6, True
pl.data_labels.number_format, pl.data_labels.number_format_is_linked = '0.000', False
pl.data_labels.font.size, pl.data_labels.position = Pt(13), XL_LABEL_POSITION.OUTSIDE_END
for q, c in zip(pl.series, (GRAY, ACC)):
    q.format.fill.solid()
    q.invert_if_negative = False
    col(q.format.fill.fore_color, c)
text(s, 450, 100, 234, 24, 'התחזית מול התוצאה', size=15, bold=True, color=ACC, align='c')
for i, (m, v, r, f) in enumerate((('HOTA', '+0.107', 'בטווח', PEACH), ('DetA', '+0.213', 'מעל הטווח', SAND), ('MOTA', '+0.758', 'מעל הטווח', SAND), ('DetRe', '−0.053', 'בטווח', PEACH))):
    y = 128 + 46 * i
    box(s, 450, y, 234, 40, f)
    text(s, 616, y, 62, 40, m, size=15, bold=True, align='c', rtl=False)
    text(s, 544, y, 70, 40, v, size=16, bold=True, color=ACC, align='c', rtl=False)
    text(s, 456, y, 86, 40, r, size=13.5, align='c')
card(s, 450, 316, 234, 44, [('הכיוון נכון ב-4 מתוך 4', 15, INK, True)], fill=BG, line=ACC)
DECK[23] = off
del DECK[24]
hid = [d for d in DECK if d['hidden']]
del DECK[-len(hid):]
gap, concl = DECK[24], DECK[25]
del DECK[24:]
add(s, 0, 'ומאיפה הגיע השיפור? מהזיהוי. DetA עלה ב-0.213, ו-AssA, השיוך, כמעט לא השתנה. זה הגיוני: הסף מוחק מלבנים, אבל הוא לא מתקן מספרים שהתחלפו. MOTA היה אפילו שלילי, כי ב-Baseline היו יותר טעויות מרחפנים, והסף הפך אותו לחיובי. ומה עם התחזית? הכיוון היה נכון בכל ארבעת המדדים. ב-HOTA וב-DetRe פגעתי בטווח, וב-DetA וב-MOTA השיפור היה גדול ממה שציפיתי. היה גם מחיר: מצאנו קצת פחות רחפנים.',
    'Codabench, הגשות 1210730 ו-1210735, 30/12/2026; התחזית: WORKLOG_competition.md, 18:18', 'גרף מדדים רשמיים, וטבלת תחזית מול תוצאה', 'תוצאות רשמיות על 98 סרטוני הבדיקה · DetRe = איזה חלק מהרחפנים האמיתיים נמצא',
    'למה טעיתי בטווח של DetA ו-MOTA? הנחתי שהסף ימחק 60 עד 95 אחוז מהמיותרים, אבל התחזית חושבה מה-Baseline המקומי, ובתחרות ה-Baseline היה חלש יותר, כך שהיה יותר מה לתקן. זה הסבר סביר, לא דבר שבדקתי.')
DECK += [gap, concl]
s = gap['s']
wipe(s, lambda x, y, h: 305 < y < 366)
card(s, 36, 312, 648, 48, [('החלק החלש הוא השיוך: AssA 0.382 לעומת DetA 0.556', 17, WHITE, True)], fill=DARK)
gap['ask'] = 'איך יודעים שהשיוך הוא החלק החלש? בציון הרשמי עם הסף, DetA הוא 0.556 ו-AssA רק 0.382. לפני הסף שניהם היו חלשים: 0.343 ו-0.363. בדיקה על 2 סרטונים הראתה שגם תשובה מושלמת עם דילוג על פריימים מקבלת HOTA של 0.89 ולא 1.'
for d in (off, gap, concl, DECK[24]):
    d['sec'] = round(len(d['say'].split()) / 2 + 2)
# backups
s = local['s']
ph = next(h for h in s.placeholders if h.placeholder_format.idx == 100)
local.update(hidden=True, sec=0, say='לשאלות בלבד. אלה התוצאות שמדדתי בעצמי על 20 סרטוני Validation, לפני ההגשה. HOTA עלה מ-0.397 ל-0.498, שיפור של 0.101, כמעט כמו בציון הרשמי.')
full = hid.pop()
DECK += hid + [local, full]
title(len(DECK) - 1, 'שקף גיבוי לשאלות', 100)
title(len(DECK) - 1, 'המדידה המקומית: 20 סרטונים')
title(len(DECK), 'כל המדדים הרשמיים')
s = full['s']
wipe(s, lambda x, y, h: True)
rows = [('מדד', 'Baseline', 'עם סף', 'שינוי')] + [(m, a, b, c) for m, a, b, c in (
    ('HOTA', '0.349', '0.457', '+0.107'), ('DetA', '0.343', '0.556', '+0.213'), ('AssA', '0.363', '0.382', '+0.019'), ('MOTA', '−0.120', '0.638', '+0.758'),
    ('IDF1', '0.371', '0.522', '+0.152'), ('DetRe', '0.679', '0.626', '−0.053'), ('DetPr', '0.375', '0.707', '+0.332'), ('AssPr', '0.505', '0.605', '+0.100'), ('LocA', '0.782', '0.795', '+0.012'))]
for r, row in enumerate(rows):
    y = 96 + 27 * r
    if r:
        box(s, 300, y, 384, 24.5, SAND if r % 2 else PEACH, None, SH.RECTANGLE)
    for x, v in zip((588, 492, 396, 300), row):
        text(s, x, y, 96, 24.5, v, size=13.5, bold=r == 0 or x == 588, color=ACC if r == 0 or x == 300 else INK, align='c', rtl=r == 0)
card(s, 36, 100, 246, 124, [('1.8 ← 0.9', 28, ACC, True), ('מלבנים על כל רחפן אמיתי', 15, INK, True), ('לפני הסף ואחריו', 13, MUT, False)])
wipe(s, lambda x, y, h: h.has_text_frame and '1.8' in h.text_frame.text)
text(s, 46, 104, 226, 116, [('מ-1.8 ל-0.9', 28, ACC, True), ('מלבנים על כל רחפן אמיתי', 15, INK, True), ('לפני הסף ואחריו', 13, MUT, False)], align='c')
card(s, 36, 236, 246, 128, [('למה MOTA היה שלילי?', 16, INK, True), ('היו יותר טעויות מרחפנים', 14.5, INK, False), ('ולכן הציון ירד מתחת ל-0', 14.5, INK, False)], fill=SAND)
text(s, 60, 373, 600, 18, 'DetPr = איזה חלק מהמלבנים נכון · AssPr = דיוק השיוך · LocA = כמה המלבנים הנכונים מדויקים', size=10.5, color=MUT, align='c')
full.update(say='לשאלות בלבד. DetPr עלה מ-0.375 ל-0.707, כלומר הרבה יותר מהמלבנים נכונים. DetRe ירד מ-0.679 ל-0.626, וזה המחיר: גם כמה רחפנים אמיתיים נמחקו. MOTA היה שלילי כי ב-Baseline המערכת סימנה בערך 1.8 מלבנים על כל רחפן אמיתי, ולכן היו יותר טעויות מרחפנים.',
            src='Codabench, הגשות 1210730 ו-1210735. מלבנים לכל רחפן = DetRe חלקי DetPr')

# ============================ version 2: real footage instead of drawings ===========
CL, RF = MEDIA + '/clips/', 'F:\\seminar\\presentation\\real_frames\\'
V, HID = DECK[:27], DECK[27:]
GREEN, RED, AMBER = RGBColor(0x2E, 0x8B, 0x3D), RGBColor(0xC6, 0x28, 0x28), RGBColor(0xB7, 0x79, 0x00)


def movie(s, n, x, y, w):
    im = Image.open(CL + n + '.png')
    m = s.shapes.add_movie(CL + n + '.mp4', Pt(x), Pt(y), Pt(w), Pt(w * im.height / im.width), CL + n + '.png', 'video/mp4')
    m.name = 'loop_' + n


def clear(d):
    wipe(d['s'], lambda x, y, h: True)
    return d['s']


def gloss(s, g):
    text(s, 60, 373, 600, 18, g, size=10.5, color=MUT, align='c')


def slide(kick, ttl, src, fig, g, ask=None):
    s = new(kick, ttl)
    add(s, 0, 'x', src, fig, g, ask)
    return s, DECK.pop()


# --- the problem
retext(OLD[2], 36, 'כל הרחפן: 11 × 9 פיקסלים')
CH = []
for k, (ttl, clip, right, left) in enumerate((
        ('קשה לראות את הרחפן', 'see', ('חצייה תרמית', 81), ('רקע עמוס', 21)),
        ('הרחפן נעלם, וחוזר במקום אחר', 'gone', ('הסתרה', 12), ('יציאה מהפריים', 31)),
        ('הרחפן זז מהר, והגודל משתנה', 'move', ('תנועה מהירה', 52), ('שינוי גודל', 27))), 1):
    s, d = slide('הבעיה · האתגרים · %d מתוך 3' % k, ttl, 'סרטונים מנתוני האימון של התחרות LTS-P, עם הסימון האמיתי; המספרים: מאפייני 120 סרטוני הבדיקה של Anti-UAV410',
                 'סרטון אמיתי לכל אתגר, עם הגדלה', 'סרטונים תרמיים אמיתיים מנתוני התחרות · המספר: בכמה מ-120 סרטוני הבדיקה של המאמר מופיע הקושי')
    movie(s, clip, 50, 92, 620)
    for x, (n, c), f in ((364, right, PEACH), (50, left, SAND)):
        card(s, x, 340, 306, 30, [('%s · %d מתוך 120' % (n, c), 16, INK, True)], fill=f)
    CH.append(d)
s = clear(V[6])
pic(s, RF + 'r4_droptrack_stuck.png', 374, 94, 310)
pic(s, RF + 'r3_siamdt_found.png', 36, 94, 310)
card(s, 374, 343, 310, 28, [('חיפוש בחלון קטן: נתקע', 16, INK, True)], fill=SAND)
card(s, 36, 343, 310, 28, [('חיפוש בכל התמונה: מצא שוב', 16, INK, True)])
gloss(s, 'אותו סרטון, פלט אמיתי · מלבן לבן: הרחפן האמיתי · DropTrack: עוקב עם חלון חיפוש מקומי')
V[6].update(fig='שני פריימים אמיתיים, DropTrack מול SiamDT', src='סרטון new10_train_newfix, קובצי התוצאות הרשמיים של הכותבים; המאמר: חיפוש מקומי מול גלובלי')

# --- architecture: one line for the role, one for the problem it solves, one ablation number
for q, role, prob, abl in ((8, 'מציע כ-1,000 מקומות מכל התמונה', 'הרחפן קפץ או חזר במקום אחר', 'בלי זה: 68.2 יורד ל-55.7'),
                           (9, 'הרחפן שלי? רחפן בכלל?', 'הרחפן הסתובב ונראה אחרת', 'שתי השאלות: 64.2, אחת: עד 63.3'),
                           (10, 'מוריד ציון למי שדומה לרקע', 'כתמים חמים שנראים כמו רחפן', 'סינון ההסחות: מ-63.3 ל-64.9')):
    s = V[q]['s']
    wipe(s, lambda x, y, h: x > 390 and 95 < y < 372)
    card(s, 403, 100, 281, 80, [('מה הוא עושה', 13, ACC, True), (role, 17, INK, True)])
    card(s, 403, 190, 281, 80, [('איזו בעיה הוא פותר', 13, ACC, True), (prob, 17, INK, True)], fill=SAND)
    card(s, 403, 280, 281, 80, [('Ablation', 13, ACC, True), (abl, 17, INK, True)], fill=BG, line=ACC)

# --- metrics of the paper
s = clear(V[12])
movie(s, 'iou', 36, 96, 345)
card(s, 400, 96, 284, 92, [('IoU = חיתוך / איחוד', 23, INK, True)])
card(s, 400, 200, 136, 92, [('0', 32, INK, True), ('לא נוגעים', 15, MUT, False)], fill=SAND)
card(s, 548, 200, 136, 92, [('1', 32, ACC, True), ('חופפים בדיוק', 15, MUT, False)], fill=SAND)
card(s, 400, 304, 284, 50, [('לבן: האמת · כתום: המערכת', 16, INK, True)], fill=BG, line=ACC)
gloss(s, 'Intersection over Union = IoU · חיתוך: השטח המשותף · איחוד: השטח הכולל · פלט אמיתי שלנו, סרטון L_07')
V[12].update(fig='סרטון אמיתי עם IoU מתעדכן', src='הגדרת IoU; סרטון L_07 מנתוני התחרות, פלט המערכת שלנו עם הסף')
s = clear(V[13])
movie(s, 'sa', 36, 96, 366)
card(s, 416, 96, 268, 66, [('SA = ממוצע הציון בכל פריים', 17, INK, True)])
box(s, 416, 172, 268, 118, SAND)
text(s, 420, 176, 260, 28, 'vₜ · IoUₜ + (1 − vₜ) · pₜ', size=18, bold=True, align='c', rtl=False)
text(s, 426, 206, 248, 80, [('vₜ: הרחפן נראה? 1 או 0', 14, INK, False), ('IoUₜ: החפיפה בפריים', 14, INK, False), ('pₜ: אמרנו "אין מטרה"? 1 או 0', 14, INK, False)])
card(s, 416, 300, 268, 56, [('SiamDT תמיד מסמן, ולכן p = 0', 16, ACC, True)], fill=BG, line=ACC)
gloss(s, 'SA = State Accuracy · t = מספר הפריים · כתום: הרחפן נראה · ירוק: הרחפן יצא, והמערכת שלנו עם הסף לא סימנה')
V[13].update(fig='סרטון אמיתי עם הציון בכל פריים והממוצע', src='הגדרת SA במאמר; הדגמה על רחפן אחד בסרטון L_07, פלט המערכת שלנו עם הסף')

# --- competition
s = clear(V[17])
movie(s, 'many', 36, 96, 330)
card(s, 380, 96, 304, 72, [('98 סרטוני בדיקה', 21, ACC, True), ('LTS-P, באתר Codabench', 15, INK, False)])
card(s, 380, 178, 304, 62, [('מגישים: מלבן ומספר', 17, INK, True), ('לכל רחפן, בכל פריים', 15, INK, False)], fill=SAND)
card(s, 380, 250, 304, 110, [('ההתאמות שלנו, לא של המאמר', 15, ACC, True), ('תבנית ומספר לכל רחפן', 15, INK, False), ('אימון מאפס, כ-36 דקות', 15, INK, False), ('כל פריים רביעי, והשלמה בקו ישר', 15, INK, False)], fill=BG, line=ACC)
gloss(s, 'Multi Object Tracking = MOT, מעקב אחרי הרבה מטרות · בסרטון: הסימון האמיתי, 40 עד 44 רחפנים בפריים')
V[17].update(fig='סרטון אמיתי מנתוני התחרות')

s = clear(V[18])
title_det = 'זיהוי: האם יש מלבן על כל רחפן?'
movie(s, 'det', 36, 96, 350)
box(s, 400, 96, 284, 116, PEACH)
text(s, 406, 100, 272, 30, 'DetA = TP / (TP + FP + FN)', size=16.5, bold=True, align='c', rtl=False)
text(s, 412, 132, 260, 76, [('TP: נמצאו', 15, GREEN, True), ('FP: מלבנים מיותרים', 15, RED, True), ('FN: רחפנים שפוספסו', 15, AMBER, True)])
card(s, 400, 222, 284, 64, [('DetPr', 16, ACC, True), ('כמה מהמלבנים נכונים?', 15.5, INK, True)], fill=SAND)
card(s, 400, 296, 284, 64, [('DetRe', 16, ACC, True), ('כמה מהרחפנים נמצאו?', 15.5, INK, True)], fill=SAND)
gloss(s, 'Detection Accuracy = DetA · Detection Precision = DetPr · Detection Recall = DetRe · פלט אמיתי שלנו, בלי הסף, סרטון L_02')
V[18].update(fig='סרטון אמיתי: נכון, מיותר ופוספס', src='הגדרות TrackEval; סרטון L_02, פלט ה-Baseline שלנו, התאמה ב-IoU של 0.5')

s, ID = slide('איך מודדים בתחרות · 2 מתוך 3', 'שיוך: האם זה עדיין אותו מספר?', 'סרטון L_02, פריימים 650 עד 735, פלט המערכת עם הסף', 'סרטון אמיתי של החלפות זהות',
              'Association Accuracy = AssA · ציון F1 של הזהויות = IDF1 · פלט אמיתי שלנו, סרטון L_02')
movie(s, 'ids', 36, 96, 350)
card(s, 400, 96, 284, 84, [('5 מספרים', 28, ACC, True), ('לאותו רחפן, ב-86 פריימים', 15, INK, True)])
card(s, 400, 190, 284, 80, [('AssA', 16, ACC, True), ('כמה המספר נשאר עקבי?', 16, INK, True)], fill=SAND)
card(s, 400, 280, 284, 80, [('IDF1', 16, ACC, True), ('כמה זיהויים קיבלו זהות נכונה?', 16, INK, True)], fill=SAND)

s, HM = slide('איך מודדים בתחרות · 3 מתוך 3', 'HOTA מחבר, MOTA סופר טעויות', 'הגדרות TrackEval', 'תמונות אמיתיות לזיהוי ולשיוך, ושתי נוסחאות',
              'Higher Order Tracking Accuracy = HOTA · Multi Object Tracking Accuracy = MOTA', D0[27]['ask'])
card(s, 366, 96, 318, 50, [('HOTA = √( DetA × AssA )', 20, INK, True)], rtl=False)
for x, n, c in ((530, 'det', 'זיהוי'), (366, 'ids', 'שיוך')):
    im = Image.open(CL + n + '.png').convert('RGB')
    im = im.crop((0, 70, im.width, 70 + int(im.width * .66)))
    f = io.BytesIO()
    im.save(f, 'PNG')
    f.seek(0)
    pic(s, f, x, 156, 154)
    text(s, x, 260, 154, 24, c, size=16, bold=True, align='c')
card(s, 366, 296, 318, 62, [('המדד שקובע את הדירוג', 16, INK, True), ('אחד נמוך? הכול יורד', 15, INK, False)], fill=BG, line=ACC)
card(s, 36, 96, 310, 50, [('MOTA = 1 − (FN + FP + IDSW) / GT', 16, INK, True)], fill=SAND, rtl=False)
card(s, 36, 156, 310, 128, [('FN: פוספסו', 15.5, AMBER, True), ('FP: מיותרים', 15.5, RED, True), ('IDSW: החלפות מספר', 15.5, INK, True), ('GT: כל הרחפנים האמיתיים', 15.5, INK, True)], fill=SAND)
card(s, 36, 296, 310, 62, [('יותר טעויות מרחפנים?', 16, INK, True), ('הציון שלילי', 15, INK, False)], fill=BG, line=ACC)

# --- official metrics: add precision
s = V[24]['s']
wipe(s, lambda x, y, h: x > 445 and 120 < y < 366)
for q, (m, v, r, f) in enumerate((('HOTA', '+0.107', 'בטווח', PEACH), ('DetA', '+0.213', 'מעל הטווח', SAND), ('MOTA', '+0.758', 'מעל הטווח', SAND), ('DetRe', '−0.053', 'בטווח', PEACH), ('DetPr', '+0.332', 'לא נחזה', BG))):
    y = 126 + 38 * q
    box(s, 450, y, 234, 34, f, MUT if f == BG else None)
    text(s, 616, y, 62, 34, m, size=15, bold=True, align='c', rtl=False)
    text(s, 544, y, 70, 34, v, size=16, bold=True, color=ACC, align='c', rtl=False)
    text(s, 456, y, 86, 34, r, size=13.5, align='c')
card(s, 450, 322, 234, 40, [('הכיוון נכון ב-4 מתוך 4', 15, INK, True)], fill=BG, line=ACC)

for d in (V[19], V[20]):
    d.update(hidden=True, sec=0)
DECK[:] = [V[0], V[1], V[3]] + CH + V[6:19] + [ID, HM] + V[21:27] + HID + [V[19], V[20]]
assert sum(not d['hidden'] for d in DECK) == 27, sum(not d['hidden'] for d in DECK)
title(3, 'רחפן קטן, סיכון גדול')
title(3, 'הבעיה · למה זה מעניין', 100)
title(7, 'רוב העוקבים מחפשים רק ליד המקום הקודם')
title(18, 'LTS-P: לעקוב אחרי הרבה רחפנים יחד')
title(19, 'איך מודדים בתחרות · 1 מתוך 3', 100)
title(19, title_det)
for n in (32, 33):
    title(n, 'שקף גיבוי לשאלות', 100)
DECK[18]['ask'] = 'מה ההבדל בין DetPr ל-DetRe? DetPr שואל כמה מהמלבנים שלנו נכונים, ו-DetRe שואל כמה מהרחפנים מצאנו. מערכת שמסמנת הרבה תקבל DetRe גבוה ו-DetPr נמוך, וזה בדיוק מה שקרה בלי הסף.'
DECK[19]['ask'] = D0[34]['ask']
SAY2 = {
1: 'שלום לכולם, אני נועה. היום אספר לכם איך מוצאים נקודה קטנה מאוד בתוך סרטון, ואיך לא מאבדים אותה. המאמר שלי נקרא Anti-UAV410. הוא פורסם ב-2024 בכתב העת IEEE TPAMI, והשיטה שהוא מציע נקראת SiamDT.',
2: 'לפני שאני מסבירה, בואו נסתכל. ארבעה עוקבים מקבלים את אותו סרטון. למעלה רואים את התמונה המלאה, ולמטה את אותו מקום בהגדלה. מסגרת ירוקה: העוקב נמצא על הרחפן. מסגרת אדומה: הוא איבד אותו. שימו לב מה קורה אחרי פחות משנייה: כולם מאבדים אותו. ועכשיו חפשו מי מבין הארבעה מוצא אותו שוב. זה SiamDT.',
3: 'למה זה מעניין? רחפנים נמצאים היום בכל מקום, והמאמר מזכיר שהם יכולים גם לסכן את הציבור. כדי להתמודד עם רחפן כזה, צריך לדעת איפה הוא נמצא בכל רגע. והוא קטן מאוד: בסרטון שראינו, כל הרחפן הוא 11 על 9 פיקסלים. אז מה המשימה? מימין, מסמנים לנו את הרחפן בפריים הראשון. זו כל העזרה. מכאן, בכל פריים, המערכת צריכה להחזיר מלבן סביב הרחפן, או לומר: אין מטרה. למשימה כזאת קוראים מעקב אחרי מטרה אחת, או בקיצור SOT. תזכרו שיש כאן רחפן אחד בלבד, כי בתחרות זה יהיה אחרת.',
4: 'אז למה זה קשה? הסרטונים הבאים אמיתיים, והעיגול הצהוב מראה איפה הרחפן. מימין, חצייה תרמית: המצלמה רואה חום ולא צבע, וכשהרחפן והקיר באותו חום, הוא כמעט נעלם. זה הקושי הנפוץ ביותר, ב-81 מתוך 120 סרטוני הבדיקה של המאמר. משמאל, רקע עמוס: חלונות, דלתות ומעקות, והרחפן הוא רק עוד נקודה קטנה ביניהם. נסו למצוא אותו בלי העיגול.',
5: 'הקושי הבא: הרחפן נעלם. מימין, הסתרה: הוא עובר מאחורי העץ, ולזמן מה אי אפשר לראות אותו. הסכנה היא שהעוקב יינעל בינתיים על העץ. משמאל, הרחפן יוצא מהתמונה, וחוזר במקום אחר לגמרי. מי שמחכה לו במקום שבו הוא יצא, לא ימצא אותו.',
6: 'ויש גם תנועה וגודל. מימין, הכול זז מהר, כי גם המצלמה זזה: בתוך כ-25 פריימים הרחפן עובר כמעט את כל גובה התמונה. משמאל, הרחפן מתקרב וגדל. בהתחלה הוא נקודה, ובסוף כבר רואים את הזרועות שלו. אז המלבן צריך להשתנות יחד איתו.',
7: 'ומה חסר בשיטות הקיימות? רובן מניחות שהמטרה לא זזה הרבה, ולכן מחפשות רק בחלון קטן סביב המקום הקודם. מימין, DropTrack: הוא נתקע על כתם בהיר, והרחפן האמיתי, במלבן הלבן, נמצא במקום אחר. משמאל, SiamDT, על אותו סרטון: הוא מחפש בכל התמונה, ומצא את הרחפן שוב. זה החידוש המרכזי. המאמר מוסיף גם מאגר של 410 סרטונים תרמיים. בואו נראה איך השיטה עובדת.',
8: 'זה התרשים המלא מהמאמר. הוא נראה מסובך, אבל נעבור עליו לאט. משמאל נכנסות שתי תמונות: למעלה הפריים הראשון, עם הסימון, ולמטה הפריים הנוכחי. שתיהן עוברות באותה רשת, Swin, שהופכת כל תמונה למפת מאפיינים שאפשר להשוות. לכן השם Siamese, כמו תאומים: שתי תמונות, רשת אחת. מימין יוצא מלבן אחד, הרחפן. את האמצע נפרק לארבעה חלקים, ותרשים קטן למעלה יראה איפה אנחנו.',
9: 'חלק ראשון, והחשוב ביותר: מאיפה מגיעים המועמדים. מהפריים הראשון שומרים שני דברים: את הרחפן עצמו, זו התבנית, וגם כתמים ברקע שדומים לו, אלה ההסחות. בפריים הנוכחי הרשת מציעה כאלף מקומות שאולי יש בהם רחפן. היא עוד לא מחליטה, רק מציעה. והחידוש: היא מחפשת בכל התמונה. לכן גם אם הרחפן קפץ, אפשר למצוא אותו. בלי זה הציון יורד מ-68.2 ל-55.7.',
10: 'חלק שני: צריך לתת ציון לכל מועמד. SiamDT שואל שתי שאלות. הראשונה: האם זה הרחפן שלי, כלומר, האם הוא דומה לתבנית. השנייה: האם זה רחפן בכלל. למה שתיים? כי אם הרחפן הסתובב, הוא כבר לא דומה לתבנית, אבל הוא עדיין נראה כמו רחפן. תזכרו את השאלה השנייה, כי עליה בניתי את הניסוי שלי.',
11: 'חלק שלישי: זוכרים את ההסחות ששמרנו? עכשיו משתמשים בהן. אם מועמד דומה לכתם חם שכבר הכרנו ברקע, הציון שלו יורד. זה החידוש: עוקב רגיל זוכר רק איך נראית המטרה, ו-SiamDT זוכר גם מה איננו המטרה. זה מוסיף 1.6 נקודות.',
12: 'והחלק הרביעי מחבר הכול. לכל מועמד יש ציון מהשאלות. אם הוא דומה להסחה, מורידים. אם שתי השאלות מצביעות על אותו מקום, מוסיפים בונוס. המועמד עם הציון הגבוה ביותר הוא הרחפן. ושימו לב: תמיד יש מועמד עם הציון הגבוה ביותר, גם כשאין רחפן בתמונה. לזה נחזור.',
13: 'איך יודעים אם העוקב טוב? מתחילים במדד פשוט, IoU. המלבן הלבן הוא המקום האמיתי, והכתום הוא מה שהמערכת סימנה. לוקחים את השטח המשותף, ומחלקים בשטח הכולל. תראו איך המספר למעלה משתנה: כשהמלבנים חופפים הוא מתקרב ל-1, וכשהם מתרחקים הוא יורד. ברחפן קטן, גם טעות של כמה פיקסלים מורידה הרבה.',
14: 'המדד של המאמר, SA, הוא ממוצע על כל הפריימים. תסתכלו על העמודות: כל עמודה היא פריים. כתום: הרחפן נראה, והציון הוא ה-IoU. ואז הרחפן יוצא מהתמונה, והעמודות נהיות ירוקות: כאן מקבלים 1 רק אם לא מסמנים כלום. זו גם הנוסחה: v אומר אם הרחפן נראה, ו-p אומר אם הודענו שאין מטרה. מה שאתם רואים הוא המערכת שלנו מהתחרות. SiamDT המקורי תמיד מסמן משהו, ולכן כשאין רחפן הוא מקבל 0.',
15: 'והתוצאה במאמר: SiamDT במקום הראשון, עם SA של 68.2 על 120 סרטוני בדיקה. הסתכלו על הצבעים: שלושת הראשונים, בכתום, מחפשים בכל התמונה, והאפורים מחפשים בחלון קטן. וביושר: הפער מהמקום השני הוא פחות מ-2 נקודות.',
16: 'איך יודעים שכל חלק נחוץ? מסירים אותו ומודדים שוב. לזה קוראים Ablation. השורה השחורה היא חלק 1: בלי חיפוש בכל התמונה הציון יורד ל-55.7. זו הירידה הגדולה ביותר. חלק 2: שתי השאלות יחד נותנות יותר מכל אחת לבד. וחלק 3: סינון ההסחות מעלה מ-63.3 ל-64.9.',
17: 'עד כאן המאמר, ומכאן העבודה שלי. הרצתי את הקוד על 15 סרטונים, וקיבלתי 62.88, לעומת 63.29 של הכותבים על אותם סרטונים. אבל מצאתי חיסרון. בתמונה הזאת מהמאמר אין רחפן, ובכל זאת כל העוקבים מסמנים משהו. בהרצה שלי היו 289 פריימים בלי רחפן, ו-SiamDT לא אמר "אין מטרה" אפילו פעם אחת. מכאן נולד הניסוי שלי.',
18: 'השתתפתי בתחרות Beyond Strong Baseline, באתר Codabench. גם כאן יש רחפנים קטנים בסרטונים תרמיים, אבל תראו כמה: יותר מ-40 בפריים אחד! לכל רחפן צריך להגיש מלבן וגם מספר קבוע. SiamDT נבנה לרחפן אחד, ולכן התאמנו אותו. לכל רחפן יש תבנית ומספר משלו. אימנו מאפס, אימון קצר של כ-36 דקות, ועיבדנו רק כל פריים רביעי. ההתאמות האלה הן שלנו, ולא של המאמר.',
19: 'איך מודדים כשיש הרבה רחפנים? קודם כול, זיהוי. ירוק: רחפן שנמצא. אדום: מלבן מיותר. צהוב: רחפן שפוספס. DetA מחבר את שלושתם. DetPr שואל כמה מהמלבנים שלנו נכונים, ו-DetRe שואל כמה מהרחפנים מצאנו. וכאן, בלי הסף, רואים הרבה אדום.',
20: 'השאלה השנייה היא שיוך: האם המערכת זוכרת מי זה מי? זה רחפן אחד, אבל תסתכלו על המספר למעלה: הוא מתחלף שוב ושוב. חמישה מספרים לאותו רחפן. AssA ו-IDF1 בודקים בדיוק את זה.',
21: 'המדד שקובע את הדירוג הוא HOTA. הוא מכפיל זיהוי בשיוך ומוציא שורש, ולכן אי אפשר להצליח רק באחד מהם. MOTA פשוט סופר טעויות: פספוסים, מיותרים והחלפות מספר. אם יש יותר טעויות מרחפנים, הוא שלילי.',
22: 'והניסוי שלי: סף ביטחון. לכל מלבן יש ציון לשאלה "רחפן בכלל?". 0.6 ומעלה, מדווחים. פחות מזה, לא. המודל זהה וההרצה זהה, ורק הסף שונה. לפני שהפעלתי אותו רשמתי תחזית: הציון הכולל יעלה, כי יהיו פחות מיותרים, ויהיה גם מחיר, נפספס כמה רחפנים. וביושר: את תוצאות הבסיס המקומיות כבר ראיתי אז.',
23: 'כך זה נראה, על אותו סרטון. משמאל בלי הסף, ומימין איתו. בתמונת הפתיחה יש 15 רחפנים. בלי הסף יש 37 מלבנים, ועם הסף נשארו 15. ומה קרה בתחרות?',
24: 'זה הציון הרשמי, על 98 סרטוני הבדיקה. HOTA עלה מ-0.349 ל-0.457, כ-30 אחוז, בתוך הטווח שחזיתי. הדירוג נשאר מקום 17 מתוך 19, כי הפער מהמקומות שמעליי גדול יותר מהשיפור. את הסף בחרתי על סרטונים אחרים, לא על סרטוני התחרות.',
25: 'ומאיפה הגיע השיפור? מהזיהוי. DetA עלה ב-0.213, ו-AssA כמעט לא השתנה. MOTA היה שלילי, והפך לחיובי. הכיוון שחזיתי היה נכון בכל ארבעת המדדים, ובשניים מהם השיפור היה אפילו גדול מהטווח. המחיר: DetRe ירד, כלומר איבדנו גם כמה רחפנים אמיתיים.',
26: 'אז זיהוי או שיוך? אחרי הסף, השיוך הוא החלק החלש: 0.382 לעומת 0.556. הסף מוחק מלבנים, אבל לא מתקן מספרים שהתחלפו. ולמה זה לא דומה למאמר? קודם כול, SA ו-HOTA הם מדדים שונים, ואסור להשוות ביניהם. חוץ מזה, יש כ-21 רחפנים במקום אחד, הם קטנים יותר, והאימון היה קצר ומאפס. אלה הסברים אפשריים. לא מדדתי כמה כל אחד מהם תרם.',
27: 'שלושה דברים לקחת הביתה. ראשון: כשהמטרה קטנה ומהירה, מחפשים בכל התמונה. שני: מערכת טובה יודעת גם מתי לא לדווח. סף אחד פשוט שיפר את הציון הרשמי בכ-30 אחוז. ושלישי: למצוא זו רק חצי מהעבודה. עם הרבה רחפנים, הקושי הוא לזכור מי זה מי, ואת זה הייתי משפרת בהמשך. תודה רבה, אשמח לשאלות.',
}
for n, say in SAY2.items():
    d = DECK[n - 1]
    d['say'] = say
    d['sec'] = max(round(len(say.split()) / 2 + 2), {2: 42, 23: 18}.get(n, 0))

MORE = {
1: 'אתחיל בבעיה, אמשיך לשיטה של המאמר, ואסיים בתחרות שהשתתפתי בה ובניסוי שלי.',
2: 'תזכרו את הרגע הזה, כי כל ההרצאה מסבירה למה הוא קרה.',
3: 'אין לו צבע, כי זו מצלמה תרמית שמודדת חום, וכמעט אין לו צורה.',
4: 'בפינה של כל סרטון יש הגדלה של הרחפן. שימו לב שגם בהגדלה הוא נראה כמו כתם מטושטש, ולא כמו רחפן.',
5: 'בשני המקרים יש רגעים שבהם התשובה הנכונה היא "אין מטרה". זו נקודה חשובה, ונחזור אליה בחלק של הניסוי שלי.',
6: 'אז ראינו שישה קשיים: הרחפן נבלע ברקע, נעלם, קופץ ומשתנה. ובסרטון אמיתי כמה מהם קורים יחד.',
7: 'חלון קטן עובד היטב כשהמטרה זזה לאט. אבל אחרי שהרחפן יצא מהחלון, קשה מאוד לחזור אליו.',
8: 'הסדר הוא תמיד אותו סדר: להציע מועמדים, לתת להם ציון, לסנן הסחות, ולהחליט.',
9: 'לחלק הזה קוראים DS-RPN.',
10: 'כך טעות בשאלה אחת לא מפילה את כל המעקב. ואפשר לראות את זה במספרים: שתי השאלות יחד נותנות 64.2, ושאלה אחת לבד נותנת לכל היותר 63.3.',
12: 'אם המערכת בטוחה מאוד, היא גם מעדכנת מעט את התבנית לקראת הפריים הבא.',
14: 'בסוף מחברים את כל העמודות ומחלקים במספר הפריימים. זה הממוצע שרואים למעלה.',
16: 'שימו לב שאי אפשר פשוט לחבר את התרומות, כי החלקים משפיעים זה על זה.',
17: 'אפס פעמים מתוך 289.',
18: 'האימון הקצר והדילוג על פריימים היו בגלל מגבלות של זמן ומחשב, והם גם מגבלה של התוצאה.',
19: 'מערכת שמסמנת כל נקודה תמצא הרבה רחפנים, אבל רוב המלבנים שלה יהיו מיותרים. לכן צריך את שני המדדים.',
20: 'שימו לב: המלבן נמצא על הרחפן כל הזמן, כלומר הזיהוי טוב. רק הזהות מתבלבלת.',
22: 'זה אמור לטפל בדיוק בחיסרון שמצאתי: המערכת סוף סוף יכולה לא לסמן כלום.',
23: 'חלק מהמיותרים היו כפולים על אותו רחפן, וחלק היו על רקע ריק.',
25: 'גם DetPr כמעט הוכפל: הרבה יותר מהמלבנים שלנו נכונים.',
}
BEFORE = {3: 'אז מה המשימה?', 4: 'נסו למצוא אותו', 7: 'משמאל, SiamDT', 9: 'מהפריים הראשון שומרים', 10: 'תזכרו את השאלה השנייה', 12: 'ושימו לב: תמיד', 14: 'זו גם הנוסחה',
          17: 'מכאן נולד הניסוי שלי', 18: 'ההתאמות האלה הן שלנו', 19: 'וכאן, בלי הסף', 22: 'וביושר:', 23: 'ומה קרה בתחרות?', 25: 'המחיר: DetRe'}
for n, m in MORE.items():
    d = DECK[n - 1]
    k = BEFORE.get(n)
    if k:
        assert d['say'].count(k) == 1, (n, k)
        d['say'] = d['say'].replace(k, m + ' ' + k)
    else:
        d['say'] += ' ' + m
    d['sec'] = max(round(len(d['say'].split()) / 2 + 2), {2: 42, 23: 22}.get(n, 0))

# ============================ assemble ============================================
lst = prs.slides._sldIdLst
rid = {id(sl.part): e for sl, e in zip(prs.slides, list(lst))}
keep = [rid[id(d['s'].part)] for d in DECK]
for e in list(lst):
    lst.remove(e)
    if e not in keep:
        prs.part.drop_rel(e.rId)
for e in keep:
    lst.append(e)
for n, d in enumerate(DECK, 1):
    s = d['s']
    for h in list(s.shapes):                                     # old slide numbers -> one uniform number
        if (h.is_placeholder and h.placeholder_format.type is not None and 'SLIDE_NUMBER' in str(h.placeholder_format.type)) or \
                (h.has_text_frame and h.top is not None and h.top > Pt(370) and h.left < Pt(40)):
            h._element.getparent().remove(h._element)
    if n > 2:
        text(s, 25, 374, 29, 18, str(n), size=10, color=MUT, align='l', anchor='t', rtl=False)
    if d['hidden']:
        s._element.set('show', '0')
    elif 'show' in s._element.attrib:
        del s._element.attrib['show']
    note = 'זמן: כ-%d שניות\n\nמה אומרים:\n%s' % (d['sec'], d['say'])
    if d['ask']:
        note += '\n\nאם ישאלו:\n' + d['ask']
    if s.notes_slide.notes_text_frame is None:                    # this deck's notes master has no body: copy one
        s.notes_slide.shapes._spTree.append(copy.deepcopy(OLD[6].notes_slide.notes_text_frame._txBody.getparent()))
    s.notes_slide.notes_text_frame.text = note + '\n\nמקור: ' + d['src']
    for p in s.notes_slide.notes_text_frame.paragraphs:
        p._p.get_or_add_pPr().set('rtl', '1')
        p.alignment = PP_ALIGN.RIGHT
prs.save(OUT)
total = sum(d['sec'] for d in DECK if not d['hidden'])
words = sum(len(d['say'].split()) for d in DECK if not d['hidden'])
for a, b, n in ((0, 7, 'why'), (7, 16, 'how+what'), (16, 27, 'so what')):
    print(n, round(sum(d['sec'] for d in DECK[a:b]) / 60, 1), 'min')
print('slides', len(DECK), 'seconds', total, '= %.1f min' % (total / 60), 'words', words)
info = []
for n, d in enumerate(DECK, 1):
    T = next((h.text_frame.text for h in d['s'].shapes if h.is_placeholder and h.placeholder_format.idx == 101), 'סרטון פתיחה' if n == 2 else 'שער')
    body = [h.text_frame.text.replace('\n', ' / ').replace('\x0b', ' ') for h in d['s'].shapes if h.has_text_frame and not h.is_placeholder and len(h.text_frame.text.strip()) > 3]
    info.append(dict(n=n, title=T, sec=d['sec'], say=d['say'], src=d['src'], fig=d['fig'], ask=d['ask'], body=' · '.join(body)[:400], hidden=d['hidden']))
json.dump(info, open(DOCX, 'w', encoding='utf-8'), ensure_ascii=False)
