# Visual 15-slide deck: little text, real images (paper figures + our real frames), processes as pictures.
# Starts from the improved 24-slide deck (theme, title, hook video, real-frame slides, results chart, HOTA backup)
# and rebuilds the rest. Detail lives in the speaker notes.
# Usage: python build_visual.py <improved 24-slide pptx> <out.pptx> <media dir>
import sys, os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE

SRC, OUT, MEDIA = sys.argv[1], sys.argv[2], sys.argv[3]
src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), 'improve_presentation.py'), encoding='utf-8').read()
head, rest = src.split('NEW = {}')[0].split('SRC, OUT, MEDIA = sys.argv[1], sys.argv[2], sys.argv[3]')
g = {}
exec(head, g)
prs = Presentation(SRC); g['prs'] = prs
exec(rest.replace('prs = Presentation(SRC)\n', ''), g)
ACC, GRAY, PEACH, BEIGE, DARK, INK, MUTED, CREAM = (g[k] for k in
    ('ACC', 'GRAY', 'PEACH', 'BEIGE', 'DARK', 'INK', 'MUTED', 'CREAM'))
text, box, arrow, badge, new_slide, source = (g[k] for k in ('text', 'box', 'arrow', 'badge', 'new_slide', 'source'))
M = lambda f: os.path.join(MEDIA, f)

def pic(s, f, x, y, w=None, h=None, alt='', frame=None):
    p = s.shapes.add_picture(M(f), Inches(x), Inches(y), Inches(w) if w else None, Inches(h) if h else None)
    p._element.nvPicPr.cNvPr.set('descr', alt)
    if frame is not None:
        p.line.color.theme_color = frame; p.line.width = Pt(2.5)
    return p

def op(s, x, y, sign, d=0.5):
    text(s, x, y, d, d, sign, size=34, color=ACC if sign != '−' else GRAY, bold=True, align='ctr', anchor='ctr', rtl=False)

ids = list(prs.slides._sldIdLst)
OLD = lambda n: ids[n - 1]
NEW = {}

# =====================================================================
# 3. the task as a picture: input -> SiamDT -> output
s = new_slide('הבעיה', 'המשימה: לעקוב אחרי רחפן אחד',
    'זו המשימה. הקלט: הפריים הראשון ומלבן שמישהו סימן סביב הרחפן. זה כל המידע שהעוקב מקבל. '
    'בכל פריים הבא העוקב צריך להחזיר מלבן סביב הרחפן, או להגיד "אין מטרה" אם הרחפן לא נראה. '
    'משמאל פלט אמיתי של SiamDT מהסרטון שראינו. '
    'זה Single Object Tracking: מטרה אחת, שידועה מראש. בסמינר עסקנו גם ב-MOT, הרבה מטרות שצריך לגלות ולשמור להן זהות, ושם מודדים ב-HOTA. כאן אין זהויות לשייך, ולכן המדד אחר. '
    'עוד הבחנה: המצלמה על הקרקע והרחפן הוא המטרה. זה לא צילום מרחפן.')
pic(s, 'r1_template.png', 6.6, 1.45, w=2.9, alt='פריים 1: הרחפן מסומן', frame=GRAY)
text(s, 6.6, 3.7, 2.9, 0.3, 'קלט: הפריים הראשון + מלבן', size=15, color=INK, bold=True, align='ctr')
arrow(s, 6.05, 2.4, w=0.4, h=0.3)
box(s, 4.0, 1.75, 1.95, 1.55, fill=DARK)
text(s, 4.0, 1.9, 1.95, 0.45, 'SiamDT', size=22, color=CREAM, bold=True, align='ctr', rtl=False)
text(s, 4.1, 2.45, 1.75, 0.7, 'מחפש בכל פריים מחדש', size=13, color=CREAM, align='ctr')
arrow(s, 3.5, 2.4, w=0.4, h=0.3)
pic(s, 'r3_siamdt_found.png', 0.5, 1.45, w=2.9, alt='פלט אמיתי של SiamDT: מלבן על הרחפן', frame=ACC)
text(s, 0.5, 3.88, 2.9, 0.3, 'פלט: מלבן בכל פריים', size=15, color=ACC, bold=True, align='ctr')
for x, f, h, b in [(4.85, PEACH, 'במאמר: SOT', 'מטרה אחת שסומנה מראש'), (0.5, BEIGE, 'בסמינר: MOT', 'הרבה מטרות, לכל אחת זהות')]:
    box(s, x, 4.45, 4.15, 0.6, fill=f)
    text(s, x + 0.15, 4.45, 3.85, 0.6, [h + ' · ' + b], size=13, color=INK, bold=True, anchor='ctr', align='ctr')
NEW['task'] = s

# =====================================================================
# 4. challenges = Fig 6 of the paper
s = new_slide('הבעיה', 'למה זה קשה: שישה אתגרים',
    'אלה פריימים אמיתיים מהמאמר, איור 6. כל עמודה היא אתגר אחד, ומתחתיה בכמה מתוך 120 סרטוני הבדיקה הוא מופיע. '
    'הכי נפוץ: חציה תרמית, 81 סרטונים. הרחפן כמעט באותה טמפרטורה כמו הרקע ונבלע בו. '
    'אחריו תנועה מהירה, 52 סרטונים. שימו לב לעמודה הימנית: הרחפן מטושטש לגמרי מהתנועה. '
    'יציאה מהפריים, 31, ורקע עמוס בכתמים חמים, 21. ועל כל אלה, הרחפן זעיר: בסרטון שראינו 11 על 9 פיקסלים, 0.03% מהתמונה. '
    'המלבן האדום הוא SiamDT, הירוק הוא האמת, והצבעים האחרים הם עוקבים מתחרים שהתבלבלו.')
pic(s, 'fig6.png', 0.5, 1.3, w=9.0, alt='איור 6 מהמאמר: פריימים מששת האתגרים')
cols = [('חציה תרמית', '81'), ('שינוי גודל', '27'), ('הסתרה', '12'), ('יציאה מהפריים', '31'), ('רקע עמוס', '21'), ('תנועה מהירה', '52')]
cw = 9.0 / 6
for i, (h, n) in enumerate(cols):   # figure columns run left -> right: TC SV OC OV DBC FM
    x = 0.5 + i * cw
    text(s, x, 4.63, cw, 0.25, h, size=12, color=INK, bold=True, align='ctr')
    text(s, x, 4.86, cw, 0.25, n + ' מתוך 120 סרטונים', size=11, color=ACC, bold=True, align='ctr')
NEW['challenges'] = s

# =====================================================================
# 6. dataset + training
s = new_slide('הדאטהסט Anti-UAV410 והאימון', 'הדאטהסט שהמאמר בנה',
    'התרומה הראשונה של המאמר: דאטהסט. משמאל ארבעה פריימים מהמאמר, איור 1: אגם, בניינים, יער והרים. הרחפן בריבוע הירוק, ובפינה בהגדלה. כתם של כמה פיקסלים. '
    '410 סרטונים תרמיים, 438 אלף מלבנים שסומנו ביד, 25 פריימים בשנייה, ובממוצע 1,069 פריימים לסרטון. '
    'החלוקה: 200 לאימון, 90 לולידציה, 120 לבדיקה, מהקלטות נפרדות. כל המספרים במצגת הם על 120 סרטוני הבדיקה. '
    'יש בו 17 אלף פריימים עם רחפן זעיר, פחות מ-10 פיקסלים באלכסון. בדאטהסטים תרמיים אחרים כמעט אין כאלה. '
    'האימון: SiamDT אומן רק על 200 סרטוני האימון. רשת הבסיס Swin-Tiny, שאותחלה ממשקלות שאומנו על COCO. 12 epochs, הפסד Cross-Entropy לסיווג ו-Smooth L1 למלבן. '
    'וגם 16 עוקבים אחרים אומנו מחדש על אותו סט, כדי שההשוואה תהיה הוגנת.')
pic(s, 'fig1_frames.png', 0.5, 1.33, h=3.55, alt='איור 1 מהמאמר: ארבעה פריימים, רחפן בהגדלה')
text(s, 0.5, 4.92, 4.3, 0.22, 'איור 1 מהמאמר. בפינה: הרחפן בהגדלה', size=10, color=MUTED)
for i, (v, l) in enumerate([('410', 'סרטונים תרמיים'), ('438K', 'מלבנים מסומנים ביד')]):
    x = 7.5 - i * 2.25
    box(s, x, 1.33, 2.0, 1.15, fill=PEACH if i == 0 else BEIGE)
    text(s, x, 1.38, 2.0, 0.6, v, size=30, color=ACC, bold=True, align='ctr', rtl=False)
    text(s, x, 1.98, 2.0, 0.3, l, size=12, color=INK, align='ctr')
x = 9.5
for n, lab, f in [(200, 'train 200', GRAY), (90, 'val 90', BEIGE), (120, 'test 120', ACC)]:
    w = 4.25 * n / 410; x -= w
    box(s, x, 2.75, w - 0.04, 0.45, fill=f, shape=MSO_SHAPE.RECTANGLE)
    text(s, x, 2.75, w - 0.04, 0.45, lab, size=12, color=CREAM if f != BEIGE else INK, bold=True, align='ctr', anchor='ctr', rtl=False)
text(s, 5.25, 3.25, 4.25, 0.25, 'כל הציונים מהמאמר: על 120 סרטוני הבדיקה', size=11, color=MUTED)
box(s, 5.25, 3.7, 4.25, 1.18, fill=DARK)
text(s, 5.45, 3.78, 3.9, 0.3, 'האימון של SiamDT', size=13, color=CREAM, bold=True)
text(s, 5.45, 4.1, 3.9, 0.75, ['רק על 200 סרטוני האימון, 12 epochs', 'רשת בסיס Swin-Tiny, מאותחלת מ-COCO', '16 עוקבים מתחרים אומנו מחדש על אותם סרטונים'], size=11, color=CREAM, space=1)
NEW['dataset'] = s

# =====================================================================
# 7. how it works = Fig 3 with numbered steps
s = new_slide('איך SiamDT עובד', 'ארבעה שלבים בכל פריים',
    'זו הארכיטקטורה מהמאמר, איור 3, ועליה מסומנים ארבעת השלבים. '
    'שלב 1: התבנית, הרחפן מהפריים הראשון, והפריים הנוכחי עוברים באותה רשת, Swin Transformer, עם אותם משקלות. זה Siamese: כך אפשר להשוות ביניהם. '
    'שלב 2, הכי חשוב: DS-RPN מציע בערך 1,000 מלבנים מועמדים מכל הפריים, לא רק ליד המיקום הקודם. "Dual-semantic" כי הוא משלב שתי מפות: דמיון לתבנית, ו"יש פה עצם בכלל". '
    'שלב 3: VR-CNN בודק כל מועמד בשתי שאלות נפרדות: האם זה הרחפן שלי, והאם זה רחפן בכלל. '
    'שלב 4: בפריים הראשון נשמרים עד 50 כתמים ברקע שדומים לרחפן, ההסחות, הקוביות הסגולות. מועמד שדומה להן מקבל ניקוד נמוך. '
    'בשקף הבא: איך מכל זה יוצאת החלטה אחת.')
FX, FY, FW = 0.5, 1.3, 9.0
FH = FW * 184 / 494
pic(s, 'fig3.png', FX, FY, w=FW, alt='איור 3 מהמאמר: הארכיטקטורה של SiamDT')
for n, fx, fy in [('1', 0.12, 0.30), ('2', 0.33, 0.05), ('3', 0.585, 0.33), ('4', 0.44, 0.02)]:
    badge(s, FX + FW * fx - 0.21, FY + FH * fy - 0.05, n, d=0.42, fill=ACC, size=16)
caps = [('1', 'רשת אחת לשתי התמונות', 'Swin Transformer'), ('2', 'מועמדים מכל הפריים', 'DS-RPN'),
        ('3', 'שתי שאלות לכל מועמד', 'VR-CNN'), ('4', 'מסננים הסחות מהרקע', 'עד 50, נשמרות מהפריים הראשון')]
cw = 9.0 / 4
for i, (n, h, b) in enumerate(caps):
    x = 9.5 - cw * (i + 1)
    badge(s, x + cw - 0.4, 4.72, n, d=0.32, fill=ACC, size=12)
    text(s, x + 0.05, 4.68, cw - 0.5, 0.25, h, size=12, color=INK, bold=True)
    text(s, x + 0.05, 4.93, cw - 0.5, 0.22, b, size=10, color=MUTED)
NEW['arch'] = s

# =====================================================================
# 8. the decision as a picture equation
s = new_slide('איך SiamDT עובד', 'ההחלטה: שלושה ציונים לכל מועמד',
    'איך מתקבלת ההחלטה? לכל מועמד מחשבים שלושה ציונים, וזה בעצם משוואה. '
    'פלוס: כמה הוא דומה לתבנית, "זה הרחפן שלי?". '
    'פלוס: כמה הוא נראה כמו רחפן בכלל, בלי קשר לתבנית. השאלות נפרדות בכוונה: ברחפן של כמה פיקסלים אין הרבה מה להשוות, ואם השאלה הראשונה טועה, השנייה עדיין מחזיקה. '
    'מינוס: כמה הוא דומה להסחות שנשמרו מהרקע. '
    'הציון הסופי הוא צירוף לינארי של שלושתם, והמועמד עם הציון הגבוה ביותר הוא התחזית. '
    'ועוד פרט: התבנית וההסחות מתעדכנות רק כשהרשת בטוחה מאוד, כששני המלבנים המובילים חופפים ביותר מ-0.8 וסכום הציונים מעל 1.9. כך לא מקלקלים את התבנית בטעות.')
tiles = [('c_template.png', 'הרחפן שלי?', 'דמיון לתבנית', ACC),
         ('c_search.png', 'רחפן בכלל?', 'בלי השוואה לתבנית', ACC),
         ('c_distr.png', 'דומה להסחה?', 'השוואה להסחות מהרקע', GRAY),
         ('c_pred.png', 'התחזית', 'המועמד עם הציון הגבוה', ACC)]
signs = ['+', '−', '=']
tw, gap = 1.85, 0.48
x = 9.5
for i, (f, h, b, c) in enumerate(tiles):
    x -= tw
    last = i == 3
    box(s, x, 1.45, tw, 2.75, fill=DARK if last else (BEIGE if c == GRAY else PEACH))
    ph = 1.35
    p = s.shapes.add_picture(M(f), Inches(x + 0.15), Inches(1.6))
    r = min((tw - 0.3) / (p.width / 914400), ph / (p.height / 914400))
    p.width, p.height = int(p.width * r), int(p.height * r)
    p.left = int(Inches(x) + (Inches(tw) - p.width) / 2); p.top = int(Inches(1.6) + (Inches(ph) - p.height) / 2)
    text(s, x, 3.1, tw, 0.4, h, size=16, color=CREAM if last else (INK if c == GRAY else ACC), bold=True, align='ctr')
    text(s, x, 3.52, tw, 0.5, b, size=11, color=CREAM if last else MUTED, align='ctr')
    if i < 3:
        x -= gap
        op(s, x, 2.55, signs[i], d=gap)
box(s, 0.5, 4.45, 9.0, 0.55, fill=BEIGE)
text(s, 4.0, 4.45, 5.3, 0.55, 'התבנית וההסחות מתעדכנות רק כשהרשת בטוחה מאוד', size=13, color=INK, bold=True, anchor='ctr')
text(s, 0.7, 4.45, 3.2, 0.55, 'IoU > 0.8 and S1 + S2 > 1.9', size=12, color=ACC, bold=True, anchor='ctr', align='l')
source(s, 'התמונות: חיתוכים מאיור 3 במאמר.', y=5.12)
NEW['decision'] = s

# =====================================================================
# 10. metrics as a picture
s = new_slide('איך מודדים', 'המדד הראשי: SA',
    'איך מודדים? הבסיס הוא IoU: שטח החיתוך בין המלבן של העוקב למלבן האמיתי, חלקי שטח האיחוד. 1 זו התאמה מושלמת, 0 זה בכלל לא חופף. '
    'המדד הראשי במאמר הוא SA, ומימין רואים איך הוא מחושב בכל פריים. אם הרחפן נראה, מקבלים את ה-IoU. אם הוא לא נראה, מקבלים 1 רק אם העוקב אמר "אין מטרה", אחרת 0. '
    'עושים ממוצע על כל הפריימים ועל כל הסרטונים, ×100. כך בדיוק זה ממומש בקוד ההערכה של הכותבים שהרצנו. '
    'המאמר מדווח גם Precision, מרחק מרכז עד 20 פיקסלים, ו-Success AUC, אבל SA הוא המדד שלפיו מדרגים. '
    'למה לא HOTA? כי HOTA נועד ל-MOT, הרבה מטרות עם זהויות. כאן מטרה אחת. יש לי שקף גיבוי על HOTA אם תרצו.')
box(s, 0.5, 1.4, 3.7, 3.55, fill=BEIGE)
text(s, 0.7, 1.5, 3.3, 0.3, 'IoU: כמה המלבנים חופפים', size=15, color=INK, bold=True, align='ctr')
box(s, 0.85, 2.0, 1.5, 1.05, fill=None, line=INK, shape=MSO_SHAPE.RECTANGLE, line_w=2.5)
box(s, 1.6, 2.45, 1.5, 1.05, fill=None, line=ACC, shape=MSO_SHAPE.RECTANGLE, line_w=2.5)
box(s, 1.62, 2.47, 0.71, 0.56, fill=PEACH, shape=MSO_SHAPE.RECTANGLE)
text(s, 0.85, 3.55, 1.2, 0.22, 'האמת', size=11, color=INK, bold=True, align='l')
text(s, 2.0, 3.55, 1.1, 0.22, 'העוקב', size=11, color=ACC, bold=True, align='r')
text(s, 3.2, 2.35, 0.9, 0.25, 'חיתוך', size=12, color=ACC, bold=True, align='ctr')
box(s, 3.3, 2.65, 0.7, 0.025, fill=INK, shape=MSO_SHAPE.RECTANGLE)
text(s, 3.2, 2.72, 0.9, 0.25, 'איחוד', size=12, color=INK, bold=True, align='ctr')
text(s, 0.7, 4.0, 3.3, 0.8, ['המאמר מדווח גם Precision ו-AUC'], size=11, color=MUTED, align='ctr', space=2)
# SA decision tree
def node(x, y, w, h, t, fill, color=INK, size=14):
    box(s, x, y, w, h, fill=fill)
    text(s, x, y, w, h, t, size=size, color=color, bold=True, align='ctr', anchor='ctr')
node(5.75, 1.4, 2.6, 0.6, 'הרחפן נראה בפריים?', PEACH)
text(s, 8.2, 2.08, 0.5, 0.25, 'כן', size=12, color=ACC, bold=True, align='ctr')
text(s, 6.25, 2.08, 0.5, 0.25, 'לא', size=12, color=MUTED, bold=True, align='ctr')
arrow(s, 7.9, 2.05, w=0.25, h=0.35, kind=MSO_SHAPE.DOWN_ARROW)
arrow(s, 5.95, 2.05, w=0.25, h=0.35, kind=MSO_SHAPE.DOWN_ARROW)
node(7.35, 2.5, 1.95, 0.75, 'ציון = IoU', DARK, CREAM, 16)
node(4.55, 2.5, 2.6, 0.75, 'העוקב אמר "אין מטרה"?', BEIGE)
arrow(s, 5.0, 3.3, w=0.25, h=0.3, kind=MSO_SHAPE.DOWN_ARROW)
arrow(s, 6.45, 3.3, w=0.25, h=0.3, kind=MSO_SHAPE.DOWN_ARROW)
node(6.0, 3.65, 1.15, 0.6, 'כן: ציון 1', DARK, CREAM, 15)
node(4.55, 3.65, 1.15, 0.6, 'לא: ציון 0', BEIGE, INK, 15)
box(s, 4.55, 4.45, 4.95, 0.5, fill=PEACH)
text(s, 4.65, 4.45, 4.75, 0.5, 'SA = ממוצע על הפריימים ואז על הסרטונים, מ-0 עד 100', size=13, color=ACC, bold=True, anchor='ctr', align='ctr')
NEW['metrics'] = s

# =====================================================================
# 12. ablation as a chart
s = new_slide('מה עושה את ההבדל', 'ניסוי ההסרה: החיפוש בכל הפריים שווה הכי הרבה',
    'מה באמת עושה את ההבדל? בניסוי ההסרה הכותבים מורידים כל רכיב בנפרד ומודדים SA על 120 סרטוני הבדיקה, זו טבלה VI. '
    'הבר התחתון: אותה רשת בדיוק, אבל עם חיפוש בחלון מקומי במקום בכל הפריים. הציון יורד מ-68.2 ל-55.7, ירידה של 12.5 נקודות. '
    'כל שאר הרכיבים יחד שווים הרבה פחות: שתי השאלות ביחד מוסיפות כ-1 נקודה מעל כל שאלה לבד, וסינון ההסחות מוסיף 1.6. '
    'כלומר הרעיון המרכזי, לחפש בכל הפריים, הוא מה שמסביר את מה שראינו בסרטון.')
cats = ['בלי חיפוש בכל הפריים', 'רק זיהוי רחפן', 'רק השוואה לתבנית', 'שתי השאלות', 'השוואה לתבנית וסינון הסחות', 'הגרסה המלאה']
vals = [55.7, 62.9, 63.3, 64.2, 64.9, 68.2]
cd = CategoryChartData(); cd.categories = cats; cd.add_series('SA', vals)
ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.4), Inches(1.35), Inches(5.9), Inches(3.65), cd).chart
ch.has_legend = False; ch.has_title = False
pl = ch.plots[0]; pl.gap_width = 40; pl.has_data_labels = True
dl = pl.data_labels; dl.number_format = '0.0'; dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(13); dl.font.bold = True; dl.font.color.theme_color = INK
for i in range(len(vals)):
    pt = pl.series[0].points[i]; pt.format.fill.solid()
    pt.format.fill.fore_color.theme_color = ACC if i == 5 else (DARK if i == 0 else GRAY)
va = ch.value_axis; va.minimum_scale = 50; va.maximum_scale = 71; va.visible = False; va.has_major_gridlines = False
ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.color.theme_color = INK
ca.format.line.fill.background()
box(s, 6.6, 1.45, 2.9, 3.45, fill=PEACH)
text(s, 6.7, 1.6, 2.7, 1.0, '−12.5', size=50, color=ACC, bold=True, align='ctr', rtl=False)
text(s, 6.75, 2.7, 2.6, 0.7, 'בלי חיפוש בכל הפריים', size=16, color=INK, bold=True, align='ctr')
text(s, 6.75, 3.45, 2.6, 1.3, ['שתי שאלות: עוד 0.9 עד 1.3', 'סינון הסחות: עוד 1.6'], size=13, color=MUTED, align='ctr', space=4)
source(s, 'מקור: טבלה VI במאמר. SA על 120 סרטוני הבדיקה.', y=5.12)
NEW['ablation'] = s

# =====================================================================
# 13. our reproduction as a scatter
s = new_slide('הרצנו את הקוד בעצמנו', 'ההרצה שלנו משחזרת את התוצאה',
    'הרצנו את הקוד של SiamDT בעצמנו, במחשב המעבדה, עם המשקולות שהכותבים פרסמו, על 15 סרטוני בדיקה. '
    'בגרף כל נקודה היא סרטון: בציר האופקי הציון לפי קבצי התוצאות של הכותבים, ובציר האנכי הציון שלנו. הקו הוא שוויון מושלם. '
    'כל הנקודות צמודות לקו: ההפרש לסרטון הוא בין מינוס 0.05 לפלוס 0.065. בממוצע 62.88 שלנו מול 63.29 שלהם. '
    'לא משווים ל-68.2 של המאמר, כי הוא ממוצע על כל 120 הסרטונים. '
    'ההרצה לא הייתה פשוטה: סביבה ישנה, ספרייה שלא תמכה בכרטיס המסך, ולכן כתבנו תחליף ל-nms ול-RoIAlign ובדקנו שהוא נותן אותה תוצאה. 39 דקות, 0.13 שניות לפריים.')
pairs = [(0.4959, 0.4491), (0.2938, 0.2886), (0.4571, 0.4675), (0.1980, 0.2247), (0.8096, 0.7892), (0.5870, 0.5742),
         (0.7922, 0.8034), (0.6845, 0.6447), (0.7326, 0.7218), (0.8033, 0.8089), (0.7404, 0.7076), (0.8002, 0.8008),
         (0.7650, 0.7618), (0.5754, 0.6400), (0.7590, 0.7491)]
xy = XyChartData()
sr = xy.add_series('סרטונים')
for a, b in pairs: sr.add_data_point(a * 100, b * 100)
ln = xy.add_series('שוויון'); ln.add_data_point(15, 15); ln.add_data_point(90, 90)
ch = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, Inches(0.4), Inches(1.3), Inches(4.7), Inches(3.7), xy).chart
ch.has_legend = False; ch.has_title = False
p0, p1 = ch.plots[0].series
p0.marker.style = XL_MARKER_STYLE.CIRCLE; p0.marker.size = 10
p0.marker.format.fill.solid(); p0.marker.format.fill.fore_color.theme_color = ACC
p0.marker.format.line.fill.background(); p0.format.line.fill.background()
p1.marker.style = XL_MARKER_STYLE.NONE; p1.format.line.color.theme_color = GRAY; p1.format.line.width = Pt(1.5)
p1.smooth = False; p0.smooth = False
for ax in (ch.value_axis, ch.category_axis):
    ax.minimum_scale, ax.maximum_scale = 15, 90
    ax.has_major_gridlines = False; ax.tick_labels.font.size = Pt(10); ax.tick_labels.font.color.theme_color = MUTED
    ax.major_unit = 25; ax.tick_labels.number_format = '0'; ax.tick_labels.number_format_is_linked = False
text(s, 0.5, 5.0, 4.6, 0.22, 'כל נקודה היא סרטון. אופקי: הכותבים, אנכי: אנחנו', size=10, color=MUTED, align='ctr')
for i, (v, l, c, f) in enumerate([('62.88', 'ההרצה שלנו', ACC, PEACH), ('63.29', 'התוצאות של הכותבים', INK, BEIGE)]):
    y = 1.45 + i * 1.3
    box(s, 5.6, y, 3.9, 1.15, fill=f)
    text(s, 7.4, y, 2.0, 1.15, v, size=38, color=c, bold=True, align='ctr', anchor='ctr', rtl=False)
    text(s, 5.7, y, 1.75, 1.15, l, size=14, color=INK, bold=True, anchor='ctr')
box(s, 5.6, 4.05, 3.9, 0.85, fill=DARK)
text(s, 5.75, 4.05, 3.6, 0.85, ['הפרש של 0.42 בלבד, על אותם 15 סרטונים', 'הקוד רץ, והתוצאה משתחזרת'], size=12, color=CREAM, bold=True, anchor='ctr', align='ctr', space=2)
NEW['repro'] = s

# =====================================================================
# 14. limitations + improvements, with a real "no drone" frame
s = new_slide('ביקורת', 'חסרונות, ומה אפשר לשפר',
    'ביקורת. בתמונה פריים אמיתי מהקוד של הכותבים: הרחפן לא בפריים, כתוב למעלה not exist. ובכל זאת כל העוקבים, כולל SiamDT בירוק כהה, מסמנים מלבן. '
    'זה החיסרון הראשון: SiamDT אף פעם לא אומר "אין מטרה". בדקנו: בכל 16,227 הפריימים שהרצנו הוא החזיר מלבן. בציון זה עולה עד כ-2 נקודות, כי רק ב-2% מהפריימים אין רחפן, אבל במערכת התראה אמיתית זו התראת שווא. '
    'שיפור: כבר יש ענף ששואל "זה רחפן בכלל?". מתחת לסף, להחזיר "אין מטרה". '
    'שני: איטי. 8 פריימים בשנייה אצלנו, מול וידאו של 25, והמאמר לא מדווח מהירות. שיפור: חיפוש היברידי, מקומי כשבטוחים וגלובלי רק כשהביטחון יורד. '
    'שלישי: אין מודל תנועה. שיפור: מסנן קלמן ונתוני מצלמה, זו העבודה העתידית שהכותבים עצמם מציעים. '
    'רביעי: היתרון על GlobalTrack קטן, 1.7 נקודות, ובגרפים לפי אתגר המאמר לא משווה אליו. וגם הוא לא מכליל: על LaSOT, מטרות כלליות, 57.7 מול 71.3. '
    'ומה שהכי קשור לסמינר: להרחיב ל-MOT, כמה רחפנים עם זהויות, ולמדוד ב-HOTA.')
pic(s, 'notexist.jpg', 0.5, 1.35, w=4.1, alt='פריים בלי רחפן: כל העוקבים מסמנים מלבן', frame=GRAY)
text(s, 0.5, 4.67, 4.1, 0.45, 'אין רחפן בפריים, ובכל זאת כל העוקבים מסמנים מלבן', size=11, color=INK, bold=True, align='ctr')
rows = [('לא אומר "אין מטרה"', 'סף על "רחפן בכלל?"'),
        ('איטי: כ-8 פריימים בשנייה', 'חיפוש היברידי'),
        ('אין מודל תנועה', 'מסנן קלמן ונתוני מצלמה'),
        ('יתרון קטן על GlobalTrack', 'השוואה מלאה מולו'),
        ('רחפן אחד בלבד', 'הרחבה ל-MOT')]
text(s, 7.1, 1.3, 2.4, 0.25, 'החיסרון', size=11, color=MUTED, bold=True)
text(s, 4.9, 1.3, 1.9, 0.25, 'השיפור', size=11, color=MUTED, bold=True)
for i, (lim, fix) in enumerate(rows):
    y = 1.58 + i * 0.68
    box(s, 6.95, y, 2.55, 0.58, fill=BEIGE)
    text(s, 7.05, y, 2.35, 0.58, lim, size=13, color=INK, bold=True, anchor='ctr')
    arrow(s, 6.6, y + 0.18, w=0.28, h=0.22)
    box(s, 4.85, y, 1.7, 0.58, fill=DARK if i == 4 else PEACH)
    text(s, 4.9, y, 1.6, 0.58, fix, size=12, color=CREAM if i == 4 else ACC, bold=True, anchor='ctr', align='ctr')
source(s, 'התמונה: מתיקיית figures בקוד של הכותבים. המספרים: ההרצה שלנו וטבלאות IV ו-V במאמר.', y=5.12)
NEW['limits'] = s

# =====================================================================
# 15. conclusions
s = new_slide('מסקנות', 'שלושה דברים לקחת הביתה',
    'לסיכום, שלושה דברים. '
    'אחד: הרעיון. לחפש את הרחפן בכל הפריים ולא רק ליד המיקום הקודם. זה שווה 12.5 נקודות, וזה מה שראינו בסרטון: כולם איבדו את הרחפן, ורק מי שמחפש בכל הפריים חזר. '
    'שתיים: התוצאה. 68.2, מקום ראשון מתוך 26 עוקבים, והיתרון גדל ככל שהרחפן קטן יותר. '
    'שלוש: זה אמיתי. הרצנו את הקוד וקיבלנו 62.88 מול 63.29 של הכותבים על אותם סרטונים. '
    'והמחיר: מהירות, ועוקב שלא יודע להגיד "אין מטרה". תודה רבה, אשמח לשאלות.')
items = [('+12.5', 'הרעיון', 'לחפש בכל הפריים, לא רק ליד המיקום הקודם'),
         ('68.2', 'התוצאה', 'מקום ראשון מתוך 26, והיתרון גדל ככל שהרחפן קטן'),
         ('62.88', 'התוצאה משתחזרת', 'הרצנו את הקוד: 62.88 מול 63.29 של הכותבים')]
cw = 2.85
for i, (v, h, b) in enumerate(items):
    x = 9.5 - cw - i * (cw + 0.225)
    box(s, x, 1.45, cw, 2.75, fill=PEACH if i == 0 else BEIGE)
    text(s, x, 1.6, cw, 0.9, v, size=44, color=ACC, bold=True, align='ctr', rtl=False)
    text(s, x, 2.6, cw, 0.4, h, size=20, color=INK, bold=True, align='ctr')
    text(s, x + 0.2, 3.1, cw - 0.4, 0.9, b, size=13, color=MUTED, align='ctr')
box(s, 0.5, 4.45, 9.0, 0.6, fill=DARK)
text(s, 0.7, 4.45, 8.6, 0.6, 'החסרונות: איטי, ולא יודע לומר "אין מטרה". תודה!', size=17, color=CREAM, bold=True, anchor='ctr', align='ctr')
NEW['concl'] = s

# ---- notes tweak on the reused results slide (GlobalTrack gap) ----
res = prs.slides[16]
nf = res.notes_slide.notes_text_frame
if 'וגם הפער' not in nf.text:
    nf.text = nf.text + ' וגם הפער גדל ככל שהרחפן קטן: ברחפנים זעירים היתרון על המתחרה השני הוא 0.11 ב-AUC, ברחפנים רגילים רק 0.04.'

# ---- wording fixes on the reused slides ----
_fill_para = g['_fill_para']
def retext(slide, old, new, size=None):
    """replace the text of the shape whose text is `old`, keeping its size/colour/bold/alignment"""
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip() == old:
            p = sh.text_frame.paragraphs[0]
            r0 = p.runs[0]
            if sh.is_placeholder:      # title / eyebrow: same formatting as new_slide()
                big = sh.placeholder_format.idx == 101
                for r in list(p.runs): p._p.remove(r._r)
                _fill_para(p, new, 28 if big else 12, INK if big else ACC, True, 'r', True)
                return
            sz = size or (r0.font.size.pt if r0.font.size else 14)
            try: col = r0.font.color.theme_color
            except Exception: col = INK
            bold = bool(r0.font.bold)
            algn = p._p.get_or_add_pPr().get('algn', 'r')
            for extra in sh.text_frame.paragraphs[1:]: extra._p.getparent().remove(extra._p)
            for r in list(p.runs): p._p.remove(r._r)
            _fill_para(p, new, sz, col, bold, algn, True)
            return
    raise SystemExit('text not found: ' + old)

def renote(slide, old, new):
    nf = slide.notes_slide.notes_text_frame
    if old not in nf.text: raise SystemExit('note text not found: ' + old)
    nf.text = nf.text.replace(old, new)

sl = prs.slides
title_s, local_s, frames_s, res_s, hota_s = sl[0], sl[6], sl[13], sl[16], sl[15]
renote(title_s, 'אני אתמקד בעוקב: איזו בעיה הוא פותר, איך הוא עובד, ולמה הוא טוב.',
       'אציג את הבעיה, את הדאטהסט, איך SiamDT עובד, את התוצאות, כולל הרצה שעשינו בעצמנו, ובסוף ביקורת.')
retext(local_s, 'הן מחפשות רק ליד המיקום הקודם', 'עוקבים אחרים מחפשים רק ליד המיקום הקודם')
retext(local_s, 'פריים 52 בסרטון. מלבן לבן = איפה הרחפן באמת.', 'פריים 52 בסרטון. המלבן הלבן: המיקום האמיתי של הרחפן.')
text(local_s, 5.4, 4.3, 3.9, 0.3, 'ציון בסרטון הזה, מ-0 עד 1', size=11, color=MUTED, align='ctr')
renote(local_s, 'הציון בסרטון: שלושת העוקבים האחרים 0.01, SiamDT 0.76.',
       'הציון בסרטון, מ-0 עד 1: שלושת העוקבים האחרים 0.01, SiamDT 0.76. את הציון נגדיר בדיוק בהמשך.')
retext(frames_s, 'בוא נראה פריים אחרי פריים', 'כך זה נראה, פריים אחרי פריים')
retext(frames_s, 'פריים 20: כולם טועים', 'פריים 20: כולם איבדו')
retext(frames_s, 'DropTrack: תקוע', 'DropTrack: לא חוזר')
retext(frames_s, 'חיפוש מקומי לא מתאושש מטעות. חיפוש בכל הפריים כן.', 'חיפוש מקומי לא מתאושש מקפיצה. חיפוש בכל הפריים כן.')
renote(frames_s, 'שני פריימים אחר כך: SiamDT שוב על הרחפן.', 'כבר בפריים 21 SiamDT שוב על הרחפן.')
retext(res_s, 'למה השיטה טובה', 'התוצאות')
retext(res_s, 'מקום ראשון על 120 סרטוני הבדיקה', 'מקום ראשון ב-120 סרטוני הבדיקה')
retext(res_s, 'מקום ראשון מתוך 26 עוקבים', 'מקום ראשון מתוך 26 עוקבים')
retext(res_s, 'שני המובילים מחפשים בכל הפריים. הרעיון המרכזי הוא שעושה את ההבדל.',
       'ציון SA. שני המובילים מחפשים בכל הפריים, וזה מה שעושה את ההבדל.')
renote(res_s, 'זה ציון SA על כל 120 סרטוני הבדיקה. SA מודד כמה המלבן חופף לרחפן, וכשהרחפן לא נראה, נותן נקודה רק אם העוקב דיווח שאין מטרה. ',
       'זה ציון SA, המדד מהשקף הקודם, על כל 120 סרטוני הבדיקה. ')
renote(res_s, 'ברחפנים זעירים היתרון על המתחרה השני הוא 0.11 ב-AUC, ברחפנים רגילים רק 0.04.',
       'בגרפים של המאמר לפי גודל, ברחפנים זעירים היתרון על העוקב השני הוא 0.11 ב-AUC, וברחפנים רגילים רק 0.04.')
retext(hota_s, 'כאן יש רחפן אחד שהזהות שלו ידועה, ולכן אין מה לשייך. לכן SA. בהרחבה לכמה רחפנים (MOT) נמדוד ב-HOTA.',
       'במאמר יש רחפן אחד שזהותו ידועה, אין זהויות לשייך, ולכן המדד הוא SA. במעקב אחרי כמה רחפנים נמדוד ב-HOTA.')

# ---- order: 15 main + HOTA backup ----
order = [OLD(1), OLD(2), NEW['task'], NEW['challenges'], OLD(7), NEW['dataset'], NEW['arch'], NEW['decision'], OLD(14),
         NEW['metrics'], OLD(17), NEW['ablation'], NEW['repro'], NEW['limits'], NEW['concl'], OLD(16)]
lst = prs.slides._sldIdLst
order = [o if not hasattr(o, 'shapes') else lst[[sl.slide_id for sl in prs.slides].index(o.slide_id)] for o in order]
for el in list(lst):
    if el not in order: prs.part.drop_rel(el.rId)
    lst.remove(el)
for el in order: lst.append(el)
hota = prs.slides[15]
for ph in hota.placeholders:
    if ph.placeholder_format.idx == 100:
        ph.text_frame.paragraphs[0].runs[0].text = 'שקף גיבוי לשאלות'
prs.save(OUT)
print('saved', len(prs.slides), 'slides ->', OUT)
