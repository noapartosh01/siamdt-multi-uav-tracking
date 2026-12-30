# Short version of the improved deck: 24 -> 15 main slides + 1 backup (HOTA).
# Usage: python shorten_presentation.py <improved 24-slide pptx> <out.pptx>
# Reuses the helpers of improve_presentation.py (imported without running it).
import sys, re, copy, importlib.util, os
from pptx import Presentation

SRC, OUT = sys.argv[1], sys.argv[2]

# load helper functions from improve_presentation.py without executing its slide-building part
src = open(os.path.join(os.path.dirname(__file__), 'improve_presentation.py'), encoding='utf-8').read()
helpers = src.split('NEW = {}')[0].split('SRC, OUT, MEDIA = sys.argv[1], sys.argv[2], sys.argv[3]')
ns = {}
exec(helpers[0], ns)
prs = Presentation(SRC)
ns['prs'] = prs
exec(helpers[1].replace('prs = Presentation(SRC)\n', ''), ns)
g = ns
ACC, GRAY, PEACH, BEIGE, DARK, INK, MUTED, CREAM = (g[k] for k in
    ('ACC', 'GRAY', 'PEACH', 'BEIGE', 'DARK', 'INK', 'MUTED', 'CREAM'))
text, box, arrow, new_slide, source = g['text'], g['box'], g['arrow'], g['new_slide'], g['source']

ids = list(prs.slides._sldIdLst)
S = lambda n: ids[n - 1]          # slide number in the 24-slide deck -> sldId

# ---- merged slide: limitations + improvements ----
s = new_slide('ביקורת', 'חסרונות, ומה אפשר לשפר',
    'עכשיו ביקורת. לכל חיסרון: העובדה, ומה אפשר לעשות. '
    'אחת: היתרון על GlobalTrack קטן, 68.2 מול 66.4, והמאמר עצמו קורא לזה slight gain. וגם, בגרפים לפי אתגר המאמר לא משווה אליו. היה צריך השוואה מלאה מולו. '
    'שתיים: איטי. אצלנו 0.13 שניות לפריים, כ-8 פריימים בשנייה, כשהווידאו ב-25. המאמר לא מדווח מהירות. '
    'הצעה: חיפוש היברידי. כל עוד העוקב בטוח, מחפשים בחלון מקומי שזה זול, ועוברים לחיפוש בכל הפריים רק כשהביטחון יורד. '
    'שלוש: הוא אף פעם לא אומר "אין מטרה". בכל 16,227 הפריימים שהרצנו הוא החזיר מלבן. בציון זה עולה עד כ-2 נקודות, כי רק ב-2% מהפריימים אין רחפן, אבל במערכת אמיתית זו התראת שווא. '
    'הצעה: כבר יש ענף ששואל "זה רחפן בכלל?". אם הציון שלו מתחת לסף, מחזירים "אין מטרה". '
    'ארבע: אין מודל תנועה. כל פריים מוחלט כמעט בנפרד. הצעה: מסנן קלמן ונתוני מצלמה, אזימוט והגבהה. זו העבודה העתידית שהכותבים עצמם מציעים. '
    'חמש: מותאם לרחפן אחד. על LaSOT, מטרות כלליות, הוא מקבל 57.7 מול 71.3 של SwinTrack. '
    'וההצעה הכי קשורה לסמינר: הרחבה ל-MOT, כמה רחפנים עם שיוך זהויות, והערכה ב-HOTA.')
rows = [('יתרון קטן', '68.2 מול 66.4 של GlobalTrack, והמאמר לא משווה אליו לפי אתגר', 'השוואה מלאה מול GlobalTrack, לפי אתגר ולפי גודל'),
        ('איטי', '0.13 שניות לפריים, כ-8 בשנייה, מול וידאו של 25', 'חיפוש היברידי: מקומי כשבטוח, בכל הפריים רק כשהביטחון יורד'),
        ('לא אומר "אין מטרה"', 'החזיר מלבן בכל 16,227 הפריימים שהרצנו', 'סף על ציון "זה רחפן בכלל?": מתחתיו מחזירים "אין מטרה"'),
        ('אין מודל תנועה', 'כל פריים מוחלט כמעט בנפרד, בלי ניבוי מסלול', 'מסנן קלמן + אזימוט והגבהה של המצלמה (העבודה העתידית במאמר)'),
        ('רחפן אחד בלבד', 'לא מכליל: ב-LaSOT ציון 57.7 מול 71.3 של SwinTrack', 'הרחבה ל-MOT: כמה רחפנים, שיוך זהויות, הערכה ב-HOTA')]
for xr, w, h in [(9.5, 1.95, 'החיסרון'), (7.4, 2.95, 'העובדה'), (4.1, 3.6, 'מה אפשר לשפר')]:
    text(s, xr - w, 1.33, w, 0.25, h, size=11, color=MUTED, bold=True)
for i, (lim, fact, imp) in enumerate(rows):
    y = 1.6 + i * 0.68
    box(s, 4.35, y, 5.15, 0.6, fill=BEIGE)
    box(s, 0.5, y, 3.6, 0.6, fill=PEACH)
    text(s, 7.55, y, 1.85, 0.6, lim, size=14, color=INK, bold=True, anchor='ctr')
    text(s, 4.5, y, 2.95, 0.6, fact, size=11, color=MUTED, anchor='ctr')
    arrow(s, 4.1, y + 0.2, w=0.22, h=0.2)
    text(s, 0.6, y, 3.4, 0.6, imp, size=11, color=INK, anchor='ctr')
source(s, 'מקורות: טבלאות IV ו-V במאמר; ההרצה שלנו (15 סרטונים, 16,227 פריימים); פרק VI במאמר.', y=5.12)
merged = list(prs.slides._sldIdLst)[-1]

# ---- conclusions: end with a thank-you (replaces the separate thank-you slide) ----
concl = prs.slides[22]
for sh in concl.shapes:
    if sh.has_text_frame and sh.text_frame.text.startswith('חיפוש בכל הפריים הוא מה'):
        r = sh.text_frame.paragraphs[0].runs[-1]
        r.text = r.text + ' תודה!'
nf = concl.notes_slide.notes_text_frame
nf.text = nf.text.replace('תודה.', 'תודה רבה, אשמח לשאלות.')

# ---- backup slide label on HOTA ----
hota = prs.slides[15]
for ph in hota.placeholders:
    if ph.placeholder_format.idx == 100:
        ph.text_frame.paragraphs[0].runs[0].text = 'שקף גיבוי לשאלות: הקשר לסמינר'

# ---- four-steps slide: next slide is now the detailed one, not the video frames ----
four = prs.slides[9]
nf = four.notes_slide.notes_text_frame
nf.text = nf.text.replace('בשקף הבא נראה את זה על הסרטון האמיתי.', 'בשקף הבא נפרק את שלבים 2 עד 4 לעומק.')

# ---- order: 15 main + HOTA backup ----
keep = [S(1), S(2), S(4), S(6), S(7), S(8), S(10), S(12), S(13), S(15), S(17), S(19), S(20), merged, S(23), S(16)]
drop = [el for el in prs.slides._sldIdLst if el not in keep]
lst = prs.slides._sldIdLst
for el in drop:
    prs.part.drop_rel(el.rId)
for el in list(lst): lst.remove(el)
for el in keep: lst.append(el)
prs.save(OUT)
print('saved', len(prs.slides), 'slides ->', OUT)
