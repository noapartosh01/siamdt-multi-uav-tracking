"""Results tables for the Anti-UAV410 / SiamDT presentation, as PowerPoint slides (Hebrew, right-to-left).

Sources:
  * Table IV / Table VI of the paper (Huang et al., TPAMI 2023)
  * our own recomputation from the official result files (results/SA_per_video_all_trackers.json)
Usage: python make_tables_pptx.py <out.pptx>
"""
import re
import sys
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

OUT = sys.argv[1]
DARK = RGBColor(0x1F, 0x2A, 0x37)
HEAD = RGBColor(0x2E, 0x4A, 0x6B)
HL = RGBColor(0xFF, 0xF2, 0xB3)      # highlight row (SiamDT)
GREY = RGBColor(0x60, 0x60, 0x60)
FONT = 'Arial'

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


HEB = re.compile('[֐-׿]')
# a stretch of English: words starting with a Latin letter, possibly several words ("Siam R-CNN", "global search")
LATIN = re.compile(r'[A-Za-z][A-Za-z0-9\-_./]*(?:[ ]+[A-Za-z][A-Za-z0-9\-_./]*)*')


def rtl_par(p, size, bold=False, color=DARK, align=PP_ALIGN.RIGHT):
    """Hebrew paragraph = right-to-left; every English stretch is its own run tagged en-US,
    the rest tagged he-IL, so PowerPoint orders mixed Hebrew/English text correctly."""
    p.alignment = align
    txt = ''.join(r.text for r in p.runs)
    for r in list(p.runs):
        p._p.remove(r._r)
    if HEB.search(txt):
        p._p.get_or_add_pPr().set('rtl', '1')
        pieces, pos = [], 0
        for m in LATIN.finditer(txt):
            if m.start() > pos:
                pieces.append((txt[pos:m.start()], 'he-IL'))
            pieces.append((m.group(0), 'en-US'))
            pos = m.end()
        if pos < len(txt):
            pieces.append((txt[pos:], 'he-IL'))
    else:
        pieces = [(txt, 'en-US')]
    for text, lang in pieces:
        r = p.add_run()
        r.text = text
        r.font.size, r.font.bold, r.font.name, r.font.color.rgb = Pt(size), bold, FONT, color
        rpr = r._r.get_or_add_rPr()
        rpr.set('lang', lang)
        if lang == 'he-IL':
            cs = rpr.makeelement(qn('a:cs'), {'typeface': FONT})
            rpr.append(cs)


def textbox(slide, text, top, size, bold=False, color=DARK, height=0.8):
    tb = slide.shapes.add_textbox(Inches(0.6), Inches(top), Inches(12.1), Inches(height))
    tf = tb.text_frame; tf.word_wrap = True
    for k, line in enumerate(text.split('\n')):
        p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        p.text = line
        rtl_par(p, size, bold, color)
    return tb


def table(slide, rows, top, col_w, highlight=(), font=16, row_h=0.45):
    """rows[0] = header. Columns are given right-to-left (first column appears on the right)."""
    n_r, n_c = len(rows), len(rows[0])
    left = (13.333 - sum(col_w)) / 2
    shp = slide.shapes.add_table(n_r, n_c, Inches(left), Inches(top), Inches(sum(col_w)), Inches(row_h * n_r))
    tbl = shp.table
    shp._element.graphic.graphicData.tbl.tblPr.set('rtl', '1')   # right-to-left column order
    for j, w in enumerate(col_w):
        tbl.columns[j].width = Inches(w)
    for i, row in enumerate(rows):
        tbl.rows[i].height = Inches(row_h)
        for j, val in enumerate(row):
            c = tbl.cell(i, j)
            c.text = str(val)
            p = c.text_frame.paragraphs[0]
            rtl_par(p, font, bold=(i == 0 or i in highlight), color=RGBColor(255, 255, 255) if i == 0 else DARK,
                    align=PP_ALIGN.CENTER)
            c.fill.solid()
            c.fill.fore_color.rgb = HEAD if i == 0 else (HL if i in highlight else
                                                        (RGBColor(0xF4, 0xF6, 0xF8) if i % 2 else RGBColor(255, 255, 255)))
    return tbl


def slide(title, subtitle=None):
    s = prs.slides.add_slide(BLANK)
    textbox(s, title, 0.35, 32, bold=True)
    if subtitle:
        textbox(s, subtitle, 1.05, 18, color=GREY)
    return s


# 1 - dataset
s = slide('הדאטהסט Anti-UAV410', '410 סרטונים תרמיים של רחפנים, כ-438 אלף מלבנים שסומנו ביד, תמונות ברוחב 640 ובגובה 512 פיקסלים, 25 פריימים בשנייה')
table(s, [['קבוצה', 'מספר סרטונים', 'תפקיד'],
          ['train', '200', 'אימון העוקב'],
          ['val', '90', 'כיוונון'],
          ['test', '120', 'בחינה (כל הציונים במצגת הם על הקבוצה הזו)'],
          ['סה"כ', '410', '']],
      2.0, [5.6, 2.4, 2.4], highlight=(3,), font=20, row_h=0.6)
textbox(s, 'מקור: המאמר, פרק III-C', 6.6, 14, color=GREY)

# 2 - overall results
s = slide('תוצאות כלליות: ציון SA על 120 סרטוני הבדיקה',
          'כל העוקבים אומנו על אותו דאטהסט (Anti-UAV410). ציון בין 0 ל-100 – גבוה יותר = טוב יותר')
table(s, [['מקום', 'עוקב', 'שנה', 'SA', 'איך מחפש'],
          ['1', 'SiamDT (המאמר)', '2023', '68.19', 'בכל התמונה'],
          ['2', 'GlobalTrack', '2020', '66.45', 'בכל התמונה'],
          ['3', 'Siam R-CNN', '2020', '63.00', 'בכל התמונה'],
          ['4', 'DropTrack', '2023', '60.15', 'חלון קטן'],
          ['5', 'MixFormerV2', '2023', '59.65', 'חלון קטן'],
          ['6', 'AiATrack', '2022', '59.56', 'חלון קטן'],
          ['7', 'Stark', '2021', '57.15', 'חלון קטן']],
      1.75, [1.2, 3.0, 1.4, 1.6, 2.6], highlight=(1,), font=18, row_h=0.52)
textbox(s, 'שלושת המקומות הראשונים – עוקבים שמחפשים בכל התמונה. SiamDT ראשון, יתרון קטן (1.7) על GlobalTrack.\n'
           'מקור: המאמר, טבלה IV. שחזרנו את המספרים בעצמנו מקבצי התוצאות הרשמיים: SiamDT 68.18 ו-GlobalTrack 66.43',
        6.0, 15, color=GREY, height=1.0)

# 3 - the hook video
s = slide('הסרטון: רחפן של 11 על 9 פיקסלים מעל הרים', 'סרטון בדיקה new10_train_newfix · 1,491 פריימים · "על הרחפן" = חפיפה (IoU) של 0.2 לפחות')
table(s, [['עוקב', 'בסרטון?', 'SA על הסרטון', '% פריימים על הרחפן', 'מה קורה'],
          ['DropTrack', '✓', '0.01', '1%', 'מאבד בפריים 19, לא חוזר'],
          ['MixFormerV2', '✓', '0.01', '1%', 'מאבד בפריים 19, לא חוזר'],
          ['AiATrack', '✓', '0.01', '1%', 'מאבד בפריים 19, לא חוזר'],
          ['GlobalTrack', '✗', '0.65', '86%', 'מאבד בפריים 18, חוזר בפריים 21'],
          ['SiamDT (המאמר)', '✓', '0.76', '96%', 'מאבד בפריים 18, חוזר בפריים 21']],
      1.9, [2.6, 1.3, 1.9, 2.4, 3.8], highlight=(5,), font=17, row_h=0.6)
textbox(s, 'מתוך 120 סרטוני הבדיקה, זה הסרטון שבו היתרון של SiamDT הכי גדול.\n'
           'מקור: חישוב שלנו מקבצי התוצאות הרשמיים שפרסמו הכותבים.', 6.0, 15, color=GREY, height=1.0)

# 4 - ablation
s = slide('מה הכי חשוב ב-SiamDT? (ניסוי הסרה)', 'הכותבים הסירו כל רכיב בנפרד ומדדו את הציון על 120 סרטוני הבדיקה')
table(s, [['גרסה', 'חיפוש בכל התמונה', '"זה הרחפן שלי?"', '"זה רחפן בכלל?"', 'דיכוי רקע', 'SA'],
          ['SiamNGS', '', '✓', '✓', '✓', '55.7'],
          ['SiamMS', '✓', '✓', '', '', '63.3'],
          ['SiamFS', '✓', '', '✓', '', '62.9'],
          ['SiamBDS', '✓', '✓', '', '✓', '64.9'],
          ['SiamDS', '✓', '✓', '✓', '', '64.2'],
          ['SiamDT (מלא)', '✓', '✓', '✓', '✓', '68.2']],
      1.8, [2.4, 2.4, 2.1, 2.1, 1.6, 1.2], highlight=(6,), font=17, row_h=0.55)
textbox(s, 'בלי חיפוש בכל התמונה הציון יורד מ-68.2 ל-55.7 (12.5-) – הרכיב הכי חשוב.\n'
           'מקור: המאמר, טבלה VI\n'
           'GS = global search · MS = matching semantics · FS = foreground semantics · BDS = background distractors suppression',
        5.9, 15, color=GREY, height=1.1)

# 5 - head to head
s = slide('SiamDT מול המתחרים, סרטון אחרי סרטון', 'בכמה מתוך 120 סרטוני הבדיקה SiamDT קיבל ציון גבוה יותר')
table(s, [['SiamDT מול', 'SiamDT טוב יותר', 'SiamDT גרוע יותר', 'תיקו (הפרש קטן מ-0.005)'],
          ['GlobalTrack (מקום 2)', '66', '20', '34'],
          ['DropTrack (מקום 4)', '102', '10', '8']],
      2.2, [3.6, 2.6, 2.6, 2.8], font=20, row_h=0.7)
textbox(s, 'מקור: חישוב שלנו מקבצי התוצאות הרשמיים (results/SA_per_video_all_trackers.json).', 6.6, 14, color=GREY)

prs.save(OUT)
print('wrote', OUT)
