"""
Leaflet STA 2026 – Ajout page 2 (agenda) sur la base du fichier utilisateur
"""

from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE = "/home/user/seminaire"
SRC  = f"{BASE}/leaflet_STA2026.docx"

NAVY      = "0D2D6E"
DARKBLUE  = "0A2055"
BLUE      = "1565C0"
BLUE2     = "1976D2"
GOLD      = "F5A623"
WHITE     = "FFFFFF"
LIGHTBLUE = "AAC4E8"

TAG_COLORS = {
    "TALK":      "6AB0F5",
    "MEAL":      "4CAF7D",
    "ACTIVITY":  GOLD,
    "LOGISTICS": "8899AA",
}

# ── helpers ──────────────────────────────────────────────────

def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for old in tcPr.findall(qn('w:shd')):
        tcPr.remove(old)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_para_bg(p, hex_color):
    pPr = p._p.get_or_add_pPr()
    for old in pPr.findall(qn('w:shd')):
        pPr.remove(old)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    pPr.append(shd)

def set_cell_margins(cell, mm=5):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for side in ('top','left','bottom','right'):
        m = OxmlElement(f'w:{side}')
        m.set(qn('w:w'), str(int(mm * 56.69)))
        m.set(qn('w:type'), 'dxa')
        tcMar.append(m)
    tcPr.append(tcMar)

def para(cell, text, bold=False, sz=11, color=WHITE,
         align=WD_ALIGN_PARAGRAPH.LEFT, sb=0, sa=2, italic=False):
    p = cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    run = p.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.size = Pt(sz)
    run.font.color.rgb = RGBColor(*bytes.fromhex(color))
    return p

def section_hdr(cell, text, bg=BLUE, fg=WHITE, sz=15, sb=8, sa=6):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(sz)
    run.font.color.rgb = RGBColor(*bytes.fromhex(fg))
    set_para_bg(p, bg)
    return p

def divider(cell, color="1E4080"):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(0)
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot = OxmlElement('w:bottom')
    bot.set(qn('w:val'), 'single')
    bot.set(qn('w:sz'), '4')
    bot.set(qn('w:space'), '1')
    bot.set(qn('w:color'), color)
    pBdr.append(bot)
    pPr.append(pBdr)

def agenda_item(cell, time_str, title, subtitle=None, tag=None):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(1)

    if time_str:
        r = p.add_run(f"{time_str}  ")
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))

    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))

    if tag and tag in TAG_COLORS:
        r = p.add_run(f"  {tag}")
        r.font.size = Pt(8)
        r.italic = True
        r.font.color.rgb = RGBColor(*bytes.fromhex(TAG_COLORS[tag]))

    if subtitle:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after  = Pt(3)
        r2 = p2.add_run(f"      {subtitle}")
        r2.font.size = Pt(9)
        r2.italic = True
        r2.font.color.rgb = RGBColor(*bytes.fromhex(LIGHTBLUE))
    else:
        p.paragraph_format.space_after = Pt(4)

    divider(cell)

def stand_item(cell, name, presenter):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after  = Pt(2)
    r1 = p.add_run(f"  ▸  {name}  ")
    r1.font.size = Pt(9.5)
    r1.bold = True
    r1.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))
    r2 = p.add_run(f"– {presenter}")
    r2.font.size = Pt(8.5)
    r2.italic = True
    r2.font.color.rgb = RGBColor(*bytes.fromhex(LIGHTBLUE))

# ── Charger le fichier utilisateur ───────────────────────────

doc = Document(SRC)

# Ajouter un saut de page après le contenu existant
doc.add_page_break()

# ── Construire la table pleine page pour l'agenda ─────────────

# S'assurer que les marges de section sont à zéro
s = doc.sections[0]
s.left_margin = s.right_margin  = Mm(0)
s.top_margin  = s.bottom_margin = Mm(0)

tbl = doc.add_table(rows=1, cols=2)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl.style = 'Table Grid'

# Supprimer les bordures de la table
tbl_el = tbl._tbl
tblPr_list = tbl_el.findall(qn('w:tblPr'))
tblPr = tblPr_list[0] if tblPr_list else OxmlElement('w:tblPr')
tblBorders = OxmlElement('w:tblBorders')
for side in ('top','left','bottom','right','insideH','insideV'):
    el = OxmlElement(f'w:{side}')
    el.set(qn('w:val'), 'none')
    tblBorders.append(el)
tblPr.append(tblBorders)

half = int(148.5 * 56.69)  # 148.5mm en twips
c_day1 = tbl.rows[0].cells[0]
c_day2 = tbl.rows[0].cells[1]

for cell in [c_day1, c_day2]:
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = OxmlElement('w:tcW')
    tcW.set(qn('w:w'), str(half))
    tcW.set(qn('w:type'), 'dxa')
    tcPr.append(tcW)
    set_cell_margins(cell, mm=5)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP

set_cell_bg(c_day1, NAVY)
set_cell_bg(c_day2, NAVY)

# ── LUNDI 22 JUIN ─────────────────────────────────────────────

section_hdr(c_day1, "LUNDI  22 JUIN", bg=BLUE, sz=15, sb=8, sa=6)

for t, title, sub, tag in [
    ("08:30",         "Shuttle departure from Paris",            None,                 "LOGISTICS"),
    ("10:00 – 10:45", "Welcome breakfast",                       None,                 "MEAL"),
    ("10:45 – 11:00", "Introduction / Safety moment",            None,                 "TALK"),
    ("11:00 – 11:30", "Opening speech (Jean-François)",          "Auditorium",         "TALK"),
    ("11:30 – 12:30", "Presentation 1: Celebrate our Success 1", "Auditorium",         "TALK"),
    ("12:30 – 14:00", "Lunch",                                   None,                 "MEAL"),
    ("14:00 – 16:00", "Activity: Movie dubbing",                 "6-7 people / group", "ACTIVITY"),
    ("16:00 – 16:30", "Break",                                   None,                 None),
    ("16:30 – 18:30", "Environmental rally",                     "Outdoor",            "ACTIVITY"),
    ("18:30 – 19:00", "Break & Check-in",                        None,                 None),
    ("19:00 – 20:00", "Cocktail hour",                           None,                 "MEAL"),
    ("20:00 – 21:30", "Dinner",                                  "Round table",        "MEAL"),
    ("21:30 – 01:00", "Evening party",                           None,                 "ACTIVITY"),
]:
    agenda_item(c_day1, t, title, sub, tag)

# ── MARDI 23 JUIN ─────────────────────────────────────────────

section_hdr(c_day2, "MARDI  23 JUIN", bg=BLUE2, sz=15, sb=8, sa=6)

agenda_item(c_day2, "07:00 – 08:30", "Breakfast & Check-out",   None,       "MEAL")
agenda_item(c_day2, "08:30 – 08:35", "Safety moment Cyber",     "5 rooms",  "TALK")

# Bloc Tech Stands
p_s = c_day2.add_paragraph()
p_s.paragraph_format.space_before = Pt(3)
p_s.paragraph_format.space_after  = Pt(1)
r = p_s.add_run("08:30 – 10:30  ")
r.bold = True; r.font.size = Pt(9.5)
r.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))
r = p_s.add_run("5 Tech Stands (20 min/stand)")
r.bold = True; r.font.size = Pt(11)
r.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))
r = p_s.add_run("  TALK")
r.font.size = Pt(8); r.italic = True
r.font.color.rgb = RGBColor(*bytes.fromhex(TAG_COLORS["TALK"]))

for name, presenter in [
    ("Aeolian cyber attack",  "Florent Auberger"),
    ("IOT demo",              "Nicolas Heitz / Arnaud Briole"),
    ("Augmented architect",   "Frédérick Sales"),
    ("TDF",                   "Amin Aissous / Jeremy Darchy"),
    ("EV Charging in Action", "Amina Mimouni / Mathieu Petit"),
]:
    stand_item(c_day2, name, presenter)

divider(c_day2)

agenda_item(c_day2, "10:30 – 10:45", "Break",                                    None,          None)
agenda_item(c_day2, "10:45 – 11:45", "Presentation 1: Celebrate our Success 2",  "Auditorium",  "TALK")
agenda_item(c_day2, "11:45 – 12:00", "Group photo",                               None,          "ACTIVITY")
agenda_item(c_day2, "12:00 – 14:00", "Lunch",                                     None,          "MEAL")
agenda_item(c_day2, "14:00 – 16:00", "Kevin Micoud: show",                        "Auditorium",  "ACTIVITY")
agenda_item(c_day2, "16:00 – 16:15", "Closing speech (Jean-François)",            "Auditorium",  "TALK")
agenda_item(c_day2, "16:45",         "Shuttle back to Paris",                     None,          "LOGISTICS")

# Légende
section_hdr(c_day2, "LÉGENDE", bg=DARKBLUE, sz=9, sb=6, sa=3)
p_leg = c_day2.add_paragraph()
p_leg.paragraph_format.space_before = Pt(2)
p_leg.paragraph_format.space_after  = Pt(4)
p_leg.alignment = WD_ALIGN_PARAGRAPH.CENTER
for label, col in [("● TALK","6AB0F5"),("  ● MEAL","4CAF7D"),
                   ("  ● ACTIVITY",GOLD),("  ● LOGISTICS","8899AA")]:
    r = p_leg.add_run(label)
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(*bytes.fromhex(col))

# ── Sauvegarde ────────────────────────────────────────────────
doc.save(SRC)
print(f"OK → {SRC}")
