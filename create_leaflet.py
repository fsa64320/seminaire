"""
Génération du leaflet STA 2026 - format A4 plié en 2 (4 panneaux)
Layout landscape A4 x 2 pages :
  Page 1 : [Panneau 4 - DOS] | [Panneau 1 - COUVERTURE]
  Page 2 : [Panneau 2 - INTÉRIEUR GAUCHE] | [Panneau 3 - INTÉRIEUR DROITE]
"""

from docx import Document
from docx.shared import Mm, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

BASE = "/home/user/seminaire"

# Palette
NAVY       = "0D2D6E"   # fond bleu marine
NAVY_LIGHT = "1565C0"   # titres de section
GOLD       = "F5A623"   # accents (activités)
WHITE      = "FFFFFF"
LIGHT_BG   = "E8EEF8"   # fond intérieur (très légèrement bleu)

# ── helpers ──────────────────────────────────────────────────────────────────

def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def add_paragraph(cell, text, bold=False, size=10, color=None, align=WD_ALIGN_PARAGRAPH.LEFT,
                  space_before=0, space_after=2, italic=False):
    p = cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*bytes.fromhex(color))
    return p

def add_image(cell, path, width_mm, align=WD_ALIGN_PARAGRAPH.CENTER):
    p = cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    if os.path.exists(path):
        run = p.add_run()
        run.add_picture(path, width=Mm(width_mm))
    else:
        run = p.add_run(f"[{os.path.basename(path)}]")
        run.font.color.rgb = RGBColor(180, 180, 180)
    return p

def add_section_title(cell, text, bg_hex=NAVY_LIGHT, fg_hex=WHITE, size=10):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(*bytes.fromhex(fg_hex))
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), bg_hex)
    pPr.append(shd)
    return p

def set_page_bg(section_el, hex_color):
    """Ajoute une couleur de fond à la page via background element."""
    pass  # Word ne supporte pas nativement le fond de page via python-docx;
          # on simule via les cellules du tableau pleine largeur.

# ── document setup ────────────────────────────────────────────────────────────

doc = Document()

section = doc.sections[0]
section.page_width  = Mm(297)
section.page_height = Mm(210)
section.left_margin   = Mm(6)
section.right_margin  = Mm(6)
section.top_margin    = Mm(6)
section.bottom_margin = Mm(6)

def make_two_col_table(doc, col_width_mm=135):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    for cell in tbl.rows[0].cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:w'), str(int(col_width_mm * 56.69)))
        tcW.set(qn('w:type'), 'dxa')
        tcPr.append(tcW)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    return tbl, tbl.rows[0].cells[0], tbl.rows[0].cells[1]

def agenda_row(cell, time_str, title, subtitle=None, tag=None, tag_color=GOLD, text_color=WHITE):
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    # time
    r1 = p.add_run(f"{time_str}  ")
    r1.bold = True
    r1.font.size = Pt(7.5)
    r1.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))
    # title
    r2 = p.add_run(title)
    r2.bold = True
    r2.font.size = Pt(8)
    r2.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))
    if tag:
        r3 = p.add_run(f"  [{tag}]")
        r3.font.size = Pt(6.5)
        r3.font.color.rgb = RGBColor(*bytes.fromhex(tag_color))
        r3.italic = True
    if subtitle:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(3)
        r = p2.add_run(f"   {subtitle}")
        r.font.size = Pt(7)
        r.italic = True
        r.font.color.rgb = RGBColor(180, 200, 230)
    else:
        p.paragraph_format.space_after = Pt(3)

# ═══════════════════════════════════════════════════════════════
# PAGE 1  –  DOS (gauche) | COUVERTURE (droite)
# ═══════════════════════════════════════════════════════════════

tbl1, cell_back, cell_cover = make_two_col_table(doc)

# ── PANNEAU DOS – fond bleu marine ───────────────────────────
set_cell_bg(cell_back, NAVY)

add_section_title(cell_back, "TRADUCTION EN ANGLAIS", bg_hex=NAVY_LIGHT, fg_hex=WHITE, size=10)

add_paragraph(cell_back,
    "Des sous-titres en anglais sont disponibles en temps réel via Microsoft Teams.",
    size=8.5, color=WHITE, space_after=3)

add_paragraph(cell_back, "Rejoignez la session Teams :", size=8.5, bold=True, color=GOLD, space_after=1)

add_image(cell_back, f"{BASE}/qr_teams.png", 42)

add_paragraph(cell_back, "tinyurl.com/sta0626", bold=True, size=10,
              color=GOLD, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=5)

add_section_title(cell_back, "COMMENT ACTIVER LES SOUS-TITRES", bg_hex="1565C0", fg_hex=WHITE, size=9)

steps = [
    "Rejoignez la session via le QR code ou le lien ci-dessus.",
    'Cliquez sur "…" (Plus d\'options) en bas de l\'écran Teams.',
    'Sélectionnez "Activer les sous-titres en direct".',
    "Les sous-titres s'affichent automatiquement en bas de l'écran.",
]
for i, step in enumerate(steps, 1):
    p = cell_back.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    r_num = p.add_run(f"{i}. ")
    r_num.bold = True
    r_num.font.size = Pt(8)
    r_num.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))
    r_txt = p.add_run(step)
    r_txt.font.size = Pt(8)
    r_txt.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))

add_paragraph(cell_back, "", size=3)
add_paragraph(cell_back,
    "Sur mobile : appuyez sur l'écran → icône sous-titres CC",
    size=7.5, italic=True, color="AAC4E8", space_after=6)

add_section_title(cell_back, "EN SAVOIR PLUS SUR LES ACTIVITÉS", bg_hex="1A5C2A", fg_hex=WHITE, size=9)
add_paragraph(cell_back, "Scannez les QR codes :", size=8, color=WHITE, space_after=3)

mini = cell_back.add_table(rows=2, cols=3)
mini.alignment = WD_TABLE_ALIGNMENT.CENTER
activities = ["Movie Dubbing", "Environmental Rally", "Tech Stands"]
qr_files   = ["qr_doublage.png", "qr_rally.png", "qr_stands.png"]
for i, (name, qrf) in enumerate(zip(activities, qr_files)):
    qr_cell = mini.rows[0].cells[i]
    set_cell_bg(qr_cell, NAVY)
    qr_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    add_image(qr_cell, f"{BASE}/{qrf}", 32)
    lbl = mini.rows[1].cells[i]
    set_cell_bg(lbl, NAVY)
    add_paragraph(lbl, name, size=7, bold=True,
                  align=WD_ALIGN_PARAGRAPH.CENTER, color=GOLD, space_before=0, space_after=2)

# ── PANNEAU COUVERTURE – fond bleu marine ────────────────────
set_cell_bg(cell_cover, NAVY)

add_paragraph(cell_cover, "", size=12)  # spacer haut

logo_path = f"{BASE}/logo.png"
add_image(cell_cover, logo_path, 90, align=WD_ALIGN_PARAGRAPH.CENTER)

add_paragraph(cell_cover, "", size=6)

add_paragraph(cell_cover, "SÉMINAIRE", bold=True, size=16,
              color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=1)

add_paragraph(cell_cover, "STA 2026", bold=True, size=30,
              color=GOLD, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=3)

add_paragraph(cell_cover, "22 – 23 JUIN 2026", bold=False, size=11,
              color="AAC4E8", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

add_paragraph(cell_cover, "────────────────────",
              size=9, color="2A4A8A", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

add_paragraph(cell_cover, "Programme & Informations pratiques",
              size=9, italic=True, color="AAC4E8", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

# ═══════════════════════════════════════════════════════════════
# PAGE 2  –  LUNDI (gauche) | MARDI (droite)
# ═══════════════════════════════════════════════════════════════

doc.add_page_break()
tbl2, cell_day1, cell_day2 = make_two_col_table(doc)

# ── LUNDI 22 JUIN ─────────────────────────────────────────────
set_cell_bg(cell_day1, NAVY)
add_section_title(cell_day1, "LUNDI  22 JUIN", bg_hex=NAVY_LIGHT, fg_hex=WHITE, size=11)

agenda_j1 = [
    ("08:30",         "Shuttle departure from Paris",  None,                    "LOGISTICS"),
    ("10:00 – 10:45", "Welcome breakfast",             None,                    "MEAL"),
    ("10:45 – 11:00", "Introduction / Safety moment", None,                    "TALK"),
    ("11:00 – 11:30", "Opening speech (Jean-François)","Auditorium",            "TALK"),
    ("11:30 – 12:30", "Presentation 1: Celebrate our Success 1", "Auditorium", "TALK"),
    ("12:30 – 14:00", "Lunch",                         None,                    "MEAL"),
    ("14:00 – 16:00", "Activity: Movie dubbing",       "6-7 people / group",    "ACTIVITY"),
    ("16:00 – 16:30", "Break",                         None,                    None),
    ("16:30 – 18:30", "Environmental rally",           "Outdoor",               "ACTIVITY"),
    ("18:30 – 19:00", "Break & Check-in",              None,                    None),
    ("19:00 – 20:00", "Cocktail hour",                 None,                    "MEAL"),
    ("20:00 – 21:30", "Dinner",                        "Round table",           "MEAL"),
    ("21:30 – 01:00", "Evening party",                 None,                    "ACTIVITY"),
]

tag_colors = {"TALK": "6AB0F5", "MEAL": "5CB85C", "ACTIVITY": GOLD, "LOGISTICS": "AAAAAA"}

for time_str, title, subtitle, tag in agenda_j1:
    tc = tag_colors.get(tag, WHITE) if tag else WHITE
    agenda_row(cell_day1, time_str, title, subtitle, tag, tag_color=tc)

# ── MARDI 23 JUIN ─────────────────────────────────────────────
set_cell_bg(cell_day2, NAVY)
add_section_title(cell_day2, "MARDI  23 JUIN", bg_hex="1565C0", fg_hex=WHITE, size=11)

agenda_j2 = [
    ("07:00 – 08:30", "Breakfast & Check-out",           None,           "MEAL"),
    ("08:30 – 08:35", "Safety moment Cyber",             "5 rooms",      "TALK"),
    ("08:30 – 10:30", "5 Tech Stands (20 min/stand)",   None,           "TALK"),
    (None,            "Stand #1: Aeolian cyber attack",  "Florent Auberger",  None),
    (None,            "Stand #2: IOT demo",              "Nicolas Heitz / Arnaud Briole", None),
    (None,            "Stand #3: Augmented architect",   "Frédérick Sales",   None),
    (None,            "Stand #4: TDF",                   "Amin Aissous / Jeremy Darchy", None),
    (None,            "Stand #5: EV Charging in Action", "Amina Mimouni / Mathieu Petit", None),
    ("10:30 – 10:45", "Break",                           None,           None),
    ("10:45 – 11:45", "Presentation 1: Celebrate our Success 2", "Auditorium", "TALK"),
    ("11:45 – 12:00", "Group photo",                     None,           "ACTIVITY"),
    ("12:00 – 14:00", "Lunch",                           None,           "MEAL"),
    ("14:00 – 16:00", "Kevin Micoud: show",              "Auditorium",   "ACTIVITY"),
    ("16:00 – 16:15", "Closing speech (Jean-François)",  "Auditorium",   "TALK"),
    ("16:45",         "Shuttle back to Paris",           None,           "LOGISTICS"),
]

for entry in agenda_j2:
    time_str, title, subtitle, tag = entry
    if time_str is None:
        # sous-entrée stand – affichée en retrait
        p = cell_day2.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(f"      • {title}")
        r.font.size = Pt(7.5)
        r.font.color.rgb = RGBColor(180, 200, 230)
        if subtitle:
            r2 = p.add_run(f"  – {subtitle}")
            r2.font.size = Pt(7)
            r2.italic = True
            r2.font.color.rgb = RGBColor(140, 170, 210)
    else:
        tc = tag_colors.get(tag, WHITE) if tag else WHITE
        agenda_row(cell_day2, time_str, title, subtitle, tag, tag_color=tc)

# ── save ──────────────────────────────────────────────────────
out = f"{BASE}/leaflet_STA2026.docx"
doc.save(out)
print(f"Fichier créé : {out}")
