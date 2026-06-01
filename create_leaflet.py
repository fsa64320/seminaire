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
import copy
import os

BASE = "/home/user/seminaire"

# ── helpers ──────────────────────────────────────────────────────────────────

def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)

def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for side, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if val:
            el = OxmlElement(f'w:{side}')
            el.set(qn('w:val'), val.get('val', 'single'))
            el.set(qn('w:sz'), str(val.get('sz', 4)))
            el.set(qn('w:space'), '0')
            el.set(qn('w:color'), val.get('color', '000000'))
            tcBorders.append(el)
    tcPr.append(tcBorders)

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
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    if os.path.exists(path):
        run = p.add_run()
        run.add_picture(path, width=Mm(width_mm))
    else:
        run = p.add_run(f"[IMAGE: {os.path.basename(path)}]")
        run.font.color.rgb = RGBColor(150, 150, 150)
    return p

def add_section_title(cell, text, bg_hex="1565C0", size=11):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # shade the paragraph via shading on the paragraph itself via pPr
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), bg_hex)
    pPr.append(shd)
    return p

def cell_vmerge_start(cell):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    vMerge = OxmlElement('w:vMerge')
    vMerge.set(qn('w:val'), 'restart')
    tcPr.append(vMerge)

# ── document setup ────────────────────────────────────────────────────────────

doc = Document()

# A4 landscape
section = doc.sections[0]
section.page_width  = Mm(297)
section.page_height = Mm(210)
section.left_margin   = Mm(8)
section.right_margin  = Mm(8)
section.top_margin    = Mm(8)
section.bottom_margin = Mm(8)

# ── helper : make a 2-column table (each panel = half A4 = ~138mm usable) ────

def make_two_col_table(doc, col_width_mm=134):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    for cell in tbl.rows[0].cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:w'), str(int(col_width_mm * 56.69)))  # EMU-ish twips
        tcW.set(qn('w:type'), 'dxa')
        tcPr.append(tcW)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    return tbl, tbl.rows[0].cells[0], tbl.rows[0].cells[1]

# ═══════════════════════════════════════════════════════════════
# PAGE 1  –  DOS (gauche) | COUVERTURE (droite)
# ═══════════════════════════════════════════════════════════════

tbl1, cell_back, cell_cover = make_two_col_table(doc)

# ── PANNEAU DOS (cell_back) ───────────────────────────────────
set_cell_bg(cell_back, "F5F5F5")

add_section_title(cell_back, "TRADUCTION EN ANGLAIS", bg_hex="1565C0", size=10)

add_paragraph(cell_back, "Des sous-titres en anglais sont disponibles en temps réel via Microsoft Teams.",
              size=9, space_after=4)

add_paragraph(cell_back, "Scannez le QR code pour rejoindre la session Teams :", size=9, bold=True, space_after=2)

add_image(cell_back, f"{BASE}/qr_teams.png", 45)

add_paragraph(cell_back, "tinyurl.com/sta0626", bold=True, size=10,
              color="1565C0", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

add_section_title(cell_back, "ACTIVER LES SOUS-TITRES TEAMS", bg_hex="1976D2", size=9)

steps = [
    ("1.", "Rejoignez la session via le lien / QR code ci-dessus."),
    ("2.", "En bas de l'écran Teams, cliquez sur les \"…\" (Plus d'options)."),
    ("3.", "Sélectionnez \"Activer les sous-titres en direct\"."),
    ("4.", "Les sous-titres apparaissent automatiquement en bas de l'écran."),
]
for num, step in steps:
    p = cell_back.add_paragraph(style='List Number')
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(f" {step}")
    run.font.size = Pt(8.5)

add_paragraph(cell_back, "", size=4)
add_paragraph(cell_back,
    "💡 Astuce : Sur mobile, appuyez sur l'écran pendant la réunion → icône sous-titres CC.",
    size=8, italic=True, color="555555", space_after=8)

add_section_title(cell_back, "LES ACTIVITÉS", bg_hex="2E7D32", size=10)
add_paragraph(cell_back, "Scannez les QR codes pour en savoir plus sur chaque activité :", size=8.5, space_after=4)

# 3 QR codes in a mini-table
mini = cell_back.add_table(rows=2, cols=3)
mini.alignment = WD_TABLE_ALIGNMENT.CENTER
activities = ["Doublage", "Rally\nEnvironnemental", "Stands"]
qr_files = ["qr_doublage.png", "qr_rally.png", "qr_stands.png"]
for i, (name, qrf) in enumerate(zip(activities, qr_files)):
    qr_cell = mini.rows[0].cells[i]
    qr_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    add_image(qr_cell, f"{BASE}/{qrf}", 35)
    label_cell = mini.rows[1].cells[i]
    add_paragraph(label_cell, name.replace('\n', ' '), size=7.5, bold=True,
                  align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)

# ── PANNEAU COUVERTURE (cell_cover) ──────────────────────────
set_cell_bg(cell_cover, "FFFFFF")

add_paragraph(cell_cover, "", size=10)  # top spacer

logo_path = f"{BASE}/logo.png"
add_image(cell_cover, logo_path, 95, align=WD_ALIGN_PARAGRAPH.CENTER)

add_paragraph(cell_cover, "", size=8)

add_paragraph(cell_cover, "SÉMINAIRE", bold=True, size=18,
              color="1565C0", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)

add_paragraph(cell_cover, "STA 2026", bold=True, size=28,
              color="1565C0", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

add_paragraph(cell_cover, "─────────────────────────",
              size=9, color="BBBBBB", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

add_paragraph(cell_cover, "Programme & Informations pratiques",
              size=10, italic=True, color="555555", align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)

# ═══════════════════════════════════════════════════════════════
# PAGE 2  –  AGENDA JOUR 1 (gauche) | AGENDA JOUR 2 (droite)
# ═══════════════════════════════════════════════════════════════

doc.add_page_break()
tbl2, cell_day1, cell_day2 = make_two_col_table(doc)

# ── AGENDA JOUR 1 ─────────────────────────────────────────────
set_cell_bg(cell_day1, "FAFAFA")
add_section_title(cell_day1, "JOUR 1  –  [DATE À COMPLÉTER]", bg_hex="1565C0", size=11)

agenda_j1 = [
    ("08:30", "Accueil & café"),
    ("09:00", "Ouverture du séminaire\n→ [Intervenant]"),
    ("09:30", "Session plénière 1\n→ [Titre de la présentation]"),
    ("10:30", "Pause café"),
    ("10:50", "Session plénière 2\n→ [Titre de la présentation]"),
    ("12:00", "Déjeuner"),
    ("13:30", "Activité : Doublage\n→ [Description courte]"),
    ("14:30", "Ateliers en groupes\n→ [Détails]"),
    ("16:00", "Pause"),
    ("16:20", "Restitution des ateliers"),
    ("17:30", "Fin de la journée"),
    ("19:30", "Dîner de séminaire"),
]

for time, desc in agenda_j1:
    p = cell_day1.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(f"{time}  ")
    r1.bold = True
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGBColor(0x15, 0x65, 0xC0)
    r2 = p.add_run(desc)
    r2.font.size = Pt(8.5)

# ── AGENDA JOUR 2 ─────────────────────────────────────────────
set_cell_bg(cell_day2, "FAFAFA")
add_section_title(cell_day2, "JOUR 2  –  [DATE À COMPLÉTER]", bg_hex="1976D2", size=11)

agenda_j2 = [
    ("08:30", "Accueil & café"),
    ("09:00", "Session plénière 3\n→ [Titre de la présentation]"),
    ("10:00", "Pause café"),
    ("10:20", "Session plénière 4\n→ [Titre de la présentation]"),
    ("11:30", "Rally environnemental\n→ [Description courte]"),
    ("12:30", "Déjeuner"),
    ("13:30", "Visite des stands\n→ [Description courte]"),
    ("15:00", "Pause"),
    ("15:20", "Table ronde / échanges"),
    ("16:30", "Synthèse & clôture\n→ [Intervenant]"),
    ("17:00", "Fin du séminaire"),
]

for time, desc in agenda_j2:
    p = cell_day2.add_paragraph()
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(f"{time}  ")
    r1.bold = True
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGBColor(0x19, 0x76, 0xD2)
    r2 = p.add_run(desc)
    r2.font.size = Pt(8.5)

add_paragraph(cell_day2, "", size=6)
add_section_title(cell_day2, "WIFI", bg_hex="37474F", size=9)
add_paragraph(cell_day2, "Réseau : [NOM DU RÉSEAU]", size=9, bold=True, space_after=1)
add_paragraph(cell_day2, "Mot de passe : [MOT DE PASSE]", size=9, space_after=4)

# ── save ──────────────────────────────────────────────────────
out = f"{BASE}/leaflet_STA2026.docx"
doc.save(out)
print(f"Fichier créé : {out}")
