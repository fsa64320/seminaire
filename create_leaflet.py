"""
Leaflet STA 2026 – v3
Pages remplies entièrement + agenda expansé + logo STA couverture
"""

from docx import Document
from docx.shared import Mm, Pt, RGBColor, Emu, Twips
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

BASE = "/home/user/seminaire"

NAVY      = "0D2D6E"
NAVY2     = "112F75"
BLUE      = "1565C0"
BLUE2     = "1976D2"
GOLD      = "F5A623"
WHITE     = "FFFFFF"
LIGHTBLUE = "AAC4E8"
DARKBLUE  = "0A2055"

# ── helpers ──────────────────────────────────────────────────

def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    # remove old shd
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

def set_cell_height(cell, height_twips):
    tr = cell._tc.getparent()
    trPr = tr.get_or_add_trPr()
    trHeight = OxmlElement('w:trHeight')
    trHeight.set(qn('w:val'), str(height_twips))
    trHeight.set(qn('w:hRule'), 'atLeast')
    trPr.append(trHeight)

def para(cell, text, bold=False, sz=10, color=WHITE, align=WD_ALIGN_PARAGRAPH.LEFT,
         sb=0, sa=2, italic=False, bg=None):
    p = cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    run = p.add_run(text)
    run.bold   = bold
    run.italic = italic
    run.font.size = Pt(sz)
    run.font.color.rgb = RGBColor(*bytes.fromhex(color))
    if bg:
        set_para_bg(p, bg)
    return p

def img(cell, path, width_mm, align=WD_ALIGN_PARAGRAPH.CENTER, sb=3, sa=3):
    p = cell.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    if os.path.exists(path):
        run = p.add_run()
        run.add_picture(path, width=Mm(width_mm))
    else:
        run = p.add_run(f"[ {os.path.basename(path)} ]")
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(100, 140, 200)
    return p

def section_hdr(cell, text, bg=BLUE, fg=WHITE, sz=10, sb=6, sa=4):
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

def divider(cell, color=BLUE):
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
    return p

TAG_COLORS = {
    "TALK":      "6AB0F5",
    "MEAL":      "4CAF7D",
    "ACTIVITY":  GOLD,
    "LOGISTICS": "8899AA",
}

def agenda_item(cell, time_str, title, subtitle=None, tag=None):
    """Ligne d'agenda avec time + titre + tag optionnel + sous-titre."""
    p = cell.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(1)

    if time_str:
        r_time = p.add_run(f"{time_str}  ")
        r_time.bold = True
        r_time.font.size = Pt(9.5)
        r_time.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))

    r_title = p.add_run(title)
    r_title.bold = True
    r_title.font.size = Pt(11)
    r_title.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))

    if tag and tag in TAG_COLORS:
        r_tag = p.add_run(f"  {tag}")
        r_tag.font.size = Pt(8)
        r_tag.italic = True
        r_tag.font.color.rgb = RGBColor(*bytes.fromhex(TAG_COLORS[tag]))

    if subtitle:
        p2 = cell.add_paragraph()
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after  = Pt(3)
        r2 = p2.add_run(f"      {subtitle}")
        r2.font.size = Pt(9)
        r2.italic = True
        r2.font.color.rgb = RGBColor(*bytes.fromhex(LIGHTBLUE))
    else:
        p.paragraph_format.space_after = Pt(3)

    divider(cell, "1E4080")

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

# ── Document ─────────────────────────────────────────────────

doc = Document()
s = doc.sections[0]
s.page_width  = Mm(297)
s.page_height = Mm(210)
s.left_margin = s.right_margin  = Mm(0)
s.top_margin  = s.bottom_margin = Mm(0)

def full_page_table(doc, padding_mm=5):
    """Table 2 colonnes pleine page, sans marges."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    # fix border = none between cells
    tbl_el = tbl._tbl
    tblPr = tbl_el.find(qn('w:tblPr')) or OxmlElement('w:tblPr')
    tblBorders = OxmlElement('w:tblBorders')
    for side in ('top','left','bottom','right','insideH','insideV'):
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'), 'none')
        tblBorders.append(el)
    tblPr.append(tblBorders)
    # col width = half page = 148.5mm in twips (1mm = 56.69 twips)
    half = int(148.5 * 56.69)
    for cell in tbl.rows[0].cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:w'), str(half))
        tcW.set(qn('w:type'), 'dxa')
        tcPr.append(tcW)
        # inner cell margin
        tcMar = OxmlElement('w:tcMar')
        for side in ('top','left','bottom','right'):
            m = OxmlElement(f'w:{side}')
            m.set(qn('w:w'), str(int(padding_mm * 56.69)))
            m.set(qn('w:type'), 'dxa')
            tcMar.append(m)
        tcPr.append(tcMar)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    return tbl, tbl.rows[0].cells[0], tbl.rows[0].cells[1]

# ════════════════════════════════════════════════════════
# PAGE 1 : DOS (gauche) | COUVERTURE (droite)
# ════════════════════════════════════════════════════════

tbl1, c_back, c_cover = full_page_table(doc)
set_cell_bg(c_back,  NAVY)
set_cell_bg(c_cover, NAVY)

# ── DOS ──────────────────────────────────────────────────

section_hdr(c_back, "▶  TRADUCTION EN ANGLAIS", bg=BLUE, sz=11, sb=8, sa=5)

para(c_back,
     "Des sous-titres en anglais sont disponibles en temps réel "
     "via Microsoft Teams.",
     sz=9, sa=5)

para(c_back, "Rejoignez la session Teams :", bold=True, sz=9, color=GOLD, sa=2)
img(c_back, f"{BASE}/qr_teams.png", 50, sb=2, sa=2)
para(c_back, "tinyurl.com/sta0626", bold=True, sz=12,
     color=GOLD, align=WD_ALIGN_PARAGRAPH.CENTER, sa=8)

section_hdr(c_back, "▶  ACTIVER LES SOUS-TITRES", bg=BLUE2, sz=10, sb=6, sa=5)

steps = [
    "Rejoignez la session via le QR code ou le lien ci-dessus.",
    "Cliquez sur « … » (Plus d'options) en bas de l'écran Teams.",
    "Sélectionnez « Activer les sous-titres en direct ».",
    "Les sous-titres s'affichent automatiquement en bas de l'écran.",
]
for i, step in enumerate(steps, 1):
    p = c_back.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(3)
    rn = p.add_run(f"  {i}.  ")
    rn.bold = True; rn.font.size = Pt(9)
    rn.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))
    rt = p.add_run(step)
    rt.font.size = Pt(8.5)
    rt.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))

para(c_back, "  Sur mobile : appuyez sur l'écran → icône CC",
     sz=8, italic=True, color=LIGHTBLUE, sb=3, sa=10)

section_hdr(c_back, "▶  EN SAVOIR PLUS SUR LES ACTIVITÉS", bg="1A5C2A", sz=10, sb=6, sa=5)
para(c_back, "Scannez les QR codes pour plus de détails :", sz=9, color=WHITE, sa=4)

mini = c_back.add_table(rows=2, cols=3)
mini.alignment = WD_TABLE_ALIGNMENT.CENTER
for row in mini.rows:
    for cell in row.cells:
        set_cell_bg(cell, NAVY)
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcMar = OxmlElement('w:tcMar')
        for side in ('top','left','bottom','right'):
            m = OxmlElement(f'w:{side}')
            m.set(qn('w:w'), '0')
            m.set(qn('w:type'), 'dxa')
            tcMar.append(m)
        tcPr.append(tcMar)

acts = [("Movie\nDubbing","qr_doublage.png"),
        ("Environmental\nRally","qr_rally.png"),
        ("Tech\nStands","qr_stands.png")]
for i,(name,qrf) in enumerate(acts):
    qc = mini.rows[0].cells[i]
    qc.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    img(qc, f"{BASE}/{qrf}", 36, sb=0, sa=0)
    lc = mini.rows[1].cells[i]
    para(lc, name.replace('\n',' '), sz=8, bold=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, color=GOLD, sb=2, sa=2)

# ── COUVERTURE ───────────────────────────────────────────

# Espace haut
para(c_cover, "", sz=6, sa=0)

# Logo (fichier fourni ou placeholder stylé)
logo_path = f"{BASE}/logo.png"
if os.path.exists(logo_path):
    img(c_cover, logo_path, 100, sb=20, sa=8)
else:
    # Placeholder stylé en attendant le fichier logo.png
    p = c_cover.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(20)
    p.paragraph_format.space_after  = Pt(4)
    r = p.add_run("STA")
    r.bold = True
    r.font.size = Pt(72)
    r.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))

para(c_cover, "SÉMINAIRE", bold=True, sz=14,
     color=LIGHTBLUE, align=WD_ALIGN_PARAGRAPH.CENTER, sb=4, sa=2)
para(c_cover, "2026", bold=True, sz=36,
     color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, sb=0, sa=2)

# Ligne décorative
p = c_cover.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(4)
p.paragraph_format.space_after  = Pt(4)
r = p.add_run("─" * 22)
r.font.size = Pt(9)
r.font.color.rgb = RGBColor(*bytes.fromhex("2A4A8A"))

para(c_cover, "22 – 23 JUIN 2026", bold=True, sz=13,
     color=GOLD, align=WD_ALIGN_PARAGRAPH.CENTER, sb=4, sa=3)
para(c_cover, "Programme & Informations pratiques", sz=10, italic=True,
     color=LIGHTBLUE, align=WD_ALIGN_PARAGRAPH.CENTER, sb=3, sa=6)

# Bloc lieu (à compléter)
section_hdr(c_cover, "LIEU", bg=BLUE, sz=9, sb=10, sa=3)
para(c_cover, "[Nom du lieu]", bold=True, sz=10,
     align=WD_ALIGN_PARAGRAPH.CENTER, color=WHITE, sb=3, sa=1)
para(c_cover, "[Adresse]", sz=9, italic=True,
     align=WD_ALIGN_PARAGRAPH.CENTER, color=LIGHTBLUE, sb=0, sa=10)

# ════════════════════════════════════════════════════════
# PAGE 2 : LUNDI (gauche) | MARDI (droite)
# ════════════════════════════════════════════════════════

doc.add_page_break()
tbl2, c_day1, c_day2 = full_page_table(doc)
set_cell_bg(c_day1, NAVY)
set_cell_bg(c_day2, NAVY)

# ── LUNDI ────────────────────────────────────────────────

section_hdr(c_day1, "LUNDI  22 JUIN", bg=BLUE, sz=15, sb=8, sa=6)

agenda_j1 = [
    ("08:30",         "Shuttle departure from Paris",         None,                                "LOGISTICS"),
    ("10:00 – 10:45", "Welcome breakfast",                    None,                                "MEAL"),
    ("10:45 – 11:00", "Introduction / Safety moment",         None,                                "TALK"),
    ("11:00 – 11:30", "Opening speech (Jean-François)",       "Auditorium",                        "TALK"),
    ("11:30 – 12:30", "Presentation 1: Celebrate our Success 1", "Auditorium",                    "TALK"),
    ("12:30 – 14:00", "Lunch",                                None,                                "MEAL"),
    ("14:00 – 16:00", "Activity: Movie dubbing",              "6-7 people / group",                "ACTIVITY"),
    ("16:00 – 16:30", "Break",                                None,                                None),
    ("16:30 – 18:30", "Environmental rally",                  "Outdoor",                           "ACTIVITY"),
    ("18:30 – 19:00", "Break & Check-in",                     None,                                None),
    ("19:00 – 20:00", "Cocktail hour",                        None,                                "MEAL"),
    ("20:00 – 21:30", "Dinner",                               "Round table",                       "MEAL"),
    ("21:30 – 01:00", "Evening party",                        None,                                "ACTIVITY"),
]
for t, title, sub, tag in agenda_j1:
    agenda_item(c_day1, t, title, sub, tag)

# ── MARDI ────────────────────────────────────────────────

section_hdr(c_day2, "MARDI  23 JUIN", bg=BLUE2, sz=15, sb=8, sa=6)

agenda_item(c_day2, "07:00 – 08:30", "Breakfast & Check-out", None, "MEAL")
agenda_item(c_day2, "08:30 – 08:35", "Safety moment Cyber", "5 rooms", "TALK")

# Tech stands bloc
p_stands = c_day2.add_paragraph()
p_stands.paragraph_format.space_before = Pt(2)
p_stands.paragraph_format.space_after  = Pt(1)
r_t = p_stands.add_run("08:30 – 10:30  ")
r_t.bold = True; r_t.font.size = Pt(9.5)
r_t.font.color.rgb = RGBColor(*bytes.fromhex(GOLD))
r_ti = p_stands.add_run("5 Tech Stands (20 min/stand)")
r_ti.bold = True; r_ti.font.size = Pt(11)
r_ti.font.color.rgb = RGBColor(*bytes.fromhex(WHITE))
r_tag = p_stands.add_run("  TALK")
r_tag.font.size = Pt(8); r_tag.italic = True
r_tag.font.color.rgb = RGBColor(*bytes.fromhex(TAG_COLORS["TALK"]))

stands = [
    ("Aeolian cyber attack",     "Florent Auberger"),
    ("IOT demo",                 "Nicolas Heitz / Arnaud Briole"),
    ("Augmented architect",      "Frédérick Sales"),
    ("TDF",                      "Amin Aissous / Jeremy Darchy"),
    ("EV Charging in Action",    "Amina Mimouni / Mathieu Petit"),
]
for name, presenter in stands:
    stand_item(c_day2, name, presenter)

divider(c_day2, "1E4080")

agenda_item(c_day2, "10:30 – 10:45", "Break", None, None)
agenda_item(c_day2, "10:45 – 11:45", "Presentation 1: Celebrate our Success 2", "Auditorium", "TALK")
agenda_item(c_day2, "11:45 – 12:00", "Group photo", None, "ACTIVITY")
agenda_item(c_day2, "12:00 – 14:00", "Lunch", None, "MEAL")
agenda_item(c_day2, "14:00 – 16:00", "Kevin Micoud: show", "Auditorium", "ACTIVITY")
agenda_item(c_day2, "16:00 – 16:15", "Closing speech (Jean-François)", "Auditorium", "TALK")
agenda_item(c_day2, "16:45",         "Shuttle back to Paris", None, "LOGISTICS")

# Légende
section_hdr(c_day2, "LÉGENDE", bg=DARKBLUE, sz=9, sb=6, sa=3)
p_leg = c_day2.add_paragraph()
p_leg.paragraph_format.space_before = Pt(2)
p_leg.paragraph_format.space_after  = Pt(4)
p_leg.alignment = WD_ALIGN_PARAGRAPH.CENTER
for label, col in [("● TALK","6AB0F5"),("  ● MEAL","4CAF7D"),("  ● ACTIVITY",GOLD),("  ● LOGISTICS","8899AA")]:
    r = p_leg.add_run(label)
    r.font.size = Pt(9)
    r.font.color.rgb = RGBColor(*bytes.fromhex(col))

# ── save ─────────────────────────────────────────────────
out = f"{BASE}/leaflet_STA2026.docx"
doc.save(out)
print(f"OK → {out}")
