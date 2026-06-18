from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

doc = Document()

# ── Page margins ──────────────────────────────────────────────────────────────
for section in doc.sections:
    section.top_margin    = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin   = Cm(2.2)
    section.right_margin  = Cm(2.0)

BLUE      = RGBColor(0x1a, 0x4a, 0x8a)
BLUE_LIGHT= RGBColor(0xd6, 0xe3, 0xf5)
WHITE     = RGBColor(0xff, 0xff, 0xff)
GREY      = RGBColor(0x55, 0x55, 0x55)
BLACK     = RGBColor(0x22, 0x22, 0x22)

def set_cell_bg(cell, rgb: RGBColor):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    hex_col = '{:02X}{:02X}{:02X}'.format(rgb[0], rgb[1], rgb[2])
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_col)
    tcPr.append(shd)

def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top','left','bottom','right'):
        val = kwargs.get(edge, {})
        if val:
            border = OxmlElement(f'w:{edge}')
            for k,v in val.items():
                border.set(qn(f'w:{k}'), str(v))
            tcBorders.append(border)
    tcPr.append(tcBorders)

def bold_run(para, text, size=10, color=BLACK, italic=False):
    run = para.add_run(text)
    run.bold = True
    run.italic = italic
    run.font.size = Pt(size)
    run.font.color.rgb = color
    return run

def normal_run(para, text, size=10, color=BLACK, italic=False):
    run = para.add_run(text)
    run.bold = False
    run.italic = italic
    run.font.size = Pt(size)
    run.font.color.rgb = color
    return run

# ── Header table: Absender links, OFFERTE rechts ──────────────────────────────
ht = doc.add_table(rows=1, cols=2)
ht.style = 'Table Grid'
ht.alignment = WD_TABLE_ALIGNMENT.CENTER
ht.columns[0].width = Cm(10)
ht.columns[1].width = Cm(7)

lc = ht.cell(0,0)
rc = ht.cell(0,1)
for cell in (lc, rc):
    set_cell_bg(cell, RGBColor(0xf0, 0xf4, 0xfb))
    for edge in ('top','left','bottom','right'):
        set_cell_border(cell, **{edge: {'val':'none','sz':'0','color':'FFFFFF'}})

p = lc.paragraphs[0]
bold_run(p, 'Mehli Werkstatt Ilanz AG', size=13, color=BLUE)
lc.add_paragraph()
pl = lc.add_paragraph()
normal_run(pl, 'Landtechnik und Motorgeräte  |  Kommunal- und Forstmaschinen', size=9, color=GREY)
pl2 = lc.add_paragraph()
normal_run(pl2, 'Via Crappa Grossa 20D  |  7130 Ilanz  |  Schweiz', size=9, color=GREY)
pl3 = lc.add_paragraph()
normal_run(pl3, 'Tel.: 081 925 28 48', size=9, color=GREY)
pl4 = lc.add_paragraph()
normal_run(pl4, 'E-Mail: ilanz@andreasmehli.ch', size=9, color=GREY)

pr = rc.paragraphs[0]
pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
bold_run(pr, 'OFFERTE', size=18, color=BLUE)
pr2 = rc.add_paragraph(); pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
normal_run(pr2, 'Datum:  18.06.2026', size=10)
pr3 = rc.add_paragraph(); pr3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
normal_run(pr3, 'Offerten-Nr.:  ___________', size=10)
pr4 = rc.add_paragraph(); pr4.alignment = WD_ALIGN_PARAGRAPH.RIGHT
normal_run(pr4, 'Sachbearbeiter:  Andreas Mehli', size=10)

doc.add_paragraph()

# ── Address + Object ──────────────────────────────────────────────────────────
at = doc.add_table(rows=1, cols=2)
at.columns[0].width = Cm(9)
at.columns[1].width = Cm(8)
for cell in (at.cell(0,0), at.cell(0,1)):
    for edge in ('top','left','bottom','right'):
        set_cell_border(cell, **{edge: {'val':'none','sz':'0','color':'FFFFFF'}})

ac = at.cell(0,0)
p = ac.paragraphs[0]
normal_run(p, 'EMPFÄNGER', size=8, color=GREY)
p.runs[0].bold = True
ac.add_paragraph()
p2 = ac.add_paragraph()
bold_run(p2, 'Luzi Cadonau', size=11)
p3 = ac.add_paragraph(); normal_run(p3, 'Scuein', size=10)
p4 = ac.add_paragraph(); normal_run(p4, '7158 Waltensburg/Vuorz', size=10)

bc = at.cell(0,1)
p = bc.paragraphs[0]
normal_run(p, 'OBJEKT / MASCHINE', size=8, color=GREY)
p.runs[0].bold = True
bc.add_paragraph()
p2 = bc.add_paragraph(); normal_run(p2, 'Ladewagen, Seriennummer: 370 211', size=10)
p3 = bc.add_paragraph(); normal_run(p3, 'Typ / Marke:  Aebi LD 38', size=10)

doc.add_paragraph()

# ── Subject bar ───────────────────────────────────────────────────────────────
st = doc.add_table(rows=1, cols=1)
sc = st.cell(0,0)
set_cell_bg(sc, BLUE_LIGHT)
set_cell_border(sc, left={'val':'single','sz':'24','color':'1a4a8a'})
sp = sc.paragraphs[0]
bold_run(sp, 'Revision Laderotor – Ladewagen SN 370 211', size=12, color=BLUE)
sp2 = sc.add_paragraph()
normal_run(sp2, 'Lieferung Ersatzteile, Verbrauchsmaterial und Arbeitsleistung gemäss nachfolgender Aufstellung', size=9, color=GREY)

doc.add_paragraph()

# ── Intro ─────────────────────────────────────────────────────────────────────
intro = doc.add_paragraph()
normal_run(intro, 'Sehr geehrter Herr Cadonau\n\n'
    'Vielen Dank für Ihre Anfrage. Gerne unterbreiten wir Ihnen folgende Offerte für die Revision des '
    'Laderotors an Ihrem Ladewagen (SN 370 211). Die Arbeiten umfassen den vollständigen Ausbau des '
    'Laderotors, den Ersatz der Sinterbronzelager (inkl. Ausreiben auf Mass), Lagerbücken, Steuerrollen, '
    'Zentralrohr, Korbprofile und weiterer Verschleissteile sowie die anschliessende Montage, Einstellung '
    'und Funktionskontrolle der Maschine.', size=10)
intro.paragraph_format.space_after = Pt(10)

# ── Items table ───────────────────────────────────────────────────────────────
cols_w = [Cm(1.0), Cm(1.5), Cm(9.5), Cm(2.7), Cm(2.7)]

tbl = doc.add_table(rows=1, cols=5)
tbl.style = 'Table Grid'
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, w in enumerate(cols_w):
    tbl.columns[i].width = w

# Header row
hdr = tbl.rows[0]
for cell in hdr.cells:
    set_cell_bg(cell, BLUE)
headers = ['Pos', 'Menge', 'Bezeichnung', 'EP CHF', 'Total CHF']
aligns  = [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
           WD_ALIGN_PARAGRAPH.LEFT,   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
for i, (h, a) in enumerate(zip(headers, aligns)):
    p = hdr.cells[i].paragraphs[0]
    p.alignment = a
    bold_run(p, h, size=9, color=WHITE)

def section_row(tbl, title):
    row = tbl.add_row()
    mc = row.cells[0].merge(row.cells[4])
    set_cell_bg(mc, BLUE_LIGHT)
    p = mc.paragraphs[0]
    bold_run(p, title, size=9, color=BLUE)

def item_row(tbl, pos, qty, desc, ep, total, even=False):
    row = tbl.add_row()
    bg = RGBColor(0xf2,0xf6,0xfc) if even else WHITE
    data = [pos, qty, desc, ep, total]
    aligns = [WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
              WD_ALIGN_PARAGRAPH.LEFT,   WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT]
    for i, (d, a) in enumerate(zip(data, aligns)):
        cell = row.cells[i]
        set_cell_bg(cell, bg)
        p = cell.paragraphs[0]
        p.alignment = a
        if i == 2:
            lines = d.split('\n')
            normal_run(p, lines[0], size=9)
            for line in lines[1:]:
                pr = cell.add_paragraph()
                normal_run(pr, line, size=8, color=GREY, italic=True)
                pr.alignment = WD_ALIGN_PARAGRAPH.LEFT
        else:
            normal_run(p, d, size=9)

# MATERIAL
section_row(tbl, 'ERSATZTEILE / MATERIAL')

items = [
    ('10',  '1 St.',   'Zentralrohr zu Laderotor\nArt.-Nr. 004072  ·  Ref. 133.201',                                                         "3'084.21", "3'084.21"),
    ('20',  '4 St.',   'Lagerbock mit Lagerbüchse rechts\nArt.-Nr. 004076  ·  Ref. 133.206',                                                  "302.92",   "1'211.68"),
    ('30',  '1 St.',   'Abdeckblech rechts, Bj. ab 2000, BL 860×75×2\nArt.-Nr. 001596  ·  Ref. 133.113',                                     "48.37",    "48.37"),
    ('40',  '3 St.',   'Korbprofil Mitte, verzinkt, ALW1 B=50 (Aebi, Lindner, ab Bj. 2000)\nArt.-Nr. 001594  ·  Ref. 133.108',               "60.44",    "181.32"),
    ('50',  '1 St.',   'Sinterbronzelager links, gebohrt, D=65/55×70 (ggf. Ausreiben erforderlich)\nArt.-Nr. 011802  ·  Ref. 133.103',        "159.68",   "159.68"),
    ('60',  '1 St.',   'Sinterbronzelager rechts, gebohrt, D=80/70×70 (ggf. Ausreiben erforderlich)\nArt.-Nr. 011805  ·  Ref. 133.102',       "220.48",   "220.48"),
    ('70',  '4 St.',   'Lagerbüchse innen SY 55/60×40 PM 5540 SY mit Schmierbohrung\nArt.-Nr. 004075  ·  Ref. 133.205',                      "42.30",    "169.20"),
    ('80',  '4 St.',   'Steuerrolle NUTR 35, Original INA Germany\nArt.-Nr. 002862  ·  Ref. 103.140 / 133.204',                               "228.55",   "914.20"),
    ('90',  '1 St.',   'Laderotor für Hecklader, komplett montiert, Förderkämme 70×8 mm\nArt.-Nr. 001599  ·  Ref. 133.200',                   "14'210.15","14'210.15"),
    ('100', '1 St.',   'Hubstange Li Ppu\nArt.-Nr. 001650  ·  Ref. 135.542',                                                                  "61.72",    "61.72"),
]
for i, item in enumerate(items):
    item_row(tbl, *item, even=(i%2==0))

# VERBRAUCHSMATERIAL
section_row(tbl, 'VERBRAUCHSMATERIAL')
item_row(tbl, '110', 'pauschal',
    'Verbrauchsmaterial pauschal\n'
    'Lagerfett / Hochdruckfett für Sinterbronzelager und Lagerbüchsen, '
    'Entfetter und Reinigungsmittel, Dichtmasse, Sicherungselemente '
    '(Sicherungsringe, Sprengringe, Schrauben und Muttern), Putzwolle',
    '–', '120.00', even=True)

# ARBEIT
section_row(tbl, 'ARBEITSLEISTUNG')
item_row(tbl, '120', '24 Std.',
    'Ausbau, Revision und Einbau Laderotor  (Stundensatz: CHF 98.00/Std.)\n'
    'Maschinenübernahme und Zustandskontrolle. Vollständiger Ausbau des Laderotors. '
    'Reinigung und Entfettung aller Laufpartien und Lagergehäuse. '
    'Einpressen der neuen Sinterbronzelager links/rechts; Ausreiben auf Endmass. '
    'Montage Lagerbücken und Lagerbüchsen. Einbau und Ausrichten der Steuerrollen. '
    'Montage neues Zentralrohr. Einbau Korbprofile und Abdeckbleche. '
    'Kompletter Einbau des revidierten Laderotors, Abschmierung, Probelauf und Funktionskontrolle.',
    '98.00', "2'352.00", even=False)

# FRACHT + ZOLL
section_row(tbl, 'FRACHT / ZOLL')
item_row(tbl, '130', 'pauschal',
    'Fracht und Zoll pauschal\n'
    'Speditionskosten Österreich–Schweiz sowie Zollabfertigung (Einfuhr CH)',
    '–', '600.00', even=True)

doc.add_paragraph()

# ── Totals ────────────────────────────────────────────────────────────────────
tt = doc.add_table(rows=7, cols=2)
tt.alignment = WD_TABLE_ALIGNMENT.RIGHT
tt.columns[0].width = Cm(6.5)
tt.columns[1].width = Cm(4.0)

totals_data = [
    ('Zwischensumme Ersatzteile',                False, "CHF 20'261.01"),
    ('Zwischensumme Verbrauchsmaterial',         False, 'CHF 120.00'),
    ('Zwischensumme Fracht und Zoll',            False, 'CHF 600.00'),
    ('Zwischensumme Arbeit (24 Std. × 98.00)',   False, "CHF 2'352.00"),
    ('Nettobetrag',                              True,  "CHF 23'333.01"),
    ("MwSt. 8.1% auf CHF 23'333.01",            False, "CHF 1'889.97"),
    ('TOTAL inkl. MwSt. 8.1%',                  True,  "CHF 25'222.98"),
]
for i, (label, is_bold, amount) in enumerate(totals_data):
    lc2 = tt.cell(i, 0)
    rc2 = tt.cell(i, 1)
    is_grand = (i == 6)
    bg = BLUE if is_grand else (RGBColor(0xf2,0xf6,0xfc) if is_bold else WHITE)
    set_cell_bg(lc2, bg); set_cell_bg(rc2, bg)
    col = WHITE if is_grand else BLACK
    pl = lc2.paragraphs[0]
    pr2 = rc2.paragraphs[0]
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if is_grand or is_bold:
        bold_run(pl, label, size=10 if not is_grand else 11, color=col)
        bold_run(pr2, amount, size=10 if not is_grand else 11, color=col)
    else:
        normal_run(pl, label, size=9, color=GREY)
        normal_run(pr2, amount, size=9, color=BLACK)

doc.add_paragraph()

# ── Conditions ────────────────────────────────────────────────────────────────
cond = doc.add_paragraph()
normal_run(cond, 'Lieferfrist: ', size=9); cond.runs[-1].bold = True
normal_run(cond, 'ca. 2–3 Wochen nach Auftragserteilung (Materiallieferzeit Gruber, Österreich)\n', size=9)
normal_run(cond, 'Zahlungsbedingungen: ', size=9); cond.runs[-1].bold = True
normal_run(cond, '30 Tage netto ab Rechnungsdatum\n', size=9)
normal_run(cond, 'Offertgültigkeit: ', size=9); cond.runs[-1].bold = True
normal_run(cond, '30 Tage ab Offertdatum\n', size=9)
normal_run(cond, 'Hinweis: ', size=9); cond.runs[-1].bold = True
normal_run(cond, 'Allfällige Zusatzarbeiten oder weitere Verschleissteile, die erst bei der Demontage '
    'sichtbar werden, werden vor Ausführung mit dem Kunden abgesprochen und separat verrechnet.', size=9)
cond.paragraph_format.space_before = Pt(4)

doc.add_paragraph()

# ── Closing + signatures ──────────────────────────────────────────────────────
cl = doc.add_paragraph()
normal_run(cl, 'Für Rückfragen stehen wir Ihnen gerne zur Verfügung. Wir freuen uns auf Ihren Auftrag.\n\n'
    'Freundliche Grüsse\nMehli Werkstatt Ilanz AG', size=10)

doc.add_paragraph()
doc.add_paragraph()

sig = doc.add_table(rows=2, cols=2)
sig.columns[0].width = Cm(9)
sig.columns[1].width = Cm(8)
for cell in (sig.cell(0,0), sig.cell(0,1), sig.cell(1,0), sig.cell(1,1)):
    for edge in ('top','left','bottom','right'):
        set_cell_border(cell, **{edge: {'val':'none','sz':'0','color':'FFFFFF'}})

for col_idx, label in enumerate(['Datum / Unterschrift Aussteller',
                                  'Datum / Unterschrift Auftraggeber\n(Auftragserteilung / Bestätigung)']):
    p_line = sig.cell(0, col_idx).paragraphs[0]
    normal_run(p_line, '___________________________________', size=10, color=GREY)
    p_lbl  = sig.cell(1, col_idx).paragraphs[0]
    normal_run(p_lbl,  label, size=8, color=GREY)

out = '/home/user/Laptop-Paul/Offerte_Cadonau_Ladewagen.docx'
doc.save(out)
print(f'Saved: {out}')
