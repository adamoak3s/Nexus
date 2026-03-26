#!/usr/bin/env python3
"""
Poster Assembly v2 — Complete visual redesign
48" × 48" | Card-based layout with accent bars, section numbering,
full-width callout, and rebalanced content across three columns.

Key changes from v1:
- Compact title (5.5" vs 7.5")
- Full-width key finding callout below title
- Discussion moved to left column for balance
- White card panels for every section with padding
- Teal accent bars under section titles
- Section number badges (circled digits)
- Bigger fonts throughout
- Even whitespace distribution
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from PIL import Image

# =====================================================================
# PALETTE
# =====================================================================
NAVY      = RGBColor(27, 42, 74)
TEAL      = RGBColor(13, 115, 119)
ACCENT    = RGBColor(232, 68, 58)
BG        = RGBColor(230, 235, 244)
CARD      = RGBColor(255, 255, 255)
DARK_TEXT  = RGBColor(42, 42, 42)
MUTED     = RGBColor(100, 115, 135)
WHITE     = RGBColor(255, 255, 255)
LIGHT_NAVY = RGBColor(210, 218, 233)
TEAL_LIGHT = RGBColor(200, 230, 230)

# =====================================================================
# LAYOUT CONSTANTS
# =====================================================================
PW, PH = 48, 48
MARGIN = 0.7
COL_GAP = 0.55
CARD_PAD = 0.4        # inner padding of white cards
CARD_RAD = 0           # pptx rectangles don't do radius natively

# Vertical zones
TITLE_H   = 5.5
CALLOUT_Y = TITLE_H + 0.35
CALLOUT_H = 3.0
COLS_TOP  = CALLOUT_Y + CALLOUT_H + 0.4  # ~9.25
FOOTER_H  = 2.2
FOOTER_Y  = PH - FOOTER_H
COLS_BOT  = FOOTER_Y - 0.35

# Column geometry
USABLE_W = PW - 2 * MARGIN - 2 * COL_GAP
COL_W = USABLE_W / 3

LX = MARGIN
LW = COL_W
CX = MARGIN + COL_W + COL_GAP
CW = COL_W
RX = MARGIN + 2 * (COL_W + COL_GAP)
RW = COL_W

SECTIONS = "/sessions/elegant-awesome-tesla/mnt/POSTER/Conference items/work/poster/poster sections"

# =====================================================================
# SETUP
# =====================================================================
prs = Presentation()
prs.slide_width = Inches(PW)
prs.slide_height = Inches(PH)
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = BG

# =====================================================================
# HELPERS
# =====================================================================
def rect(x, y, w, h, color, line_color=None, line_width=None):
    s = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = color
    if line_color:
        s.line.color.rgb = line_color
        if line_width:
            s.line.width = Pt(line_width)
    else:
        s.line.fill.background()
    return s

def card(x, y, w, h):
    """White card with subtle border"""
    s = rect(x, y, w, h, CARD, line_color=RGBColor(210, 218, 230), line_width=1.2)
    return s

def accent_bar(x, y, w, h=0.12):
    """Teal accent bar (goes under section titles)"""
    rect(x, y, w, h, TEAL)

def text_box(x, y, w, h, text, size=24, color=DARK_TEXT, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=None,
             font_name=None, italic=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.15)
    tf.margin_right = Inches(0.15)
    tf.margin_top = Inches(0.05)
    tf.margin_bottom = Inches(0.05)
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.alignment = align
    if line_spacing:
        p.line_spacing = Pt(line_spacing)
    if font_name:
        p.font.name = font_name
    return tf

def section_header(x, y, w, num, title, size=46):
    """Section title with number badge and teal accent bar below."""
    # Number badge — small teal circle with white number
    badge_size = 0.75
    badge = slide.shapes.add_shape(
        20,  # oval
        Inches(x + 0.15), Inches(y + 0.05),
        Inches(badge_size), Inches(badge_size)
    )
    badge.fill.solid()
    badge.fill.fore_color.rgb = TEAL
    badge.line.fill.background()
    tf = badge.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = str(num)
    p.font.size = Pt(30)
    p.font.color.rgb = WHITE
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER

    # Title text
    text_box(x + 1.1, y, w - 1.1, 0.85, title, size=size, color=NAVY,
             bold=True, font_name='Georgia', anchor=MSO_ANCHOR.MIDDLE)

    # Accent bar
    accent_bar(x + 0.15, y + 0.95, w - 0.3, 0.1)

    return y + 1.2  # return next y position

def bullet_block(x, y, w, h, items, size=24, color=DARK_TEXT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.25)
    tf.margin_right = Inches(0.15)
    tf.margin_top = Inches(0.1)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"\u25a0  {item}"
        p.font.size = Pt(size)
        p.font.color.rgb = color
        p.alignment = PP_ALIGN.LEFT
        p.line_spacing = Pt(size * 1.55)
        p.space_before = Pt(size * 0.5) if i > 0 else Pt(0)
    return tf

def add_fig(path, x, y, w):
    img = Image.open(path)
    aspect = img.height / img.width
    h = w * aspect
    slide.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w))
    return h

# =====================================================================
# 1. TITLE BANNER
# =====================================================================
rect(0, 0, PW, TITLE_H, NAVY)

# Subtle gradient accent line at bottom of title
rect(0, TITLE_H - 0.12, PW, 0.12, TEAL)

# University logo in white box
logo_path = "/sessions/elegant-awesome-tesla/mnt/POSTER/Conference items/preparing Nexus posters and abstracts/CmpSci_transparent.png"
logo_bg = rect(0.8, 0.55, 5.0, 2.0, CARD)
slide.shapes.add_picture(logo_path, Inches(0.9), Inches(0.6), width=Inches(4.8))

# Main title
text_box(0, 1.0, PW, 2.8,
         "Methylation Network Modules\nAssociated with Schizophrenia",
         size=96, color=WHITE, bold=True,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
         line_spacing=110, font_name='Georgia')

# Authors
text_box(0, 3.7, PW, 0.8,
         "Adam Oakes  and  Sharlee Climer, Ph.D.",
         size=40, color=WHITE, align=PP_ALIGN.CENTER, font_name='Calibri')

# Affiliation
text_box(0, 4.5, PW, 0.7,
         "Department of Computer Science  \u00b7  University of Missouri \u2013 St. Louis",
         size=28, color=RGBColor(150, 165, 190), align=PP_ALIGN.CENTER, font_name='Calibri')

# =====================================================================
# 2. FULL-WIDTH KEY FINDING CALLOUT
# =====================================================================
callout_x = MARGIN + 0.3
callout_w = PW - 2 * MARGIN - 0.6
rect(callout_x, CALLOUT_Y, callout_w, CALLOUT_H, TEAL)

# Left side: "Key Finding" label
text_box(callout_x + 0.5, CALLOUT_Y + 0.2, 8, CALLOUT_H - 0.4,
         "KEY FINDING", size=34, color=TEAL_LIGHT, bold=True,
         anchor=MSO_ANCHOR.MIDDLE, font_name='Calibri')

# Center: OR and CI
tb = slide.shapes.add_textbox(
    Inches(callout_x + 8), Inches(CALLOUT_Y + 0.15),
    Inches(callout_w - 16), Inches(CALLOUT_H - 0.3))
tf = tb.text_frame
tf.word_wrap = True
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
p.text = "One Validated Module  \u2014  OR = 1.76  (95% CI: 1.04\u20133.00)"
p.font.size = Pt(46)
p.font.bold = True
p.font.color.rgb = WHITE
p.alignment = PP_ALIGN.CENTER
p.font.name = 'Calibri'

# Right side: p-value
text_box(callout_x + callout_w - 8.5, CALLOUT_Y + 0.2, 8, CALLOUT_H - 0.4,
         "p = 0.047", size=46, color=WHITE, bold=True,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, font_name='Calibri')

# =====================================================================
# LEFT COLUMN: Introduction + Methods + Discussion
# =====================================================================
y = COLS_TOP
inner_x = LX + CARD_PAD
inner_w = LW - 2 * CARD_PAD

# --- Introduction Card ---
intro_items = [
    "Schizophrenia is a complex psychiatric disorder affecting ~1% of the global population",
    "Epigenome-wide association studies have identified individual differentially methylated CpG sites, but single-marker approaches may miss coordinated epigenetic patterns",
    "Network-based methods can reveal higher-order co-methylation structure that single-site analyses overlook",
    "We applied the Duo algorithm to construct co-methylation networks from Illumina 450K data and tested modules for schizophrenia association",
]
intro_bullet_h = 8.5
intro_card_h = 1.2 + intro_bullet_h + 0.4
card(LX, y, LW, intro_card_h)
ny = section_header(inner_x, y + 0.25, inner_w, 1, "Introduction")
bullet_block(inner_x, ny + 0.1, inner_w, intro_bullet_h, intro_items, size=25)
y += intro_card_h + 0.45

# --- Methods Card ---
pipeline_w = inner_w - 0.3
pipeline_h = pipeline_w * 0.338  # from aspect ratio
methods_items = [
    "Data: Blood DNA methylation from the Dublin cohort (GEO: GSE147221); 484,057 CpG probes on Illumina HumanMethylation450 BeadChip",
    "After quality control: 348 schizophrenia cases, 331 controls",
    "Discovery set: 234 cases, 222 controls (n = 456); Validation set: 114 cases, 109 controls (n = 223)",
    "Network construction: Duo algorithm with permutation-based significance testing for pairwise co-methylation",
    "Module detection: BFS decomposition of connected components \u2192 24 testable modules",
    "Association: Youden\u2019s J statistic (d2d) per module; significant modules validated in held-out sample",
]
methods_bullet_h = 10.5
methods_card_h = 1.2 + pipeline_h + 0.4 + methods_bullet_h + 0.5
card(LX, y, LW, methods_card_h)
ny = section_header(inner_x, y + 0.25, inner_w, 2, "Methods")
fig_h = add_fig(f"{SECTIONS}/Fig1_Pipeline.png", inner_x + 0.15, ny + 0.15, pipeline_w)
bullet_y = ny + fig_h + 0.35
bullet_block(inner_x, bullet_y, inner_w, methods_bullet_h, methods_items, size=23)
y += methods_card_h + 0.45

# --- Discussion Card ---
discussion_items = [
    "The extremely low edge count (threshold 0.56) suggests methylation data exhibit different co-variation properties than gene expression data",
    "Two probes on opposite strands in close proximity \u2014 coordinated but structurally distinct regulation",
    "Despite modest effect size (OR = 1.76), the module replicated independently, supporting biological relevance",
    "Network approaches uncover multi-locus epigenetic signatures missed by single-site EWAS",
    "Future: functional characterization of chr12 locus, replication in additional cohorts, application to related psychiatric conditions",
]
disc_bullet_h = COLS_BOT - y - 1.2 - 0.7  # fill remaining space
discussion_card_h = 1.2 + disc_bullet_h + 0.4
card(LX, y, LW, discussion_card_h)
ny = section_header(inner_x, y + 0.25, inner_w, 6, "Discussion")
bullet_block(inner_x, ny + 0.1, inner_w, disc_bullet_h, discussion_items, size=23)

# =====================================================================
# CENTER COLUMN: Disc vs Norm + Results Table
# =====================================================================
y = COLS_TOP
inner_x = CX + CARD_PAD
inner_w = CW - 2 * CARD_PAD

# --- Discretization vs Normalization Card ---
fig2_w = inner_w - 0.3
fig2_h = fig2_w * 0.802

disc_text = (
    "Discretized methylation values (P5) produced 16.7M edges "
    "with no phenotype-associated modules. Continuous normalization (P6) "
    "yielded a sparser network; a threshold of 0.56 retained ~1,000 "
    "significant edges, enabling meaningful module detection."
)
disc_text_h = 3.8
disc_card_h = 1.2 + fig2_h + 0.4 + disc_text_h + 0.3
card(CX, y, CW, disc_card_h)
ny = section_header(inner_x, y + 0.25, inner_w, 3, "Edge Analysis", size=44)
fig_h = add_fig(f"{SECTIONS}/Fig2_EdgeCount.png", inner_x + 0.15, ny + 0.15, fig2_w)
text_box(inner_x, ny + fig_h + 0.35, inner_w, disc_text_h,
         disc_text, size=24, color=DARK_TEXT, line_spacing=36)
y += disc_card_h + 0.45

# --- Results Card ---
results_card_h = COLS_BOT - y - 0.0  # fill to bottom
card(CX, y, CW, results_card_h)
ny = section_header(inner_x, y + 0.25, inner_w, 4, "Results", size=44)

# Results table
rows, cols = 6, 3
table_w = inner_w - 0.2
table_h = 8.5
ts = slide.shapes.add_table(rows, cols,
    Inches(inner_x + 0.1), Inches(ny + 0.25),
    Inches(table_w), Inches(table_h))
table = ts.table
table.columns[0].width = Inches(table_w * 0.42)
table.columns[1].width = Inches(table_w * 0.29)
table.columns[2].width = Inches(table_w * 0.29)

data = [
    ["", "Discovery", "Validation"],
    ["Cases", "234", "114"],
    ["Controls", "222", "109"],
    ["Significant Modules", "1", "1 (validated)"],
    ["Odds Ratio (95% CI)", "\u2014", "1.76 (1.04\u20133.00)"],
    ["Youden J p-value", "\u2014", "0.047"],
]
for ri, row_data in enumerate(data):
    for ci, val in enumerate(row_data):
        cell = table.cell(ri, ci)
        cell.text = val
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        if ri == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY
            p.font.bold = True
            p.font.size = Pt(24)
            p.font.color.rgb = WHITE
            p.alignment = PP_ALIGN.CENTER
        else:
            if ri % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(235, 240, 248)
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = CARD
            p.font.size = Pt(23)
            p.font.color.rgb = DARK_TEXT
            if ci == 0:
                p.font.bold = True
                p.alignment = PP_ALIGN.LEFT
            else:
                p.alignment = PP_ALIGN.CENTER

# Footnote below table
footnote_y = ny + 0.25 + table_h + 0.4
footnote_h = results_card_h - (footnote_y - y) - 0.3
text_box(inner_x, footnote_y, inner_w, footnote_h,
         "Of 24 testable modules from BFS decomposition, one achieved "
         "significance in discovery and replicated independently. "
         "The remaining 967,882 singleton components and 23 other "
         "modules showed no association.",
         size=22, color=MUTED, line_spacing=34, italic=True)

# =====================================================================
# RIGHT COLUMN: Validated Locus (Fig3 + bullets + Fig4)
# =====================================================================
y = COLS_TOP
inner_x = RX + CARD_PAD
inner_w = RW - 2 * CARD_PAD

# --- Validated Locus Card (large, spanning most of column) ---
fig3_w = inner_w - 0.3
fig3_h = fig3_w * 0.636

locus_items = [
    "Module: two CpG probes on opposite strands of chromosome 12",
    "cg13830619 \u2014 Reverse strand (\u2212), position 9,555,480",
    "cg27502298 \u2014 Forward strand (+), position 9,555,721",
    "Probes are 241 bp apart within non-coding RNA gene LOC728715",
    "Locus overlaps SNP rs74192474, an insertion/deletion variant",
    "Opposing strand orientation suggests coordinated but structurally distinct methylation regulation",
]
locus_bullet_h = 9.5

locus_card_h = 1.2 + fig3_h + 0.35 + locus_bullet_h + 0.4
card(RX, y, RW, locus_card_h)
ny = section_header(inner_x, y + 0.25, inner_w, 5, "Validated Locus", size=44)
fig_h = add_fig(f"{SECTIONS}/Fig3_Locus.png", inner_x + 0.15, ny + 0.15, fig3_w)
bullet_block(inner_x, ny + fig_h + 0.25, inner_w, locus_bullet_h, locus_items, size=23)
y += locus_card_h + 0.45

# --- Genomic Context Card (Fig4) ---
fig4_w = inner_w - 0.3
fig4_h = fig4_w * 0.604

genomic_card_h = COLS_BOT - y - 0.0  # fill to bottom
card(RX, y, RW, genomic_card_h)

# Mini header (no number badge, just a label)
text_box(inner_x, y + 0.2, inner_w, 0.7,
         "Genomic Context  \u2014  dbSNP Sequence Viewer",
         size=30, color=NAVY, bold=True, font_name='Georgia')
accent_bar(inner_x + 0.15, y + 0.95, inner_w - 0.3, 0.08)

# Figure
fig_y = y + 1.2
# Scale fig4 to fit available space
available_fig_h = genomic_card_h - 1.2 - 1.5  # leave room for caption
if fig4_h > available_fig_h:
    # Scale down
    scale = available_fig_h / fig4_h
    fig4_w_actual = fig4_w * scale
    fig4_h_actual = available_fig_h
    fig_x_offset = (inner_w - fig4_w_actual) / 2
else:
    fig4_w_actual = fig4_w
    fig4_h_actual = fig4_h
    fig_x_offset = 0.15

add_fig(f"{SECTIONS}/Fig4_dbSNP_Context.png",
        inner_x + fig_x_offset, fig_y, fig4_w_actual)

# Caption
cap_y = fig_y + fig4_h_actual + 0.3
text_box(inner_x, cap_y, inner_w, 1.0,
         "NCBI RefSNP Sequence Viewer  \u00b7  GRCh38.p14 Primary Assembly  \u00b7  "
         "Chromosome 12: 9,403,138\u20139,403,188",
         size=18, color=MUTED, align=PP_ALIGN.CENTER, italic=True, line_spacing=26)

# =====================================================================
# FOOTER
# =====================================================================
rect(0, FOOTER_Y, PW, FOOTER_H, NAVY)

# Thin teal accent line at top of footer
rect(0, FOOTER_Y, PW, 0.08, TEAL)

text_box(1.0, FOOTER_Y + 0.25, 22, 0.4,
         "References", size=26, color=WHITE, bold=True, font_name='Georgia')
text_box(1.0, FOOTER_Y + 0.7, 22, 1.3,
         "Hannon E, et al. DNA methylation meta-analysis reveals cellular alterations in psychosis "
         "and markers of treatment-resistant schizophrenia. eLife. 2021;10. PMID: 33646943  \u00b7  "
         "GEO Accession: GSE147221  \u00b7  "
         "Platform: Illumina HumanMethylation450 BeadChip (GPL13534)",
         size=18, color=RGBColor(170, 180, 200), line_spacing=26)

text_box(25, FOOTER_Y + 0.25, 22, 0.4,
         "Acknowledgments", size=26, color=WHITE, bold=True, font_name='Georgia')
text_box(25, FOOTER_Y + 0.7, 22, 1.3,
         "We thank Dr. Sharlee Climer for mentorship and guidance. "
         "Data obtained from the Gene Expression Omnibus (GEO) under accession GSE147221. "
         "Network analysis performed using the Duo algorithm suite developed by the "
         "Climer Lab, University of Missouri \u2013 St. Louis.",
         size=18, color=RGBColor(170, 180, 200), line_spacing=26)

# =====================================================================
# SAVE
# =====================================================================
out = "/sessions/elegant-awesome-tesla/mnt/POSTER/Conference items/work/poster/poster.pptx"
prs.save(out)
print(f"Poster saved: {out}")
