import os
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement

BASE_DIR = r"C:\Users\abhid\.gemini\antigravity\scratch\forensic_wastewater_ppt"
TEMPLATE_PPTX = r"C:\Users\abhid\Downloads\GROUP 7 PPT 6.pptx"
REF_MEDIA = os.path.join(BASE_DIR, "ref_media")
PHOTOS = os.path.join(BASE_DIR, "photos_clean")
DIAGRAMS = os.path.join(BASE_DIR, "diagrams")
OUT_PPTX = os.path.join(BASE_DIR, "Forensic_Investigation_Industrial_Wastewater_Pollution.pptx")

# Exact college palette extracted from GROUP 7 PPT 6.pptx
C_NAVY = RGBColor(0x00, 0x42, 0x5F)       # #00425F title & primary college navy-teal
C_DARK_NAVY = RGBColor(0x00, 0x20, 0x60)  # #002060 Slide 1 ribbon navy
C_DEEP_NAVY = RGBColor(0x0E, 0x28, 0x41)  # #0E2841 dark text/borders
C_ORANGE = RGBColor(0xE3, 0x5E, 0x13)     # #E35E13 college orange banner
C_TBL_BLUE = RGBColor(0x4F, 0x81, 0xBD)   # #4F81BD reference table blue
C_BLACK = RGBColor(0x11, 0x18, 0x27)
C_MUTED = RGBColor(0x47, 0x55, 0x69)
C_SLIDE_NUM = RGBColor(0x59, 0x59, 0x59)
C_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
C_BG_NAVY = RGBColor(0xEE, 0xF4, 0xF8)
C_BG_ALT = RGBColor(0xE9, 0xEF, 0xF6)
C_BG_ORANGE = RGBColor(0xFD, 0xF2, 0xEC)
C_BORDER = RGBColor(0xB8, 0xC7, 0xD4)

FONT = "Times New Roman"
TOP_BANNER = os.path.join(REF_MEDIA, "image1.jpg")
BOT_BANNER = os.path.join(REF_MEDIA, "image2.png")


def delete_slide(prs, index):
    rId = prs.slides._sldIdLst[index].rId
    prs.part.drop_rel(rId)
    del prs.slides._sldIdLst[index]


def set_run(run, text, size_pt=22, bold=False, italic=False, underline=False, color=C_BLACK):
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.underline = underline
    run.font.color.rgb = color


def add_textbox(slide, x, y, w, h, lines=None, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
                fill_color=None, border_color=None, border_pt=1.0,
                margins=(0.06, 0.06, 0.04, 0.04)):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_color:
        tb.fill.solid()
        tb.fill.fore_color.rgb = fill_color
    if border_color:
        tb.line.color.rgb = border_color
        tb.line.width = Pt(border_pt)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])
    if lines:
        for i, item in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = item.get("align", align)
            p.space_before = Pt(item.get("space_before", 0))
            p.space_after = Pt(item.get("space_after", 4))
            if "line_spacing" in item:
                p.line_spacing = item["line_spacing"]
            for seg in item["runs"]:
                r = p.add_run()
                set_run(
                    r,
                    seg["text"],
                    size_pt=seg.get("size", 22),
                    bold=seg.get("bold", False),
                    italic=seg.get("italic", False),
                    underline=seg.get("underline", False),
                    color=seg.get("color", C_BLACK),
                )
    return tb


def add_bullets(slide, x, y, w, h, items, size_pt=18, space_after=6, line_spacing=1.12, bullet="• "):
    lines = []
    for title, body in items:
        runs = []
        if bullet:
            runs.append({"text": bullet, "size": size_pt, "bold": True, "color": C_ORANGE})
        if title:
            runs.append({"text": title + " ", "size": size_pt, "bold": True, "color": C_NAVY})
        runs.append({"text": body, "size": size_pt, "bold": False, "color": C_BLACK})
        lines.append({"runs": runs, "space_after": space_after, "line_spacing": line_spacing})
    return add_textbox(slide, x, y, w, h, lines=lines, margins=(0.04, 0.04, 0.02, 0.02))


def add_round_card(slide, x, y, w, h, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.5):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.adjustments[0] = 0.04
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    sh.line.color.rgb = border_color
    sh.line.width = Pt(border_pt)
    return sh


def add_rect(slide, x, y, w, h, fill_color, border_color=None, border_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    if border_color:
        sh.line.color.rgb = border_color
        sh.line.width = Pt(border_pt)
    else:
        sh.line.fill.background()
    return sh


def add_picture_fit(slide, img_path, bx, by, bw, bh, border_color=C_BORDER, border_pt=1.0, align="center"):
    im = Image.open(img_path)
    iw, ih = im.size
    ratio = min(bw / iw, bh / ih)
    fw, fh = iw * ratio, ih * ratio
    fx = bx + (bw - fw) / 2 if align == "center" else bx
    fy = by + (bh - fh) / 2
    slide.shapes.add_picture(img_path, Inches(fx), Inches(fy), Inches(fw), Inches(fh))
    if border_color:
        frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(fx), Inches(fy), Inches(fw), Inches(fh))
        frame.fill.background()
        frame.line.color.rgb = border_color
        frame.line.width = Pt(border_pt)
    return fx, fy, fw, fh


def add_caption(slide, x, y, w, h, title, desc, size_pt=18, align=PP_ALIGN.LEFT, line_spacing=1.08):
    lines = [{
        "runs": [
            {"text": title + " ", "size": size_pt, "bold": True, "color": C_NAVY},
            {"text": desc, "size": size_pt, "italic": False, "color": C_BLACK},
        ],
        "space_after": 0,
        "line_spacing": line_spacing,
        "align": align,
    }]
    return add_textbox(slide, x, y, w, h, lines=lines, margins=(0.04, 0.04, 0.01, 0.01))


def set_cell_border(cell, color="FFFFFF", width_emu="12700"):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for existing in tcPr.findall(f"{{{tcPr.nsmap['a']}}}{tag.split(':')[1]}"):
            tcPr.remove(existing)
        ln = OxmlElement(tag)
        ln.set("w", width_emu)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", color)
        sf.append(clr)
        ln.append(sf)
        tcPr.append(ln)


def style_table(table, headers, rows_data, col_widths, font_size=18, hdr_color=C_NAVY, cell_pad_v=0.03):
    for ci, w in enumerate(col_widths):
        table.columns[ci].width = Inches(w)

    def format_cell(cell, text, is_hdr=False, alt=False, bold_col0=False):
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.07)
        cell.margin_right = Inches(0.07)
        cell.margin_top = Inches(cell_pad_v)
        cell.margin_bottom = Inches(cell_pad_v)
        cell.fill.solid()
        if is_hdr:
            cell.fill.fore_color.rgb = hdr_color
        else:
            cell.fill.fore_color.rgb = C_BG_ALT if alt else C_BG_NAVY
        set_cell_border(cell, "FFFFFF", "12700")
        tf = cell.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        p.line_spacing = 1.05
        r = p.add_run()
        set_run(
            r,
            text,
            size_pt=font_size,
            bold=(is_hdr or bold_col0),
            color=(C_WHITE if is_hdr else (C_NAVY if bold_col0 else C_BLACK)),
        )

    for ci, htxt in enumerate(headers):
        format_cell(table.cell(0, ci), htxt, is_hdr=True)
    for ri, rdata in enumerate(rows_data, 1):
        for ci, val in enumerate(rdata):
            format_cell(table.cell(ri, ci), val, is_hdr=False, alt=(ri % 2 == 0), bold_col0=(ci == 0))


def add_college_chrome(slide, title_text, slide_num, title_align=PP_ALIGN.CENTER):
    slide.shapes.add_picture(TOP_BANNER, Inches(0.377), Inches(0.000), Inches(12.957), Inches(0.976))
    slide.shapes.add_picture(BOT_BANNER, Inches(0.000), Inches(7.104), Inches(11.459), Inches(0.396))
    add_textbox(
        slide, 12.50, 7.15, 0.55, 0.25,
        lines=[{"runs": [{"text": str(slide_num), "size": 10, "color": C_SLIDE_NUM}], "align": PP_ALIGN.RIGHT}],
        margins=(0, 0, 0, 0),
    )
    if title_text:
        add_textbox(
            slide, 0.40, 0.98, 12.53, 0.54,
            lines=[{"runs": [{"text": title_text, "size": 32, "bold": True, "color": C_NAVY}], "align": title_align}],
            valign=MSO_ANCHOR.MIDDLE,
            margins=(0.02, 0.02, 0.0, 0.0),
        )


def new_content_slide(prs, title_text, slide_num):
    blank_layout = prs.slide_layouts[4]
    slide = prs.slides.add_slide(blank_layout)
    add_college_chrome(slide, title_text, slide_num)
    return slide


def build_deck():
    prs = Presentation(TEMPLATE_PPTX)

    # ------------------------------------------------------------------
    # SLIDE 1: Preserve original Slide 1 JSS STU crest & institutional header!
    # ------------------------------------------------------------------
    s1 = prs.slides[0]
    for sh in [sh for sh in s1.shapes if sh.name != "object 14"]:
        sp = sh._element
        sp.getparent().remove(sp)

    # Subtitle positioned cleanly clear of JSS logo on the right
    add_textbox(
        s1, 0.20, 1.82, 12.93, 0.34,
        lines=[{"runs": [{"text": "DEPARTMENT OF ENVIRONMENTAL ENGINEERING  |  ACADEMIC YEAR 2026", "size": 18, "bold": True, "color": C_BLACK}], "align": PP_ALIGN.CENTER}],
        valign=MSO_ANCHOR.MIDDLE,
        margins=(0, 0, 0, 0),
    )

    add_rect(s1, 0.00, 2.20, 13.333, 0.14, C_DARK_NAVY)
    add_rect(s1, 0.00, 2.34, 13.333, 1.00, C_ORANGE)
    add_rect(s1, 0.00, 3.34, 13.333, 0.14, C_DARK_NAVY)

    add_textbox(
        s1, 0.35, 2.34, 12.63, 1.00,
        lines=[{
            "runs": [{"text": "FORENSIC INVESTIGATION OF INDUSTRIAL WASTEWATER POLLUTION", "size": 32, "bold": True, "color": C_DARK_NAVY}],
            "align": PP_ALIGN.CENTER,
            "line_spacing": 1.04,
            "space_after": 0,
        }],
        valign=MSO_ANCHOR.MIDDLE,
        margins=(0.04, 0.04, 0.02, 0.02),
    )

    # Left-center column: cleanly aligned 2-column member list + guide
    add_textbox(
        s1, 0.50, 3.60, 7.20, 0.34,
        lines=[{"runs": [{"text": "Presented By:", "size": 18, "bold": True, "underline": True, "color": C_NAVY}], "align": PP_ALIGN.CENTER}],
        margins=(0, 0, 0, 0),
    )
    add_textbox(
        s1, 1.15, 3.96, 3.20, 1.25,
        lines=[
            {"runs": [{"text": "GNANAVI G", "size": 18, "color": C_BLACK}], "space_after": 2},
            {"runs": [{"text": "PREETI A BADIGER", "size": 18, "color": C_BLACK}], "space_after": 2},
            {"runs": [{"text": "SANGEETHA S", "size": 18, "color": C_BLACK}], "space_after": 2},
            {"runs": [{"text": "VARUN B T", "size": 18, "color": C_BLACK}], "space_after": 0},
        ],
        margins=(0.02, 0.02, 0, 0),
    )
    add_textbox(
        s1, 4.45, 3.96, 2.75, 1.25,
        lines=[
            {"runs": [{"text": "(02JST23UEV014)", "size": 18, "color": C_BLACK}], "space_after": 2},
            {"runs": [{"text": "(02JST23UEV039)", "size": 18, "color": C_BLACK}], "space_after": 2},
            {"runs": [{"text": "(02JST23UEV046)", "size": 18, "color": C_BLACK}], "space_after": 2},
            {"runs": [{"text": "(02JST23UEV055)", "size": 18, "color": C_BLACK}], "space_after": 0},
        ],
        margins=(0.02, 0.02, 0, 0),
    )
    add_textbox(
        s1, 0.50, 5.26, 7.20, 1.95,
        lines=[
            {"runs": [{"text": "Under the guidance of:", "size": 18, "bold": True, "underline": True, "color": C_NAVY}], "align": PP_ALIGN.CENTER, "space_after": 3},
            {"runs": [{"text": "Dr. Thanushree M.S", "size": 18, "bold": True, "color": C_BLACK}], "align": PP_ALIGN.CENTER, "space_after": 1},
            {"runs": [{"text": "Assistant Professor, Department of Environmental Engineering", "size": 18, "color": C_BLACK}], "align": PP_ALIGN.CENTER, "space_after": 2},
            {"runs": [{"text": "JSS Science and Technology University, Mysuru", "size": 18, "bold": True, "color": C_NAVY}], "align": PP_ALIGN.CENTER, "space_after": 4},
            {"runs": [{"text": "2026", "size": 18, "bold": True, "color": C_ORANGE}], "align": PP_ALIGN.CENTER, "space_after": 0},
        ],
        margins=(0.02, 0.02, 0, 0),
    )

    fx, fy, fw, fh = add_picture_fit(s1, os.path.join(PHOTOS, "s01_outfall.jpg"), 8.05, 3.65, 4.75, 2.75, border_color=C_NAVY, border_pt=1.5)
    add_caption(
        s1, 7.95, fy + fh + 0.06, 4.95, 0.85,
        "Industrial Effluent Discharge Point.",
        "Turbid wastewater entering surface water — primary target for forensic inspection.",
        size_pt=18, align=PP_ALIGN.CENTER
    )

    for idx in range(len(prs.slides) - 1, 0, -1):
        delete_slide(prs, idx)

    # ------------------------------------------------------------------
    # SLIDE 2: CONTENTS
    # ------------------------------------------------------------------
    s2 = new_content_slide(prs, "CONTENTS", 2)
    contents_left = [
        "1.  Introduction",
        "2.  Sources of Industrial Wastewater Pollution",
        "3.  Major Pollutants",
        "4.  Environmental Impacts",
        "5.  Objectives",
        "6.  Environmental Forensics",
        "7.  Investigation Methodology",
    ]
    contents_right = [
        "8.   Sampling and Evidence Collection",
        "9.   Laboratory Analysis",
        "10. Pollutant Fingerprinting",
        "11. Case Studies",
        "12. Regulatory Framework",
        "13. Challenges and Recommendations",
        "14. Conclusion and References",
    ]
    for col_x, col_items in [(0.75, contents_left), (6.85, contents_right)]:
        add_round_card(s2, col_x, 1.75, 5.75, 4.95, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.2)
        lines = []
        for citem in col_items:
            num, rest = citem.split(" ", 1)
            lines.append({
                "runs": [
                    {"text": num + " ", "size": 22, "bold": True, "color": C_ORANGE},
                    {"text": rest.strip(), "size": 22, "bold": False, "color": C_BLACK},
                ],
                "space_after": 12,
                "line_spacing": 1.15,
            })
        add_textbox(s2, col_x + 0.25, 1.95, 5.30, 4.60, lines=lines)

    # ------------------------------------------------------------------
    # SLIDE 3: INTRODUCTION (5 bullets fit cleanly above footer at 22 pt!)
    # ------------------------------------------------------------------
    s3 = new_content_slide(prs, "INTRODUCTION", 3)
    s3_items = [
        ("Wastewater Generation:", "Industrial processes generate effluents rich in heavy metals, organics, and salts."),
        ("Major Sources:", "Untreated discharges from tanneries, dye works, chemical, and plating plants."),
        ("Discharge Effects:", "Depletes dissolved oxygen and raises toxicity and salinity in receiving waters."),
        ("Migration Pathways:", "Pollutants spread via river plumes, sediments, and groundwater infiltration."),
        ("Forensic Role:", "Scientifically links contamination to culprits using defensible chemical evidence."),
    ]
    add_bullets(s3, 0.50, 1.62, 7.15, 5.20, s3_items, size_pt=22, space_after=8, line_spacing=1.10)
    fx, fy, fw, fh = add_picture_fit(s3, os.path.join(PHOTOS, "s03_plume.jpg"), 7.85, 1.68, 4.95, 3.25, border_color=C_NAVY, border_pt=1.5)
    add_caption(
        s3, 7.80, fy + fh + 0.10, 5.05, 1.65,
        "Industrial Effluent Discharge into Receiving Water.",
        "Visible foam and discolouration mark the mixing zone, guiding preliminary inspection and upstream–downstream sampling.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 4: SOURCES OF INDUSTRIAL WASTEWATER POLLUTION
    # ------------------------------------------------------------------
    s4 = new_content_slide(prs, "SOURCES OF INDUSTRIAL WASTEWATER POLLUTION", 4)
    sectors = [
        ("1. Textile and Dyeing", "Azo dyes, surfactants, high COD/BOD, colour, salts.", "Marker: Dye chromophores & surfactant peaks (HPLC)."),
        ("2. Leather Tanneries", "Trivalent/hexavalent chromium, sulfides, chlorides, TDS.", "Marker: High Cr paired with elevated Cl⁻ / TDS ratio."),
        ("3. Pharmaceutical Mfg.", "Active pharmaceutical ingredients (APIs), solvents, phenols.", "Marker: Solvent spectra & API residues (GC-MS)."),
        ("4. Chemical & Petrochem.", "BTEX, hydrocarbons, chlorinated organics, acids, Hg.", "Marker: Hydrocarbon ratios & catalyst trace metals."),
        ("5. Paper and Pulp", "Lignin derivatives, chlorinated phenolics (AOX), TSS.", "Marker: Chlorophenol profiles & high lignin COD."),
        ("6. Metal & Electroplating", "Cr, Pb, Cd, Ni, Zn, Cu, cyanides, mineral acids.", "Marker: Multi-metal ratios (ICP-MS / AAS profile)."),
    ]
    cw, ch, gx, gy = 3.92, 2.24, 0.28, 0.20
    sx, sy = 0.50, 1.62
    for idx, (sec_title, sec_poll, sec_mark) in enumerate(sectors):
        r, c = divmod(idx, 3)
        cx = sx + c * (cw + gx)
        cy = sy + r * (ch + gy)
        add_round_card(s4, cx, cy, cw, ch, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.4)
        add_rect(s4, cx, cy, cw, 0.42, C_NAVY)
        add_textbox(
            s4, cx + 0.08, cy + 0.02, cw - 0.16, 0.38,
            lines=[{"runs": [{"text": sec_title, "size": 18, "bold": True, "color": C_WHITE}], "align": PP_ALIGN.CENTER}],
            valign=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0),
        )
        add_textbox(
            s4, cx + 0.10, cy + 0.46, cw - 0.20, 0.80,
            lines=[{"runs": [{"text": sec_poll, "size": 18, "color": C_BLACK}], "line_spacing": 1.06}],
            margins=(0.04, 0.04, 0.02, 0.02),
        )
        add_round_card(s4, cx + 0.10, cy + 1.30, cw - 0.20, 0.84, fill_color=C_BG_ORANGE, border_color=C_ORANGE, border_pt=1.1)
        add_textbox(
            s4, cx + 0.14, cy + 1.32, cw - 0.28, 0.80,
            lines=[{"runs": [{"text": sec_mark, "size": 18, "bold": True, "color": RGBColor(0x7C, 0x2D, 0x12)}], "line_spacing": 1.04}],
            valign=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.04, 0.02, 0.02),
        )
    add_caption(
        s4, 0.50, 6.40, 12.33, 0.58,
        "Industry-to-Pollutant Infographic.",
        "Links major industrial sectors to characteristic chemical signatures used during forensic source screening.",
        size_pt=18, align=PP_ALIGN.CENTER
    )

    # ------------------------------------------------------------------
    # SLIDE 5: MAJOR POLLUTANTS AND THEIR CHARACTERISTICS
    # ------------------------------------------------------------------
    s5 = new_content_slide(prs, "MAJOR POLLUTANTS AND THEIR CHARACTERISTICS", 5)
    s5_items = [
        ("Heavy Metals (Cr, Pb, Hg, Cd):", "Persistent and toxic at trace levels; elemental ratios differentiate plating, tannery, and chemical sources."),
        ("Organic Pollutants (Oils, Solvents, Phenols, Dyes):", "Deplete oxygen and resist breakdown; chromatographic peak profiles identify parent compounds."),
        ("Nutrients (Nitrates, Phosphates):", "Drive eutrophication; separate detergent, fertiliser, or food-processing streams."),
        ("Suspended Solids (TSS):", "Reduce water clarity and carry adsorbed metals and hydrophobic organics into sediments."),
        ("Dissolved Salts (Cl⁻, SO₄²⁻, TDS):", "Act as conservative tracers of brine and tannery discharges across long river reaches."),
        ("Industrial Additives:", "Surfactants, chelators, and stabilisers provide process-specific chemical markers."),
    ]
    add_bullets(s5, 0.50, 1.62, 6.85, 5.25, s5_items, size_pt=18, space_after=6, line_spacing=1.10)
    fx, fy, fw, fh = add_picture_fit(s5, os.path.join(DIAGRAMS, "diag_s05_pollutants.png"), 7.45, 1.62, 5.35, 4.45, border_color=C_BORDER, border_pt=1.0)
    add_caption(
        s5, 7.45, fy + fh + 0.06, 5.35, 0.85,
        "Pollutant Regulatory Benchmarks.",
        "Compares trace-metal limits against organic/solids thresholds under CPCB Schedule VI (1986).",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 6: ENVIRONMENTAL IMPACTS
    # ------------------------------------------------------------------
    s6 = new_content_slide(prs, "ENVIRONMENTAL IMPACTS", 6)
    cards_s6 = [
        (0.50, 1.60, "s06_aquatic.jpg", False, "Aquatic Ecosystem Damage.", "Oxygen depletion and acute chemical toxicity trigger fish mortality and biodiversity loss."),
        (6.78, 1.60, "s06_soil.jpg", False, "Soil Contamination.", "Effluent seepage raises salinity and accumulates heavy metals, degrading agricultural land."),
        (0.50, 4.30, "s06_gw.jpg", False, "Groundwater Pollution.", "Soluble chromium, chlorides, and solvents leach into aquifers, contaminating drinking wells."),
        (6.78, 4.30, "diag_s06_bioaccum.png", True, "Bioaccumulation & Health.", "Mercury and organics biomagnify up food chains, causing organ and neurological harm."),
    ]
    cw6, ch6 = 6.05, 2.58
    for cx, cy, fname, is_diag, ctitle, cdesc in cards_s6:
        add_round_card(s6, cx, cy, cw6, ch6, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.2)
        fpath = os.path.join(DIAGRAMS if is_diag else PHOTOS, fname)
        if is_diag:
            add_picture_fit(s6, fpath, cx + 0.12, cy + 0.08, cw6 - 0.24, 1.40, border_color=None)
            add_caption(s6, cx + 0.14, cy + 1.50, cw6 - 0.28, 0.98, ctitle, cdesc, size_pt=18, line_spacing=1.05)
        else:
            add_picture_fit(s6, fpath, cx + 0.12, cy + 0.14, 2.75, 2.30, border_color=C_BORDER, border_pt=1.0)
            add_caption(s6, cx + 2.95, cy + 0.16, 3.00, 2.28, ctitle, cdesc, size_pt=18)

    # ------------------------------------------------------------------
    # SLIDE 7: OBJECTIVES OF FORENSIC INVESTIGATION
    # ------------------------------------------------------------------
    s7 = new_content_slide(prs, "OBJECTIVES OF FORENSIC INVESTIGATION", 7)
    add_round_card(s7, 0.55, 1.58, 12.23, 1.08, fill_color=C_BG_ORANGE, border_color=C_ORANGE, border_pt=1.6)
    add_rect(s7, 0.55, 1.58, 0.14, 1.08, C_ORANGE)
    add_textbox(
        s7, 0.85, 1.62, 11.75, 1.00,
        lines=[
            {"runs": [{"text": "Main Objective:", "size": 22, "bold": True, "color": C_NAVY}], "space_after": 2},
            {"runs": [{"text": "To scientifically identify, trace and establish the source and extent of industrial wastewater pollution.", "size": 22, "bold": False, "color": C_BLACK}], "space_after": 0, "line_spacing": 1.05},
        ],
        valign=MSO_ANCHOR.MIDDLE,
    )
    add_textbox(
        s7, 0.55, 2.74, 12.23, 0.38,
        lines=[{"runs": [{"text": "Specific Objectives:", "size": 22, "bold": True, "color": C_NAVY}]}],
        margins=(0.04, 0.04, 0, 0),
    )
    obj_list = [
        ("1. Identify Pollutants:", "Detect heavy metals, organics, nutrients, and salts in affected water."),
        ("2. Trace Sources:", "Match environmental chemical profiles against candidate industrial effluents."),
        ("3. Determine Extent:", "Delineate concentration gradients across surface streams and aquifers."),
        ("4. Establish Pathways:", "Map transport routes via drains, mixing zones, sediments, and strata."),
        ("5. Collect Defensible Evidence:", "Maintain standard sampling and chain of custody for legal proceedings."),
    ]
    add_bullets(s7, 0.65, 3.16, 12.05, 3.70, obj_list, size_pt=22, space_after=6, line_spacing=1.08, bullet="")

    # ------------------------------------------------------------------
    # SLIDE 8: ENVIRONMENTAL FORENSICS
    # ------------------------------------------------------------------
    s8 = new_content_slide(prs, "ENVIRONMENTAL FORENSICS", 8)
    s8_items = [
        ("Definition & Importance:", "Applies analytical chemistry and hydrology to reconstruct pollution events, trace sources, and support legal enforcement."),
        ("Core Tools:", "Relies on chemical fingerprinting, organic biomarkers, historical records, and documented evidence."),
    ]
    add_bullets(s8, 0.50, 1.60, 7.65, 1.85, s8_items, size_pt=18, space_after=6, line_spacing=1.10)

    tbl_shape = s8.shapes.add_table(5, 3, Inches(0.50), Inches(3.52), Inches(7.65), Inches(3.35))
    style_table(
        tbl_shape.table,
        ["Aspect", "Routine Wastewater Analysis", "Forensic Investigation"],
        [
            ["Primary Goal", "Check permit compliance at ETP outlet", "Trace unknown/disputed pollution source"],
            ["Parameters", "Bulk indicators (pH, BOD, COD, TSS)", "Trace metals, ratios, GC-MS & isotopes"],
            ["Custody & Logs", "Standard laboratory logbook", "Tamper-evident seals, GPS & COC logs"],
            ["Legal Role", "Operational process control", "Scientifically defensible court evidence"],
        ],
        [1.95, 2.85, 2.85],
        font_size=18,
    )

    fx, fy, fw, fh = add_picture_fit(s8, os.path.join(PHOTOS, "s08_forensic.jpg"), 8.35, 1.65, 4.48, 3.10, border_color=C_NAVY, border_pt=1.5)
    add_caption(
        s8, 8.32, fy + fh + 0.10, 4.52, 2.00,
        "Forensic Field Sample Collection.",
        "Investigators wearing protective gear collect samples in amber glass bottles using dedicated samplers to prevent contamination and preserve evidence integrity.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 9: FORENSIC INVESTIGATION WORKFLOW
    # ------------------------------------------------------------------
    s9 = new_content_slide(prs, "FORENSIC INVESTIGATION WORKFLOW", 9)
    wf_steps = [
        ("01", "Incident Identification", "Pollution report, fish kill, or quality alert."),
        ("02", "Preliminary Inspection", "Outfall survey, drains, GPS & photo logs."),
        ("03", "Sampling & Custody", "Control, effluent & sediment COC logging."),
        ("04", "Laboratory Analysis", "Physicochemical, ICP-MS, GC-MS & IC."),
        ("05", "Fingerprinting", "Compare metal ratios, peaks & isotopes."),
        ("06", "Source Attribution", "Link GIS plumes & profiles to source."),
        ("07", "Forensic Reporting", "Defensible technical & legal report."),
    ]
    bw9, bh9 = 2.72, 1.98
    gap9 = 0.48
    r1_x0, r1_y = 0.50, 1.62
    for i in range(4):
        bx = r1_x0 + i * (bw9 + gap9)
        num, stitle, sdesc = wf_steps[i]
        add_round_card(s9, bx, r1_y, bw9, bh9, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.6)
        add_rect(s9, bx, r1_y, bw9, 0.42, C_NAVY)
        add_textbox(
            s9, bx + 0.06, r1_y + 0.02, bw9 - 0.12, 0.38,
            lines=[{"runs": [{"text": f"Step {num}", "size": 18, "bold": True, "color": C_WHITE}], "align": PP_ALIGN.CENTER}],
            valign=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0),
        )
        add_textbox(
            s9, bx + 0.08, r1_y + 0.48, bw9 - 0.16, 1.44,
            lines=[
                {"runs": [{"text": stitle, "size": 18, "bold": True, "color": C_NAVY}], "align": PP_ALIGN.CENTER, "space_after": 4},
                {"runs": [{"text": sdesc, "size": 18, "color": C_BLACK}], "align": PP_ALIGN.CENTER, "line_spacing": 1.06},
            ],
            valign=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.04, 0.02, 0.02),
        )
        if i < 3:
            arr = s9.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(bx + bw9 + 0.06), Inches(r1_y + bh9/2 - 0.14), Inches(gap9 - 0.12), Inches(0.28))
            arr.fill.solid()
            arr.fill.fore_color.rgb = C_ORANGE
            arr.line.fill.background()

    r2_x0, r2_y = 2.10, 4.10
    add_rect(s9, 11.44, 3.60, 0.05, 0.26, C_ORANGE)
    add_rect(s9, 3.44, 3.82, 8.05, 0.05, C_ORANGE)
    d_arr = s9.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(3.34), Inches(3.86), Inches(0.26), Inches(0.24))
    d_arr.fill.solid()
    d_arr.fill.fore_color.rgb = C_ORANGE
    d_arr.line.fill.background()

    for j in range(3):
        bx = r2_x0 + j * (bw9 + gap9)
        num, stitle, sdesc = wf_steps[4 + j]
        is_last = (j == 2)
        hdr_c = C_ORANGE if is_last else C_NAVY
        bg_c = C_BG_ORANGE if is_last else C_BG_NAVY
        add_round_card(s9, bx, r2_y, bw9, bh9, fill_color=bg_c, border_color=hdr_c, border_pt=1.6)
        add_rect(s9, bx, r2_y, bw9, 0.42, hdr_c)
        add_textbox(
            s9, bx + 0.06, r2_y + 0.02, bw9 - 0.12, 0.38,
            lines=[{"runs": [{"text": f"Step {num}", "size": 18, "bold": True, "color": C_WHITE}], "align": PP_ALIGN.CENTER}],
            valign=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0),
        )
        add_textbox(
            s9, bx + 0.08, r2_y + 0.48, bw9 - 0.16, 1.44,
            lines=[
                {"runs": [{"text": stitle, "size": 18, "bold": True, "color": (C_ORANGE if is_last else C_NAVY)}], "align": PP_ALIGN.CENTER, "space_after": 4},
                {"runs": [{"text": sdesc, "size": 18, "color": C_BLACK}], "align": PP_ALIGN.CENTER, "line_spacing": 1.06},
            ],
            valign=MSO_ANCHOR.MIDDLE, margins=(0.04, 0.04, 0.02, 0.02),
        )
        if j < 2:
            arr = s9.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(bx + bw9 + 0.06), Inches(r2_y + bh9/2 - 0.14), Inches(gap9 - 0.12), Inches(0.28))
            arr.fill.solid()
            arr.fill.fore_color.rgb = C_ORANGE
            arr.line.fill.background()

    add_caption(
        s9, 0.50, 6.26, 12.33, 0.65,
        "Forensic Investigation Workflow.",
        "Sequential seven-stage protocol connecting field reconnaissance and chain-of-custody sampling to chemical attribution and legal reporting.",
        size_pt=18, align=PP_ALIGN.CENTER
    )

    # ------------------------------------------------------------------
    # SLIDE 10: PRELIMINARY SITE INVESTIGATION
    # ------------------------------------------------------------------
    s10 = new_content_slide(prs, "PRELIMINARY SITE INVESTIGATION", 10)
    s10_items = [
        ("Discharge Survey:", "Inspect premises and storm drains."),
        ("Outfall Mapping:", "Locate active pipes and staining."),
        ("Control Points:", "Select upstream & mixing sites."),
        ("GPS & Photos:", "Log coordinates, flow & photos."),
        ("Pathway Check:", "Trace drains & seepage paths."),
    ]
    add_bullets(s10, 0.50, 1.60, 5.85, 2.80, s10_items, size_pt=18, space_after=6, line_spacing=1.06)

    fx, fy, fw, fh = add_picture_fit(s10, os.path.join(PHOTOS, "s10_inspect.jpg"), 0.50, 4.68, 2.90, 2.18, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s10, 3.50, 4.74, 2.85, 2.15,
        "Outfall Bank Inspection.",
        "Investigators document discharge bank staining, GPS location, and channel flow before sampling.",
        size_pt=18
    )

    fx, fy, fw, fh = add_picture_fit(s10, os.path.join(DIAGRAMS, "diag_s10_site.png"), 6.45, 1.62, 6.38, 4.35, border_color=C_BORDER, border_pt=1.0)
    add_caption(
        s10, 6.45, fy + fh + 0.08, 6.38, 0.85,
        "Site-Investigation Schematic.",
        "Maps industrial outfalls, upstream controls, downstream mixing zones, and subsurface seepage pathways.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 11: WASTEWATER SAMPLING TECHNIQUES
    # ------------------------------------------------------------------
    s11 = new_content_slide(prs, "WASTEWATER SAMPLING TECHNIQUES", 11)
    s11_items = [
        ("Grab Sampling:", "Discrete snapshot capturing instantaneous spikes or batch dumps."),
        ("Composite Sampling:", "Time- or flow-weighted aliquots pooled to measure average load."),
        ("Upstream Reference:", "Establishes background water quality above industrial entry."),
        ("Downstream Sampling:", "Tracks mixing-zone dilution and concentration decay."),
        ("Groundwater Sampling:", "Purged monitoring wells verify subsurface leachate migration."),
        ("Sediment Sampling:", "Benthic cores capture historical metal and organic buildup."),
        ("Reference Effluent:", "Direct source sample used for forensic fingerprint matching."),
    ]
    add_bullets(s11, 0.50, 1.60, 5.95, 5.30, s11_items, size_pt=18, space_after=6, line_spacing=1.09)

    fx, fy, fw, fh = add_picture_fit(s11, os.path.join(DIAGRAMS, "diag_s11_sampling.png"), 6.55, 1.60, 6.25, 2.32, border_color=C_BORDER, border_pt=1.0)
    add_caption(
        s11, 6.55, 3.96, 6.25, 0.62,
        "Forensic Sampling Network.",
        "Links upstream control (U1) with outfall (E0), downstream (D1–D2), sediment & well.",
        size_pt=18
    )
    fx, fy, fw, fh = add_picture_fit(s11, os.path.join(PHOTOS, "s11_sampler.jpg"), 6.55, 4.74, 2.80, 2.10, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s11, 9.45, 4.76, 3.35, 2.10,
        "Composite Autosampler.",
        "Automated field sampler collects timed aliquots to detect intermittent discharges.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 12: CHAIN OF CUSTODY AND EVIDENCE PRESERVATION
    # ------------------------------------------------------------------
    s12 = new_content_slide(prs, "CHAIN OF CUSTODY AND EVIDENCE PRESERVATION", 12)
    s12_items = [
        ("Identification & Labelling:", "Assign unique sample IDs, waterproof labels, sampler initials, and tamper-evident seals."),
        ("Location & Time Log:", "Record exact date, time, GPS coordinates, and field pH/temperature/conductivity."),
        ("Container Selection:", "Use acid-washed HDPE bottles for trace metals; amber glass with PTFE caps for organics."),
        ("Sample Preservation:", "Acidify metals (HNO₃, pH < 2), preserve COD (H₂SO₄), and chill samples at 4 °C."),
        ("Transport & Lab Receipt:", "Verify seal integrity, temperature, and holding times upon handover to the lab custodian."),
        ("COC Documentation:", "Signed chronological transfer sheet ensuring unbroken legal provenance for every sample."),
    ]
    add_bullets(s12, 0.50, 1.62, 7.05, 5.28, s12_items, size_pt=18, space_after=8, line_spacing=1.13)

    fx, fy, fw, fh = add_picture_fit(s12, os.path.join(PHOTOS, "s12_field.jpg"), 7.75, 1.60, 5.05, 2.02, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s12, 7.75, 3.66, 5.05, 0.72,
        "Field Collection & Logging.",
        "Bottles are labelled on-site with field custody log entries.",
        size_pt=18
    )
    fx, fy, fw, fh = add_picture_fit(s12, os.path.join(PHOTOS, "s12_vials.jpg"), 7.75, 4.46, 2.40, 2.40, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s12, 10.25, 4.50, 2.58, 2.35,
        "Lab Receipt & Labelled Vials.",
        "Custodian logs sealed bottles and transfers aliquots into barcoded vials.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 13: PHYSICOCHEMICAL ANALYSIS
    # ------------------------------------------------------------------
    s13 = new_content_slide(prs, "PHYSICOCHEMICAL ANALYSIS", 13)
    tbl13 = s13.shapes.add_table(8, 2, Inches(0.50), Inches(1.62), Inches(7.70), Inches(5.22))
    style_table(
        tbl13.table,
        ["Parameter", "Forensic & Environmental Significance"],
        [
            ["pH", "Indicates acidic (plating/pickling) or alkaline (textile/tannery) discharge; controls metal solubility."],
            ["BOD", "Quantifies biodegradable organic matter causing dissolved oxygen depletion downstream."],
            ["COD", "Measures total chemically oxidisable substances, including recalcitrant industrial organics."],
            ["TDS", "Reflects dissolved inorganic salts; acts as a conservative tracer for saline effluents."],
            ["TSS", "Quantifies suspended particulates that increase turbidity and transport adsorbed pollutants."],
            ["Conductivity", "Screens total ionic strength rapidly during field surveys and plume boundary tracking."],
            ["Turbidity", "Measures light scattering from colloids and fine solids, flagging discharge plumes."],
        ],
        [1.80, 5.90],
        font_size=18,
        cell_pad_v=0.03,
    )

    fx, fy, fw, fh = add_picture_fit(s13, os.path.join(PHOTOS, "s13_ph.jpg"), 8.40, 1.60, 4.42, 1.72, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s13, 8.40, 3.36, 4.42, 0.72,
        "Digital Benchtop pH Meter.",
        "Measures effluent acidity or alkalinity on-site and in the lab.",
        size_pt=18
    )
    fx, fy, fw, fh = add_picture_fit(s13, os.path.join(PHOTOS, "s13_do.jpg"), 8.40, 4.22, 4.42, 1.72, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s13, 8.40, 5.98, 4.42, 0.78,
        "Dissolved Oxygen (DO) Meter.",
        "Measures stream oxygen sag and supports 5-day BOD tests.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 14: ADVANCED ANALYTICAL TECHNIQUES
    # ------------------------------------------------------------------
    s14 = new_content_slide(prs, "ADVANCED ANALYTICAL TECHNIQUES", 14)
    techs = [
        ("AAS (Atomic Absorption)", "s14_aas.jpg", "Free atoms absorb element-specific lamp light.", "Target metals (Cr, Pb, Cd) at mg/L–µg/L.", "Quantifies metals in tannery/plating waste."),
        ("ICP-MS", "s14_icpms.jpg", "Argon plasma ionises atoms sorted by m/z.", "Multi-element metals & isotopes (ng/L).", "Builds multi-metal source fingerprints."),
        ("GC-MS", "s14_gcms.jpg", "Capillary gas separation with MS fragmentation.", "VOCs, SVOCs, solvents, phenols & PAHs.", "Matches organics to feedstock spectra."),
        ("HPLC", "s14_hplc.jpg", "Pressurised liquid phase separates polar analytes.", "Textile dyes, APIs & pesticides.", "Profiles non-volatile dyes and APIs."),
        ("FTIR Spectroscopy", "s14_ftir.jpg", "IR absorption excites bond vibrations.", "Functional groups, oils & polymers.", "Identifies resins, oils & microplastics."),
        ("Ion Chromatography", "s14_ic.jpg", "Ion-exchange column separates dissolved ions.", "Cl⁻, SO₄²⁻, NO₃⁻, F⁻ & Cr(VI).", "Traces salt ratios & toxic Cr(VI)."),
    ]
    cw14, ch14, gx14, gy14 = 3.98, 2.66, 0.20, 0.10
    sx14, sy14 = 0.50, 1.56
    for idx, (tname, pfile, tprinc, tdet, trole) in enumerate(techs):
        r, c = divmod(idx, 3)
        cx = sx14 + c * (cw14 + gx14)
        cy = sy14 + r * (ch14 + gy14)
        add_round_card(s14, cx, cy, cw14, ch14, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.3)
        add_rect(s14, cx, cy, cw14, 0.34, C_NAVY)
        add_textbox(
            s14, cx + 0.06, cy + 0.01, cw14 - 0.12, 0.32,
            lines=[{"runs": [{"text": tname, "size": 18, "bold": True, "color": C_WHITE}], "align": PP_ALIGN.CENTER}],
            valign=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0),
        )
        add_picture_fit(s14, os.path.join(PHOTOS, pfile), cx + 0.08, cy + 0.39, 1.44, 1.05, border_color=C_BORDER, border_pt=0.8)
        add_textbox(
            s14, cx + 1.56, cy + 0.38, cw14 - 1.62, 1.08,
            lines=[
                {"runs": [{"text": "Principle: ", "size": 18, "bold": True, "color": C_NAVY}, {"text": tprinc, "size": 18, "color": C_BLACK}], "space_after": 0, "line_spacing": 0.96},
            ],
            margins=(0.02, 0.02, 0, 0),
        )
        add_textbox(
            s14, cx + 0.08, cy + 1.48, cw14 - 0.16, 1.12,
            lines=[
                {"runs": [{"text": "Detects: ", "size": 18, "bold": True, "color": C_ORANGE}, {"text": tdet, "size": 18, "color": C_BLACK}], "space_after": 1, "line_spacing": 0.96},
                {"runs": [{"text": "Role: ", "size": 18, "bold": True, "color": C_NAVY}, {"text": trole, "size": 18, "color": C_BLACK}], "space_after": 0, "line_spacing": 0.96},
            ],
            margins=(0.02, 0.02, 0, 0),
        )

    # ------------------------------------------------------------------
    # SLIDE 15: POLLUTANT FINGERPRINTING AND SOURCE IDENTIFICATION
    # ------------------------------------------------------------------
    s15 = new_content_slide(prs, "Pollutant Fingerprinting and Source Identification", 15)
    s15_items = [
        ("Heavy-Metal Patterns:", "Multi-metal profiles (Cr–Zn–Pb vs. Ni–Cu) separate plating and tannery waste."),
        ("Chemical Ratios:", "Diagnostic ratios (Cl⁻/SO₄²⁻, Cr/Fe) stay consistent under dilution."),
        ("Organic Profiles:", "GC-MS and HPLC chromatograms match dye, solvent, and additive peaks."),
        ("Isotope Signatures:", "Stable isotopes (δ¹⁵N, δ¹⁸O, Pb, Hg) resolve overlapping sources."),
        ("Statistical Analysis:", "PCA and clustering group impacted samples with culprit effluents."),
        ("Effluent Matching:", "Compares downstream water and sediment directly with raw effluent."),
    ]
    add_bullets(s15, 0.50, 1.60, 5.40, 5.25, s15_items, size_pt=18, space_after=6, line_spacing=1.08)
    fx, fy, fw, fh = add_picture_fit(s15, os.path.join(DIAGRAMS, "diag_s15_fingerprint.png"), 6.00, 1.62, 6.83, 4.40, border_color=C_BORDER, border_pt=1.0)
    add_caption(
        s15, 6.00, fy + fh + 0.06, 6.83, 0.85,
        "Pollutant Fingerprint Match (Hypothetical Example).",
        "Shared relative metal ratios and chromatographic peak positions link downstream water to Unit A.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 16: DATA INTERPRETATION AND CONTAMINATION MAPPING
    # ------------------------------------------------------------------
    s16 = new_content_slide(prs, "Data Interpretation and Contamination Mapping", 16)
    s16_items = [
        ("Upstream vs. Downstream:", "Confirms statistically elevated levels above natural background."),
        ("Concentration Gradients:", "Shows sharp spike at outfall followed by downstream dilution."),
        ("Standard Benchmarks:", "Checks exceedances against CPCB Schedule-VI limits."),
        ("GIS Spatial Mapping:", "Delineates river plumes and impacted groundwater zones."),
        ("Statistical Correlation:", "Links spatial metal patterns to industrial drain networks."),
        ("Uncertainty Assessment:", "Accounts for analytical MDL, sampling error, and flow."),
    ]
    add_bullets(s16, 0.50, 1.60, 4.45, 5.25, s16_items, size_pt=18, space_after=6, line_spacing=1.08)

    add_picture_fit(s16, os.path.join(DIAGRAMS, "diag_s16_gis_map.png"), 5.05, 1.62, 3.85, 3.95, border_color=C_BORDER, border_pt=1.0)
    add_picture_fit(s16, os.path.join(DIAGRAMS, "diag_s16_gradient.png"), 8.98, 1.62, 3.85, 3.95, border_color=C_BORDER, border_pt=1.0)
    add_caption(
        s16, 5.05, 5.66, 7.78, 1.25,
        "Illustrative GIS Plume Map and Downstream Gradient (Hypothetical Data).",
        "Spatial interpolation and concentration profiles pinpoint outfall entry and trace exceedances relative to CPCB limits.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 17: CASE STUDY 1 — MINAMATA BAY, JAPAN
    # ------------------------------------------------------------------
    s17 = new_content_slide(prs, "MINAMATA BAY, JAPAN", 17)
    s17_items = [
        ("Location:", "Minamata City, Kumamoto Prefecture, Kyushu coast, Japan."),
        ("Industrial Source:", "Chisso Corporation acetaldehyde plant using HgSO₄ catalyst."),
        ("Toxic Discharge:", "Methylmercury (CH₃Hg⁺) byproduct discharged into bay (1932–1968)."),
        ("Marine Contamination:", "Persisted in sediments and biomagnified in shellfish and fish."),
        ("Human Exposure:", "Fishing communities suffered toxicity from contaminated seafood."),
        ("Minamata Disease:", "Recognised May 1956; caused ataxia, sensory loss, and birth defects."),
    ]
    add_bullets(s17, 0.50, 1.60, 6.20, 5.25, s17_items, size_pt=18, space_after=6, line_spacing=1.10)

    fx, fy, fw, fh = add_picture_fit(s17, os.path.join(PHOTOS, "s17_minamata_bay.jpg"), 6.85, 1.62, 2.85, 2.40, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s17, 9.78, 1.65, 3.05, 2.35,
        "Minamata Bay (1974 Aerial Photo).",
        "Coastal receiving basin where industrial methylmercury accumulated in marine sediments and seafood.",
        size_pt=18
    )
    fx, fy, fw, fh = add_picture_fit(s17, os.path.join(PHOTOS, "s17_chisso.jpg"), 6.85, 4.25, 2.85, 2.25, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s17, 9.78, 4.28, 3.05, 2.25,
        "Chisso (JNC) Plant, Minamata.",
        "Facility whose acetaldehyde process effluent discharged methylmercury into the bay until 1968.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 18: MINAMATA: FORENSIC INVESTIGATION AND FINDINGS
    # ------------------------------------------------------------------
    s18 = new_content_slide(prs, "MINAMATA: FORENSIC INVESTIGATION AND FINDINGS", 18)
    s18_items = [
        ("Clinical & Epidemiology:", "Kumamoto University linked neurological symptoms directly to diets rich in Minamata Bay seafood."),
        ("Animal Bioassays:", "Feeding bay seafood and Chisso effluent to cats (Cat No. 400, 1959) reproduced identical lesions."),
        ("Chemical Identification:", "Methylmercury was isolated from shellfish, sediments, autopsy organs, and umbilical cords."),
        ("Discharge Attribution:", "Sediment mercury gradients peaked directly at Chisso's Hyakken outfall channel."),
        ("Outcome & Legacy:", "Government attributed the disease to Chisso in Sep 1968; inspired the 2013 Minamata Convention."),
    ]
    add_bullets(s18, 0.50, 1.60, 6.05, 5.25, s18_items, size_pt=18, space_after=8, line_spacing=1.10)

    fx, fy, fw, fh = add_picture_fit(s18, os.path.join(DIAGRAMS, "diag_s18_minamata.png"), 6.68, 1.62, 6.15, 4.35, border_color=C_BORDER, border_pt=1.0)
    add_caption(
        s18, 6.68, fy + fh + 0.08, 6.15, 0.85,
        "Methylmercury Pathway & Forensic Evidence.",
        "Traces catalytic discharge through marine biomagnification to clinical and chemical attribution.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 19: CASE STUDY 2 — VELLORE TANNERIES POLLUTION, INDIA
    # ------------------------------------------------------------------
    s19 = new_content_slide(prs, "VELLORE TANNERIES POLLUTION, INDIA", 19)
    s19_items = [
        ("Location:", "Vellore district (Ranipet, Ambur, Vaniyambadi, Walajapet) along the Palar River basin, Tamil Nadu."),
        ("Industry Involved:", "Dense cluster of leather tanneries discharging untreated chrome-tanning and processing wastewaters."),
        ("Effluent Constituents:", "High-TDS, high-COD discharges containing chromium compounds, chlorides, sulfides, and organic matter."),
        ("Groundwater Impact:", "Seepage from open channels and sludge dumps contaminated alluvial aquifers and drinking water wells."),
        ("Soil & Agriculture:", "Salinisation and chromium accumulation degraded ~35,000 ha of farmland across the Palar basin."),
    ]
    add_bullets(s19, 0.50, 1.62, 6.20, 5.25, s19_items, size_pt=18, space_after=8, line_spacing=1.12)

    fx, fy, fw, fh = add_picture_fit(s19, os.path.join(PHOTOS, "s19_palar.jpg"), 6.85, 1.62, 2.90, 2.25, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s19, 9.83, 1.64, 3.00, 2.25,
        "Palar River, Vellore, Tamil Nadu.",
        "Seasonal river basin whose alluvial aquifer suffered severe salinity and chromium intrusion.",
        size_pt=18
    )
    fx, fy, fw, fh = add_picture_fit(s19, os.path.join(PHOTOS, "s19_tannery.jpg"), 6.85, 4.25, 2.90, 2.25, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s19, 9.83, 4.27, 3.00, 2.25,
        "Indian Leather Tannery Processing.",
        "Chrome tanning and wet finishing generate saline, Cr-rich wastewater needing CETP treatment.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 20: VELLORE: INVESTIGATION AND LEGAL SIGNIFICANCE
    # ------------------------------------------------------------------
    s20 = new_content_slide(prs, "VELLORE: INVESTIGATION AND LEGAL SIGNIFICANCE", 20)
    s20_items = [
        ("Documentation & PIL:", "Vellore Citizens Welfare Forum filed an Article 32 PIL supported by agricultural surveys documenting ~35,000 ha of degraded land and non-potable wells."),
        ("Supreme Court Ruling (1996):", "Vellore Citizens Welfare Forum v. Union of India ((1996) 5 SCC 647) linked unpolluted water to the Right to Life (Article 21)."),
        ("Precautionary Principle:", "Authorities must prevent serious environmental harm proactively; burden of proof shifts to the industry."),
        ("Polluter-Pays Principle:", "Tanneries held strictly liable to compensate victims and pay full ecological restoration costs."),
        ("Accountability Directives:", "Ordered closure of units without ETPs/CETPs and set up a Section 3(3) EPA authority to assess fines."),
    ]
    add_bullets(s20, 0.50, 1.62, 7.65, 5.25, s20_items, size_pt=18, space_after=8, line_spacing=1.12)

    fx, fy, fw, fh = add_picture_fit(s20, os.path.join(PHOTOS, "s20_gw.jpg"), 8.35, 1.62, 4.48, 3.55, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s20, 8.35, fy + fh + 0.08, 4.48, 1.65,
        "Groundwater Monitoring Investigation.",
        "Well installation and groundwater sampling document subsurface plume extent to support regulatory compliance and remediation.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 21: COMPARATIVE CASE STUDY ANALYSIS (Zero overlap!)
    # ------------------------------------------------------------------
    s21 = new_content_slide(prs, "COMPARATIVE CASE STUDY ANALYSIS", 21)
    tbl21 = s21.shapes.add_table(7, 3, Inches(0.50), Inches(1.60), Inches(12.33), Inches(3.85))
    style_table(
        tbl21.table,
        ["Factor", "Minamata Bay (Japan)", "Vellore Tannery Belt (India)"],
        [
            ["Country", "Japan (Kumamoto Prefecture)", "India (Vellore / Palar Basin, Tamil Nadu)"],
            ["Industry", "Chemical plant (Chisso Corp.)", "Leather tanneries (Ranipet, Ambur, Vaniyambadi)"],
            ["Pollutant", "Methylmercury (CH₃Hg⁺) byproduct", "Tannery effluent (Cr, chlorides, high TDS)"],
            ["Pathway", "Marine sediment → seafood chain", "Open drainage → soil & alluvial groundwater"],
            ["Evidence", "Chemical, sediment & epidemiology", "Land/well degradation surveys & Article 32 PIL"],
            ["Significance", "Public health & Minamata Convention", "Polluter-Pays & Precautionary rulings (1996)"],
        ],
        [2.05, 5.14, 5.14],
        font_size=18,
        cell_pad_v=0.02,
    )

    add_round_card(s21, 0.50, 5.78, 12.33, 1.08, fill_color=C_BG_ORANGE, border_color=C_ORANGE, border_pt=1.5)
    add_rect(s21, 0.50, 5.78, 0.14, 1.08, C_ORANGE)
    add_caption(
        s21, 0.78, 5.84, 11.95, 0.96,
        "Forensic Conclusion:",
        "Both tragedies demonstrate that systematic chemical analysis, pathway tracing, and documented field evidence are essential to establish pollution sources and enforce legal accountability.",
        size_pt=18
    )

    # ------------------------------------------------------------------
    # SLIDE 22: ENVIRONMENTAL REGULATIONS IN INDIA
    # ------------------------------------------------------------------
    s22 = new_content_slide(prs, "ENVIRONMENTAL REGULATIONS IN INDIA", 22)
    s22_items = [
        ("Water Act, 1974:", "Prohibits unconsented effluent discharge; empowers boards to sample effluents legally (Section 21)."),
        ("Environment (Protection) Act, 1986:", "Umbrella Act notifying Schedule-VI discharge limits (e.g., pH 5.5–9.0, BOD 30, COD 250, Hg 0.01, Cr⁶⁺ 0.1 mg/L)."),
        ("CPCB & SPCBs:", "CPCB sets national standards and coordinates states; SPCBs inspect plants, monitor rivers, and enforce action."),
        ("CTE & CTO Consents:", "Mandatory Consent to Establish (pre-construction) and Consent to Operate (post-ETP inspection) under Sec. 25/26."),
        ("Judicial Principles:", "Polluter-Pays and Precautionary doctrines underpin ZLD mandates, closure notices, and remediation fines."),
    ]
    add_bullets(s22, 0.50, 1.62, 7.25, 5.25, s22_items, size_pt=18, space_after=8, line_spacing=1.12)

    fx, fy, fw, fh = add_picture_fit(s22, os.path.join(PHOTOS, "s22_etp.jpg"), 7.95, 1.62, 4.88, 3.05, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s22, 7.95, fy + fh + 0.06, 4.88, 1.05,
        "Effluent Treatment Compliance.",
        "Operational clarifiers and compliant discharge outfalls are prerequisites for maintaining CTO validity.",
        size_pt=18
    )
    add_round_card(s22, 7.95, 5.88, 4.88, 1.02, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.2)
    add_textbox(
        s22, 8.05, 5.92, 4.68, 0.94,
        lines=[
            {"runs": [{"text": "Regulatory Cycle:", "size": 18, "bold": True, "color": C_NAVY}], "align": PP_ALIGN.CENTER, "space_after": 2},
            {"runs": [{"text": "CTE (NOC) → ETP Setup → CTO → SPCB Audit", "size": 18, "bold": True, "color": C_ORANGE}], "align": PP_ALIGN.CENTER, "space_after": 0},
        ],
        valign=MSO_ANCHOR.MIDDLE, margins=(0.02, 0.02, 0, 0),
    )

    # ------------------------------------------------------------------
    # SLIDE 23: CHALLENGES AND RECOMMENDATIONS (All 8 fit comfortably inside!)
    # ------------------------------------------------------------------
    s23 = new_content_slide(prs, "CHALLENGES AND RECOMMENDATIONS", 23)
    chal_list = [
        ("Multiple Sources:", "Mixed municipal-industrial flows."),
        ("Changing Loads:", "Dilution and breakdown downstream."),
        ("Intermittent Dumps:", "Night releases evade grab tests."),
        ("Weak Sampling:", "Few controls or spatial coverage gaps."),
        ("Limited Labs:", "Shortage of ICP-MS & GC-MS units."),
        ("Similar Inputs:", "Clusters sharing identical chemicals."),
        ("Contamination:", "Poor bottles or broken 4 °C chain."),
        ("Missing Records:", "Incomplete historical waste logs."),
    ]
    rec_list = [
        ("Regular Audits:", "Online sensors & surprise checks."),
        ("Standard Sampling:", "CPCB/APHA composite protocols."),
        ("Evidence Custody:", "Tamper seals, 4 °C & strict COC."),
        ("Fingerprinting:", "Metal ratios, dyes & stable isotopes."),
        ("GIS Mapping:", "Spatial plumes & aquifer models."),
        ("Better Treatment:", "Upgraded CETPs and ZLD systems."),
        ("Strict Action:", "Closures and Polluter-Pays fines."),
        ("Open Databases:", "Baseline water & chemical logs."),
    ]
    for cx, title_txt, hdr_c, bg_c, items_c in [
        (0.50, "Investigation Challenges", C_NAVY, C_BG_NAVY, chal_list),
        (6.85, "Technical & Policy Recommendations", C_ORANGE, C_BG_ORANGE, rec_list),
    ]:
        add_round_card(s23, cx, 1.58, 5.98, 5.38, fill_color=bg_c, border_color=hdr_c, border_pt=1.5)
        add_rect(s23, cx, 1.58, 5.98, 0.44, hdr_c)
        add_textbox(
            s23, cx + 0.10, 1.60, 5.78, 0.40,
            lines=[{"runs": [{"text": title_txt, "size": 22, "bold": True, "color": C_WHITE}], "align": PP_ALIGN.CENTER}],
            valign=MSO_ANCHOR.MIDDLE, margins=(0, 0, 0, 0),
        )
        add_bullets(s23, cx + 0.12, 2.12, 5.74, 4.75, items_c, size_pt=18, space_after=8, line_spacing=1.08)

    # ------------------------------------------------------------------
    # SLIDE 24: CONCLUSION AND REFERENCES
    # ------------------------------------------------------------------
    s24 = new_content_slide(prs, "CONCLUSION AND REFERENCES", 24)
    conc_items = [
        ("Source Attribution:", "Forensics links pollution to sources via evidence."),
        ("Sampling & Analysis:", "COC sampling and lab tests profile pollutants."),
        ("Fingerprinting:", "Metal ratios, organics & isotopes match discharges."),
        ("Spatial Mapping:", "GIS plumes guide remediation and accountability."),
    ]
    add_bullets(s24, 0.50, 1.56, 8.20, 1.90, conc_items, size_pt=18, space_after=4, line_spacing=1.05)

    fx, fy, fw, fh = add_picture_fit(s24, os.path.join(PHOTOS, "s24_clean.jpg"), 8.88, 1.54, 3.95, 1.24, border_color=C_NAVY, border_pt=1.3)
    add_caption(
        s24, 8.88, fy + fh + 0.04, 3.95, 0.56,
        "Clean Water Restoration.",
        "Forensic accountability protects rivers.",
        size_pt=18, line_spacing=1.02
    )

    add_round_card(s24, 0.50, 3.55, 12.33, 3.40, fill_color=C_BG_NAVY, border_color=C_NAVY, border_pt=1.2)
    refs = [
        "1. APHA, AWWA & WEF (2023). Standard Methods for the Examination of Water and Wastewater (24th ed.). APHA.",
        "2. CPCB (1986/2011). Schedule VI Effluent Standards & Water Quality Monitoring Guidelines. MoEFCC, India.",
        "3. MOEJ (2013). Lessons from Minamata Disease and Mercury Management in Japan. Ministry of Env., Tokyo.",
        "4. Murphy, B. L., & Morrison, R. D. (2007). Introduction to Environmental Forensics (2nd ed.). Elsevier.",
        "5. Supreme Court of India (1996). Vellore Citizens Welfare Forum v. Union of India, (1996) 5 SCC 647.",
        "6. Sankaran, S., et al. (2010). Subsurface Cr in Ranipet, Vellore. Environ. Earth Sci., 60, 757–767.",
    ]
    ref_lines = [{"runs": [{"text": "Verified Academic & Institutional References:", "size": 18, "bold": True, "color": C_NAVY}], "space_after": 4}]
    for rtxt in refs:
        ref_lines.append({"runs": [{"text": rtxt, "size": 18, "color": C_BLACK}], "space_after": 4, "line_spacing": 1.02})
    add_textbox(s24, 0.62, 3.62, 12.10, 3.28, lines=ref_lines, margins=(0.04, 0.04, 0.02, 0.02))

    # ------------------------------------------------------------------
    # SLIDE 25: THANK YOU
    # ------------------------------------------------------------------
    s25 = prs.slides.add_slide(prs.slide_layouts[0])
    for ph in list(s25.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)

    add_textbox(
        s25, 1.50, 2.55, 10.33, 2.10,
        lines=[
            {"runs": [{"text": "THANK YOU", "size": 32, "bold": True, "color": C_NAVY}], "align": PP_ALIGN.CENTER, "space_after": 18},
            {"runs": [{"text": "Questions and Discussion.", "size": 22, "bold": False, "color": C_BLACK}], "align": PP_ALIGN.CENTER, "space_after": 12},
            {"runs": [{"text": "Department of Environmental Engineering  |  JSS Science and Technology University, Mysuru", "size": 18, "bold": True, "color": C_ORANGE}], "align": PP_ALIGN.CENTER, "space_after": 0},
        ],
        valign=MSO_ANCHOR.MIDDLE,
    )

    prs.save(OUT_PPTX)
    print("Rebuilt:", OUT_PPTX, "with", len(prs.slides), "slides.")


if __name__ == "__main__":
    build_deck()
