# -*- coding: utf-8 -*-
"""
Reusable HUST Academic PPT Kit (`ppt_kit.py`)
Provides cover-matched palette tokens, dual-font typography helpers (微软雅黑 + Times New Roman),
standard academic layout components, native chart styling, and automated compliance auditing.
"""

import os
import re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT_TEMPLATE = os.path.join(SKILL_ROOT, "resources", "HUST_模板.pptx")

# Harmonized Cover-Matched Palette
NAVY_COVER = RGBColor(0x22, 0x2A, 0x35)
NAVY = RGBColor(0x10, 0x25, 0x3F)
NAVY_MID = RGBColor(0x1F, 0x43, 0x70)
BLUE_LIGHT = RGBColor(0xEE, 0xF3, 0xF9)
BLUE_TINT = RGBColor(0xDF, 0xE8, 0xF3)
RED = RGBColor(0x8C, 0x1D, 0x24)
RED_LIGHT = RGBColor(0xFA, 0xF0, 0xF1)
BORDER_BLUE = RGBColor(0xBF, 0xCE, 0xE0)
BORDER_RED = RGBColor(0xDC, 0xB4, 0xB7)
BG_CARD = RGBColor(0xF8, 0xFA, 0xFD)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TEXT_DARK = RGBColor(0x1E, 0x29, 0x3B)
TEXT_MUTED = RGBColor(0x4B, 0x55, 0x63)
GRAY_LINE = RGBColor(0xD0, 0xD8, 0xE2)
GOLD_SOFT = RGBColor(0xF0, 0xD2, 0x8A)

ASCII_SPLIT_RE = re.compile(r"([A-Za-z0-9_%\+\-\/\(\)\[\]\.\,:<>~=\*\^\s\|·≤≥]+)")
FONT_CN = "微软雅黑"
FONT_EN = "Times New Roman"


def load_hust_template(template_path=None):
    """
    Load the bundled `HUST_模板.pptx`, keep only Slide 1 (Cover) and the last slide (Ending),
    and remove all fictional example content slides in between so new decks start clean.
    """
    prs = Presentation(template_path or DEFAULT_TEMPLATE)
    sldIdLst = prs.slides._sldIdLst
    # Remove all middle example slides (indices 1 .. len-2), keeping Cover (0) and Ending (-1)
    while len(sldIdLst) > 2:
        el = sldIdLst[1]
        rId = el.get(qn("r:id"))
        if rId:
            prs.part.drop_rel(rId)
        sldIdLst.remove(el)
    for sh in prs.slides[0].shapes:
        normalize_existing_textbox(sh)
    for sh in prs.slides[1].shapes:
        normalize_existing_textbox(sh)
    return prs


def finalize_ending_slide(prs):
    """Move the original template Ending slide (at index 1 after load_hust_template) to the very end."""
    sldIdLst = prs.slides._sldIdLst
    if len(sldIdLst) > 2:
        ending_el = sldIdLst[1]
        sldIdLst.remove(ending_el)
        sldIdLst.append(ending_el)


def set_run_dual_font(run, is_ascii, size_pt, bold=False, italic=False, color=TEXT_DARK):
    run.font.size = Pt(size_pt)
    run.font.bold = bool(bold)
    run.font.italic = bool(italic) if is_ascii else False
    run.font.color.rgb = color
    run.font.name = FONT_EN if is_ascii else FONT_CN
    rPr = run._r.get_or_add_rPr()
    for tag, typeface in (("a:latin", FONT_EN), ("a:ea", FONT_CN), ("a:cs", FONT_EN)):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", typeface)


def add_rich_runs(p, segments, default_size=12.0, default_color=TEXT_DARK, default_bold=False):
    for seg in segments:
        if isinstance(seg, str):
            text, color, bold, italic, sz = seg, default_color, default_bold, False, default_size
        else:
            text = seg[0]
            color = seg[1] if len(seg) > 1 and seg[1] is not None else default_color
            bold = seg[2] if len(seg) > 2 and seg[2] is not None else default_bold
            italic = seg[3] if len(seg) > 3 and seg[3] is not None else False
            sz = seg[4] if len(seg) > 4 and seg[4] is not None else default_size

        text = text.replace("。", "")
        for part in ASCII_SPLIT_RE.split(text):
            if not part:
                continue
            is_ascii = bool(ASCII_SPLIT_RE.fullmatch(part))
            r = p.add_run()
            r.text = part
            set_run_dual_font(r, is_ascii, sz, bold=bold, italic=italic, color=color)


def normalize_existing_textbox(shape):
    if not shape.has_text_frame:
        return
    for p in shape.text_frame.paragraphs:
        full_text = "".join(r.text for r in p.runs)
        if not full_text:
            continue
        first_r = p.runs[0]
        sz = first_r.font.size.pt if first_r.font.size else 24
        bold = True if first_r.font.bold is None else first_r.font.bold
        color = NAVY
        try:
            if first_r.font.color and first_r.font.color.rgb:
                color = first_r.font.color.rgb
        except Exception:
            color = RGBColor(0x00, 0x00, 0x00)
        for r in list(p.runs):
            p._p.remove(r._r)
        add_rich_runs(p, [full_text], default_size=sz, default_color=color, default_bold=bold)


def set_shape_border_dash(shape, dash_style="sysDash"):
    spPr = shape._element.spPr
    ln = spPr.find(qn("a:ln"))
    if ln is None:
        ln = OxmlElement("a:ln")
        spPr.append(ln)
    prstDash = ln.find(qn("a:prstDash"))
    if prstDash is None:
        prstDash = OxmlElement("a:prstDash")
        ln.append(prstDash)
    prstDash.set("val", dash_style)


def add_rect(slide, x, y, w, h, fill=WHITE, border=None, border_pt=1.0,
             rounded=False, radius=0.06, dashed=False):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = radius
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if border is not None:
        sh.line.color.rgb = border
        sh.line.width = Pt(border_pt)
        if dashed:
            set_shape_border_dash(sh, "sysDash")
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def add_textbox(slide, x, y, w, h, lines, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
                margin_lr=0.08, margin_tb=0.04, line_spacing=1.24, space_after=4):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        if isinstance(line, str):
            add_rich_runs(p, [line])
        elif isinstance(line, dict):
            p.alignment = line.get("align", align)
            p.space_after = Pt(line.get("space_after", space_after))
            p.line_spacing = line.get("line_spacing", line_spacing)
            add_rich_runs(
                p, line["segs"],
                default_size=line.get("size", 12.0),
                default_color=line.get("color", TEXT_DARK),
                default_bold=line.get("bold", False),
            )
        else:
            add_rich_runs(p, line)
    return tb


def add_pill_header(slide, x, y, w, h, text, fill=NAVY, text_color=WHITE, size_pt=13.0, radius=0.45):
    sh = add_rect(slide, x, y, w, h, fill=fill, border=None, rounded=True, radius=radius)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, [text], default_size=size_pt, default_color=text_color, default_bold=True)
    return sh


def add_header_bar(slide, x, y, w, h, text, fill=NAVY, text_color=WHITE, size_pt=12.8, align=PP_ALIGN.CENTER):
    sh = add_rect(slide, x, y, w, h, fill=fill, border=None, rounded=False)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.12)
    tf.margin_right = Inches(0.12)
    p = tf.paragraphs[0]
    p.alignment = align
    add_rich_runs(p, [text], default_size=size_pt, default_color=text_color, default_bold=True)
    return sh


def add_arrow(slide, x, y, w, h, direction="right", fill=NAVY_MID):
    dmap = {
        "right": MSO_SHAPE.RIGHT_ARROW,
        "down": MSO_SHAPE.DOWN_ARROW,
        "left": MSO_SHAPE.LEFT_ARROW,
        "up": MSO_SHAPE.UP_ARROW,
        "bidir": MSO_SHAPE.LEFT_RIGHT_ARROW,
        "chevron": MSO_SHAPE.CHEVRON,
    }
    sh = slide.shapes.add_shape(dmap[direction], Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def set_slide_title(slide, title_text, is_existing_template_slide=False):
    if is_existing_template_slide:
        for sh in list(slide.shapes):
            if sh.has_text_frame:
                sp = sh._element
                sp.getparent().remove(sp)
    tb = slide.shapes.add_textbox(Inches(0.76), Inches(0.14), Inches(10.8), Inches(0.52))
    tf = tb.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    add_rich_runs(p, [title_text], default_size=23.0, default_color=NAVY, default_bold=True)
    return tb


def add_top_summary_banner(slide, y, h, lines, badge_text=None, accent=NAVY):
    add_rect(slide, 0.26, y, 12.81, h, fill=WHITE, border=BORDER_BLUE, border_pt=1.0, rounded=True, radius=0.06)
    if badge_text:
        b = add_rect(slide, 0.38, y + 0.10, 0.62, h - 0.20, fill=BLUE_LIGHT, border=NAVY, border_pt=1.2, rounded=True, radius=0.18)
        tf = b.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_rich_runs(p, [badge_text], default_size=14.5, default_color=NAVY, default_bold=True)
        add_arrow(slide, 1.08, y + h / 2 - 0.09, 0.20, 0.18, direction="chevron", fill=NAVY)
        tx, tw = 1.34, 11.64
    else:
        add_rect(slide, 0.26, y, 0.10, h, fill=accent, border=None, rounded=False)
        tx, tw = 0.46, 12.52
    add_textbox(slide, tx, y + 0.04, tw, h - 0.08, lines, valign=MSO_ANCHOR.MIDDLE, margin_lr=0.04, margin_tb=0.02)


def add_bottom_banner(slide, text, fill=NAVY):
    sh = add_rect(slide, 0.26, 6.76, 12.81, 0.50, fill=fill, border=None, rounded=True, radius=0.12)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    add_rich_runs(p, [text], default_size=13.5, default_color=WHITE, default_bold=True)
    return sh


def style_chart_fonts(chart, size_pt=10.0):
    chart.font.name = FONT_CN
    chart.font.size = Pt(size_pt)
    if chart.has_legend:
        chart.legend.font.name = FONT_CN
        chart.legend.font.size = Pt(size_pt)
        chart.legend.include_in_layout = False
    try:
        chart.category_axis.tick_labels.font.name = FONT_EN
        chart.category_axis.tick_labels.font.size = Pt(size_pt)
        chart.category_axis.format.line.color.rgb = GRAY_LINE
    except Exception:
        pass
    try:
        chart.value_axis.tick_labels.font.name = FONT_EN
        chart.value_axis.tick_labels.font.size = Pt(size_pt)
        chart.value_axis.format.line.color.rgb = GRAY_LINE
        chart.value_axis.major_gridlines.format.line.color.rgb = RGBColor(0xE6, 0xEC, 0xF3)
    except Exception:
        pass


def audit_presentation(prs):
    """Verify strict dual-font (微软雅黑 + Times New Roman), 0 CN italic, and 0 Chinese periods (`。`)."""
    ea_fonts, latin_fonts = set(), set()
    periods, cn_italic = 0, 0
    for s in prs.slides:
        for sh in s.shapes:
            tfs = [sh.text_frame] if sh.has_text_frame else []
            if sh.has_table:
                tfs.extend(c.text_frame for row in sh.table.rows for c in row.cells)
            for tf in tfs:
                for p in tf.paragraphs:
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        if "。" in r.text:
                            periods += 1
                        rPr = r._r.find(qn("a:rPr"))
                        if rPr is not None:
                            ea = rPr.find(qn("a:ea"))
                            lt = rPr.find(qn("a:latin"))
                            if ea is not None:
                                ea_fonts.add(ea.get("typeface"))
                            if lt is not None:
                                latin_fonts.add(lt.get("typeface"))
                        if r.font.name == FONT_CN and r.font.italic:
                            cn_italic += 1
    return {
        "slides": len(prs.slides),
        "ea_fonts": ea_fonts,
        "latin_fonts": latin_fonts,
        "periods": periods,
        "cn_italic": cn_italic,
    }
