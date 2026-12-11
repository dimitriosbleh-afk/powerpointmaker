"""
Shared machinery for building lessons inside the Diamond Creek East "CATCH" template.

This is NOT a PptxGenJS theme build. The house template is a Google-Slides export with
bespoke chalkboard chrome, so decks are produced by cloning template slides with
python-pptx and re-authoring their content. Front matter (title, curriculum, weekly
overview, learning-model and icon legend slides) is carried over from the template.

House conventions enforced here:
  - reveals are click animations on ONE slide, never duplicate slide pairs
  - Appear (presetID 1) is the reveal effect, because it survives export to Google Slides
  - every slide gets the template's slow 700ms fade transition

Import from a per-unit build script; this module builds nothing on its own.
"""

import copy
import itertools
import math
import os
import shutil

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

# --------------------------------------------------------------------------------------
# Paths
# --------------------------------------------------------------------------------------

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATE = os.path.join(  # portable kit: the template ships in templates/
    ROOT, "templates",
    "Session 1, Week 8 -  Number_ Addition & Subtraction 9.pptx",
)
ICONS = os.path.join(ROOT, "assets", "catch")

# --------------------------------------------------------------------------------------
# Template palette / metrics (13.333in x 7.5in canvas)
# --------------------------------------------------------------------------------------

BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xFF, 0x00, 0x00)
GREEN = RGBColor(0x6A, 0xA8, 0x4F)      # template's "answer" green
CHALK = RGBColor(0x3E, 0x4A, 0x43)      # chalkboard body text grey
ORANGE = RGBColor(0xE8, 0x71, 0x1C)     # template's bar / arrow orange
BLUE = RGBColor(0x1F, 0x77, 0xB4)
LIGHTBLUE = RGBColor(0xDC, 0xE6, 0xF1)
CALLOUT = RGBColor(0x00, 0xA2, 0xE8)    # "Now move to your grid book" bar
YELLOW = RGBColor(0xFF, 0xFF, 0x00)

FONT = "Arial"
SAFE_BOTTOM = 6.95

# Template slide indices (1-based) used as clone bases
B_REVIEW_DIVIDER = 8       # chalkboard + "Daily Review" + "We are Reviewing:"
B_FLUENCY_DIVIDER = 12     # chalkboard + "Number Fluency" + "*NEW* Fluency Title:"
B_LESSON_HEADER = 22       # big CATCH logo + "Lesson N" + yellow band
B_LI_SC = 23               # "What we want to CATCH today."
B_VOCAB_TITLE = 24         # chalkboard + "this vocabulary" + word table
B_VOCAB = 25               # blank vocab card (definition + example / non-example)
B_LAUNCH = 27              # chalkboard + yellow title + Launch chevron + needs table
B_HINGE = 31               # green Hinge banner (blank layout)
B_HINGE_OPTIONS = 36       # green Hinge banner + 4 option panels
B_EXPLORE = 37             # chalkboard + yellow title + Explore chevron + needs table
B_WHITE = 40               # plain white slide, black bold title, teacher icon
B_WEDO = 44                # blank, black title, whiteboard icon, grid-book callout
B_SUMMARISE = 52           # chalkboard + Summarise chevron + materials/instructions
B_REVIEW_MATRIX = 53       # chalkboard + Summarise chevron + review matrix table

FIRST_LESSON_SLIDE = 8     # template slides 8..53 are replaced
LAST_LESSON_SLIDE = 53


# --------------------------------------------------------------------------------------
# Low-level helpers
# --------------------------------------------------------------------------------------

def rid_num(rid):
    return int(rid[3:])


def clone_slide(prs, one_based_index):
    """Append a deep copy of an existing slide and return it.

    Relationship ids are re-created in source order so the copied shape XML keeps
    resolving (layout = rId1, notes = rId2, images/hyperlinks = rId3+).
    """
    src = prs.slides[one_based_index - 1]
    dest = prs.slides.add_slide(src.slide_layout)

    for shape in list(dest.shapes):
        shape._element.getparent().remove(shape._element)

    dest.notes_slide  # force the notesSlide relationship into rId2

    sp_tree = dest.shapes._spTree
    for shape in src.shapes:
        sp_tree.append(copy.deepcopy(shape._element))

    # Reveals are done with duplicate slides, not animation, and any inherited
    # p:timing would point at shapes this build deletes.
    for timing in dest._element.findall(qn("p:timing")):
        dest._element.remove(timing)

    for rid in sorted(src.part.rels.keys(), key=rid_num):
        rel = src.part.rels[rid]
        tail = rel.reltype.rsplit("/", 1)[-1]
        if tail in ("slideLayout", "notesSlide"):
            continue
        if rel.is_external:
            new_rid = dest.part.rels._add_relationship(
                rel.reltype, rel.target_ref, is_external=True
            )
        else:
            new_rid = dest.part.rels._add_relationship(rel.reltype, rel._target)
        assert new_rid == rid, "rId drift cloning slide %d: %s -> %s" % (
            one_based_index, rid, new_rid,
        )
    return dest


def delete_slides(prs, one_based_indices):
    id_list = prs.slides._sldIdLst
    for index in sorted(one_based_indices, reverse=True):
        slide_id = id_list[index - 1]
        prs.part.drop_rel(slide_id.rId)
        id_list.remove(slide_id)


FADE_XML = (
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
    '<mc:Choice Requires="p14">'
    '<p:transition spd="slow" p14:dur="700"><p:fade/></p:transition>'
    "</mc:Choice>"
    "<mc:Fallback>"
    '<p:transition spd="slow"><p:fade/></p:transition>'
    "</mc:Fallback>"
    "</mc:AlternateContent>"
)

MC_NS = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"


def set_fade(slide):
    """Give the slide the same slow fade transition the template already uses."""
    sld = slide._element
    for existing in sld.findall(MC_NS + "AlternateContent"):
        sld.remove(existing)
    for existing in sld.findall(qn("p:transition")):
        sld.remove(existing)
    node = etree.fromstring(FADE_XML)
    timing = sld.find(qn("p:timing"))
    if timing is not None:
        timing.addprevious(node)
    else:
        sld.append(node)


def shapes_named(slide, *suffixes):
    """Template shape names look like 'Google Shape;1234;p160'; match on the id part."""
    wanted = set(str(s) for s in suffixes)
    found = []
    for shape in slide.shapes:
        parts = shape.name.split(";")
        if len(parts) > 1 and parts[1] in wanted:
            found.append(shape)
    return found


def keep_only(slide, *suffixes):
    wanted = set(str(s) for s in suffixes)
    for shape in list(slide.shapes):
        parts = shape.name.split(";")
        if len(parts) < 2 or parts[1] not in wanted:
            shape._element.getparent().remove(shape._element)


def drop(slide, *suffixes):
    for shape in shapes_named(slide, *suffixes):
        shape._element.getparent().remove(shape._element)


def one(slide, suffix):
    found = shapes_named(slide, suffix)
    assert found, "shape %s not found" % suffix
    return found[0]


def set_runs(shape, lines, size=None, bold=None, color=None, font=None, align=None):
    """Replace a text frame's content, reusing the first paragraph's run formatting."""
    tf = shape.text_frame
    template_para = tf.paragraphs[0]
    template_run = template_para.runs[0] if template_para.runs else None
    template_rpr = copy.deepcopy(template_run._r.get_or_add_rPr()) if template_run else None
    template_ppr = copy.deepcopy(template_para._p.get_or_add_pPr())

    for para in list(tf.paragraphs)[1:]:
        para._p.getparent().remove(para._p)
    first = tf.paragraphs[0]
    for run in list(first.runs):
        run._r.getparent().remove(run._r)

    if isinstance(lines, str):
        lines = [lines]

    for i, line in enumerate(lines):
        para = first if i == 0 else tf.add_paragraph()
        if i > 0:
            para._p.insert(0, copy.deepcopy(template_ppr))
        run = para.add_run()
        run.text = line
        if template_rpr is not None:
            run._r.insert(0, copy.deepcopy(template_rpr))
        if size is not None:
            run.font.size = Pt(size)
        if bold is not None:
            run.font.bold = bold
        if color is not None:
            run.font.color.rgb = color
        if font is not None:
            run.font.name = font
        if align is not None:
            para.alignment = align
    return shape


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# --------------------------------------------------------------------------------------
# Drawing helpers in the template's visual language
# --------------------------------------------------------------------------------------

def textbox(slide, x, y, w, h, lines, size=18, bold=False, color=BLACK,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False, font=FONT,
            space_after=0, wrap=True):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = 0
    if isinstance(lines, str):
        lines = [lines]
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        if space_after:
            para.space_after = Pt(space_after)
        run = para.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.name = font
        run.font.color.rgb = color
    return box


def add_shape(slide, kind, x, y, w, h):
    """add_shape without the theme's shape style, which carries a drop shadow."""
    shape = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    element = shape._element
    for style in element.findall(qn("p:style")):
        element.remove(style)
    shape.shadow.inherit = False
    return shape


def numbox(slide, x, y, text, w=0.95, h=0.90, size=30, color=BLACK,
           line=BLACK, line_w=1.5, bold=False, fill=WHITE):
    """The template's signature white box with a heavy black outline."""
    box = add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = line
    box.line.width = Pt(line_w)
    tf = box.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = str(text)
    run.font.size = Pt(size)
    run.font.name = FONT
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def operator(slide, x, y, symbol, size=32, color=BLACK, h=0.90, w=0.56):
    return textbox(slide, x, y, w, h, symbol, size=size, bold=True, color=color,
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def equation_row(slide, x, y, a, op1, b, op2, c, bw=0.95, h=0.90, gap=0.18,
                 size=30, colors=None):
    """[a] op1 [b] op2 [c] laid out left to right; returns the right edge."""
    colors = colors or {}
    cx = x
    numbox(slide, cx, y, a, w=bw, h=h, size=size,
           color=colors.get("a", BLACK), line=colors.get("a_line", BLACK),
           bold=colors.get("a_bold", False))
    cx += bw + gap
    operator(slide, cx, y, op1, size=size + 2)
    cx += 0.56 + gap
    numbox(slide, cx, y, b, w=bw, h=h, size=size,
           color=colors.get("b", BLACK), line=colors.get("b_line", BLACK),
           bold=colors.get("b_bold", False))
    cx += bw + gap
    operator(slide, cx, y, op2, size=size + 2)
    cx += 0.56 + gap
    numbox(slide, cx, y, c, w=bw, h=h, size=size,
           color=colors.get("c", BLACK), line=colors.get("c_line", BLACK),
           bold=colors.get("c_bold", False))
    return cx + bw


def icon(slide, name, x, y, size=1.05):
    path = os.path.join(ICONS, "icon_%s.png" % name)
    return slide.shapes.add_picture(path, Inches(x), Inches(y),
                                    height=Inches(size))


def gap_bar(slide, x, y, width, low, high, bar_color=ORANGE, box_w=0.95,
            box_h=0.80, size=26, label=None, label_color=CHALK):
    """A constant-difference bar: [low] =====gap===== [high]."""
    numbox(slide, x, y, low, w=box_w, h=box_h, size=size)
    bar = add_shape(slide, MSO_SHAPE.RECTANGLE, x + box_w, y + box_h / 2 - 0.10,
                    width, 0.20)
    bar.fill.solid()
    bar.fill.fore_color.rgb = bar_color
    bar.line.fill.background()
    numbox(slide, x + box_w + width, y, high, w=box_w, h=box_h, size=size)
    if label:
        textbox(slide, x + box_w, y + box_h + 0.04, width, 0.40, label, size=15,
                bold=True, color=label_color, align=PP_ALIGN.CENTER)
    return x + box_w * 2 + width


def shift_arrow(slide, x, y, w, h, text, color=RED, size=16):
    """Small '+n to both' marker drawn between the two gap bars."""
    arrow = add_shape(slide, MSO_SHAPE.DOWN_ARROW, x, y, w, h)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = color
    arrow.line.fill.background()
    textbox(slide, x + w + 0.06, y + h / 2 - 0.16, 1.4, 0.34, text, size=size,
            bold=True, color=color)
    return arrow


def callout(slide, x, y, w, h, top_line, bottom_line):
    """The blue 'Now move to your grid book' bar."""
    bar = add_shape(slide, MSO_SHAPE.RECTANGLE, x, y, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = CALLOUT
    bar.line.fill.background()
    tf = bar.text_frame
    tf.word_wrap = True
    tf.margin_top = tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = top_line
    r1.font.size = Pt(18)
    r1.font.bold = True
    r1.font.name = FONT
    r1.font.color.rgb = YELLOW
    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.add_run()
    r2.text = bottom_line
    r2.font.size = Pt(16)
    r2.font.name = FONT
    r2.font.color.rgb = WHITE
    return bar


def optional_icon(slide, x, y, size=1.05):
    """Recreates the template's 'optional slide' teacher icon (blue ring, orange disc)."""
    ring = add_shape(slide, MSO_SHAPE.OVAL, x, y, size, size)
    ring.fill.solid()
    ring.fill.fore_color.rgb = RGBColor(0x4A, 0x7E, 0xBB)
    ring.line.fill.background()
    pad = size * 0.11
    disc = add_shape(slide, MSO_SHAPE.OVAL, x + pad, y + pad,
                     size - pad * 2, size - pad * 2)
    disc.fill.solid()
    disc.fill.fore_color.rgb = RGBColor(0xF0, 0xA2, 0x2E)
    disc.line.fill.background()
    icon(slide, "teacher", x + size * 0.16, y + size * 0.16, size * 0.68)


def set_cell(cell, text, size=None, bold=None, color=None):
    tf = cell.text_frame
    para = tf.paragraphs[0]
    rpr = copy.deepcopy(para.runs[0]._r.get_or_add_rPr()) if para.runs else None
    for extra in list(tf.paragraphs)[1:]:
        extra._p.getparent().remove(extra._p)
    for run in list(para.runs):
        run._r.getparent().remove(run._r)
    run = para.add_run()
    run.text = text
    if rpr is not None:
        run._r.insert(0, rpr)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.font.bold = bold
    if color is not None:
        run.font.color.rgb = color
    return cell


def set_para(shape, index, text):
    """Replace the text of one existing paragraph, keeping its bullet/indent format."""
    para = shape.text_frame.paragraphs[index]
    rpr = copy.deepcopy(para.runs[0]._r.get_or_add_rPr()) if para.runs else None
    for run in list(para.runs):
        run._r.getparent().remove(run._r)
    run = para.add_run()
    run.text = text
    if rpr is not None:
        run._r.insert(0, rpr)
    return para


def clone_para(shape, index):
    """Duplicate paragraph `index` immediately after itself and return the copy."""
    para = shape.text_frame.paragraphs[index]
    new_p = copy.deepcopy(para._p)
    para._p.addnext(new_p)
    return shape.text_frame.paragraphs[index + 1]


# --------------------------------------------------------------------------------------
# Slide-base convenience wrappers
# --------------------------------------------------------------------------------------

def white_slide(prs, title, icon_name=None, icon_x=11.95, icon_y=0.18, icon_size=1.05):
    """Plain white teaching slide: black bold title top-left, response icon top-right."""
    sl = clone_slide(prs, B_WHITE)
    keep_only(sl, "1528", "1529", "1530", "1581")
    set_runs(one(sl, "1530"), title)
    drop(sl, "1581")
    if icon_name:
        icon(sl, icon_name, icon_x, icon_y, icon_size)
    return sl


def hinge_slide(prs, question, icon_name="thumb"):
    """Green 'Hinge' banner slide used for every check for understanding."""
    sl = clone_slide(prs, B_HINGE)
    keep_only(sl, "1123", "1148", "1149", "1150")
    set_runs(one(sl, "1149"), question)
    if icon_name:
        icon(sl, icon_name, 12.32, 1.52, 0.88)
    return sl


def wedo_slide(prs, title, left_heading="Worked Example", right_heading="Student Question",
               icon_name="whiteboard", show_callout=True):
    """Blank two-column slide: modelled example on the left, student attempt on the right."""
    sl = clone_slide(prs, B_WEDO)
    keep_only(sl, "1735", "1803", "1804", "1805", "1806", "1807")
    set_runs(one(sl, "1803"), title)
    set_runs(one(sl, "1805"), left_heading)
    set_runs(one(sl, "1806"), right_heading)
    drop(sl, "1804")
    if not show_callout:
        drop(sl, "1807")
    if icon_name:
        icon(sl, icon_name, 11.95, 0.20, 1.05)
    return sl


def needs_table(shape, headings):
    table = shape.table
    for col, heading in enumerate(headings):
        set_cell(table.cell(0, col), heading)

# --------------------------------------------------------------------------------------
# Click animation (Appear on click)
#
# Reveals are on-slide animations rather than duplicate slides: one click per teaching
# step. Appear (presetID 1) is used throughout because it survives the round trip into
# Google Slides intact.
# --------------------------------------------------------------------------------------

TIMING_NS = (
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
)


def capture(slide, draw):
    """Run `draw` and return the shapes it added, so they can be given a click step."""
    before = set(shape.shape_id for shape in slide.shapes)
    draw()
    return [shape for shape in slide.shapes if shape.shape_id not in before]


def _appear_effect(counter, spid, first):
    node_id = next(counter)
    behaviour_id = next(counter)
    return (
        '<p:par><p:cTn id="%d" presetID="1" presetClass="entr" presetSubtype="0" '
        'fill="hold" grpId="0" nodeType="%s">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
        "<p:childTnLst><p:set><p:cBhvr>"
        '<p:cTn id="%d" dur="1" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl>'
        "<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>"
        "</p:cBhvr>"
        '<p:to><p:strVal val="visible"/></p:to>'
        "</p:set></p:childTnLst></p:cTn></p:par>"
        % (node_id, "clickEffect" if first else "withEffect", behaviour_id, spid)
    )


def _click_block(counter, shapes):
    outer, middle, inner = next(counter), next(counter), next(counter)
    effects = "".join(
        _appear_effect(counter, shape.shape_id, index == 0)
        for index, shape in enumerate(shapes)
    )
    return (
        '<p:par><p:cTn id="%d" fill="hold">'
        '<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>'
        '<p:par><p:cTn id="%d" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        '<p:par><p:cTn id="%d" fill="hold">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>%s'
        "</p:childTnLst></p:cTn></p:par>"
        "</p:childTnLst></p:cTn></p:par>"
        "</p:childTnLst></p:cTn></p:par>" % (outer, middle, inner, effects)
    )


def click_reveal(slide, steps):
    """steps: list of shape lists. Each list appears together on one mouse click."""
    steps = [[s for s in step if s is not None] for step in steps]
    steps = [step for step in steps if step]
    if not steps:
        return

    counter = itertools.count(3)
    blocks = "".join(_click_block(counter, step) for step in steps)
    xml = (
        "<p:timing %s><p:tnLst>"
        '<p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">'
        '<p:childTnLst><p:seq concurrent="1" nextAc="seek">'
        '<p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>%s'
        "</p:childTnLst></p:cTn>"
        '<p:prevCondLst><p:cond evt="onPrev" delay="0">'
        "<p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>"
        '<p:nextCondLst><p:cond evt="onNext" delay="0">'
        "<p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>"
        "</p:seq></p:childTnLst></p:cTn></p:par>"
        "</p:tnLst></p:timing>" % (TIMING_NS, blocks)
    )

    sld = slide._element
    for existing in sld.findall(qn("p:timing")):
        sld.remove(existing)
    sld.append(etree.fromstring(xml))


def click_note(count):
    """Standard reminder line for teacher notes on an animated slide."""
    return "ANIMATION: %d clicks reveal the steps in order." % count


# --------------------------------------------------------------------------------------
# Short division drawn in pieces, so each step can have its own click
# --------------------------------------------------------------------------------------

DIGIT_W = 0.85


def div_frame(sl, x, y, divisor, digits, headers=None, size=40):
    """Divisor, bracket and dividend digits. Everything that is on screen at the start."""
    shapes = [textbox(sl, x, y + 0.45, 0.70, 0.80, divisor, size=size, color=BLACK,
                      align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)]

    bar_w = DIGIT_W * len(digits) + 0.25
    for start, end in (((x + 0.80, y + 0.35), (x + 0.80, y + 1.32)),
                       ((x + 0.80, y + 0.35), (x + 0.80 + bar_w, y + 0.35))):
        line = sl.shapes.add_connector(1, Inches(start[0]), Inches(start[1]),
                                       Inches(end[0]), Inches(end[1]))
        line.line.color.rgb = BLACK
        line.line.width = Pt(2.5)
        shapes.append(line)

    for i, digit in enumerate(digits):
        dx = x + 0.92 + i * DIGIT_W
        if headers:
            shapes.append(textbox(sl, dx, y - 1.02, DIGIT_W, 0.42, headers[i], size=19,
                                  bold=True, color=BLUE, align=PP_ALIGN.CENTER))
        shapes.append(textbox(sl, dx, y + 0.45, DIGIT_W, 0.80, digit, size=size,
                              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return shapes


def div_quotient(sl, x, y, index, text, size=40):
    return textbox(sl, x + 0.92 + index * DIGIT_W, y - 0.45, DIGIT_W, 0.80, text,
                   size=size, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def div_rename(sl, x, y, index, text):
    """The small red digit renamed into a column."""
    return textbox(sl, x + 0.92 + index * DIGIT_W - 0.24, y + 0.38, 0.38, 0.38, text,
                   size=17, bold=True, color=RED, align=PP_ALIGN.CENTER)


def div_remainder(sl, x, y, quotient_len, text, size=40):
    return textbox(sl, x + 0.92 + quotient_len * DIGIT_W, y - 0.45, 1.25, 0.80,
                   "r %s" % text, size=size - 4, bold=True, color=RED,
                   align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE)


def rename_flag(sl, x, y, text, w=3.60, colour=RED):
    """Coloured banner naming the rename or rule that just happened."""
    flag = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.52)
    flag.fill.solid()
    flag.fill.fore_color.rgb = colour
    flag.line.fill.background()
    tf = flag.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(17)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    return flag


# --------------------------------------------------------------------------------------
# Gap-bar pair, drawn in three pieces so the movement can be clicked through
# --------------------------------------------------------------------------------------

def slot_x(x, index, bw=0.95, gap=0.18):
    """x of the 1st / 2nd / 3rd number box in an equation_row."""
    return (x, x + bw + 0.56 + 2 * gap, x + 2 * bw + 1.12 + 4 * gap)[index]


def fill_slot(sl, x, y, index, text, bw=0.95, h=0.90, gap=0.18, size=30,
              color=BLACK, line=BLACK, bold=False):
    """Draw a filled number box over an empty one, for click-to-reveal answers."""
    return numbox(sl, slot_x(x, index, bw, gap), y, text, w=bw, h=h, size=size,
                  color=color, line=line, bold=bold)


def gap_pair(sl, x, y, low1, high1, low2, high2, shift_label, bar_w=3.20,
             box_w=1.05, box_h=0.80, shift=0.50, top_label=None, bottom_label=None):
    """Returns (top bar shapes, shift arrow shapes, bottom bar shapes)."""
    top = capture(sl, lambda: gap_bar(sl, x, y, bar_w, low1, high1, box_w=box_w,
                                      box_h=box_h, size=24, label=top_label))
    arrows = capture(sl, lambda: (
        shift_arrow(sl, x + box_w / 2 - 0.13, y + box_h + 0.10, 0.26, 0.62, shift_label),
        shift_arrow(sl, x + box_w + bar_w + box_w / 2 - 0.13, y + box_h + 0.10, 0.26,
                    0.62, shift_label),
    ))
    bottom = capture(sl, lambda: gap_bar(sl, x + shift, y + 1.62, bar_w, low2, high2,
                                         box_w=box_w, box_h=box_h, size=24,
                                         label=bottom_label))
    return top, arrows, bottom


def vocab_card(prs, word, definition, example_lines, nonexample_lines,
               example_draw=None, nonexample_draw=None, note_lines=None):
    sl = white_slide(prs, word, icon_name="choral")
    textbox(sl, 0.80, 1.55, 11.00, 0.70, definition, size=22, color=BLACK)

    for x0, heading in ((0.80, "Example"), (6.90, "Non-example")):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x0, 2.45, 5.60, 4.05)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        textbox(sl, x0 + 0.15, 2.58, 4.60, 0.45, heading, size=19, bold=True,
                color=CHALK)

    if example_draw:
        example_draw(sl, 0.95, 3.25)
    if nonexample_draw:
        nonexample_draw(sl, 7.05, 3.25)

    textbox(sl, 0.95, 5.45, 5.30, 0.95, example_lines, size=18, color=BLACK,
            space_after=6)
    textbox(sl, 7.05, 5.45, 5.30, 0.95, nonexample_lines, size=18, color=BLACK,
            space_after=6)

    icon(sl, "tick", 5.55, 2.52, 0.55)
    icon(sl, "cross", 11.72, 2.52, 0.55)
    notes(sl, "\n".join(note_lines))
    return sl


def step_chip(sl, x, y, label, w=1.35):
    chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.55)
    chip.fill.solid()
    chip.fill.fore_color.rgb = ORANGE
    chip.line.fill.background()
    tf = chip.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = label
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    return chip


def check_bounds(prs):
    """Flag any shape that falls off the 13.333 x 7.5 canvas."""
    problems = []
    for index, slide in enumerate(prs.slides, 1):
        for shape in slide.shapes:
            if shape.left is None or shape.top is None:
                continue
            left = shape.left / 914400.0
            top = shape.top / 914400.0
            right = left + (shape.width or 0) / 914400.0
            bottom = top + (shape.height or 0) / 914400.0
            if left < -0.05 or top < -0.05 or right > 13.39 or bottom > 7.55:
                problems.append(
                    "  slide %2d  %-28s  %.2f,%.2f -> %.2f,%.2f"
                    % (index, shape.name[:28], left, top, right, bottom)
                )
    return problems


def check_animation(prs):
    """Every animated shape must exist on its slide and be targeted exactly once."""
    problems = []
    for index, slide in enumerate(prs.slides, 1):
        timing = slide._element.find(qn("p:timing"))
        if timing is None:
            continue
        ids = [int(el.get("spid")) for el in timing.iter(qn("p:spTgt"))]
        present = set(shape.shape_id for shape in slide.shapes)
        for spid in ids:
            if spid not in present:
                problems.append("  slide %d animates missing shape %d" % (index, spid))
        counts = {}
        for spid in ids:
            counts[spid] = counts.get(spid, 0) + 1
        for spid, count in counts.items():
            if count > 1:
                problems.append("  slide %d animates shape %d %d times"
                                % (index, spid, count))
    return problems


# --------------------------------------------------------------------------------------
# Number line with jumps
# --------------------------------------------------------------------------------------

def number_line(sl, x, y, w, labels, jumps=None, tick_h=0.16, label_size=17,
                line_color=CHALK):
    """A horizontal number line with evenly spaced landing points.

    labels: list of strings for each landing, left to right.
    jumps:  list of (from index, to index, caption) drawn as arrows above the line.
    Returns dict with 'line' (axis + ticks + labels) and 'jumps' (list per jump), so
    each jump can be given its own click.
    """
    parts = {"line": [], "jumps": []}
    step = w / float(len(labels) - 1) if len(labels) > 1 else w

    axis = sl.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
    axis.line.color.rgb = line_color
    axis.line.width = Pt(2.5)
    parts["line"].append(axis)

    for i, label in enumerate(labels):
        tx = x + i * step
        tick = sl.shapes.add_connector(1, Inches(tx), Inches(y - tick_h / 2),
                                       Inches(tx), Inches(y + tick_h / 2))
        tick.line.color.rgb = line_color
        tick.line.width = Pt(2.5)
        parts["line"].append(tick)
        parts["line"].append(
            textbox(sl, tx - 0.55, y + 0.14, 1.10, 0.40, label, size=label_size,
                    bold=True, color=BLACK, align=PP_ALIGN.CENTER))

    for start, end, caption in (jumps or []):
        sx, ex = x + start * step, x + end * step
        left, right = min(sx, ex), max(sx, ex)
        arc = add_shape(sl, MSO_SHAPE.LEFT_RIGHT_ARROW if start == end else
                        (MSO_SHAPE.RIGHT_ARROW if end > start else MSO_SHAPE.LEFT_ARROW),
                        left, y - 0.58, right - left, 0.30)
        arc.fill.solid()
        arc.fill.fore_color.rgb = ORANGE
        arc.line.fill.background()
        cap = textbox(sl, left, y - 1.02, right - left, 0.40, caption, size=16,
                      bold=True, color=RED, align=PP_ALIGN.CENTER)
        parts["jumps"].append([arc, cap])
    return parts


# --------------------------------------------------------------------------------------
# Place value columns (H T O)
# --------------------------------------------------------------------------------------

def pv_columns(sl, x, y, headers, rows, col_w=1.05, row_h=0.72, head_h=0.52,
               size=26, head_size=20, row_colors=None):
    """A hundreds/tens/ones grid. rows is a list of digit lists (blank string = empty).

    Returns dict: 'headers', and 'rows' (list of per-row shape lists).
    """
    parts = {"headers": [], "rows": []}
    for i, head in enumerate(headers):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * col_w, y, col_w, head_h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = BLUE
        cell.line.color.rgb = WHITE
        cell.line.width = Pt(1.0)
        tf = cell.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = head
        run.font.size = Pt(head_size)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        parts["headers"].append(cell)

    row_colors = row_colors or [BLACK] * len(rows)
    for r, digits in enumerate(rows):
        shapes = []
        ry = y + head_h + r * row_h
        for i, digit in enumerate(digits):
            shapes.append(numbox(sl, x + i * col_w, ry, digit, w=col_w, h=row_h,
                                 size=size, color=row_colors[r], line_w=1.0))
        parts["rows"].append(shapes)
    return parts


def partition_row(sl, x, y, parts_list, size=26, color=BLACK, box_w=1.10, box_h=0.75,
                  gap=0.44):
    """200 + 30 + 4 style expansion. Returns the shapes."""
    shapes = []
    cx = x
    for i, value in enumerate(parts_list):
        if i:
            shapes.append(textbox(sl, cx, y, gap, box_h, "+", size=size, bold=True,
                                  color=color, align=PP_ALIGN.CENTER,
                                  anchor=MSO_ANCHOR.MIDDLE))
            cx += gap
        shapes.append(numbox(sl, cx, y, value, w=box_w, h=box_h, size=size,
                             color=color, line_w=1.0))
        cx += box_w
    return shapes


# --------------------------------------------------------------------------------------
# Tenths bar (decimal daily review)
# --------------------------------------------------------------------------------------

def tenths_bar(sl, x, y, shaded, w=4.60, h=0.62, fill=ORANGE):
    """A bar split into ten equal parts with the first `shaded` parts filled."""
    shapes = []
    part_w = w / 10.0
    for i in range(10):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * part_w, y, part_w, h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill if i < shaded else WHITE
        cell.line.color.rgb = BLACK
        cell.line.width = Pt(1.25)
        shapes.append(cell)
    return shapes


# --------------------------------------------------------------------------------------
# Shared assembly helpers
# --------------------------------------------------------------------------------------

def copy_resources(out_dir, renames):
    """renames: {absolute source pdf path: destination filename}."""
    dest = os.path.join(out_dir, "Resources")
    os.makedirs(dest, exist_ok=True)
    for src, dest_name in sorted(renames.items(), key=lambda kv: kv[1]):
        if os.path.exists(src):
            shutil.copyfile(src, os.path.join(dest, dest_name))
            print("  resource: %s" % dest_name)
        else:
            print("  ! missing resource: %s" % src)


def finish(prs, out_dir, out_name, first_lesson_slide, last_lesson_slide):
    """Delete the template's own lesson slides, apply transitions, check, save."""
    delete_slides(prs, range(first_lesson_slide, last_lesson_slide + 1))

    for slide in prs.slides:
        set_fade(slide)

    problems = check_bounds(prs) + check_animation(prs)
    if problems:
        print("LAYOUT / ANIMATION WARNINGS (%d):" % len(problems))
        for line in problems:
            print(line)

    animated = sum(
        1 for slide in prs.slides if slide._element.find(qn("p:timing")) is not None
    )
    print("  %d slides carry click animations" % animated)

    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, out_name)
    prs.save(out_path)
    print("Wrote %s (%d slides)" % (out_path, len(prs.slides._sldIdLst)))
    return out_path


FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Short division, three digits shared by one digit.",
    "- When a column has something left over we RENAME it into the next column.",
    "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
    "",
    "DO:",
    "- Grid books open. Rule up if your class records fluency there.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry, all lesson. The digit does not move - it changes unit.",
]




# --------------------------------------------------------------------------------------
# Generic lesson-shape builders
# --------------------------------------------------------------------------------------

def divider_review(prs, focus, note_lines):
    sl = clone_slide(prs, B_REVIEW_DIVIDER)
    set_runs(one(sl, "824"), focus)
    notes(sl, "\n".join(note_lines))
    return sl




def divider_fluency(prs, focus, note_lines):
    """The Number Fluency divider. `focus` fills the blue box: the session's skill
    (Years 3-6) or its operation (Years 1-2). The template's "*NEW* Fluency
    Title:" label is removed - the box says what the session is."""
    sl = clone_slide(prs, B_FLUENCY_DIVIDER)
    label = one(sl, "893")
    label._element.getparent().remove(label._element)
    box = one(sl, "894")
    # A skill is longer than an operation word: the biggest size that fits on
    # two lines of the box, and the box grows to hold the second line.
    width = box.width / 914400.0 - 0.3
    size = next(s for s in (60, 48, 40, 34, 30, 26, 22)
                if len(focus) * s * 0.56 / 72.0 <= width * (1 if s >= 40 else 2))
    set_runs(box, focus, size=size)
    body = box.text_frame._txBody.bodyPr
    for fit in list(body):
        if fit.tag in (qn("a:normAutofit"), qn("a:spAutoFit")):
            body.remove(fit)
    box.text_frame.word_wrap = True
    if size < 40:
        box.top, box.height = Inches(3.30), Inches(2.10)
    notes(sl, "\n".join(note_lines))
    return sl




def needs_launch(prs, title, note_lines):
    sl = clone_slide(prs, B_LAUNCH)
    set_runs(one(sl, "1042"), title)
    notes(sl, "\n".join(note_lines))
    return sl




def needs_explore(prs, title, practice_href, note_lines):
    sl = clone_slide(prs, B_EXPLORE)
    set_runs(one(sl, "1409"), title)
    for shape in sl.shapes:
        if shape.has_table:
            set_cell(shape.table.cell(1, 2), "Practice Sheet")
            run = shape.table.cell(1, 2).text_frame.paragraphs[0].runs[0]
            run.hyperlink.address = practice_href
    notes(sl, "\n".join(note_lines))
    return sl




def section_header(prs, lesson_label, topic, note_lines):
    sl = clone_slide(prs, B_LESSON_HEADER)
    set_runs(one(sl, "970"), lesson_label)
    body = one(sl, "969")
    set_para(body, 0, topic)
    set_para(body, 2, "Explicit Teaching")
    notes(sl, "\n".join(note_lines))
    return sl




def li_sc_slide(prs, intention, criteria, note_lines):
    sl = clone_slide(prs, B_LI_SC)
    body = one(sl, "978")
    set_para(body, 2, intention)
    set_para(body, 6, criteria[0])
    set_para(body, 7, criteria[1])
    clone_para(body, 7)
    set_para(body, 8, criteria[2])
    notes(sl, "\n".join(note_lines))
    return sl




def vocab_title_slide(prs, word_a, word_b, draw_a, draw_b, note_lines):
    sl = clone_slide(prs, B_VOCAB_TITLE)
    graphic = next(shape for shape in sl.shapes if shape.has_table)
    table = graphic.table
    set_cell(table.cell(0, 0), word_a)
    set_cell(table.cell(0, 1), word_b)
    grid = table._tbl.tblGrid
    for index in (3, 2):
        grid.remove(grid[index])
        for row in table._tbl.tr_lst:
            row.remove(row.tc_lst[index])
    graphic.width = sum(int(col.get("w")) for col in grid)

    left = graphic.left / 914400.0
    top = graphic.top / 914400.0
    col_w = [column.width / 914400.0 for column in table.columns]
    row_top = top + table.rows[0].height / 914400.0
    draw_a(sl, left + col_w[0] / 2, row_top)
    draw_b(sl, left + col_w[0] + col_w[1] / 2, row_top)
    notes(sl, "\n".join(note_lines))
    return sl




def overview_cell(cell, text):
    """Set a weekly-overview cell, one paragraph per line, dropping the template's
    hyperlinks - they still point at the deck the template was copied from."""
    tf = cell.text_frame
    first = tf.paragraphs[0]
    rpr = copy.deepcopy(first.runs[0]._r.get_or_add_rPr()) if first.runs else None
    if rpr is not None:
        for link in rpr.findall(qn("a:hlinkClick")):
            rpr.remove(link)
    template_ppr = copy.deepcopy(first._p.get_or_add_pPr())

    for extra in list(tf.paragraphs)[1:]:
        extra._p.getparent().remove(extra._p)
    for run in list(first.runs):
        run._r.getparent().remove(run._r)

    for i, line in enumerate(text.split("\n")):
        para = first if i == 0 else tf.add_paragraph()
        if i > 0:
            para._p.insert(0, copy.deepcopy(template_ppr))
        run = para.add_run()
        run.text = line
        if rpr is not None:
            run._r.insert(0, copy.deepcopy(rpr))
    return cell




SLIDE_RELTYPE = ("http://schemas.openxmlformats.org/officeDocument/2006/"
                 "relationships/slide")


def link_cell_to_slide(cell, source_slide, target_slide):
    """Point every run in a table cell at another slide in the same deck.

    The template's overview cells carry external Google Drive links to the deck it
    was copied from; this replaces them with a jump to this deck's own lesson.
    """
    rid = source_slide.part.relate_to(target_slide.part, SLIDE_RELTYPE)
    for para in cell.text_frame.paragraphs:
        for run in para.runs:
            rpr = run._r.get_or_add_rPr()
            link = rpr.get_or_add_hlinkClick()
            link.set(qn("r:id"), rid)
            link.set("action", "ppaction://hlinksldjump")
    return cell


def worked_panel(sl, x, y, w, h, heading, draw):
    """Bordered 'set it out like this' panel for the left of a You Do slide."""
    panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    panel.fill.background()
    panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
    panel.line.width = Pt(1.0)
    tab = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.18, y + 0.14, w - 0.36, 0.52)
    tab.fill.solid()
    tab.fill.fore_color.rgb = CHALK
    tab.line.fill.background()
    tf = tab.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = heading
    run.font.size = Pt(17)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    draw(sl, x, y + 0.80)
    return panel




def you_do_slide(prs, title, steps, columns, callout_line, note_lines,
                 worked_heading="Worked example - set it out like this",
                 worked_draw=None):
    """Worked example on the left, differentiated question sets on the right."""
    sl = white_slide(prs, title, icon_name="gridbook")
    textbox(sl, 0.85, 1.52, 11.00, 0.42,
            "   ".join("%d. %s" % (i + 1, s.split(": ", 1)[-1])
                       for i, s in enumerate(steps)),
            size=17, bold=True, color=CHALK)

    if worked_draw:
        worked_panel(sl, 0.85, 2.00, 4.95, 4.55, worked_heading, worked_draw)

    y = 2.00
    for key, label, questions, blurb in columns:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, 6.10, y, 6.40, 1.42)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        icon(sl, key, 6.28, y + 0.12, 0.42)
        textbox(sl, 7.35, y + 0.14, 2.00, 0.44, label, size=21, bold=True, color=CHALK)
        textbox(sl, 9.20, y + 0.18, 3.15, 0.40, blurb, size=12, color=CHALK)
        textbox(sl, 6.28, y + 0.72, 6.05, 0.50, "     ".join(questions), size=19,
                color=BLACK)
        y += 1.57

    callout(sl, 0.85, 6.70, 4.95, 0.62, "Now move to your grid book", callout_line)
    notes(sl, "\n".join(note_lines))
    return sl




# --------------------------------------------------------------------------------------
# Number Fluency: independent practice in the fluency book
# --------------------------------------------------------------------------------------

def fluency_practice_slide(prs, title, worked, questions, note_lines,
                           dense=False, hint_size=13):
    """Worked example plus a graded question set, answers revealed one click each.

    worked:    dict(divisor, digits, quotient, renames, answer, hints, remainder)
    questions: list of (prompt, answer), easiest first.
    dense:     tighter cells so a set of six still finishes above the footer.
               Four is what the two-row default fits.
    """
    sl = white_slide(prs, title, icon_name="gridbook")

    def draw_worked(sl_, px, py):
        x, y = px + 0.55, py + 1.08
        div_frame(sl_, x, y, worked["divisor"], worked["digits"],
                  headers=worked.get("headers") or ["H", "T", "O"])
        for index, digit in enumerate(worked["quotient"]):
            div_quotient(sl_, x, y, index, digit)
        for index, digit in worked.get("renames", {}).items():
            div_rename(sl_, x, y, index, digit)
        if worked.get("remainder"):
            div_remainder(sl_, x, y, len(worked["quotient"]), worked["remainder"])
        textbox(sl_, px + 0.25, py + 2.52, 4.45, 0.50, worked["answer"], size=24,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        # Four hint lines is the most this panel holds. At 13 pt they just
        # clear the border; anything longer needs hint_size dropped to 12.
        textbox(sl_, px + 0.25, py + 3.12, 4.45, 1.10, worked["hints"],
                size=hint_size, color=CHALK, space_after=4)

    worked_panel(sl, 0.85, 1.60, 4.95, 4.95,
                 "Worked example - copy this method", draw_worked)

    textbox(sl, 6.10, 1.62, 6.40, 0.85,
            "Solve these in your fluency book. Each one is a little harder than the "
            "last.", size=18, bold=True, color=CHALK)

    pitch, cell_h = (1.28, 1.16) if dense else (1.80, 1.62)
    q_size, a_size = (19, 23) if dense else (22, 26)
    q_dy, a_dy = (0.12, 0.60) if dense else (0.20, 0.88)
    reveal = []
    for index, (prompt, answer) in enumerate(questions):
        cx = 6.10 + (index % 2) * 3.30
        cy = 2.60 + (index // 2) * pitch
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, cy, 3.10, cell_h)
        cell.fill.background()
        cell.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        cell.line.width = Pt(1.0)
        textbox(sl, cx + 0.18, cy + q_dy, 2.75, 0.50,
                "%d.   %s" % (index + 1, prompt), size=q_size, bold=True,
                color=BLACK)
        reveal.append(capture(sl, lambda cx=cx, cy=cy, answer=answer, a=a_size,
                              dy=a_dy: textbox(sl, cx + 0.18, cy + dy, 2.75, 0.55,
                                               answer, size=a, bold=True,
                                               color=GREEN)))

    textbox(sl, 6.10, 6.35, 6.40, 0.50,
            "Show your renaming, not just the answer.", size=17, color=CHALK)

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl




def exit_slide(prs, prompt, questions, blanks, note_lines,
               title="Show what you know", icon_name="gridbook", question_size=32):
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.85, 1.55, 11.60, 0.55, prompt, size=22, bold=True, color=CHALK)
    for i, (x, question) in enumerate(((1.30, questions[0]), (7.40, questions[1]))):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x - 0.35, 2.35, 4.90, 3.45)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        textbox(sl, x - 0.20, 2.50, 4.60, 0.45, "Question %d" % (i + 1), size=19,
                bold=True, color=CHALK)
        textbox(sl, x - 0.20, 3.00, 4.60, 1.15, question, size=question_size,
                bold=True, color=BLACK)
        textbox(sl, x - 0.20, 4.25, 4.60, 1.45, blanks, size=18, color=BLACK,
                space_after=8)
    notes(sl, "\n".join(note_lines))
    return sl




def summarise_slide(prs, title, materials, instructions, note_lines):
    sl = clone_slide(prs, B_SUMMARISE)
    set_runs(one(sl, "2332"), title)
    set_para(one(sl, "2333"), 0, materials)
    body = one(sl, "2334")
    set_para(body, 1, instructions[0])
    set_para(body, 2, instructions[1])
    notes(sl, "\n".join(note_lines))
    return sl




def reflect_slide(prs, criteria, question, note_lines):
    sl = clone_slide(prs, B_SUMMARISE)
    set_runs(one(sl, "2332"), "Review & Reflect")
    set_para(one(sl, "2333"), 0, "Show me a thumb for each goal:")
    body = one(sl, "2334")
    set_para(body, 0, criteria[0])
    set_para(body, 1, criteria[1])
    set_para(body, 2, criteria[2])
    set_para(body, 3, question)
    icon(sl, "thumb", 11.35, 2.05, 0.90)
    icon(sl, "turntalk", 12.30, 2.05, 0.90)
    notes(sl, "\n".join(note_lines))
    return sl




def matrix_slide(prs):
    sl = clone_slide(prs, B_REVIEW_MATRIX)
    notes(sl, "\n".join([
        "SAY:",
        "- Choose the review activity that suits your class today.",
        "",
        "TEACHER NOTES:",
        "Pick one cell based on what you saw during the Explore.",
    ]))
    return sl




# --------------------------------------------------------------------------------------
# Number Fluency: short division with renaming (shared by all six fluency slides)
# --------------------------------------------------------------------------------------

def division_slide(prs, title, icon_name, divisor, digits, quotient, steps, answer,
                   check, note_lines, x=1.20, y=2.90, headers=None):
    """steps: list of dicts with optional keys
         q     = (index, digit)  digit written in the quotient
         rn    = (index, digit)  digit renamed into that column
         rem   = (quotient_len, digit)  remainder written after the quotient
         flag  = red banner text under the bracket
         text  = right-hand explanation line

    headers: place-value labels over the dividend. Defaults to H/T/O; decimal
    fluency passes its own, e.g. ["O", "", "t"] with a "." digit column.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    div_frame(sl, x, y, divisor, digits, headers=headers or ["H", "T", "O"])

    line_y = 1.72
    flag_used = [False]
    reveal = []
    for step in steps:
        def draw(step=step, ly=line_y):
            made = []
            if step.get("q"):
                made.append(div_quotient(sl, x, y, step["q"][0], step["q"][1]))
            if step.get("rn"):
                made.append(div_rename(sl, x, y, step["rn"][0], step["rn"][1]))
            if step.get("rem"):
                made.append(div_remainder(sl, x, y, step["rem"][0], step["rem"][1]))
            if step.get("flag"):
                made.append(rename_flag(sl, x, 4.62 + (0.62 if flag_used[0] else 0),
                                        step["flag"]))
                flag_used[0] = True
            made.append(textbox(sl, 6.30, ly, 6.30, 0.80, step["text"], size=19,
                                color=BLACK))
            return made
        reveal.append(capture(sl, draw))
        line_y += 0.78

    reveal.append(capture(sl, lambda: (
        textbox(sl, 6.30, line_y + 0.18, 6.30, 0.60, answer, size=30, bold=True,
                color=GREEN),
        textbox(sl, 6.30, line_y + 0.90, 6.30, 0.50, check, size=18, color=CHALK),
    )))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl




def session(prs, cfg):
    divider_review(prs, cfg["review_focus"], cfg["review_divider_notes"])
    cfg["review_model"](prs)
    cfg["review_turn"](prs)

    divider_fluency(prs, "Renaming Across Columns", FLUENCY_NOTE)
    division_slide(prs, **cfg["fluency_model"])
    division_slide(prs, **cfg["fluency_turn"])
    fluency_practice_slide(prs, **cfg["fluency_practice"])

    needs_launch(prs, cfg["launch_title"], cfg["launch_notes"])
    cfg["launch"](prs)

    section_header(prs, cfg["lesson_label"], cfg["topic"], cfg["header_notes"])
    li_sc_slide(prs, cfg["intention"], cfg["criteria"], cfg["li_notes"])
    vocab_title_slide(prs, cfg["word_a"], cfg["word_b"], cfg["mini_a"], cfg["mini_b"],
                      cfg["vocab_title_notes"])
    cfg["vocab_a"](prs)
    cfg["vocab_b"](prs)

    needs_explore(prs, cfg["explore_title"], cfg["practice_href"],
                  cfg["explore_notes"])
    cfg["i_do_1"](prs)
    cfg["i_do_2"](prs)

    cfg["hinge_1"](prs)
    cfg["reteach_1"](prs)
    cfg["we_do"](prs)
    cfg["hinge_2"](prs)
    cfg["reteach_2"](prs)

    you_do_slide(prs, cfg["you_do_title"], cfg["you_do_steps"], cfg["you_do_columns"],
                 cfg["you_do_callout"], cfg["you_do_notes"],
                 worked_draw=cfg["you_do_worked"])
    exit_slide(prs, cfg["exit_prompt"], cfg["exit_questions"], cfg["exit_blanks"],
               cfg["exit_notes"])

    summarise_slide(prs, cfg["topic_short"], cfg["materials"], cfg["instructions"],
                    cfg["summarise_notes"])
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    matrix_slide(prs)


# --------------------------------------------------------------------------------------
# Time visuals: analogue clocks, digital readouts, day timelines, unit ladders
# --------------------------------------------------------------------------------------

def _clock_point(cx, cy, radius, degrees):
    """Point on a clock face. degrees measured clockwise from 12 o'clock."""
    angle = math.radians(degrees - 90)
    return cx + radius * math.cos(angle), cy + radius * math.sin(angle)


def clock_face(sl, cx, cy, r, hour=None, minute=None, marks="minutes",
               numbers=True, minute_numbers=False, digital=None,
               hour_color=None, minute_color=None):
    """Analogue clock centred on (cx, cy) with radius r inches.

    marks: "minutes" (60 ticks), "fives" (12 ticks) or None.
    minute_numbers: draw 5, 10, 15 ... outside the face in red - the scale
        students count in when reading the minute hand.
    Returns the parts grouped so each can be given its own click.
    """
    parts = {"face": [], "numbers": [], "minute_numbers": [], "hands": []}
    hour_color = hour_color or CHALK
    minute_color = minute_color or RED

    rim = add_shape(sl, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r)
    rim.fill.solid()
    rim.fill.fore_color.rgb = WHITE
    rim.line.color.rgb = CHALK
    rim.line.width = Pt(2.5)
    parts["face"].append(rim)

    if marks:
        step = 1 if marks == "minutes" else 5
        for tick in range(0, 60, step):
            major = tick % 5 == 0
            inner = r * (0.86 if major else 0.91)
            x1, y1 = _clock_point(cx, cy, inner, tick * 6)
            x2, y2 = _clock_point(cx, cy, r * 0.96, tick * 6)
            line = sl.shapes.add_connector(1, Inches(x1), Inches(y1),
                                           Inches(x2), Inches(y2))
            line.line.color.rgb = CHALK if major else RGBColor(0x9A, 0x9A, 0x9A)
            line.line.width = Pt(2.0 if major else 0.9)
            parts["face"].append(line)

    size = max(11, int(round(r * 19)))
    if numbers:
        for n in range(1, 13):
            px, py = _clock_point(cx, cy, r * 0.72, n * 30)
            parts["numbers"].append(
                textbox(sl, px - 0.48, py - 0.21, 0.96, 0.42, str(n), size=size,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE, wrap=False))

    if minute_numbers:
        for n in range(1, 13):
            px, py = _clock_point(cx, cy, r * 1.17, n * 30)
            parts["minute_numbers"].append(
                textbox(sl, px - 0.44, py - 0.18, 0.88, 0.36, str((n * 5) % 60),
                        size=max(9, size - 8), bold=True, color=minute_color,
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                        wrap=False))

    if hour is not None and minute is not None:
        hx, hy = _clock_point(cx, cy, r * 0.46, (hour % 12) * 30 + minute * 0.5)
        hand = sl.shapes.add_connector(1, Inches(cx), Inches(cy), Inches(hx), Inches(hy))
        hand.line.color.rgb = hour_color
        hand.line.width = Pt(6.0)
        parts["hands"].append(hand)

        mx, my = _clock_point(cx, cy, r * 0.80, minute * 6)
        hand = sl.shapes.add_connector(1, Inches(cx), Inches(cy), Inches(mx), Inches(my))
        hand.line.color.rgb = minute_color
        hand.line.width = Pt(3.2)
        parts["hands"].append(hand)

        pin = add_shape(sl, MSO_SHAPE.OVAL, cx - 0.07, cy - 0.07, 0.14, 0.14)
        pin.fill.solid()
        pin.fill.fore_color.rgb = CHALK
        pin.line.fill.background()
        parts["hands"].append(pin)

    if digital:
        parts["digital"] = [digital_box(sl, cx - 0.95, cy + r + 0.16, 1.90, 0.60,
                                        digital)]
    return parts


def digital_box(sl, x, y, w, h, text, size=None):
    """Dark digital-clock readout."""
    box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = CHALK
    box.line.fill.background()
    tf = box.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size or max(16, int(h * 44)))
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = RGBColor(0x7C, 0xE8, 0x7C)
    return box


def clock_label(sl, cx, cy, r, hand_labels=True):
    """Short-hand / long-hand callouts beside a clock."""
    made = []
    if hand_labels:
        made.append(textbox(sl, cx - r - 1.85, cy - 0.55, 1.70, 0.42,
                            "short hand = HOUR", size=15, bold=True, color=CHALK,
                            align=PP_ALIGN.RIGHT))
        made.append(textbox(sl, cx - r - 1.85, cy - 0.05, 1.70, 0.42,
                            "long hand = MINUTES", size=15, bold=True, color=RED,
                            align=PP_ALIGN.RIGHT))
    return made


def day_bar(sl, x, y, w, h=0.62, events=None):
    """Midnight -> midday -> midnight bar showing the am and pm halves."""
    parts = {"bar": [], "events": []}
    half = w / 2.0
    for i, (fill, label) in enumerate(((LIGHTBLUE, "am"), (RGBColor(0x44, 0x5A, 0x7A), "pm"))):
        seg = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * half, y, half, h)
        seg.fill.solid()
        seg.fill.fore_color.rgb = fill
        seg.line.color.rgb = CHALK
        seg.line.width = Pt(1.0)
        tf = seg.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = label
        run.font.size = Pt(20)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK if i == 0 else WHITE
        parts["bar"].append(seg)

    for offset, caption in ((0.0, "midnight\n12 am"), (half, "midday\n12 pm"),
                            (w, "midnight\n12 am")):
        parts["bar"].append(
            textbox(sl, x + offset - 0.75, y + h + 0.08, 1.50, 0.62,
                    caption.split("\n"), size=13, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER, space_after=0))

    for fraction, caption, colour in (events or []):
        ex = x + w * fraction
        marker = add_shape(sl, MSO_SHAPE.DOWN_ARROW, ex - 0.09, y - 0.46, 0.18, 0.40)
        marker.fill.solid()
        marker.fill.fore_color.rgb = colour
        marker.line.fill.background()
        parts["events"].append(marker)
        parts["events"].append(
            textbox(sl, ex - 1.10, y - 0.92, 2.20, 0.42, caption, size=14, bold=True,
                    color=colour, align=PP_ALIGN.CENTER))
    return parts


def unit_ladder(sl, x, y, rows, w=5.20, row_h=0.72, gap=0.14):
    """Stacked 'A = B' conversion rows, e.g. 1 minute = 60 seconds."""
    made = []
    for i, (left, right) in enumerate(rows):
        ry = y + i * (row_h + gap)
        box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, ry, w, row_h)
        box.fill.solid()
        box.fill.fore_color.rgb = LIGHTBLUE
        box.line.color.rgb = BLUE
        box.line.width = Pt(1.0)
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = "%s  =  %s" % (left, right)
        run.font.size = Pt(21)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK
        made.append(box)
    return made
