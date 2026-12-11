"""Planning-day walkthrough decks: one per area (Grade 2, 3/4, 5/6).
python build_pd.py  -> out/<grade>.pptx  (images from g1/g2/g3 renders)"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

HERE = os.path.dirname(os.path.abspath(__file__))
INK = RGBColor(0x1F, 0x23, 0x28)
MUTED = RGBColor(0x5F, 0x66, 0x6D)
BG = RGBColor(0xFA, 0xFA, 0xFA)
LINE = RGBColor(0xD9, 0xDC, 0xE0)
TEAL = RGBColor(0x0E, 0x6E, 0x8C)
TEAL_SOFT = RGBColor(0xE3, 0xF1, 0xF5)
STAGE = {  # colours taken from the DCE model bar on template slide 4
    "Review": RGBColor(0x8E, 0x7C, 0xC3), "Review and Fluency": RGBColor(0x7A, 0x6B, 0xB8), "Fluency": RGBColor(0x5B, 0x8D, 0xD9),
    "Launch 'I Do'": RGBColor(0xE8, 0x71, 0x1C), "Hinge": RGBColor(0x4E, 0x9A, 0x3A),
    "Explore 'We Do'": RGBColor(0xE8, 0x71, 0x1C), "Summarise 'You Do'": RGBColor(0x00, 0x8C, 0xC8),
    "Friday": RGBColor(0x1F, 0x23, 0x28), "Google Slides": RGBColor(0x1F, 0x23, 0x28),
}
FONT = "Arial"


def text(sl, x, y, w, h, runs, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, space=4):
    """runs: list of paragraphs; a paragraph is a str or a list of (str, bold)."""
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    for i, para in enumerate(runs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space)
        for t, b in ([(para, bold)] if isinstance(para, str) else para):
            r = p.add_run()
            r.text = t
            r.font.size = Pt(size)
            r.font.bold = b
            r.font.color.rgb = color
            r.font.name = FONT
    return tb


def box(sl, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE):
    s = sl.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    s.shadow.inherit = False
    return s


def pill(sl, x, y, label, color):
    w = 0.16 + 0.095 * len(label)
    s = box(sl, x, y, w, 0.3, color, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
    tf = s.text_frame
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, 0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = label
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    r.font.name = FONT
    return w


def picture(sl, path, x, y, w):
    h = w * 9 / 16
    box(sl, x - 0.02, y - 0.02, w + 0.04, h + 0.04, LINE)
    sl.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h))
    return h


def new_slide(prs, notes):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.background.fill.solid()
    sl.background.fill.fore_color.rgb = BG
    sl.notes_slide.notes_text_frame.text = "\n".join(notes)
    return sl


def title(sl, t, stage=None, y=0.42):
    if stage:
        pill(sl, 0.5, 0.3, stage, STAGE[stage])
        y = 0.72
    text(sl, 0.5, y, 9.0, 0.5, [t], size=24, bold=True)


def vtlm(sl, line):
    b = box(sl, 0.5, 4.93, 9.0, 0.42, TEAL_SOFT)
    text(sl, 0.65, 4.93, 8.7, 0.42, [[("VTLM 2.0  ", True), (line, False)]],
         size=13, color=TEAL, anchor=MSO_ANCHOR.MIDDLE, space=0)


def stage_slide(prs, g, d):
    sl = new_slide(prs, d["notes"])
    title(sl, d["title"], d["stage"])
    (a, ca), (b, cb) = d["images"]
    for x, img, cap in ((0.5, a, ca), (5.1, b, cb)):
        picture(sl, os.path.join(g["dir"], img), x, 1.38, 4.4)
        text(sl, x, 3.92, 4.4, 0.95, cap, size=14)
    vtlm(sl, d["vtlm"])


TABLE_HEAD = ["Stage", "Model", "Session 1", "What the slides do", "VTLM 2.0 strategy"]
TABLE_ROWS = [
    ["Review", "5", "5", "Earlier unit, 4 whiteboard questions", "Revisit and review"],
    ["Fluency", "5", "7", "Daily operation: model, try, practise", "Vary practice"],
    ["Launch 'I Do'", "5-10", "10", "LI/SC, hook, vocab, I Do model", "Focus the learning; model"],
    ["Hinge 1", "-", "in Launch", "A-D on boards: go on or reteach", "Monitor progress"],
    ["Explore 'We Do'", "20-25", "20", "Teacher starts, class finishes", "Scaffold practice"],
    ["Hinge 2", "-", "in Explore", "A-D on boards: go on or reteach", "Monitor progress"],
    ["Summarise 'You Do'", "15-20", "18", "3 levels, then exit ticket", "Apply learning; inclusive"],
]


def model_slide(prs, g):
    sl = new_slide(prs, [
        "SAY: Every session in the new decks follows our Numeracy Learning Model in the same order.",
        "The minutes in the Session 1 column come from the header slide's teacher notes (DCE TIMING line).",
        "Fluency runs 7 minutes, 2 more than the model, to fit a short practice set; the header notes say "
        "where to save time if a lesson runs long.",
        "The orange and blue arrow labels on the slides (Launch / I Do, Explore / We Do, Summarise / You Do) "
        "are the model's own stage names, so a glance tells you where you are.",
        "VTLM 2.0 strategy names are quoted from the VTLM 2.0 Guide Pack (Explicit teaching: focus the "
        "learning, explicit explanation and modelling, scaffold practice, monitor progress; Supported "
        "application: revisit and review, vary practice, apply learning and build mastery; Enabling "
        "learning: inclusive learning).",
        "The model itself is hidden slide 4 in every deck.",
    ])
    title(sl, "Every session follows our model in about 60 minutes")
    rows, cols = len(TABLE_ROWS) + 1, len(TABLE_HEAD)
    widths = [1.95, 0.7, 1.0, 3.0, 2.35]
    shp = sl.shapes.add_table(rows, cols, Inches(0.5), Inches(1.2), Inches(9.0), Inches(0.42 * rows))
    tbl = shp.table
    tbl.first_row = False
    tbl.horz_banding = False
    for i, w in enumerate(widths):
        tbl.columns[i].width = Inches(w)
    for r in range(rows):
        tbl.rows[r].height = Inches(0.42)
        vals = TABLE_HEAD if r == 0 else TABLE_ROWS[r - 1]
        for c in range(cols):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = BG if r == 0 else RGBColor(0xFF, 0xFF, 0xFF)
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c in (1, 2) else PP_ALIGN.LEFT
            run = p.add_run()
            run.text = vals[c]
            run.font.size = Pt(13 if r else 13)
            run.font.bold = (r == 0 or c == 0)
            run.font.name = FONT
            run.font.color.rgb = INK
            if r and c == 0:
                stage = vals[0].split(" ")[0] if vals[0].startswith("Hinge") else vals[0]
                run.font.color.rgb = STAGE.get(stage, INK)
    text(sl, 0.5, 4.75, 9.0, 0.5, [
        "Minutes from the Session 1 header notes. Fluency is 2 minutes over the model to fit a short "
        "practice set. Hinges sit inside Launch and Explore."], size=11, color=MUTED)


def title_slide(prs, g):
    sl = new_slide(prs, [
        "SAY: Today we walk through one real session from your new maths deck, slide by slide, so you "
        "know what each part is for and how to teach it.",
        "The example is %s. Every other session in the week uses the same structure." % g["session"],
        "The slide pictures in this deck show every click already revealed. In Present mode the "
        "answers stay hidden until you click.",
    ])
    text(sl, 0.5, 0.9, 4.6, 1.75, [g["title"]], size=30, bold=True, anchor=MSO_ANCHOR.BOTTOM)
    text(sl, 0.5, 2.95, 4.5, 1.0, ["Planning day walkthrough of " + g["session"]], size=16, color=MUTED)
    text(sl, 0.5, 4.55, 4.5, 0.4, [g["week"]], size=13, color=MUTED)
    picture(sl, os.path.join(g["dir"], "s008.jpg"), 5.3, 1.55, 4.2)


def friday_slide(prs, g):
    sl = new_slide(prs, g["friday_notes"])
    title(sl, "Friday has two versions of Session 5: teach one", "Friday")
    picture(sl, os.path.join(g["dir"], g["rotation"]), 0.5, 1.38, 4.4)
    text(sl, 5.15, 1.38, 4.35, 3.4, [
        [("Option 1: Review and apply. ", True), (g["opt1"], False)],
        [("Option 2: Games day. ", True), (g["opt2"], False)],
        [("Both end in a rotation: ", True),
         ("Your Turn, a game, and a teacher table for check-in groups named from Thursday's exit ticket.", False)],
    ], size=14, space=10)
    vtlm(sl, "Planning: Enact a Multi-Tiered System of Supports  |  Supported application: Apply learning")


def slides_slide(prs, g):
    sl = new_slide(prs, [
        "SAY: The decks do most of the work for you in Google Slides if you present them.",
        "Presenter view: Slideshow, then Presenter view. The notes are a script: SAY lines to read, DO "
        "lines for actions, CLICK lines that tell you what each click reveals, and TEACHER NOTES.",
        "Click reveals: every answer, model step and misconception is a click. Present the deck rather "
        "than scrolling in edit view, or students will see the answers.",
        "Weekly Overview: click a Session heading to jump to that lesson. In the Session 5 column, click "
        "Option 1 or Option 2.",
        "Sheets: each session's Enabling Scaffold, Extension and Answer Key (plus Core sheets where used) "
        "are PDFs in the Resources folder, named by session. Print them before the lesson.",
        "Hidden slides 4 to 7 hold the learning model and the icon keys for reference.",
        "TRY IT: with a partner, open the deck in Present mode and run Session 1's first hinge, "
        "one of you teaching, one of you the class.",
    ])
    title(sl, "In Google Slides, present the deck and read the notes", "Google Slides")
    picture(sl, os.path.join(g["dir"], "s003.jpg"), 0.5, 1.38, 4.4)
    text(sl, 0.5, 3.95, 4.4, 0.6, ["Weekly Overview: click a session to jump to it."], size=14, color=MUTED)
    text(sl, 5.15, 1.38, 4.35, 3.5, [
        [("Presenter view ", True), ("shows the teacher notes: SAY, DO, CLICK.", False)],
        [("Each click ", True), ("reveals the next step or answer.", False)],
        [("Explore slides ", True), ("name the sheets; they are in the Resources folder.", False)],
        [("Try it: ", True), ("run Session 1's first hinge with a partner.", False)],
    ], size=15, space=12)


def build(g):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(10), Inches(5.625)
    title_slide(prs, g)
    model_slide(prs, g)
    for d in g["stages"]:
        stage_slide(prs, g, d)
    friday_slide(prs, g)
    slides_slide(prs, g)
    os.makedirs(os.path.join(HERE, "out"), exist_ok=True)
    out = os.path.join(HERE, "out", g["file"])
    prs.save(out)
    return out


if __name__ == "__main__":
    from pd_content import GRADES
    for g in GRADES:
        print(build(g))
