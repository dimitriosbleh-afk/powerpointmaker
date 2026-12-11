"""Blank CATCH week templates from the four DCE Model Example decks.

Copies each model deck and strips the lesson content while keeping every slide,
the template chrome, the stage chevrons, the response icons and the structural
headings (Lesson N, I Do:, Step 1, Example / Non-example, Enabler / Core /
Extension, Question 1 ...). Teachers hand the result to the CATCH prompt to fill.

    python builds/make_catch_blank_templates.py
"""
import copy
import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_AUTO_SHAPE_TYPE
from pptx.util import Emu

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "output" / "CATCH_DCE_Model_Examples"

DECKS = [
    ("Discovery 1", "Discovery 1 - CATCH Week Blank Template.pptx"),
    ("Discovery 2", "Discovery 2 - CATCH Week Blank Template.pptx"),
    ("Challenge 3-6", "Challenge 3-6 - CATCH Week Blank Template.pptx"),
    ("Enrichment 5-6", "Enrichment 5-6 - CATCH Week Blank Template.pptx"),
]

FIRST_LESSON_SLIDE = 8  # slides 1-3 front matter, 4-7 hidden template reference (kept as-is)

# Text that names a part of the lesson, not its content: kept verbatim.
STRUCTURAL = [r"step \d+", r"example", r"non-example", r"enabler", r"core", r"extension",
              r"question \d+", r"common misconception", r"[a-d]", r"worked example.*",
              r"learning objectives?", r"success criteria", r"i can", r"materials:?",
              r"instructions:?", r"show what you can do", r"in this (i|we) do you will need:",
              r"whiteboards?", r"scrapbooks?", r"grid ?books?", r"questions", r"cfu",
              r"i do", r"we do", r"you do", r"you do \(apply\)", r"\(apply\)", r"daily review",
              r"number fluency", r"we are reviewing:", r"\*new\* fluency title:", r"lesson \d+",
              r"explicit teaching", r"score:.*", r"time:\s*_+", r"this session( we learn)?",
              r"last session( we learned)?", r"session \d+", r"today", r"done",
              r"answer both on your whiteboard\.?", r"answer:\s*_+", r"i know because\s*_+",
              r"\d+\.", r"\(\w\)", r"five sessions this week\. today is the blue one\.",
              r"draw it, then write it in your (scrapbook|grid ?book).*",
              r"answers only\. be quick!", r"teacher table", r"optional",
              r"enabling scaffold", r"core template", r"answer key"]
STRUCT_RE = re.compile(r"^(" + "|".join(STRUCTURAL) + r")$", re.I)

# Sentence stems: keep the stem, blank the rest.
STEMS = [r"We are learning to", r"I can", r"First:", r"Next:", r"Then:", r"First,", r"Next,",
         r"Then,", r"Answer:", r"I know because"]
STEM_RE = re.compile(r"^(" + "|".join(re.escape(s) for s in STEMS) + r")\s+\S", re.I)

# Title prefixes that name the slide's job: keep the prefix, blank what follows.
TITLE_PREFIXES = ["Daily Review", "Do Now", "I Do", "We Do", "Your Turn", "Fluency Practice",
                  "Optional Reteach", "Prior Knowledge", "Our Week", "Speedy Number Facts",
                  "Exit Ticket", "Review", "Challenging Task", "Game", "Games Day"]
KEEP_TITLES = re.compile(r"^(Exit Ticket: Show what you know|Review & Reflect|this vocabulary|"
                         r"What we want to.*|Weekly Overview|Victorian Curriculum.*|"
                         r"Diamond Creek East.*|Student Icons|Written Icons|Teacher Icons)$",
                         re.I | re.S)

PH = "[ ... ]"


def inches(v):
    return Emu(v or 0).inches


def area(sh):
    return inches(sh.width) * inches(sh.height)


def text_of(sh):
    return sh.text_frame.text.strip() if sh.has_text_frame else ""


def norm(t):
    return re.sub(r"\s+", " ", t.replace("\x0b", " ")).strip()


def set_para(p, text):
    """Replace a paragraph's text, keeping its first run's formatting."""
    runs = p.runs
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    for br in p._p.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}br"):
        p._p.remove(br)
    if runs:
        runs[0].text = text
        runs[0].hyperlink.address = None
        hl = runs[0]._r.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick")
        if hl is not None:
            hl.getparent().remove(hl)
    elif text:
        p.add_run().text = text


def set_frame(tf, text):
    paras = tf.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    set_para(paras[0], text)


def is_struct(t):
    t = norm(t)
    return t == "" or bool(STRUCT_RE.match(t))


def blank_paragraphs(tf):
    """Paragraph-level blanking. Returns True if anything structural survived."""
    kept = False
    for p in tf.paragraphs:
        t = norm("".join(r.text for r in p.runs))
        if t == "" or is_struct(t):
            kept = kept or t != ""
            continue
        m = STEM_RE.match(t)
        if m:
            set_para(p, m.group(1) + " " + PH)
            kept = True
            continue
        if ":" in t and not t.endswith(":"):
            head = t.split(":", 1)[0]
            if is_struct(head):
                set_para(p, head + ": " + PH)
                kept = True
                continue
        set_para(p, PH)
    return kept


def all_content(tf):
    return all(not is_struct(norm("".join(r.text for r in p.runs))) and
               not STEM_RE.match(norm("".join(r.text for r in p.runs)))
               for p in tf.paragraphs if norm("".join(r.text for r in p.runs)))


def visible_fill(sh):
    try:
        f = sh.fill.type
    except Exception:
        f = None
    try:
        ln = sh.line.fill.type
    except Exception:
        ln = None
    return f == 1 or ln == 1


def is_oval(sh):
    try:
        return sh.auto_shape_type in (MSO_AUTO_SHAPE_TYPE.OVAL, MSO_AUTO_SHAPE_TYPE.ARC,
                                      MSO_AUTO_SHAPE_TYPE.RIGHT_ARROW, MSO_AUTO_SHAPE_TYPE.PIE,
                                      MSO_AUTO_SHAPE_TYPE.CHORD, MSO_AUTO_SHAPE_TYPE.BLOCK_ARC)
    except Exception:
        return False


def group_text(sh):
    out = []
    for g in sh.shapes:
        if g.shape_type == MSO_SHAPE_TYPE.GROUP:
            out.append(group_text(g))
        elif g.has_text_frame:
            out.append(g.text_frame.text)
    return norm(" ".join(out))


def find_title(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and sh.placeholder_format.type in (1, 3) and text_of(sh):
            return sh
    # BLANK-layout CFU slides: the biggest-font text box in the top band
    best = None
    for sh in slide.shapes:
        if sh.has_text_frame and text_of(sh) and inches(sh.top) < 0.6:
            if best is None or inches(sh.width) > inches(best.width):
                best = sh
    return best


def slide_role(slide):
    groups = [group_text(sh) for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.GROUP]
    texts = [norm(text_of(sh)) for sh in slide.shapes if sh.has_text_frame]
    if any(g.endswith("CFU") for g in groups):
        return "cfu"
    if any(g.endswith("We Do") for g in groups):
        return "wedo_divider"
    if any(g.endswith("I Do") for g in groups):
        return "ido_divider"
    if "Example" in texts and "Non-example" in texts:
        return "vocab"
    return "other"


def blank_title(sh, role):
    tf = sh.text_frame
    t = norm(tf.text)
    if KEEP_TITLES.match(t) or is_struct(t):
        return
    if sh.is_placeholder and sh.placeholder_format.type == 3:  # section header: Lesson focus // Explicit Teaching
        blank_paragraphs(tf)
        return
    for pre in TITLE_PREFIXES:
        if t.lower().startswith(pre.lower() + ":"):
            set_frame(tf, f"{pre}: {PH}")
            return
    label = {"cfu": "[CFU question]", "vocab": "[Vocabulary word]",
             "wedo_divider": "[We Do focus]", "hook": "[Hook title]"}.get(role, "[Slide title]")
    if t.lower().startswith("review") or t.lower().startswith("games day") or "challeng" in t.lower():
        label = re.split(r"[:\-]", t)[0].strip() + ": " + PH if (":" in t or " - " in t) else label
    set_frame(tf, label)


def blank_table(tbl):
    rows = list(tbl.rows)
    col0_label = all(len(norm(r.cells[0].text)) <= 25 for r in rows[1:])
    for ri, row in enumerate(rows):
        for ci, cell in enumerate(row.cells):
            if ri == 0 or (ci == 0 and col0_label):
                continue
            if norm(cell.text):
                set_frame(cell.text_frame, "")


def within(inner, outer):
    return (inches(inner.left) >= inches(outer.left) - 0.05 and
            inches(inner.top) >= inches(outer.top) - 0.05 and
            inches(inner.left) + inches(inner.width) <= inches(outer.left) + inches(outer.width) + 0.05 and
            inches(inner.top) + inches(inner.height) <= inches(outer.top) + inches(outer.height) + 0.05)


def blank_slide(slide, after_lo=False):
    role = slide_role(slide)
    if after_lo and role == "other":
        role = "hook"
    title = find_title(slide)
    has_materials = any(norm(text_of(sh)).startswith("Materials:") for sh in slide.shapes)
    tiles = [sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and
             visible_fill(sh) and not text_of(sh)]
    doomed = []
    boxes = []
    for sh in slide.shapes:
        st = sh.shape_type
        if title is not None and sh._element is title._element:
            blank_title(sh, role)
            continue
        if sh.is_placeholder and sh.placeholder_format.type == 13:  # slide number
            continue
        if st == MSO_SHAPE_TYPE.PICTURE:
            # Your Turn material pictures are lesson-specific; response icons are not.
            if has_materials and any(within(sh, t) for t in tiles):
                doomed.append(sh)
            continue
        if st == MSO_SHAPE_TYPE.GROUP:
            gt = group_text(sh)
            if not (gt and is_struct(gt)) and gt not in ("You Do (Apply)",):
                doomed.append(sh)
            continue
        if st == MSO_SHAPE_TYPE.TABLE:
            blank_table(sh.table)
            continue
        if st in (MSO_SHAPE_TYPE.LINE, MSO_SHAPE_TYPE.FREEFORM) or getattr(sh, "is_connector", False):
            doomed.append(sh)
            continue
        if st not in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.TEXT_BOX, MSO_SHAPE_TYPE.PLACEHOLDER):
            doomed.append(sh)
            continue
        t = text_of(sh)
        if is_oval(sh):
            doomed.append(sh)
            continue
        if not t:
            # empty panels/cards stay; small drawing parts (dots, arrows, cells) go
            if sh.is_placeholder or not visible_fill(sh):
                continue
            try:
                boxy = sh.auto_shape_type in (MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                                              MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE)
            except Exception:
                boxy = False
            if not boxy or area(sh) < 1.5:
                doomed.append(sh)
            else:
                boxes.append(sh)
            continue
        tf = sh.text_frame
        if not all_content(tf):
            blank_paragraphs(tf)
            continue
        big_text = inches(sh.width) >= 2.5 and inches(sh.height) >= 0.3
        if sh.is_placeholder or big_text or (visible_fill(sh) and area(sh) >= 0.6):
            set_frame(tf, PH)
        else:
            doomed.append(sh)
    gone = {id(d._element) for d in doomed}
    kept_text = [sh for sh in slide.shapes if id(sh._element) not in gone and
                 sh.shape_type != MSO_SHAPE_TYPE.GROUP and text_of(sh) and
                 not (sh.is_placeholder and sh.placeholder_format.type == 13)]

    def holds_text(box):
        for t in kept_text:
            if t._element is box._element:
                continue
            cx = inches(t.left) + inches(t.width) / 2
            cy = inches(t.top) + inches(t.height) / 2
            if (inches(box.left) <= cx <= inches(box.left) + inches(box.width) and
                    inches(box.top) <= cy <= inches(box.top) + inches(box.height)):
                return True
        return False

    doomed += [b for b in boxes if not holds_text(b)]
    for sh in doomed:
        sh._element.getparent().remove(sh._element)
    # click animations pointed at the content that is gone
    timing = slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}timing")
    if timing is not None:
        slide._element.remove(timing)


def blank_title_slide(slide):
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                t = r.text
                t = re.sub(r"Week \d+", "Week __", t)
                t = re.sub(r"Term \d", "Term __", t)
                t = re.sub(r"\b20\d\d\b", "20__", t)
                t = re.sub(r"(Sessions \d+ to \d+) - .*", r"\1 - [Unit topic]", t)
                r.text = t


def blank_notes(slide, i):
    if not slide.has_notes_slide:
        return
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        return
    set_frame(tf, f"[Teacher notes for this slide]" if i >= FIRST_LESSON_SLIDE else tf.text)


SET_OUT = re.compile(r"^(I Do: Set Out Your|We Do: Set Up Your Page|I Do: Gluing In a Sheet)")
TOPIC = re.compile(r"^(Watch me set out today's page: )(.+)$")
_TOPIC = {}  # today's title, from the I Do, also blanked on the We Do page


def blank_set_out(slide):
    """The book set-out slides (_book_setout) are the same routine every week:
    keep them, and their notes, whole - blank only today's title and the Core
    questions on the page. Returns False for any other slide."""
    title = find_title(slide)
    if title is None or not SET_OUT.match(norm(title.text_frame.text)):
        return False
    texts = [sh for sh in slide.shapes if sh.has_text_frame]
    topic = _TOPIC.get("now")
    for sh in texts:
        found = TOPIC.match(norm(sh.text_frame.text))
        if found:
            topic = _TOPIC["now"] = found.group(2)
            set_frame(sh.text_frame, found.group(1) + PH)
    for sh in texts:
        t = norm(sh.text_frame.text)
        if t and (t == topic or ("____" in t and not t.startswith("Answer:"))):
            set_frame(sh.text_frame, PH)
    return True


def build(folder, out_name):
    src_dir = SRC / folder
    src = next(src_dir.glob("*(DCE Model Example).pptx"))
    prs = Presentation(str(src))
    n = len(prs.slides._sldIdLst)
    prev_lo = False
    for i, slide in enumerate(prs.slides, 1):
        if i == 1:
            blank_title_slide(slide)
        elif i in (2, 3):
            blank_slide(slide)
        elif i >= FIRST_LESSON_SLIDE and blank_set_out(slide):
            prev_lo = False
        elif i >= FIRST_LESSON_SLIDE:
            title = find_title(slide)
            is_lo = title is not None and norm(title.text_frame.text).startswith("What we want to")
            blank_slide(slide, after_lo=prev_lo)
            prev_lo = is_lo
            blank_notes(slide, i)
    # Each year-level folder holds its own blank template beside its model deck.
    dest = src_dir / out_name
    prs.save(str(dest))
    print(f"{dest.name}: {n} slides (from {src.name})")
    return dest


if __name__ == "__main__":
    which = sys.argv[1:] or [d[0] for d in DECKS]
    for folder, name in DECKS:
        if folder in which or any(w in folder for w in which):
            build(folder, name)
