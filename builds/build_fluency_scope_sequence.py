"""Number Fluency scope and sequence (CATCH Maths) - Word document + PDF, per year level.

Four terms x 10 weeks x 5 sessions, following the fixed CATCH fluency day pattern:
Session 1 addition, 2 subtraction, 3 multiplication, 4 division, 5 Speedy Number Facts
(odd weeks + and - facts, even weeks x facts). Each row gives the I Do, We Do and the
You Do practice set split Mild / Core / Spicy. The content lives in _fluency_ss<level>_data.py;
every worked example there is checked by check_arithmetic() before the file is written.

    python builds/build_fluency_scope_sequence.py [F|1|2|34|56|all]
    python builds/build_fluency_scope_sequence.py all --markdown   # also rewrites the appendix
                                                                   # embedded in the CATCH prompt
"""

import importlib
import os
import re
import subprocess
import sys
from fractions import Fraction

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from _fluency_ss_common import LEVEL_MODULES, rows  # noqa: E402
from _fluency_vis import describe as describe_visual, render as render_visual  # noqa: E402
from PIL import Image  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(ROOT, "output", "CATCH_Fluency_Scope_and_Sequence")
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"
FONT = "Arial"

# The grid-book tab words (builds/build_grid_book_tabs.py WORDS).
TAB_WORDS = ["Add", "Subtract", "Multiply", "Divide", "Speedy"]

# Section colours shared with the grid-book tabs (builds/_intro_common.py SECTIONS).
OPS = [
    ("Addition", "1F77B4"),
    ("Subtraction", "D8321F"),
    ("Multiplication", "469947"),
    ("Division", "6B4F9E"),
    ("Speedy Number Facts", "E8711C"),
]

# --------------------------------------------------------------------------------------
# Arithmetic check: every 'a op b = c' chain in a description must hold.
# --------------------------------------------------------------------------------------
NUM = (r"\(−\d+(?:\.\d+)?\)"              # (−3)
       r"|\d+ \d+/\d+|\d+/\d+"                # 2 1/2, 3/4
       r"|−?\$?\d{1,3}(?: \d{3})+(?:\.\d+)?"   # 12 345, $1 250.50
       r"|−?\$?\d+(?:\.\d+)?")                 # 45, 2.75, −7, $3.60
EXPR = rf"(?:{NUM})(?: [+−×÷] (?:{NUM}))*"
CHAIN = re.compile(rf"(?<![\d?$/.])({EXPR}(?: = {EXPR})+)")
PY_OP = {"+": "+", "−": "-", "×": "*", "÷": "/"}


def _num(token):
    t = token.replace("$", "").replace("(", "").replace(")", "").replace("−", "-")
    mixed = re.fullmatch(r"(\d+) (\d+)/(\d+)", t)
    if mixed:
        return Fraction(int(mixed[1])) + Fraction(int(mixed[2]), int(mixed[3]))
    return Fraction(re.sub(r"(?<=\d) (?=\d{3})", "", t))


def _value(expr):
    """Exact value of '12 345 + 2.5 × 3/4' style text (fractions, decimals, negatives)."""
    parts = re.split(r" ([+−×÷]) ", expr)
    env, code = {}, ""
    for i, part in enumerate(parts):
        if i % 2:
            code += PY_OP[part]
        else:
            env[f"v{i}"] = _num(part)
            code += f"v{i}"
    return eval(code, {}, env)  # noqa: S307 - names and operators only


def check_arithmetic(TERMS):
    problems, checked = [], 0
    for t, term in enumerate(TERMS, 1):
        for w, week in enumerate(term, 1):
            for s, row in enumerate(week, 1):
                for field in ("i_do", "we_do", "mild", "core", "spicy"):
                    problems_here, n = _check_text(row[field] or "")
                    checked += n
                    problems += [f"T{t} W{w} S{s} {field}: {p}" for p in problems_here]
    return checked, problems


def _check_text(text):
    problems, checked = [], 0
    for m in CHAIN.finditer(text):
        chain = m.group(1)
        parts = chain.split(" = ")
        before = text[:m.start()].rstrip()
        if before.endswith(("?", "+", "−", "×", "÷", "=")):
            continue  # part of a missing-number equation
        after = text[m.end():]
        if after.startswith(" r ") or re.match(r" [+−×÷] \?", after):
            continue  # remainder answer, or an equation with a gap
        if not re.search(r"[+−×÷]", parts[0]):
            continue  # 'half of 18 = 9' style fragments
        vals = [_value(p) for p in parts]
        checked += 1
        if any(v != vals[0] for v in vals):
            problems.append(f"{chain} -> {vals}")
    return problems, checked


def check_codes(D):
    """Every curriculum code a row cites must be listed (with its VCAA wording) in D."""
    listed = {code for code, _ in D.DESCRIPTORS}
    elabs = getattr(D, "ELABORATIONS", {})
    for t, term in enumerate(D.TERMS, 1):
        for w, week in enumerate(term, 1):
            for row in week:
                for code, nums in re.findall(r"(VC2M(?:\d|FD|F)[NA]\d\d)((?: e\d+)*)",
                                             row["links"]):
                    assert code in listed, f"T{t} W{w}: {code} is not in DESCRIPTORS"
                    for n in re.findall(r"\d+", nums):
                        assert 1 <= int(n) <= len(elabs.get(code, [])), \
                            f"T{t} W{w}: {code} has no elaboration e{n}"
                if getattr(D, "VISUAL", False) and not row.get("vis"):
                    raise AssertionError(f"T{t} W{w}: '{row['goal']}' has no picture")


SPEEDY_EVEN_RE = r"\bx\d|x 1\d|\bx facts|factor|squar|multiples"


def check_shape(TERMS, even_re=SPEEDY_EVEN_RE):
    for t, term in enumerate(TERMS, 1):
        assert len(term) == 10, f"Term {t} has {len(term)} weeks"
        for w, week in enumerate(term, 1):
            assert len(week) == 5, f"T{t} W{w} has {len(week)} sessions"
            assert [r["speedy"] for r in week] == [False] * 4 + [True], f"T{t} W{w} order"
            speedy = week[4]["goal"]
            assert speedy.startswith("Speedy"), f"T{t} W{w} S5 is not Speedy"
            odd = w % 2 == 1
            has_x = bool(re.search(even_re, speedy))
            assert has_x != odd, f"T{t} W{w} Speedy odd/even: {speedy}"
            for row in week:
                text = " ".join(v for v in row.values() if isinstance(v, str))
                for bad in ("—", "–", "‘", "’", "“", "”", "…", "--"):
                    assert bad not in text, f"T{t} W{w}: {bad!r}"


# --------------------------------------------------------------------------------------
# Word helpers
# --------------------------------------------------------------------------------------
def shade(cell, hex_fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def cell_margins(table, mm=1.4):
    tbl_pr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(int(mm * 56.7)))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tbl_pr.append(mar)


def top_border(cell, size=12, color="555555"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), str(size))
    top.set(qn("w:color"), color)
    borders.append(top)
    tc_pr.append(borders)


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)


def no_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def write(cell, text, size=9, bold=False, color=None, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    if align:
        p.alignment = align
    lines = text.split("\n")
    for i, line in enumerate(lines):
        run = p.add_run(line)
        run.font.size = Pt(size)
        run.font.name = FONT
        run.bold = bold
        if color:
            run.font.color.rgb = RGBColor.from_string(color)
        if i < len(lines) - 1:
            run.add_break()
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def keep_equations_whole(text):
    """Non-breaking spaces inside 4-6 digit numbers and after each operator, so a long
    equation can only wrap before an operator, never inside a number."""
    nb = " "
    text = re.sub(r"(?<=\d) (?=\d{3}\b)", nb, text)
    return re.sub(r"(?<=[=+−×÷]) (?=[\d?$(])", nb, text)


def set_widths(table, widths_mm):
    table.autofit = False
    for i, w in enumerate(widths_mm):
        table.columns[i].width = Mm(w)
        for cell in table.columns[i].cells:
            cell.width = Mm(w)


def heading(doc, text, size=15, color="1F3864", before=8, after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.name = FONT
    r.font.color.rgb = RGBColor.from_string(color)
    return p


def para(doc, text, size=10, after=3, bold_lead=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    if bold_lead:
        r = p.add_run(bold_lead + " ")
        r.bold = True
        r.font.size = Pt(size)
        r.font.name = FONT
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.name = FONT
    return p


def header_row(table, labels, fill="1F3864"):
    row = table.rows[0]
    repeat_header(row)
    for cell, label in zip(row.cells, labels):
        write(cell, label, size=9, bold=True, color="FFFFFF")
        shade(cell, fill)


# --------------------------------------------------------------------------------------
# Document
# --------------------------------------------------------------------------------------
def build(level):
    D = importlib.import_module(LEVEL_MODULES[level])
    name = f"{D.YEAR} Number Fluency Scope and Sequence"
    print(f"== {name}")
    check_shape(D.TERMS, getattr(D, "SPEEDY_EVEN_RE", SPEEDY_EVEN_RE))
    check_codes(D)
    checked, problems = check_arithmetic(D.TERMS)
    if problems:
        print("ARITHMETIC ERRORS:")
        for p in problems:
            print("  " + p)
        sys.exit(1)
    print(f"Arithmetic check: {checked} worked examples, all correct.")

    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Mm(297), Mm(210)
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Mm(14))
    sec.top_margin, sec.bottom_margin = Mm(12), Mm(12)
    style = doc.styles["Normal"]
    style.font.name = FONT
    style.font.size = Pt(10)

    foot = sec.footer.paragraphs[0]
    foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = foot.add_run(f"CATCH Maths - {name} - draft for review, December 2026")
    fr.font.size = Pt(8)
    fr.font.name = FONT
    fr.font.color.rgb = RGBColor(0x77, 0x77, 0x77)

    # Title
    heading(doc, f"{D.YEAR} Number Fluency: Scope and Sequence", size=22, before=0, after=2)
    para(doc, "CATCH Maths | 4 terms x 10 weeks x 5 sessions | Victorian Curriculum 2.0 "
              f"Mathematics, {D.LEVELS} | National Numeracy Learning Progression", size=11,
         after=8)

    heading(doc, "How to read this", size=13)
    for lead, text in [
        ("Fixed day pattern.", "Session 1 addition, Session 2 subtraction, Session 3 "
         "multiplication, Session 4 division, Session 5 Speedy Number Facts. "
         + getattr(D, "SPEEDY_HOW", "Speedy is 30 timed facts: odd weeks + and − facts, "
                   "even weeks × facts.")),
        ("One row = one fluency block.", "Sessions 1-4 use the three fluency slides. "
         "I Do: the Model slide, worked step by step with any renaming shown; the same example sits on "
         "the You Do slide. We Do: the Your turn slide, solved on whiteboards and "
         "click-revealed. You Do: the Practice set, six questions in the fluency book, each "
         "harder than the last, answers revealed one click each."),
        ("Mild, Core, Spicy.", "On the You Do slide, Q1-2 are Mild (green): one step below "
         "the skill, where a stuck student starts. Q3-4 are Core (yellow): the skill itself, "
         "like the We Do. Q5-6 are Spicy (red): one step above, for students who finish. "
         "Speedy Number Facts has no I Do or We Do; its three columns run Mild, Core, Spicy "
         "in the same way."),
        ("Examples.", "Each cell shows the kind and size of question with sample numbers. "
         "Every equation in the document has been checked by the build script."),
        ("Progression.", D.PROGRESSION_NOTE),
        ("Links column.", "Victorian Curriculum 2.0 code | Numeracy Learning Progression "
         "level (AdS = Additive strategies, MuS = Multiplicative strategies, NPV = Number and "
         "place value, NPA = Number patterns and algebraic thinking, UnM = Understanding "
         "money). " + ("e1, e2 ... after a code is the numbered VCAA elaboration the row's "
                       "activity comes from. " if getattr(D, "ELABORATIONS", None) else "")
         + "Both are listed in full at the end."),
        ("Language.", "Rename, never carry. Week numbers are the school week, so the Speedy "
         "odd/even pattern matches the prompt."),
    ] + getattr(D, "HOW_EXTRA", []):
        para(doc, text, size=10, bold_lead=lead)

    # Year at a glance
    heading(doc, "The year at a glance", size=13, before=10)
    g = doc.add_table(rows=1 + len(D.GLANCE), cols=5)
    g.style = "Table Grid"
    g.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell_margins(g)
    header_row(g, ["Session", "Term 1", "Term 2", "Term 3", "Term 4"])
    for i, (op, *terms) in enumerate(D.GLANCE, 1):
        row = g.rows[i]
        no_split(row)
        write(row.cells[0], f"{i}\n{op}", size=9, bold=True, color="FFFFFF")
        shade(row.cells[0], OPS[i - 1][1])
        for j, text in enumerate(terms, 1):
            write(row.cells[j], text, size=8.5)
    set_widths(g, [33, 59, 59, 59, 59])

    # Term tables
    pic = getattr(D, "VISUAL", False)
    names = ["tw", "ses", "goal"] + (["pic"] if pic else []) + [
        "i_do", "we_do", "mild", "core", "spicy", "links"]
    head = {"tw": "Term\nWeek", "ses": "Session", "goal": "Skill / learning goal",
            "pic": "Picture and materials", "i_do": "I Do (Model slide)",
            "we_do": "We Do (whiteboards)", "mild": "You Do Q1-2\nMild (enabler)",
            "core": "You Do Q3-4\nCore", "spicy": "You Do Q5-6\nSpicy (extender)",
            "links": "Curriculum | progression"}
    wide = ({"tw": 11, "ses": 17, "goal": 27, "pic": 38, "i_do": 31, "we_do": 28, "mild": 30,
             "core": 28, "spicy": 30, "links": 25} if pic else
            {"tw": 12, "ses": 19, "goal": 33, "i_do": 37, "we_do": 34, "mild": 37, "core": 34,
             "spicy": 37, "links": 26})
    col = {n: i for i, n in enumerate(names)}
    widths = [wide[n] for n in names]
    tiers = {"mild": ("2E7D32", "FFFFFF", "EAF5EB"), "core": ("F2C200", "222222", "FFF8DC"),
             "spicy": ("C62828", "FFFFFF", "FCEBEA")}
    speedy_text = getattr(D, "SPEEDY_TEXT", "One timed slide, no I Do or We Do: 30 facts in 3 "
                          "columns of 10, answers revealed a column at a time; score /30 and time.")
    speedy_labels = getattr(D, "SPEEDY_LABELS", ["Column 1 (Q1-10): ", "Column 2 (Q11-20): ",
                                                 "Column 3 (Q21-30): "])
    for t, term in enumerate(D.TERMS, 1):
        h = heading(doc, f"Term {t}", size=18, before=0, after=4)
        h.paragraph_format.page_break_before = True
        tbl = doc.add_table(rows=1 + 50, cols=len(names))
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell_margins(tbl, mm=1.1)
        set_widths(tbl, widths)
        header_row(tbl, [head[n] for n in names])
        for key, (fill, ink, _) in tiers.items():
            write(tbl.rows[0].cells[col[key]], head[key], size=8.5, bold=True, color=ink)
            shade(tbl.rows[0].cells[col[key]], fill)
        r = 1
        for w, week in enumerate(term, 1):
            band = "F2F2F2" if w % 2 == 0 else "FFFFFF"
            for s, row_data in enumerate(week, 1):
                row = tbl.rows[r]
                no_split(row)
                cells = row.cells
                write(cells[col["tw"]], f"T{t}\nW{w}", size=8, bold=(s == 1),
                      align=WD_ALIGN_PARAGRAPH.CENTER)
                write(cells[col["ses"]], f"{s}\n{TAB_WORDS[s - 1]}", size=8, bold=True,
                      color="FFFFFF")
                shade(cells[col["ses"]], OPS[s - 1][1])
                write(cells[col["goal"]], row_data["goal"], size=8.5, bold=True)
                if pic:
                    c = cells[col["pic"]]
                    write(c, "", size=7)
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    img = render_visual(row_data["vis"])
                    iw, ih = Image.open(img).size
                    img.seek(0)
                    w_mm = min(wide["pic"] - 6, 22 * iw / ih)  # never taller than 22 mm
                    c.paragraphs[0].add_run().add_picture(img, width=Mm(w_mm))
                    mp = c.add_paragraph()
                    mp.paragraph_format.space_after = Pt(0)
                    mr = mp.add_run(row_data.get("mat") or "")
                    mr.font.size = Pt(7)
                    mr.font.name = FONT
                    mr.font.color.rgb = RGBColor(0x40, 0x40, 0x40)
                    shade(c, band)
                if row_data["speedy"]:
                    merged = cells[col["i_do"]].merge(cells[col["we_do"]])
                    merged.width = Mm(wide["i_do"] + wide["we_do"])
                    write(merged, speedy_text, size=8, color="555555")
                    shade(merged, band)
                    labels = speedy_labels
                else:
                    for key in ("i_do", "we_do"):
                        write(cells[col[key]], keep_equations_whole(row_data[key]), size=8)
                        shade(cells[col[key]], band)
                    labels = ["", "", ""]
                for key, label in zip(("mild", "core", "spicy"), labels):
                    write(cells[col[key]], label + keep_equations_whole(row_data[key]), size=8)
                    shade(cells[col[key]], tiers[key][2])
                links = row_data["links"]
                write(cells[col["links"]], links, size=7.5,
                      color="9C2A00" if "Beyond" in links else "404040")
                for key in ("tw", "goal", "links"):
                    shade(cells[col[key]], band)
                if s == 1 and w > 1:
                    for c in row.cells:
                        top_border(c)
                r += 1

    # References
    h = heading(doc, "Victorian Curriculum 2.0 Mathematics descriptors used", size=13, before=0)
    h.paragraph_format.page_break_before = True
    d = doc.add_table(rows=1 + len(D.DESCRIPTORS), cols=2)
    d.style = "Table Grid"
    cell_margins(d)
    header_row(d, ["Code", "Content descriptor"])
    elabs = getattr(D, "ELABORATIONS", {})
    for i, (code, text) in enumerate(D.DESCRIPTORS, 1):
        write(d.rows[i].cells[0], code, size=9, bold=True)
        write(d.rows[i].cells[1], text, size=9, bold=bool(elabs.get(code)))
        for n, e in enumerate(elabs.get(code, []), 1):
            ep = d.rows[i].cells[1].add_paragraph()
            ep.paragraph_format.space_after = Pt(0)
            er = ep.add_run(f"e{n}  {e}")
            er.font.size = Pt(8)
            er.font.name = FONT
    set_widths(d, [28, 241])
    if elabs:
        para(doc, "e1, e2 ... are the VCAA elaborations for each descriptor, quoted in full. A "
                  "row's links cite the elaboration its activity and materials come from.",
             size=9, after=6)
    para(doc, D.BEYOND_NOTE, size=9, after=6)

    if getattr(D, "MATERIALS", None):
        heading(doc, "Materials kit and where the curriculum names them", size=13)
        mt = doc.add_table(rows=1 + len(D.MATERIALS), cols=3)
        mt.style = "Table Grid"
        cell_margins(mt)
        header_row(mt, ["Picture", "Material", "Curriculum evidence"])
        for i, (spec, material, why) in enumerate(D.MATERIALS, 1):
            pc = mt.rows[i].cells[0]
            write(pc, "", size=7)
            pc.paragraphs[0].add_run().add_picture(render_visual(spec), width=Mm(30))
            write(mt.rows[i].cells[1], material, size=9, bold=True)
            write(mt.rows[i].cells[2], why, size=9)
            no_split(mt.rows[i])
        set_widths(mt, [34, 50, 185])

    heading(doc, "Numeracy Learning Progression levels used", size=13)
    pr = doc.add_table(rows=1 + len(D.PROGRESSION), cols=3)
    pr.style = "Table Grid"
    cell_margins(pr)
    header_row(pr, ["Level", "Sub-element and level", "What it looks like (summary)"])
    for i, (code, label, text) in enumerate(D.PROGRESSION, 1):
        write(pr.rows[i].cells[0], code, size=9, bold=True)
        write(pr.rows[i].cells[1], label, size=9)
        write(pr.rows[i].cells[2], text, size=9)
    set_widths(pr, [18, 100, 151])

    h = heading(doc, "Decisions for you before this goes into the prompt", size=13, before=0)
    h.paragraph_format.page_break_before = True
    for i, (lead, text) in enumerate(D.DECISIONS, 1):
        para(doc, text, size=10, after=5, bold_lead=f"{i}. {lead}")

    os.makedirs(OUT_DIR, exist_ok=True)
    for suffix in ["", " (updated)", " (updated 2)", " (updated 3)"]:
        docx_path = os.path.join(OUT_DIR, name + suffix + ".docx")
        try:
            doc.save(docx_path)
            break
        except PermissionError:  # that file is open in Word: try the next name
            print(f"'{name}{suffix}.docx' is open in Word; saving under another name.")
    else:
        sys.exit("Every output name is open in Word; close the documents and rerun.")
    print("Wrote", docx_path)
    if "--no-pdf" not in sys.argv and os.path.exists(SOFFICE):
        subprocess.run([SOFFICE, "--headless", "--convert-to", "pdf", "--outdir", OUT_DIR,
                        docx_path], check=True, capture_output=True)
        print("Wrote", os.path.splitext(docx_path)[0] + ".pdf")


PROMPT_PATH = os.path.join(ROOT, "IMPORTANT", "CATCH MATH LESSON PROMPT.md")
BEGIN = "<!-- BEGIN FLUENCY SCOPE AND SEQUENCE: generated by builds/build_fluency_scope_sequence.py, do not edit by hand -->"
END = "<!-- END FLUENCY SCOPE AND SEQUENCE -->"


def _cell(text):
    return (text or "").replace("|", ";").replace("\n", " ")


def plan_markdown():
    """Every row of every level, with its id: the appendix embedded in the CATCH prompt."""
    out = ["# APPENDIX - Number Fluency scope and sequence (every year level, every row)", "",
           "*Generated from `builds/_fluency_ss<level>_data.py` by "
           "`python builds/build_fluency_scope_sequence.py all --markdown`; edit the data "
           "files and rerun, never this block. The Word versions are in "
           "`output/CATCH_Fluency_Scope_and_Sequence/`.*", "",
           "Rows are a queue per session number, not a calendar: a class takes the next row it "
           "has not been taught (see \"The queue\"). The Term/Week in an id is where the row "
           "was planned, not a date. Read only your year level's section.", "",
           "Columns: **I Do** = Model slide; **We Do** = Your turn (whiteboards); **Mild / Core "
           "/ Spicy** = You Do practice set Q1-2 / Q3-4 / Q5-6. Speedy rows: Mild / Core / Spicy "
           "= column 1 (Q1-10) / column 2 (Q11-20) / column 3 (Q21-30). Speedy kind: add-sub "
           "rows are used in odd weeks, mult rows in even weeks. **Materials** and **Picture** "
           "(Foundation and Year 1) name the manipulative the slides show and the exact picture "
           "to draw with the shared visual helpers.", ""]
    for level in LEVEL_MODULES:
        D = importlib.import_module(LEVEL_MODULES[level])
        out += [f"## {D.YEAR}: {D.LEVELS} - ids Y{level}-...", "",
                f"{D.PROGRESSION_NOTE} {D.BEYOND_NOTE}", ""]
        term = None
        for r in rows(level):
            if r["term"] != term:
                term = r["term"]
                out += [f"### {D.YEAR} - Term {term}", "",
                        "| Id | Operation | Skill / learning goal | I Do | We Do | Mild | Core | "
                        "Spicy | Curriculum; progression |",
                        "|---|---|---|---|---|---|---|---|---|"]
            op = r["operation"] + (f" ({r['kind']})" if r["kind"] else "")
            i_do = "-" if r["speedy"] else _cell(r["i_do"])
            we_do = "-" if r["speedy"] else _cell(r["we_do"])
            mat = f" Materials: {_cell(r['mat'])}." if r.get("mat") else ""
            pic = f" Picture: {_cell(describe_visual(r['vis']))}." if r.get("vis") else ""
            out.append(f"| {r['id']} | {op} | {_cell(r['goal'])}{mat}{pic} | {i_do} | {we_do} | "
                       f"{_cell(r['mild'])} | {_cell(r['core'])} | {_cell(r['spicy'])} | "
                       f"{_cell(r['links'])} |")
            if r["session"] == 5 and r["week"] == 10:
                out.append("")
    return "\n".join(out).rstrip("\n")


def write_markdown():
    """Replace the generated block at the end of the CATCH prompt (appended the first time)."""
    prompt = open(PROMPT_PATH, encoding="utf-8").read()
    block = f"{BEGIN}\n\n{plan_markdown()}\n\n{END}\n"
    if BEGIN in prompt:
        if prompt.count(BEGIN) != 1 or prompt.count(END) != 1:
            sys.exit("The prompt's generated fluency block markers are damaged; fix them by hand.")
        head, rest = prompt.split(BEGIN)
        prompt = head + block + rest.split(END, 1)[1].lstrip("\n")
    else:
        prompt = prompt.rstrip("\n") + "\n\n---\n\n" + block
    open(PROMPT_PATH, "w", encoding="utf-8", newline="\n").write(prompt)
    print("Wrote the fluency appendix into", PROMPT_PATH)


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")] or ["all"]
    if "--markdown" in sys.argv:
        for lvl in LEVEL_MODULES:  # the gates still run on every level first
            D = importlib.import_module(LEVEL_MODULES[lvl])
            check_shape(D.TERMS, getattr(D, "SPEEDY_EVEN_RE", SPEEDY_EVEN_RE))
            check_codes(D)
            assert not check_arithmetic(D.TERMS)[1], f"arithmetic errors in level {lvl}"
        write_markdown()
        if args == ["all"] and "--no-docx" in sys.argv:
            sys.exit(0)
    for lvl in (LEVEL_MODULES if args == ["all"] else args):
        build(lvl)
