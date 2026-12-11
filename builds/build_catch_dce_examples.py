"""
DCE MODEL EXAMPLES - one CATCH week per year level, built so every row of the
planner review (DCE learning model + CATCH prompt) is met.

    python builds/build_catch_dce_examples.py 1      Grade 1 (Discovery 1) Four
                                                     Operations
    python builds/build_catch_dce_examples.py 34     Grade 3/4 Chance and Data
    python builds/build_catch_dce_examples.py 2      Grade 2 Four Operations
    python builds/build_catch_dce_examples.py 56     Grade 5/6 Fractions, Decimals
                                                     and Percentages
    python builds/build_catch_dce_examples.py all

Each deck: front matter, Sessions 1 to 5. Session 5 is ONE Friday option, a
different one in each example: Grade 2 Games, Grade 3/4 Explicit Review,
Grade 5/6 Challenging Task (Grade 1 Games).
Companion PDFs: build_catch_dce_resources.js; Grade 3/4 reuses the Example
Week sheets. Only the PDFs the deck links to are copied into Resources.
"""

import importlib
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

import _catch_frames as F
from _catch_lib import (FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE,
                        finish)

OUT_ROOT = os.path.join(ROOT, "output", "CATCH_DCE_Model_Examples")
PDF_SRC = os.path.join(ROOT, "output", "_dce_pdf")

GRADES = {
    "1": dict(
        folder="Discovery 1",
        deck="Discovery 1, Week 9 - Four Operations (DCE Model Example).pptx",
        common="_dce1",
        sessions=[("_dce1_s1", "SESSION_1"), ("_dce1_s2", "SESSION_2"),
                  ("_dce1_s3", "SESSION_3"), ("_dce1_s4", "SESSION_4"),
                  ("_dce1_s5", "SESSION_5")],
        copy_from=None,
        # Grade 1 work in a blank scrapbook, not a grid book: the template's
        # own legend and materials-table wording follows (longest first).
        replace=[("your Fluency or Math Grid Book", "your maths scrapbook"),
                 ("Grid Book", "Scrapbook")],
        notes_replace=[("Fluency books open at the Speedy Number Facts section: date and "
                        "title.", "Scrapbooks open to the next clean page: date and title.")],
    ),
    "34": dict(
        folder="Challenge 3-6",
        deck="Challenge 3-6, Week 9 - Chance and Data (DCE Model Example).pptx",
        common="_dce34",
        sessions=[("_dce34", "SESSION_1"), ("_dce34", "SESSION_2"),
                  ("_dce34", "SESSION_3"), ("_dce34", "SESSION_4"),
                  ("_dce34", "SESSION_5")],
        copy_from=os.path.join(ROOT, "output", "CATCH_Example_Week_Chance_and_Data",
                               "Resources"),
    ),
    "2": dict(
        folder="Discovery 2",
        deck="Discovery 2, Week 9 - Four Operations (DCE Model Example).pptx",
        common="_dce2",
        sessions=[("_dce2_s1", "SESSION_1"), ("_dce2_s2", "SESSION_2"),
                  ("_dce2_s3", "SESSION_3"), ("_dce2_s4", "SESSION_4"),
                  ("_dce2_s5b", "SESSION_5B")],
        copy_from=None,
        # Years 1-2 start using scrapbooks at the main lesson (fluency is on
        # whiteboards): the template's legend and materials tables follow.
        replace=[("your Fluency or Math Grid Book", "your maths scrapbook"),
                 ("Grid Book", "Scrapbook")],
    ),
    "56": dict(
        folder="Enrichment 5-6",
        deck="Enrichment 5-6, Week 6 - Fractions, Decimals and Percentages "
             "(DCE Model Example).pptx",
        common="_dce56",
        sessions=[("_dce56_s1", "SESSION_1"), ("_dce56_s2", "SESSION_2"),
                  ("_dce56_s3", "SESSION_3"), ("_dce56_s4", "SESSION_4"),
                  ("_dce56_s5", "SESSION_5")],
        copy_from=None,
    ),
}


def build(key):
    spec = GRADES[key]
    common = importlib.import_module(spec["common"])
    out_dir = os.path.join(OUT_ROOT, spec["folder"])
    print("== %s" % spec["folder"])
    prs = Presentation(TEMPLATE)
    common.front_matter(prs)
    headers = []
    for module, name in spec["sessions"]:
        try:
            cfg = getattr(importlib.import_module(module), name)
        except ImportError as err:
            if module not in str(err):
                raise
            print("  (skipping %s - not written yet)" % module)
            continue
        print("Building %s.%s..." % (module, name))
        headers.append(common.session(prs, cfg))

    # Session headings jump to Sessions 1-5.
    if len(headers) == 5:
        F.link_overview(prs, headers)

    # The template's front matter still carries relationships to the Drive deck
    # it was copied from; nothing points at them any more, so drop them.
    for slide in list(prs.slides)[:3]:
        xml = slide._element.xml
        for rid, rel in list(slide.part.rels.items()):
            if rel.is_external and ('r:id="%s"' % rid) not in xml:
                slide.part.drop_rel(rid)

    # Teams run sessions on different days: the reused Grade 3/4 notes still say
    # "yesterday", so point them at the session instead.
    for slide in prs.slides:
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            text = tf.text
            fixed = (text.replace("Do Now, from yesterday", "Do Now, from earlier this week")
                     .replace("yesterday's exit ticket", "the last session's exit ticket")
                     .replace("Do Now from yesterday", "Do Now from earlier this week")
                     .replace("Tomorrow we ", "Next session we ")
                     .replace("Yesterday we ", "Last session we ")
                     .replace("yesterday's exit ticket", "the last session's exit ticket"))
            for old, new in spec.get("notes_replace", []):
                fixed = fixed.replace(old, new)
            if fixed != text:
                tf.text = fixed

    replace = spec.get("replace", [])
    hits = 0
    for slide in prs.slides:
        frames = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                frames.append(shape.text_frame)
            if shape.has_table:
                frames += [cell.text_frame for row in shape.table.rows
                           for cell in row.cells]
        for tf in frames:
            for para in tf.paragraphs:
                for run in para.runs:
                    for old, new in replace:
                        if old in run.text:
                            run.text = run.text.replace(old, new)
                            hits += 1
    assert hits or not replace, "template wording to replace not found"

    path = finish(prs, out_dir, spec["deck"], FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)

    res = os.path.join(out_dir, "Resources")
    os.makedirs(res, exist_ok=True)
    # Only the sheets the deck links to: a sheet from a dropped option must not
    # linger in the folder.
    linked = set()
    for slide in Presentation(path).slides:
        for rel in slide.part.rels.values():
            if rel.is_external and rel.target_ref.startswith("Resources/"):
                linked.add(rel.target_ref[len("Resources/"):].replace("%20", " "))
    for name in os.listdir(res):
        if name.endswith(".pdf"):
            os.remove(os.path.join(res, name))
    sources = []
    if spec["copy_from"]:
        sources.append(spec["copy_from"])
    sources.append(os.path.join(PDF_SRC, key))
    for src in sources:
        if not os.path.isdir(src):
            print("  ! no PDFs yet in %s" % src)
            continue
        for name in sorted(os.listdir(src)):
            if name.endswith(".pdf") and name in linked:
                shutil.copyfile(os.path.join(src, name), os.path.join(res, name))
    have = set(n for n in os.listdir(res) if n.endswith(".pdf"))
    print("  %d PDFs in Resources" % len(have))
    for name in sorted(linked - have):
        print("  ! MISSING linked PDF: %s" % name)
    return path


if __name__ == "__main__":
    keys = sys.argv[1:] or ["all"]
    if keys == ["all"]:
        keys = ["1", "2", "34", "56"]
    for key in keys:
        build(key)
