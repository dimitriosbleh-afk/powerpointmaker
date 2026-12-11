"""
Term 4, Week 4 2026 - Number: Vertical Algorithms, Sessions 1 to 4 (Year 3/4
Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. One idea runs through the week, "line
up the places, start at the ones, rename when a place is too full or too
short", concrete (MAB) before the column set-out:

    Session 1  vertical addition with renaming              VC2M3N04, VC2M4N06
    Session 2  vertical subtraction with renaming            VC2M3N04, VC2M4N06,
               and the inverse check                         VC2M4A01
    Session 3  vertical multiplication, 2-digit x 1-digit    VC2M3N05, VC2M4N06,
                                                             VC2M4N05, VC2M4A02
    Session 4  Market Day project (review and application)   VC2M4N09, VC2M3N08
               - _va_s4p.py; the earlier word-problem review is _va_s4.py

Level 2 is the floor (Mild parts, enabling scaffolds, re-teach slides); Level 5
is the ceiling (the Extension slide and sheet only).

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
column visuals in _w6as_vis.py and _va_vis.py; this unit's front matter in
_va_common.py; one module per session. Companion PDFs:
build_catch_vertical_resources.js.

Usage:  python builds/build_catch_vertical_unit.py [session numbers...]
        python builds/build_catch_vertical_unit.py --standalone 4
            one session as its own finished deck (front matter included, the
            overview's Session 4 heading linked to it)
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
    link_cell_to_slide,
)
from _catch_frames import LINK_BLUE
from _va_common import front_matter, link_overview, session
from _alg_vis import enlarge_boxes

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week4_Number_Vertical_Algorithms")
OUT_NAME = "Sessions 1-4, Week 4 - Number_ Vertical Algorithms.pptx"


MODULES = [("_va_s1", 1), ("_va_s2", 2), ("_va_s3", 3), ("_va_s4p", 4)]

STANDALONE_NAME = {
    4: "Session 4, Week 4 - Number_ Market Day Project.pptx",
}


def sessions(wanted=None):
    every = []
    for module, number in MODULES:
        try:
            every.append(getattr(__import__(module), "SESSION_%d" % number))
        except ImportError as err:
            if module not in str(err):
                raise
    if not wanted:
        return every
    return [cfg for cfg in every if cfg["session"] in wanted]


def build(configs=None, out_name=None):
    configs = sessions() if configs is None else configs
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    headers = []
    for cfg in configs:
        print("Building Session %d..." % cfg["session"])
        headers.append(session(prs, cfg))

    if [cfg["session"] for cfg in configs] == [1, 2, 3, 4]:
        link_overview(prs, headers)
    else:
        link_sessions(prs, configs, headers)
    done, skipped = enlarge_boxes(prs)
    print("  %d unknown boxes enlarged%s" % (
        done, ", %d skipped (no run size)" % skipped if skipped else ""))
    return finish(prs, OUT_DIR, out_name or OUT_NAME, FIRST_LESSON_SLIDE,
                  LAST_LESSON_SLIDE)


def link_sessions(prs, configs, headers):
    """Link only the overview headings of the sessions this deck holds."""
    slide = prs.slides[2]
    table = next(shape for shape in slide.shapes if shape.has_table).table
    for cfg, target in zip(configs, headers):
        cell = table.cell(0, cfg["session"])
        link_cell_to_slide(cell, slide, target)
        for para in cell.text_frame.paragraphs:
            for run in para.runs:
                run.font.underline = True
                run.font.color.rgb = LINK_BLUE


if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--standalone":
        n = int(args[1])
        build(sessions([n]), out_name=STANDALONE_NAME[n])
        sys.exit(0)
    wanted = [int(arg) for arg in args]
    if wanted:
        build(sessions(wanted), out_name="_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build()
