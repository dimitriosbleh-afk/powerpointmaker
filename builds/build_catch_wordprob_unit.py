"""
Term 4, Week 8 2026 - Number: Worded Problems and Vertical Algorithms, Sessions
1 to 4 (Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. One routine runs through the week,
"Read it, Draw it, Write it, Solve it, Answer it", with the Week 4 column
methods as the Solve it step:

    Session 1  add or subtract: is the whole or a part missing?  VC2M3N04,
                                                                 VC2M4N06,
                                                                 VC2M4N09,
                                                                 VC2M4A01
    Session 2  equal groups and times as many                    VC2M3N05,
                                                                 VC2M3N08
    Session 3  share or group: divide, check by multiplying      VC2M3N08,
                                                                 VC2M4A02
    Session 4  review and application: choose the operation,     VC2M4N09
               two-step problems

Level 2 is the floor (Mild parts, enabling scaffolds, re-teach slides); Level 5
is the ceiling (the Extension slide and sheet only).

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
this week's visuals in _wp_vis.py; front matter in _wp_common.py; one module
per session. Companion PDFs: build_catch_wordprob_resources.js.

Usage:  python builds/build_catch_wordprob_unit.py [session numbers...]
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
from _wp_common import front_matter, link_overview, session
from _alg_vis import enlarge_boxes

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week8_Number_Worded_Problems")
OUT_NAME = "Sessions 1-4, Week 8 - Number_ Worded Problems.pptx"

MODULES = [("_wp_s1", 1), ("_wp_s2", 2), ("_wp_s3", 3), ("_wp_s4", 4)]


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


if __name__ == "__main__":
    wanted = [int(arg) for arg in sys.argv[1:]]
    if wanted:
        build(sessions(wanted), out_name="_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build()
