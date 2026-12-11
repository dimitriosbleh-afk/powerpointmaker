"""
Term 4, Week 9 2026 - Statistics and Probability: Chance and Data, Sessions
1 to 4 (Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. Sequence (confirmed by the teacher):

    Session 1  how likely is it? chance words, order events     VC2M3P01, VC2M4P01
    Session 2  chance experiments, frequency tables, variation, VC2M3P02, VC2M4P02,
               independent and dependent events                VC2M4P01, VC2M3ST01
    Session 3  show the data: column graphs, many-to-one        VC2M3ST02, VC2M4ST01,
               pictographs                                     VC2M4ST02
    Session 4  review and application: a class investigation   VC2M3ST03, VC2M4ST03

Level 2 is the floor (Part 1, enabling scaffolds, re-teach slides); Level 5 is
the ceiling (the Extension slide and sheet only).

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
this week's visuals in _cd_vis.py; front matter in _cd_common.py; one module
per session. Companion PDFs: build_catch_chance_data_resources.js.

Usage:  python builds/build_catch_chance_data_unit.py [session numbers...]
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
from _cd_common import front_matter, link_overview, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week9_Chance_and_Data")
OUT_NAME = "Sessions 1-4, Week 9 - Statistics_ Chance and Data.pptx"

MODULES = [("_cd_s1", 1), ("_cd_s2", 2), ("_cd_s3", 3), ("_cd_s4", 4)]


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
    return finish(prs, OUT_DIR, out_name or OUT_NAME, FIRST_LESSON_SLIDE,
                  LAST_LESSON_SLIDE)


if __name__ == "__main__":
    wanted = [int(arg) for arg in sys.argv[1:]]
    if wanted:
        build(sessions(wanted), out_name="_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build()
