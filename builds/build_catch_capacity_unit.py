"""
Week 9, Term 3 2026 - Measurement: Capacity, Sessions 1 to 3 (Year 3/4 Numeracy).

Converts the source planner (output/Measurement_Capacity_Unit_Y34) into the
Diamond Creek East "CATCH" template, folding its five lessons into three:

    Session 1  = source lessons 1 + 2   litres, millilitres, and reading a jug
    Session 2  = source lesson  3       reading between the marks
    Session 3  = source lessons 4 + 5   mixed units, decimals, compare and order

House style, as for the Week 8 Mass unit:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice
    set with its own worked example and answers revealed one click each
  - short division uses renaming language in place-value terms, never "carry"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual, and close with the common misconception
  - vocabulary words carry a diagram beside them, large and centred
  - You Do slides carry a worked example of the set-out students must copy

Shared machinery lives in builds/_catch_lib.py; capacity visuals in _cap_vis.py
(itself a layer over _mass_vis.py); the front matter and lesson shape in
_cap_common.py; one module per session.

Companion PDFs are built separately by build_catch_capacity_resources.js.

Usage:  python builds/build_catch_capacity_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _cap_common import front_matter, link_overview, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week9_Measurement_Capacity")
OUT_NAME = "Sessions 1-3, Week 9 -  Measurement_ Capacity.pptx"


def sessions(wanted=None):
    from _cap_s1 import SESSION_1
    from _cap_s2 import SESSION_2
    from _cap_s3 import SESSION_3
    every = [SESSION_1, SESSION_2, SESSION_3]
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

    link_overview(prs, headers)
    return finish(prs, OUT_DIR, out_name or OUT_NAME, FIRST_LESSON_SLIDE,
                  LAST_LESSON_SLIDE)


if __name__ == "__main__":
    wanted = [int(arg) for arg in sys.argv[1:]]
    if wanted:
        build(sessions(wanted), out_name="_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build()
