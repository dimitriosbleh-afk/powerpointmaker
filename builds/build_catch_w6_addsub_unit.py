"""
Week 6, Term 3 2026 - Sessions 3 to 5: Addition & Subtraction 2 (Year 3/4 Numeracy).

Converts the source planner (AddSubY34 Lessons 7, 8 and 9) into the Diamond Creek
East "CATCH" template:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice
    set with its own worked example and answers revealed one click each
  - the written algorithm uses renaming language in place-value terms, never "carry"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual, and close with the common misconception
  - vocabulary words carry a diagram beside them, large and centred
  - You Do slides carry a worked example of the set-out students must copy

Shared machinery lives in builds/_catch_lib.py; algorithm visuals in _w6as_vis.py;
the front matter and lesson shape in _w6as_common.py; one module per session.

Companion PDFs are built separately by build_catch_w6_addsub_resources.js.

Usage:  python builds/build_catch_w6_addsub_unit.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _w6as_common import front_matter, link_overview, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week6_Addition_And_Subtraction")
OUT_NAME = "Sessions 3-5, Week 6 -  Number_ Addition & Subtraction 2.pptx"


def sessions():
    from _w6as_s3 import SESSION_3
    from _w6as_s4 import SESSION_4
    from _w6as_s5 import SESSION_5
    return [SESSION_3, SESSION_4, SESSION_5]


def build(configs=None):
    configs = sessions() if configs is None else configs
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    headers = []
    for cfg in configs:
        print("Building Session %d..." % cfg["session"])
        headers.append(session(prs, cfg))

    link_overview(prs, headers)
    return finish(prs, OUT_DIR, OUT_NAME, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)


if __name__ == "__main__":
    build()
