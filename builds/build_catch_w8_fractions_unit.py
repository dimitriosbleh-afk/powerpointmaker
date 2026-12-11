"""
Week 8, Term 3 2026 - Understanding & Operating with Fractions, Sessions 1 to 4
(Year 6 Numeracy).

Converts the source planner into the Diamond Creek East "CATCH" template:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice
    set with its own worked example and answers revealed one click each
  - decimal division uses renaming language in place-value terms, never "carry"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual, and close with the common misconception
  - vocabulary words carry a diagram beside them, large and centred
  - You Do slides carry a worked example of the set-out students must copy

Shared machinery lives in builds/_catch_lib.py; fraction visuals in _frac_vis.py;
the lesson shape and front matter in _w8f_common.py; one module per session.

Companion PDFs are built separately by build_catch_w8_fractions_resources.js.

Usage:  python builds/build_catch_w8_fractions_unit.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _w8f_common import front_matter, link_overview, session
from _w8f_s1 import SESSION_1
from _w8f_s2 import SESSION_2
from _w8f_s3 import SESSION_3
from _w8f_s4 import SESSION_4

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week8_Fractions")
OUT_NAME = ("Sessions 1-4, Week 8 -  Number_ Understanding & Operating with "
            "Fractions.pptx")

SESSIONS = [SESSION_1, SESSION_2, SESSION_3, SESSION_4]


def build():
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    headers = []
    for cfg in SESSIONS:
        print("Building Session %d..." % cfg["session"])
        headers.append(session(prs, cfg))

    link_overview(prs, headers)
    return finish(prs, OUT_DIR, OUT_NAME, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)


if __name__ == "__main__":
    build()
