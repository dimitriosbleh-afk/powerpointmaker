"""
Term 4, Week 2 2026 - Number: Place Value, Sessions 1 to 5 (Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. The teaching sequence follows the
place-value system itself, concrete before abstract, one idea per session:

    Session 1  what each place is worth, and renaming a number    VC2M3N02
    Session 2  extending left - beyond 10 000, and estimating     VC2M3N02/N06
    Session 3  what the ones place tells you - odd and even       VC2M3N01
    Session 4  extending right - tenths and hundredths            VC2M4N01
    Session 5  review and application

Level 2 (VC2M2N01, VC2M2N02) is the floor: Mild sets, enabling scaffolds and
every re-teach slide sit there. Level 3 and Level 4 carry the I Do, We Do, hinge
and Core sets. Level 5 (VC2M5N01 - decimals past two places, ordered and placed
on a number line) is the ceiling and appears only in the Spicy sets and the
extension sheets.

House style, as for the Week 1 Angles unit:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice
    set with its own worked example and answers revealed one click each
  - subtraction uses renaming language in place-value terms, never "borrow"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual, and close with the common misconception
  - vocabulary words carry a diagram beside them, large and centred
  - Your Turn is TWO slides, both completable from the screen and the grid book

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
place-value visuals in _pv_vis.py; this unit's front matter in _pv_common.py;
one module per session.

Companion PDFs are built separately by build_catch_placevalue_resources.js.

Usage:  python builds/build_catch_placevalue_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _pv_common import front_matter, link_overview, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week2_Number_PlaceValue")
OUT_NAME = "Sessions 1-5, Week 2 -  Number_ Place Value.pptx"


def sessions(wanted=None):
    every = []
    for module in ("_pv_s1", "_pv_s2", "_pv_s3", "_pv_s4", "_pv_s5"):
        try:
            every.append(getattr(__import__(module), "SESSION_%s" % module[-1]))
        except ImportError:
            pass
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
