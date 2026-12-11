"""
Term 4, Week 1 2026 - Measurement: Angles, Sessions 1 to 4 (Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. The teaching sequence goes concrete
before abstract, one idea per session, each building on the last:

    Session 1  Angles as turns                    quarter / half / three-quarter
    Session 2  The right angle as our benchmark   smaller, same, bigger
    Session 3  Naming angles                      acute, obtuse, straight, reflex
    Session 4  Review and application             choose and justify

Level 2 (VC2M2M05) is the floor: Mild sets, enabling scaffolds and every re-teach
slide sit there. Level 3 and Level 4 (VC2M3M05, VC2M4M04) carry the I Do, We Do,
hinge and Core sets. Level 5 (VC2M5M04 - degrees and the protractor) is the
ceiling and appears only in the Spicy sets and extension sheets.

House style, as for the Week 8 Mass and Week 9 Capacity units:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice
    set with its own worked example and answers revealed one click each
  - subtraction uses renaming language in place-value terms, never "borrow"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual, and close with the common misconception
  - vocabulary words carry a diagram beside them, large and centred
  - Your Turn is TWO slides, both completable from the screen and the grid book

Shared machinery lives in builds/_catch_lib.py; angle visuals in _ang_vis.py;
the front matter and lesson shape in _ang_common.py; one module per session.

Companion PDFs are built separately by build_catch_angles_resources.js.

Usage:  python builds/build_catch_angles_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _ang_common import front_matter, link_overview, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week1_Measurement_Angles")
OUT_NAME = "Sessions 1-4, Week 1 -  Measurement_ Angles.pptx"


def sessions(wanted=None):
    every = []
    for module in ("_ang_s1", "_ang_s2", "_ang_s3", "_ang_s4"):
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
