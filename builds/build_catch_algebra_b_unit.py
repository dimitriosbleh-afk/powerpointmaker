"""
Term 4, Week 3 2026 - Number: Algebra, Sessions 1 to 4 (Year 3/4 Numeracy).

The "b" build: written in a second terminal alongside build_catch_algebra_unit.py,
so every file it owns is named algb and it writes to its own output folder. The
two builds share only _catch_lib.py, which neither edits.

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. One idea runs through the week,
"undo it to find the missing number", additive before multiplicative, and the
relational equals sign last because it is the hardest move:

    Session 1  addition and subtraction are inverses        VC2M3A01/A02
    Session 2  multiplication and division are inverses     VC2M3A03, VC2M4A02
    Session 3  the equals sign means "the same as"          VC2M4A01
    Session 4  review and application

Level 2 (VC2M2A01-A04) is the floor: Mild parts, enabling scaffolds and every
re-teach slide. Level 5 (VC2M5A01/A02) is the ceiling: the Extension slide and
sheet only.

Idea banks (adapted, not copied): VCAA Level 3 Multiplicative thinking L1, L2,
L9; Level 3 Additive strategies L5; Level 4 Multiplicative thinking L6, L8.

Usage:  python builds/build_catch_algebra_b_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _algb_common import front_matter, link_overview, session
import _algb_vis as AL

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week3_Number_Algebra_B")
OUT_NAME = "Sessions 1-4, Week 3 - Number_ Algebra (B).pptx"


def sessions(wanted=None):
    every = []
    for module in ("_algb_s1", "_algb_s2", "_algb_s3", "_algb_s4"):
        try:
            every.append(getattr(__import__(module), "SESSION_%s" % module[-1]))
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

    link_overview(prs, headers)
    done, skipped = AL.enlarge_boxes(prs)
    print("  enlarged %d unknown boxes (%d without a size)" % (done, skipped))
    return finish(prs, OUT_DIR, out_name or OUT_NAME, FIRST_LESSON_SLIDE,
                  LAST_LESSON_SLIDE)


if __name__ == "__main__":
    wanted = [int(arg) for arg in sys.argv[1:]]
    if wanted:
        build(sessions(wanted), out_name="_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build()
