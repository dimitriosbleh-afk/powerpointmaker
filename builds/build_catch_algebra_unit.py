"""
Term 4, Week 3 2026 - Number: Algebra, Sessions 1 to 4 (Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. One idea runs through the week,
"undo it to find the missing number", additive before multiplicative:

    Session 1  addition and subtraction are inverses        VC2M3A01/A02, VC2M4A01
    Session 2  the equals sign means "the same as"          VC2M4A01, VC2M3A02
    Session 3  multiplication and division are inverses     VC2M3A03, VC2M4A02
    Session 4  review and application

Level 2 (VC2M2A01-A04) is the floor: Mild parts, enabling scaffolds and every
re-teach slide. Level 5 (VC2M5A01/A02) is the ceiling: the Extension slide and
sheet only.

House style as for the earlier CATCH weeks, plus the Your Turn rules now in
docs/catch-lesson-brief.md: slide 1 carries Part 1 (green) and both Core parts
(yellow), each with First / Next / Then steps, a worked example and about three
questions that match the Practice sheet; slide 2 carries the extension alone.
Every answer is its own click (Appear).

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
algebra visuals in _alg_vis.py; this unit's front matter in _alg_common.py;
one module per session. Companion PDFs: build_catch_algebra_resources.js.

Usage:  python builds/build_catch_algebra_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _alg_common import front_matter, link_overview, session
from _alg_vis import enlarge_boxes

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week3_Number_Algebra")
OUT_NAME = "Sessions 1-4, Week 3 - Number_ Algebra.pptx"


def sessions(wanted=None):
    every = []
    for module in ("_alg_s1", "_alg_s2", "_alg_s3", "_alg_s4"):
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
