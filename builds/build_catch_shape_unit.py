"""
Term 4, Week 5 2026 - Space: Shape, Sessions 1 to 3 (Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. Real objects first, then the words,
then building, then designing:

    Session 1  faces, edges and vertices                   VC2M3SP01, VC2M4SP01
    Session 2  build it from a net (requested in the brief) VC2M3SP01, VC2M4SP01
                                                            (VC2M5SP01 at Spicy)
    Session 3  project: design a cubby house               VC2M4SP02, VC2M3SP01

Level 2 (VC2M2SP01) is the floor; Level 5 (VC2M5SP01) the ceiling. Number fluency
is "none" this week, as briefed, so no fluency block is built.

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
3D objects, nets and 2D shapes in _sh_vis.py; this unit's front matter in
_sh_common.py; one module per session. Companion PDFs:
build_catch_shape_resources.js.

Usage:  python builds/build_catch_shape_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _sh_common import front_matter, link_overview, session
from _alg_vis import enlarge_boxes

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week5_Space_Shape")
OUT_NAME = "Sessions 1-3, Week 5 - Space_ Shape.pptx"

MODULES = [("_sh_s1", 1), ("_sh_s2", 2), ("_sh_s3", 3)]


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
