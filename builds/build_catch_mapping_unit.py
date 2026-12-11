"""
Term 4, Week 6 2026 - Space: Grids, Maps and Locations, Sessions 1 to 4
(Year 3/4 Numeracy).

Written from the Victorian Curriculum 2.0 descriptors and elaborations in the
weekly brief - there is no source planner. A map first, then a grid on the map,
then moving along the grid, then using all of it:

    Session 1  Map it: maps from a bird's-eye view        VC2M3SP02
    Session 2  Grid it: grid references                   VC2M4SP03
    Session 3  Move it: pathways and compass directions   VC2M4SP03, VC2M3SP02
    Session 4  Use it: review and application             VC2M3SP02, VC2M4SP03

Level 2 (VC2M2SP02) is the floor; Level 5 (VC2M5SP02) the ceiling. Number
fluency (PLC) is skipped this week, as instructed, so no fluency block is built.

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py; maps
in _map_vis.py (data in _map_data.json, shared with the PDFs); this unit's front
matter in _map_common.py; one module per session. Companion PDFs:
build_catch_mapping_resources.js.

Usage:  python builds/build_catch_mapping_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _map_common import front_matter, link_overview, session
from _alg_vis import enlarge_boxes

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Term4_Week6_Space_Maps_Grids")
OUT_NAME = "Sessions 1-4, Week 6 - Space_ Grids, Maps and Locations.pptx"

MODULES = [("_map_s1", 1), ("_map_s2", 2), ("_map_s3", 3), ("_map_s4", 4)]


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
