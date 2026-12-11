"""Shared row helpers for the Number Fluency scope-and-sequence data modules
(_fluency_ss2_data.py, _fluency_ss34_data.py, _fluency_ss56_data.py)."""


def R(goal, i_do, we_do, mild, core, spicy, links, mat=None, vis=None):
    """A Session 1-4 row: I Do, We Do, then the You Do practice set Q1-2 / Q3-4 / Q5-6.
    Early-years levels add mat (the materials) and vis (a _fluency_vis picture spec)."""
    return dict(goal=goal, i_do=i_do, we_do=we_do, mild=mild, core=core, spicy=spicy,
                links=links, speedy=False, mat=mat, vis=vis)


def SP(goal, mild, core, spicy, links, mat=None, vis=None):
    """A Session 5 Speedy Number Facts row: columns 1 / 2 / 3."""
    return dict(goal=goal, i_do=None, we_do=None, mild=mild, core=core, spicy=spicy,
                links=links, speedy=True, mat=mat, vis=vis)


# --------------------------------------------------------------------------------------
# Levels and stable row ids, shared by the builder, the markdown export and the tracker
# --------------------------------------------------------------------------------------
LEVEL_MODULES = {"F": "_fluency_ssF_data", "1": "_fluency_ss1_data",
                 "2": "_fluency_ss2_data", "34": "_fluency_ss34_data",
                 "56": "_fluency_ss56_data"}
OPERATIONS = ["Addition", "Subtraction", "Multiplication", "Division", "Speedy Number Facts"]


def load(level):
    import importlib
    return importlib.import_module(LEVEL_MODULES[level])


def row_id(level, term, week, session):
    """Stable id of a planned row, e.g. Y34-T2W5-S1 (Years 3-4, Term 2 Week 5, Session 1)."""
    return f"Y{level}-T{term}W{week}-S{session}"


def rows(level):
    """Every planned row of a level in teaching order, with its id and place in the plan.

    Speedy rows carry kind 'add-sub' (planned in an odd week) or 'mult' (even week)."""
    out = []
    for t, term in enumerate(load(level).TERMS, 1):
        for w, week in enumerate(term, 1):
            for s, r in enumerate(week, 1):
                kind = None
                if r["speedy"]:
                    kind = "add-sub" if w % 2 else "mult"
                out.append(dict(r, id=row_id(level, t, w, s), term=t, week=w, session=s,
                                operation=OPERATIONS[s - 1], kind=kind))
    return out
