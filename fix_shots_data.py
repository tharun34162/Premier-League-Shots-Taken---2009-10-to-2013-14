"""
fix_shots_data.py  -  one-off data corrections (December 2026)

1) Fills in the 5 shots whose [situation] was blank, using judgements made
   from reviewing the match footage in the Premier League archives.
2) Own goals: X/Y were recorded from the defending team's perspective.
   They are rotated to the attacking team's perspective:
       X -> 100 - X,  Y -> 100 - Y,  goalMouthY -> 100 - goalMouthY
   and [Location] is recalculated from the corrected X/Y.

Run it once from inside the repo folder:   python fix_shots_data.py
It edits the five Premier-League-Shots-20XX-XX.xlsx files in place and
refuses to run a second time (so coordinates can't be flipped back).
"""

import openpyxl

FILES = [
    "Premier-League-Shots-2009-10.xlsx",
    "Premier-League-Shots-2010-11.xlsx",
    "Premier-League-Shots-2011-12.xlsx",
    "Premier-League-Shots-2012-13.xlsx",
    "Premier-League-Shots-2013-14.xlsx",
]

FLIP_GOALMOUTH_Y = True

# (matchId, playerName, minute) -> corrected situation
SITUATION_FIXES = {
    (317793, "Stephen Jordan", 32): "SetPiece",      # Stoke v Burnley, Delap throw-in
    (317933, "Jody Craddock", 34): "OpenPlay",       # Wolves v Arsenal, Arsenal counter
    (318019, "Thomas Vermaelen", 44): "SetPiece",    # Arsenal v Chelsea, Cole throw-in
    (505593, "Laurent Koscielny", 68): "OpenPlay",   # Blackburn v Arsenal, Blackburn counter
    (614137, "Youssouf Mulumbu", 58): "SetPiece",    # West Brom v Man Utd, throw-in
}


def location_from_xy(x, y):
    """Shot location from X/Y (attacking left to right, 0-100 scale).
    Corrected version of the fallback in notebook (3): the penalty-area
    width check is y > 78.9 or y < 21.1 (the notebook had y < 78.9)."""
    if x < 83 or y > 78.9 or y < 21.1:
        return "Outside the Box"
    if x >= 94.2 and 36.8 <= y <= 63.2:
        return "Six Yard Box"
    return "Penalty Area"


def flip(value):
    return None if value is None else round(100 - value, 1)


situations_done = set()
total_own_goals = 0

for path in FILES:
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    header = [c.value for c in ws[1]]
    col = {name: i for i, name in enumerate(header)}

    rows = list(ws.iter_rows(min_row=2))
    own_goals = [r for r in rows if r[col["result"]].value == "OwnGoal"]

    # Safety check: uncorrected own goals sit at the wrong end (X < 50).
    if own_goals:
        mean_x = sum(r[col["X"]].value for r in own_goals) / len(own_goals)
        if mean_x > 50:
            raise SystemExit(f"{path}: own goals already look flipped - stopping, nothing changed.")

    for r in own_goals:
        r[col["X"]].value = flip(r[col["X"]].value)
        r[col["Y"]].value = flip(r[col["Y"]].value)
        if FLIP_GOALMOUTH_Y:
            r[col["goalMouthY"]].value = flip(r[col["goalMouthY"]].value)
        r[col["Location"]].value = location_from_xy(r[col["X"]].value, r[col["Y"]].value)

    for r in rows:
        key = (r[col["matchId"]].value, r[col["playerName"]].value, r[col["minute"]].value)
        if key in SITUATION_FIXES:
            if r[col["situation"]].value is not None:
                raise SystemExit(f"{path}: {key} already has a situation - stopping, nothing changed.")
            r[col["situation"]].value = SITUATION_FIXES[key]
            situations_done.add(key)

    wb.save(path)
    total_own_goals += len(own_goals)
    print(f"{path}: flipped {len(own_goals)} own goals")

missing = set(SITUATION_FIXES) - situations_done
print(f"Filled {len(situations_done)} of {len(SITUATION_FIXES)} situations; {total_own_goals} own goals flipped in total.")
if missing:
    print("WARNING - not found:", missing)
