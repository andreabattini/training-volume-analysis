"""
STEP 3 - Weekly volume per muscle group

Reads exercises.csv (from extract_data.py) and muscle_rules.csv, and writes:

  1. exercise_map.csv    every exercise name with the muscles assigned to it (for checking the rules)
  2. muscle_volume.csv   weekly sets per muscle, for every programme, phase and block

Counting rule ("fractional" sets):
  primary muscle             -> a set counts 1
  secondary muscle           -> a set counts 0.5
  secondary with a weight    -> 'Biceps:0.25' in the secondary column = a set counts 0.25

Exercise names are in Italian (as written in the programmes), so the keywords
in muscle_rules.csv are Italian too; muscles and categories are in English.
"""

import csv
import re
import statistics
import unicodedata
from pathlib import Path


# ---------------------------------------------------------------
# 1. SETTINGS
# ---------------------------------------------------------------

WORK_FOLDER = Path(__file__).resolve().parent.parent / "example_data"

SECONDARY_WEIGHT = 0.5

# Programmes to skip by hand (anonymised file name). Programmes split by week
# blocks instead of sessions are recognised and skipped automatically.
PROGRAMMES_TO_SKIP = []


# ---------------------------------------------------------------
# 2. HELPERS
# ---------------------------------------------------------------

def normalise(text):
    """'Hipthrust  con bilanciere (lento)' -> 'HIPTHRUST CON BILANCIERE'"""
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode().upper()
    text = re.sub(r"\(.*?\)", " ", text)          # drop brackets
    text = re.sub(r"[^A-Z0-9+ ]", " ", text)       # keep letters, digits and '+'
    return re.sub(r"\s+", " ", text).strip()


def to_number(text):
    try:
        return float(str(text).replace(",", "."))
    except ValueError:
        return 0.0


def read_csv(name):
    with open(WORK_FOLDER / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def write_csv(name, rows, columns):
    with open(WORK_FOLDER / name, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            clean = {}
            for k in columns:
                v = row.get(k, "")
                clean[k] = f"{v:g}" if isinstance(v, float) else v
            writer.writerow(clean)


def load_rules():
    """Rules are tried in order: the first one with a matching keyword wins."""
    rules = read_csv("muscle_rules.csv")
    rules.sort(key=lambda r: int(r["order"]))
    for r in rules:
        r["words"] = [normalise(w) for w in r["keywords"].split("|") if w.strip()]
        # 'Glutes|Biceps:0.25' -> [('Glutes', 0.5), ('Biceps', 0.25)]
        r["secondary_list"] = []
        for item in r["secondary"].split("|"):
            if not item.strip():
                continue
            muscle, _, weight = item.partition(":")
            r["secondary_list"].append((muscle.strip(), to_number(weight) if weight else SECONDARY_WEIGHT))
    return rules


def blocks_of(block):
    """'2' -> ['2'] ; '1-3' -> ['1', '2', '3']"""
    if "-" in str(block):
        a, b = str(block).split("-")
        return [str(i) for i in range(int(a), int(b) + 1)]
    return [str(block)]


def find_rule(name, rules):
    for rule in rules:
        if any(word in name for word in rule["words"]):
            return rule
    return None


# ---------------------------------------------------------------
# 3. MAIN PROGRAMME
# ---------------------------------------------------------------

def main():
    rules = load_rules()
    exercises = read_csv("exercises.csv")
    print("Rules:", len(rules))
    print("Exercise rows:", len(exercises))

    exercise_map = {}   # exercise name -> row of exercise_map.csv
    volume = {}         # (programme, period, muscle) -> sets
    programmes = {}     # (programme, period) -> programme details

    for r in exercises:
        if r["file"] in PROGRAMMES_TO_SKIP or r.get("layout") == "week blocks":
            continue
        # Only real sessions count towards weekly volume:
        # no optional extras, rotating alternatives, postural or abs tables
        counts = r.get("table_type", "session") == "session"
        sets = to_number(r["sets"])
        # period = (phase, block): phase = week/part of the programme, block = repeated row
        periods = [(r.get("phase") or "1", b) for b in blocks_of(r["block"])]

        # In a superset ('LEG CURL + PONTE GLUTEO') each exercise is done for all the sets
        for piece in normalise(r["exercise"]).split("+"):
            name = piece.strip()
            if not name:
                continue
            rule = find_rule(name, rules)
            entry = exercise_map.setdefault(name, {
                "exercise": name, "count": 0,
                "rule": rule["order"] if rule else "",
                "category": rule["category"] if rule else "TO CLASSIFY",
                "primary": rule["primary"] if rule else "",
                "secondary": rule["secondary"] if rule else "",
            })
            entry["count"] += 1
            if rule is None or rule["category"] != "strength" or not rule["primary"] or not counts:
                continue

            for period in periods:
                programme = (r["client_id"], r["visit"], r["file"])
                programmes.setdefault((programme, period), {
                    "client_id": r["client_id"], "visit": r["visit"], "file": r["file"],
                    "start_date": r["start_date"], "weeks": r["weeks"],
                    "phase": period[0], "block": period[1], "sessions": set(),
                })["sessions"].add(r["session"])

                primary = volume.setdefault((programme, period, rule["primary"]),
                                            {"direct": 0.0, "indirect": 0.0, "weighted": 0.0})
                primary["direct"] += sets
                for muscle, weight in rule["secondary_list"]:
                    secondary = volume.setdefault((programme, period, muscle),
                                                  {"direct": 0.0, "indirect": 0.0, "weighted": 0.0})
                    secondary["indirect"] += sets
                    secondary["weighted"] += sets * weight

    # Each table of the programme = one session a week, so the sum is one week of volume.
    # A muscle not trained in a programme gets 0 sets (written anyway), otherwise
    # averages would only include the programmes that train it.
    all_muscles = {muscle for (_, _, muscle) in volume}
    for key in programmes:
        for muscle in all_muscles:
            volume.setdefault((*key, muscle), {"direct": 0.0, "indirect": 0.0, "weighted": 0.0})

    volume_rows = []
    for (programme, period, muscle), s in sorted(volume.items()):
        info = programmes[(programme, period)]
        volume_rows.append({
            "client_id": info["client_id"], "visit": info["visit"], "start_date": info["start_date"],
            "weeks": info["weeks"], "phase": info["phase"], "block": info["block"],
            "sessions_per_week": len(info["sessions"]), "muscle": muscle,
            "direct_sets": s["direct"], "indirect_sets": s["indirect"],
            "weekly_sets": s["direct"] + s["weighted"], "file": info["file"],
        })

    map_rows = sorted(exercise_map.values(), key=lambda v: (v["category"] != "TO CLASSIFY", -v["count"]))
    write_csv("exercise_map.csv", map_rows, ["exercise", "count", "category", "primary", "secondary", "rule"])
    write_csv("muscle_volume.csv", volume_rows,
              ["client_id", "visit", "start_date", "weeks", "phase", "block", "sessions_per_week",
               "muscle", "direct_sets", "indirect_sets", "weekly_sets", "file"])

    to_classify = [v for v in exercise_map.values() if v["category"] == "TO CLASSIFY"]
    print("Different exercise names:", len(exercise_map))
    print("To classify:", len(to_classify), "(at the top of exercise_map.csv)")
    print("Programmes analysed:", len({k[0] for k in programmes}))
    print("Volume rows:", len(volume_rows))

    # Summary: weekly sets per muscle in the first period of each programme
    per_muscle = {}
    for r in volume_rows:
        if r["block"] == "1" and r["phase"] == "1":
            per_muscle.setdefault(r["muscle"], []).append(r["weekly_sets"])
    print("\nWeekly sets per muscle, first period of each programme:")
    print(f"   {'muscle':22s} {'median':>7s} {'min':>7s} {'max':>7s}  programmes with 0 sets")
    for muscle, values in sorted(per_muscle.items(), key=lambda x: -statistics.median(x[1])):
        zeros = sum(1 for v in values if v == 0)
        print(f"   {muscle:22s} {statistics.median(values):7.1f} {min(values):7.1f} {max(values):7.1f}  {zeros}")


if __name__ == "__main__":
    main()
