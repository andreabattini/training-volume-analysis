"""
STEP 6 - How do programmes change with the client's goal and caloric phase?

Training intensity (the load) is not recorded in the programmes, so it cannot be measured here.
What can be compared is how the programmes are built:
  - weekly strength volume
  - set structure (reps per set, rest) - descriptive only: rest also reflects accumulated
    fatigue, not just load, so it is NOT used as a proxy for intensity
  - "strength-endurance" techniques: drop sets, stripping, rest-pause, supersets and sets to
    failure. In this practice they are typical of hypertrophy phases in a caloric surplus.

Part A compares goal groups (one point per client).
Part B is EXPLORATORY: the caloric phase was not recorded, so it is inferred from the waist
circumference between two assessments (up = likely surplus, down = likely deficit). Because the
tape measure has an error, the comparison is repeated with several thresholds and ALL of them
are reported (sensitivity analysis), to show whether the trend depends on the threshold.

Writes:  programme_structure.csv   one row per programme
         waist_phase.csv           one row per interval between two assessments
"""

import csv
import random
import re
import statistics
import unicodedata
from datetime import date, timedelta
from pathlib import Path


WORK_FOLDER = Path(__file__).resolve().parent.parent / "example_data"

# Goal groups to compare (the others have too few clients)
MAIN_GROUPS = ["hypertrophy", "recomposition"]

# Thresholds (cm) to say the waist really went up or down. "SWC" = 0.2 x between-client SD.
# 1 cm = two marks on a tape measure read to the nearest half centimetre.
WAIST_THRESHOLDS = [0.0, 0.5, 1.0, "SWC"]
MIN_DAYS, MAX_DAYS, MARGIN_DAYS = 21, 240, 3


def read_csv(name):
    with open(WORK_FOLDER / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def write_csv(name, rows, columns):
    with open(WORK_FOLDER / name, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        for r in rows:
            writer.writerow({k: ("" if r.get(k) is None else round(r[k], 2) if isinstance(r[k], float) else r[k])
                             for k in columns})


def to_number(text):
    try:
        return float(str(text).replace(",", "."))
    except ValueError:
        return None


def to_date(text):
    try:
        return date.fromisoformat(str(text))
    except (TypeError, ValueError):
        return None


def normalise(text):
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode().upper()
    text = re.sub(r"\(.*?\)", " ", text)
    text = re.sub(r"[^A-Z0-9+ ]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def is_strength_exercise(name, rules):
    """Same rules as the volume: only the 'strength' category counts."""
    name = normalise(name).split("+")[0].strip()
    for rule in rules:
        if any(word in name for word in rule["words"]):
            return rule["category"] == "strength"
    return False


def goal_on(goals, client_id, day):
    items = goals.get(client_id, [])
    valid = [g for d, g in items if day and d <= day and g != "unclear"]
    if valid:
        return valid[-1]
    others = [g for _, g in items if g != "unclear"]
    return others[0] if others else ""


def blocks_of(block):
    """'2' -> ['2'] ; '1-3' -> ['1', '2', '3']"""
    if "-" in str(block):
        a, b = str(block).split("-")
        return [str(i) for i in range(int(a), int(b) + 1)]
    return [str(block)]


def weighted_mean(pairs):
    """[(value, weight), ...] -> weighted mean (here the weight is the number of sets)."""
    total = sum(w for _, w in pairs)
    return sum(v * w for v, w in pairs) / total if total else None


def techniques(r):
    """Which strength-endurance techniques appear in this row (the programme text is Italian)."""
    text = (r["sets_reps_text"] + " " + r.get("set_notes", "")).lower()
    found = set()
    if re.search(r"drop|strip", text + " " + r["exercise"].lower()):
        found.add("drop / stripping")
    if re.search(r"\d*\s*rp\b|rp\d|rest-pause", text):
        found.add("rest-pause")
    if "max" in text or "failure" in r["set_type"] or "failure" in text:
        found.add("to failure")
    if "+" in r["exercise"] and "drop / stripping" not in found:
        found.add("superset")
    return found


def bootstrap_difference(a, b, resamples=4000):
    """95% CI of the difference between the medians of two groups (clients resampled)."""
    random.seed(1)
    diff = sorted(statistics.median(random.choices(a, k=len(a))) -
                  statistics.median(random.choices(b, k=len(b))) for _ in range(resamples))
    return diff[int(0.025 * resamples)], diff[int(0.975 * resamples) - 1]


def waist_phase_analysis(rows):
    """Compares volume and strength-endurance work between periods with waist up, stable or down."""
    waist = {}
    for r in read_csv("measurements.csv"):
        if r["measure"] == "WAIST" and to_date(r["date"]) and to_number(r["value"]) is not None:
            waist.setdefault(r["client_id"], {}).setdefault(to_date(r["date"]), []).append(to_number(r["value"]))
    if not waist:
        print("\nNo waist measurements: phase analysis skipped.")
        return
    waist = {c: {d: statistics.mean(v) for d, v in per_date.items()} for c, per_date in waist.items()}
    swc = 0.2 * statistics.stdev(series[min(series)] for series in waist.values())

    client_programmes = {}
    for r in rows:
        client_programmes.setdefault(r["client_id"], []).append(r)

    intervals = []
    margin = timedelta(days=MARGIN_DAYS)
    for client_id, series in waist.items():
        days = sorted(series)
        for before, after in zip(days, days[1:]):
            if not (MIN_DAYS <= (after - before).days <= MAX_DAYS):
                continue
            inside = [p for p in client_programmes.get(client_id, [])
                      if p["start_date"] and before - margin <= p["start_date"] < after - margin]
            if inside:
                intervals.append({
                    "client_id": client_id, "date_before": before, "date_after": after,
                    "waist_change_cm": series[after] - series[before],
                    "strength_endurance_pct": statistics.mean(p["pct_strength_endurance"] for p in inside),
                    "weekly_strength_sets": statistics.mean(p["weekly_strength_sets"] for p in inside)})
    write_csv("waist_phase.csv", intervals, ["client_id", "date_before", "date_after", "waist_change_cm",
                                             "strength_endurance_pct", "weekly_strength_sets"])

    print(f"\nPHASE INFERRED FROM WAIST (exploratory) - intervals: {len(intervals)}, "
          f"clients: {len({r['client_id'] for r in intervals})}, waist SWC = {swc:.2f} cm")
    print(f"   {'threshold':>9s} | {'waist up':>24s} | {'waist stable':>24s} | {'waist down':>24s}"
          f" | SE difference up-down [95% CI]")
    for threshold in WAIST_THRESHOLDS:
        limit = swc if threshold == "SWC" else threshold
        groups = {"up": {}, "stable": {}, "down": {}}
        for r in intervals:
            phase = "up" if r["waist_change_cm"] > limit else "down" if r["waist_change_cm"] < -limit else "stable"
            groups[phase].setdefault(r["client_id"], []).append(r)
        cells, se = [], {}
        for phase, per_client in groups.items():
            se[phase] = [statistics.mean(x["strength_endurance_pct"] for x in v) for v in per_client.values()]
            vol = [statistics.mean(x["weekly_strength_sets"] for x in v) for v in per_client.values()]
            cells.append(f"{len(se[phase]):3d} cl. SE {statistics.median(se[phase]):4.1f}% {statistics.median(vol):3.0f} s"
                         if se[phase] else "-")
        if len(se["up"]) >= 5 and len(se["down"]) >= 5:
            low, high = bootstrap_difference(se["up"], se["down"])
            diff = f"{statistics.median(se['up']) - statistics.median(se['down']):+.1f} [{low:+.1f}; {high:+.1f}]"
        else:
            diff = "groups too small"
        name = f"SWC {swc:.1f}" if threshold == "SWC" else f"{threshold:.1f} cm"
        print(f"   {name:>9s} | " + " | ".join(f"{c:>24s}" for c in cells) + f" | {diff}")
    print("   (cl. = clients, SE = % strength-endurance sets, s = weekly strength sets; medians per client)")


def main():
    rules = read_csv("muscle_rules.csv")
    rules.sort(key=lambda r: int(r["order"]))
    for r in rules:
        r["words"] = [normalise(w) for w in r["keywords"].split("|") if w.strip()]

    goals = {}
    for r in read_csv("client_goals.csv"):
        if to_date(r["date"]):
            goals.setdefault(r["client_id"], []).append((to_date(r["date"]), r["goal"]))
    goals = {c: sorted(v, key=lambda x: x[0]) for c, v in goals.items()}
    sex = {r["client_id"]: r["sex"] for r in read_csv("clients.csv")}

    # Collect the strength sets of every programme
    programmes = {}
    for r in read_csv("exercises.csv"):
        if r.get("table_type", "session") != "session" or r.get("layout") == "week blocks":
            continue
        sets = to_number(r["sets"])
        if not sets or not is_strength_exercise(r["exercise"], rules):
            continue
        p = programmes.setdefault(r["file"], {"client_id": r["client_id"], "start_date": to_date(r["start_date"]),
                                              "reps": [], "rest": [], "sets": 0.0, "pyramid_sets": 0.0,
                                              "per_period": {}, "se_sets": 0.0, "per_technique": {}})
        p["sets"] += sets
        # weekly sets: counted per period (phase and block), as in the volume
        for b in blocks_of(r["block"]):
            period = (r.get("phase") or "1", b)
            p["per_period"][period] = p["per_period"].get(period, 0.0) + sets
        reps = to_number(r.get("reps_per_set", ""))
        # supersets add up the reps of two exercises: not used for reps per set
        if reps and r["set_type"] in ("straight sets", "rep range", "pyramid"):
            p["reps"].append((reps, sets))
        rest = to_number(r.get("rest_s", ""))
        if rest:
            p["rest"].append((rest, sets))
        found = techniques(r)
        if found:
            p["se_sets"] += sets
        for t in found:
            p["per_technique"][t] = p["per_technique"].get(t, 0.0) + sets
        if r["set_type"] == "pyramid":
            p["pyramid_sets"] += sets

    rows = []
    for file, p in programmes.items():
        if not p["reps"]:
            continue
        rows.append({
            "client_id": p["client_id"], "sex": sex.get(p["client_id"], ""), "file": file,
            "start_date": p["start_date"], "goal": goal_on(goals, p["client_id"], p["start_date"]),
            "weekly_strength_sets": statistics.mean(p["per_period"].values()),
            "reps_per_set": weighted_mean(p["reps"]),
            "pct_sets_up_to_8_reps": 100 * sum(w for v, w in p["reps"] if v <= 8) / sum(w for _, w in p["reps"]),
            "pct_sets_12_plus_reps": 100 * sum(w for v, w in p["reps"] if v >= 12) / sum(w for _, w in p["reps"]),
            "rest_s": weighted_mean(p["rest"]),
            "pct_strength_endurance": 100 * p["se_sets"] / p["sets"],
            "pct_drop_stripping": 100 * p["per_technique"].get("drop / stripping", 0) / p["sets"],
            "pct_rest_pause": 100 * p["per_technique"].get("rest-pause", 0) / p["sets"],
            "pct_to_failure": 100 * p["per_technique"].get("to failure", 0) / p["sets"],
            "pct_superset": 100 * p["per_technique"].get("superset", 0) / p["sets"],
            "pct_pyramid": 100 * p["pyramid_sets"] / p["sets"],
        })
    columns = ["client_id", "sex", "goal", "start_date", "file", "weekly_strength_sets", "reps_per_set",
               "pct_sets_up_to_8_reps", "pct_sets_12_plus_reps", "rest_s", "pct_strength_endurance",
               "pct_drop_stripping", "pct_rest_pause", "pct_to_failure", "pct_superset", "pct_pyramid"]
    write_csv("programme_structure.csv", rows, columns)

    with_goal = [r for r in rows if r["goal"]]
    print("Programmes analysed:", len(rows), "- with a known goal:", len(with_goal),
          "- clients:", len({r["client_id"] for r in with_goal}))

    # Part A - one point per client and goal: mean of their programmes
    indicators = [("weekly_strength_sets", "weekly strength sets"), ("reps_per_set", "reps per set"),
                  ("pct_sets_up_to_8_reps", "% sets up to 8 reps"), ("pct_sets_12_plus_reps", "% sets 12+ reps"),
                  ("rest_s", "rest (s), descriptive"), ("pct_strength_endurance", "% strength-endurance sets"),
                  ("pct_drop_stripping", "  of which drop/stripping"), ("pct_rest_pause", "  of which rest-pause"),
                  ("pct_to_failure", "  of which to failure"), ("pct_superset", "  of which supersets"),
                  ("pct_pyramid", "% pyramid sets")]
    per_client = {}
    for r in with_goal:
        per_client.setdefault((r["goal"], r["client_id"]), []).append(r)
    groups = sorted({g for g, _ in per_client}, key=lambda g: (g not in MAIN_GROUPS, g))

    def client_values(group, key):
        values = []
        for (g, _), programmes_of_client in per_client.items():
            v = [p[key] for p in programmes_of_client if p[key] is not None]
            if g == group and v:
                values.append(statistics.mean(v))
        return values

    print(f"\n{'indicator (median)':28s}" + "".join(f"{g[:14]:>16s}" for g in groups))
    print(f"{'clients':28s}" + "".join(f"{sum(1 for (g, _) in per_client if g == x):16d}" for x in groups))
    for key, name in indicators:
        line = f"{name:28s}"
        for g in groups:
            values = client_values(g, key)
            line += f"{statistics.median(values):16.1f}" if values else f"{'-':>16s}"
        print(line)

    # Many programmes never use drop sets or rest-pause, so the median is 0:
    # also show how many programmes use each technique at least once
    print(f"\n{'% of programmes using it':28s}" + "".join(f"{g[:14]:>16s}" for g in groups))
    for key, name in indicators[5:10]:
        line = f"{name.strip():28s}"
        for g in groups:
            of_group = [r for r in with_goal if r["goal"] == g]
            line += f"{100 * sum(1 for r in of_group if r[key] > 0) / len(of_group):15.0f}%"
        print(line)

    a_name, b_name = MAIN_GROUPS
    print(f"\nDifference {a_name} - {b_name} (medians, 95% bootstrap CI):")
    for key, name in indicators:
        a, b = client_values(a_name, key), client_values(b_name, key)
        if len(a) >= 5 and len(b) >= 5:
            low, high = bootstrap_difference(a, b)
            print(f"   {name:28s} {statistics.median(a) - statistics.median(b):+7.1f}   [{low:+.1f}; {high:+.1f}]")

    # Part B
    waist_phase_analysis(rows)
    print("\nGroups other than", " and ".join(MAIN_GROUPS), "have few clients: do not interpret them.")


if __name__ == "__main__":
    main()
