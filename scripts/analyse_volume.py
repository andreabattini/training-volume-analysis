"""
STEP 5 - Is programme volume related to the changes clients show?

For each client:
  1. take two consecutive assessments (before and after)
  2. find the programmes started between them (the interval)
  3. compute the change in the measure and the mean weekly volume of the related muscles
Then relate volume and change with Spearman's correlation, ONE POINT PER CLIENT
(mean of their intervals), so that nobody is counted several times.
Finally, compare goal groups (stratification) to check for confounding.

Writes:
  intervals.csv     one row per interval and measure
  results.csv       one row per measure: SWC, correlation, confidence interval
  figures/*.png     one chart per measure (needs matplotlib)
"""

import csv
import random
import statistics
from datetime import date, timedelta
from pathlib import Path


# ---------------------------------------------------------------
# 1. SETTINGS
# ---------------------------------------------------------------

WORK_FOLDER = Path(__file__).resolve().parent.parent / "example_data"

# Measure -> muscles whose volume should influence it
LINKS = {
    # circumferences (mean of right and left)
    "ARM": ["Biceps", "Triceps"],
    "THIGH": ["Quadriceps", "Hamstrings", "Adductors"],
    "CHEST": ["Chest", "Back (lats)"],
    "GLUTES": ["Glutes"],
    # dynamometer peak force (mean of right and left)
    "Knee Extension": ["Quadriceps"],
    "Knee Flexion": ["Hamstrings"],
    "Hip Extension": ["Glutes"],
    "Shoulder Abduction": ["Side delts"],
    "Shoulder Flexion": ["Front delts"],
    "Shoulder Extension": ["Back (lats)"],
    # body composition -> total volume (all muscles, direct sets only)
    "BODY_MASS": ["TOTAL"],
    "MUSCLE_MASS": ["TOTAL"],
    "FAT_MASS": ["TOTAL"],
}

# A programme belongs to the interval if it starts from 3 days before the first
# assessment up to 3 days before the second one
MARGIN_DAYS = 3

# Very short or very long intervals say little
MIN_DAYS = 21
MAX_DAYS = 240

BOOTSTRAP_RESAMPLES = 2000
random.seed(1)          # same result on every run


# ---------------------------------------------------------------
# 2. HELPERS
# ---------------------------------------------------------------

def read_csv(name):
    with open(WORK_FOLDER / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def to_number(text):
    try:
        return float(str(text).replace(",", "."))
    except ValueError:
        return None


def to_date(text):
    try:
        return date.fromisoformat(text)
    except (TypeError, ValueError):
        return None


def write_csv(name, rows, columns):
    with open(WORK_FOLDER / name, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            clean = {}
            for k in columns:
                v = row.get(k, "")
                clean[k] = "" if v is None else (round(v, 3) if isinstance(v, float) else v)
            writer.writerow(clean)


def ranks(values):
    """[10, 30, 20] -> [1, 3, 2]; ties get the mean of their positions."""
    order = sorted(range(len(values)), key=lambda i: values[i])
    rank = [0.0] * len(values)
    i = 0
    while i < len(order):
        j = i
        while j + 1 < len(order) and values[order[j + 1]] == values[order[i]]:
            j += 1
        for k in range(i, j + 1):
            rank[order[k]] = (i + j) / 2 + 1
        i = j + 1
    return rank


def spearman(x, y):
    """Spearman correlation = Pearson correlation computed on the ranks."""
    if len(x) < 3:
        return None
    rx, ry = ranks(x), ranks(y)
    mx, my = statistics.mean(rx), statistics.mean(ry)
    num = sum((a - mx) * (b - my) for a, b in zip(rx, ry))
    den = (sum((a - mx) ** 2 for a in rx) * sum((b - my) ** 2 for b in ry)) ** 0.5
    return num / den if den else None


def bootstrap_ci(x, y):
    """Resample clients at random (with replacement), recompute rho: the central 95% is the CI."""
    estimates = []
    n = len(x)
    for _ in range(BOOTSTRAP_RESAMPLES):
        picked = [random.randrange(n) for _ in range(n)]
        rho = spearman([x[i] for i in picked], [y[i] for i in picked])
        if rho is not None:
            estimates.append(rho)
    if len(estimates) < 100:
        return None, None
    estimates.sort()
    return estimates[int(0.025 * len(estimates))], estimates[int(0.975 * len(estimates)) - 1]


# ---------------------------------------------------------------
# 3. DATA PREPARATION
# ---------------------------------------------------------------

def values_per_measure():
    """{(client_id, measure): {date: value}}, mean of right and left."""
    raw = {}
    for r in read_csv("measurements.csv"):
        if r["category"] not in ("circumference", "body_composition") or r["measure"] not in LINKS:
            continue
        day, value = to_date(r["date"]), to_number(r["value"])
        if day and value is not None:
            raw.setdefault((r["client_id"], r["measure"]), {}).setdefault(day, []).append(value)
    for r in read_csv("dynamometer.csv"):
        if r["movement"] not in LINKS:
            continue
        day = to_date(r["date"])
        sides = [v for v in (to_number(r["peak_R"]), to_number(r["peak_L"])) if v is not None]
        # if the same date has both the PDF report and the Word transcription, the PDF wins
        if day and sides:
            existing = raw.setdefault((r["client_id"], r["movement"]), {})
            if r["source"] == "pdf_report" or day not in existing:
                existing[day] = sides
    return {k: {d: statistics.mean(v) for d, v in days.items()} for k, days in raw.items()}


def copied_visits():
    """
    Visits where ALL values of a category (circumferences or body composition) equal the
    previous visit: the measurement was probably not repeated, only the table was copied.
    Returns {(client_id, measure, date)}.
    """
    groups = {}
    for r in read_csv("measurements.csv"):
        if r["category"] in ("circumference", "body_composition"):
            groups.setdefault((r["client_id"], r["category"]), {}).setdefault(
                to_date(r["date"]), set()).add((r["measure"], r["side"], r["value"]))
    copied = set()
    for (client_id, _), per_date in groups.items():
        days = sorted(d for d in per_date if d)
        for before, after in zip(days, days[1:]):
            if per_date[before] == per_date[after]:
                for measure, _, _ in per_date[after]:
                    copied.add((client_id, measure, after))
    return copied


def volume_per_programme():
    """{client_id: [(start_date, {muscle: mean weekly sets of the programme})]}"""
    per_period = {}
    for r in read_csv("muscle_volume.csv"):
        key = (r["client_id"], r["file"], to_date(r["start_date"]), r["phase"], r["block"])
        period = per_period.setdefault(key, {})
        period[r["muscle"]] = to_number(r["weekly_sets"]) or 0.0
        period["TOTAL"] = period.get("TOTAL", 0.0) + (to_number(r["direct_sets"]) or 0.0)

    programmes = {}
    for (client_id, file, start, _, _), muscles in per_period.items():
        programmes.setdefault((client_id, file, start), []).append(muscles)

    result = {}
    for (client_id, file, start), periods in programmes.items():
        if start is None:
            continue
        # mean over the periods of the programme (phases and blocks)
        all_muscles = {m for p in periods for m in p}
        mean = {m: statistics.mean(p.get(m, 0.0) for p in periods) for m in all_muscles}
        result.setdefault(client_id, []).append((start, mean))
    return result


def read_goals():
    """{client_id: [(date, goal)]} from client_goals.csv, if it exists."""
    if not (WORK_FOLDER / "client_goals.csv").exists():
        return {}
    goals = {}
    for r in read_csv("client_goals.csv"):
        if to_date(r["date"]):
            goals.setdefault(r["client_id"], []).append((to_date(r["date"]), r["goal"]))
    return {c: sorted(v, key=lambda x: x[0]) for c, v in goals.items()}


def goal_on(goals, client_id, day):
    """The last goal written before that date (or the first one, if all come later)."""
    items = goals.get(client_id)
    if not items:
        return ""
    valid = [g for d, g in items if d <= day and g != "unclear"]
    if valid:
        return valid[-1]
    others = [g for _, g in items if g != "unclear"]
    return others[0] if others else "unclear"


# ---------------------------------------------------------------
# 4. MAIN PROGRAMME
# ---------------------------------------------------------------

def main():
    values = values_per_measure()
    programmes = volume_per_programme()
    sex = {r["client_id"]: r["sex"] for r in read_csv("clients.csv")}
    goals = read_goals()
    copied = copied_visits()
    skipped_copies = 0

    intervals = []
    for (client_id, measure), series in sorted(values.items()):
        days = sorted(series)
        for before, after in zip(days, days[1:]):
            n_days = (after - before).days
            if not (MIN_DAYS <= n_days <= MAX_DAYS):
                continue
            if (client_id, measure, after) in copied:
                skipped_copies += 1
                continue
            margin = timedelta(days=MARGIN_DAYS)
            inside = [vol for start, vol in programmes.get(client_id, [])
                      if before - margin <= start < after - margin]
            if not inside:
                continue
            muscles = LINKS[measure]
            volume = statistics.mean(sum(v.get(m, 0.0) for m in muscles) for v in inside)
            change = series[after] - series[before]
            intervals.append({
                "client_id": client_id, "sex": sex.get(client_id, ""),
                "goal": goal_on(goals, client_id, before), "measure": measure,
                "date_before": before, "date_after": after, "days": n_days,
                "value_before": series[before], "value_after": series[after],
                "change": change, "change_per_4_weeks": change / n_days * 28,
                "weekly_volume": volume, "muscles": "+".join(muscles), "n_programmes": len(inside),
            })

    write_csv("intervals.csv", intervals,
              ["client_id", "sex", "goal", "measure", "date_before", "date_after", "days", "value_before",
               "value_after", "change", "change_per_4_weeks", "weekly_volume", "muscles", "n_programmes"])
    print("Intervals skipped because the visit was a copy of the previous one:", skipped_copies)
    print("Intervals with programmes:", len(intervals), "- clients:", len({r["client_id"] for r in intervals}))

    # SWC = 0.2 x between-client standard deviation of the first value
    results = []
    for_charts = {}
    for measure in LINKS:
        firsts = [series[min(series)] for (c, m), series in values.items() if m == measure and series]
        rows = [r for r in intervals if r["measure"] == measure]
        if len(firsts) < 5 or not rows:
            continue
        swc = 0.2 * statistics.stdev(firsts)
        beyond = sum(1 for r in rows if abs(r["change"]) > swc)

        # One point per client: mean volume and mean change per 4 weeks
        per_client = {}
        for r in rows:
            per_client.setdefault(r["client_id"], []).append(r)
        x = [statistics.mean(r["weekly_volume"] for r in rr) for rr in per_client.values()]
        y = [statistics.mean(r["change_per_4_weeks"] for r in rr) for rr in per_client.values()]
        s = [rr[0]["sex"] for rr in per_client.values()]
        rho = spearman(x, y)
        low, high = bootstrap_ci(x, y) if len(x) >= 8 else (None, None)

        row = {"measure": measure, "muscles": "+".join(LINKS[measure]), "clients": len(x),
               "intervals": len(rows), "swc": swc, "pct_intervals_beyond_swc": beyond / len(rows) * 100,
               "spearman_rho": rho, "ci95_low": low, "ci95_high": high}
        for letter in ("F", "M"):
            xs = [a for a, g in zip(x, s) if g == letter]
            ys = [b for b, g in zip(y, s) if g == letter]
            row[f"rho_{letter}"] = spearman(xs, ys) if len(xs) >= 6 else None
            row[f"clients_{letter}"] = len(xs)
        results.append(row)
        for_charts[measure] = (x, y, s, swc)

    write_csv("results.csv", results,
              ["measure", "muscles", "clients", "intervals", "swc", "pct_intervals_beyond_swc",
               "spearman_rho", "ci95_low", "ci95_high", "clients_F", "rho_F", "clients_M", "rho_M"])

    print(f"\n{'measure':22s} {'clients':>7s} {'SWC':>6s} {'%>SWC':>6s} {'rho':>6s}  95% CI")
    for r in results:
        rho = "  -  " if r["spearman_rho"] is None else f"{r['spearman_rho']:6.2f}"
        ci = "" if r["ci95_low"] is None else f"[{r['ci95_low']:.2f}; {r['ci95_high']:.2f}]"
        print(f"{r['measure']:22s} {r['clients']:7d} {r['swc']:6.2f} {r['pct_intervals_beyond_swc']:6.0f} {rho}  {ci}")

    if goals:
        compare_goals(intervals)
    draw_charts(for_charts)


def compare_goals(intervals):
    """For the main measures: typical volume and change of each goal group."""
    print("\nBy goal (one point per client; medians):")
    for measure in ("FAT_MASS", "MUSCLE_MASS", "BODY_MASS", "ARM", "THIGH"):
        per_client = {}
        for r in intervals:
            if r["measure"] == measure:
                per_client.setdefault(r["client_id"], []).append(r)
        if not per_client:
            continue
        groups = {}
        for rows in per_client.values():
            counts = {}
            for r in rows:
                counts[r["goal"] or "not stated"] = counts.get(r["goal"] or "not stated", 0) + 1
            group = max(counts, key=counts.get)
            groups.setdefault(group, []).append((
                statistics.mean(r["weekly_volume"] for r in rows),
                statistics.mean(r["change_per_4_weeks"] for r in rows)))
        print(f"\n  {measure}")
        print(f"   {'goal':24s} {'clients':>7s} {'volume':>7s} {'change/4wk':>11s}")
        for group, points in sorted(groups.items(), key=lambda x: -len(x[1])):
            print(f"   {group:24s} {len(points):7d} {statistics.median(p[0] for p in points):7.1f}"
                  f" {statistics.median(p[1] for p in points):11.2f}")


def draw_charts(for_charts):
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
    except ImportError:
        print("\nTo draw the charts install matplotlib:  pip install matplotlib")
        return
    folder = WORK_FOLDER / "figures"
    folder.mkdir(exist_ok=True)
    colours = {"F": "#C2410C", "M": "#1D4ED8", "": "#6B7280"}
    for measure, (x, y, s, swc) in for_charts.items():
        fig, ax = plt.subplots(figsize=(6, 4.2))
        ax.axhspan(-swc, swc, color="#E5E7EB", zorder=0, label="±SWC (change too small)")
        for letter, label in (("F", "women"), ("M", "men"), ("", "sex unknown")):
            xs = [a for a, g in zip(x, s) if g == letter]
            ys = [b for b, g in zip(y, s) if g == letter]
            if xs:
                ax.scatter(xs, ys, s=36, color=colours[letter], label=label, zorder=2)
        ax.axhline(0, color="#374151", linewidth=0.8)
        ax.set_xlabel("mean weekly sets (" + "+".join(LINKS[measure]) + ")")
        ax.set_ylabel("change per 4 weeks")
        ax.set_title(measure)
        ax.legend(fontsize=8, frameon=False)
        for side in ("top", "right"):
            ax.spines[side].set_visible(False)
        fig.tight_layout()
        fig.savefig(folder / f"{measure.replace(' ', '_')}.png", dpi=150)
        plt.close(fig)
    print(f"\nCharts saved in {folder}")


if __name__ == "__main__":
    main()
