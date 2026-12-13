"""
Creates SYNTHETIC data with the same structure as the real datasets, so that
compute_volume.py and analyse_volume.py can run without any real person's data.

The synthetic data reproduce the pattern found in the real data: the client's goal
drives both the training volume and the change in fat mass (a confounder).
Exercise names are Italian, as in the real programmes, so the muscle rules apply.
"""

import csv
import random
from datetime import date, timedelta
from pathlib import Path

FOLDER = Path(__file__).resolve().parent.parent / "example_data"
random.seed(42)

# goal: (sets per exercise, fat mass change in % points every 4 weeks)
GOALS = {
    "hypertrophy": (4.5, 0.25),
    "recomposition": (3.0, -1.0),
    "fat loss": (3.3, -0.9),
    "strength & performance": (3.0, -0.2),
}
# Strength-endurance techniques, written the Italian way (drop set, rest-pause, to failure)
TECHNIQUES = ["+DROP", "+2RP10''", "+Max"]
SESSIONS = {
    1: ["BACK SQUAT CON BILANCIERE", "LEG PRESS ORIZZONTALE", "LEG CURL DA SEDUTO", "LEG EXTENSION",
        "ABDUCTOR", "CALF ALLA PRESSA", "STRETCHING ISCHIOCRURALI"],
    2: ["LAT MACHINE PRESA LARGA", "SPINTE MANUBRI SU PANCA INCLINATA 30", "PULLEY CON TRIANGOLO",
        "LENTO AVANTI MANUBRI DA SEDUTO", "CURL BILANCIERE EZ", "PUSHDOWN CORDA"],
    3: ["HIPTHRUST CON BILANCIERE", "MEZZO STACCO GT CON BILANCIERE", "AFFONDI BULGARI CON MANUBRI",
        "LEG CURL DA SDRAIATO", "ADDUCTOR", "STRETCHING PIRIFORME IN QUADRUPEDIA"],
    4: ["REMATORE MANUBRIO SINGOLO", "CHEST PRESS", "ALZATE LATERALI CON MANUBRI", "REAR DELT",
        "CURL DOPPIO MANUBRIO A MARTELLO", "FRENCHPRESS DOPPIO MANUBRIO"],
}
MOVEMENTS = ["Knee Extension", "Knee Flexion", "Hip Extension", "Shoulder Abduction"]


def write(name, rows, columns):
    with open(FOLDER / name, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        for r in rows:
            writer.writerow({k: (round(v, 2) if isinstance(v, float) else r.get(k, "")) for k, v in
                             ((k, r.get(k, "")) for k in columns)})


def main():
    FOLDER.mkdir(exist_ok=True)
    measurements, exercises, clients, goals, dynamometer = [], [], [], [], []
    for n in range(1, 41):
        client_id = f"X{n:03d}"
        sex = random.choice("FM")
        goal = random.choices(list(GOALS), weights=[4, 4, 1, 1])[0]
        sets_per_exercise, fat_change = GOALS[goal]
        age = random.randint(20, 60)
        day = date(2022, 1, 10) + timedelta(days=random.randint(0, 900))
        clients.append({"client_id": client_id, "sex": sex, "age_first_assessment": age,
                        "first_assessment_date": day.isoformat(), "n_assessments": 0})

        arm = random.gauss(33 if sex == "M" else 27, 2.5)
        thigh = random.gauss(58 if sex == "M" else 55, 3)
        chest = random.gauss(100 if sex == "M" else 88, 5)
        waist = random.gauss(88 if sex == "M" else 74, 7)
        body_mass = random.gauss(80 if sex == "M" else 62, 8)
        fat = random.gauss(18 if sex == "M" else 26, 4)
        knee_ext = random.gauss(30 if sex == "M" else 22, 5)
        has_dynamometer = random.random() < 0.4

        for visit in range(1, random.randint(3, 7)):
            clients[-1]["n_assessments"] += 1
            base = {"client_id": client_id, "visit": f"{visit:02d}", "date": day.isoformat(),
                    "date_source": "header", "sex": sex, "age": age,
                    "file": f"{client_id}_assessment_V{visit:02d}.docx"}
            measurements.append({**base, "category": "circumference", "measure": "WAIST", "side": "-",
                                 "value": round((waist + random.gauss(0, 0.4)) * 2) / 2, "unit": "cm"})
            for measure, value in (("ARM", arm), ("THIGH", thigh), ("CHEST", chest)):
                for side in "RL":
                    measurements.append({**base, "category": "circumference", "measure": measure, "side": side,
                                         "value": round((value + random.gauss(0, 0.3)) * 2) / 2, "unit": "cm"})
            for measure, value, unit in (("BODY_MASS", body_mass, "kg"), ("FAT_MASS", fat, "%"),
                                         ("MUSCLE_MASS", 70 - fat + random.gauss(0, 0.5), "%")):
                measurements.append({**base, "category": "body_composition", "measure": measure, "side": "-",
                                     "value": round(value, 1), "unit": unit})
            goals.append({"client_id": client_id, "date": day.isoformat(), "goal": goal})
            if has_dynamometer:
                for movement in MOVEMENTS:
                    peak_r = knee_ext * random.uniform(0.6, 1.1)
                    peak_l = peak_r * random.uniform(0.85, 1.15)
                    dynamometer.append({"client_id": client_id, "visit": f"{visit:02d}", "date": day.isoformat(),
                                        "date_source": "report", "source": "pdf_report", "movement": movement,
                                        "mean_R": peak_r * 0.85, "mean_L": peak_l * 0.85,
                                        "peak_R": peak_r, "peak_L": peak_l,
                                        "difference_kg": abs(peak_r - peak_l),
                                        "asymmetry_pct": abs(peak_r - peak_l) / ((peak_r + peak_l) / 2) * 100,
                                        "file": f"{client_id}_dynamometer_V{visit:02d}.pdf"})

            # programme starting one week after the assessment
            start = day + timedelta(days=7)
            file = f"{client_id}_programme_V{visit:02d}.docx"
            weeks = random.randint(8, 16)
            fat_step = fat_change * weeks / 4 + random.gauss(0, 0.8)
            # strength-endurance work is a bit more frequent when the waist is going up (surplus)
            technique_chance = 0.12 + (0.08 if fat_step > 0 else 0.0)
            for session, names in SESSIONS.items():
                for order, exercise in enumerate(names, start=1):
                    stretch = exercise.startswith("STRETCHING")
                    sets = 2 if stretch else max(2, round(random.gauss(sets_per_exercise, 0.6)))
                    reps = 60 if stretch else random.choice([8, 10, 12])
                    technique = "" if stretch or random.random() > technique_chance else random.choice(TECHNIQUES)
                    exercises.append({
                        "client_id": client_id, "visit": f"{visit:02d}", "start_date": start.isoformat(),
                        "date_source": "header", "weeks": 8, "layout": "sessions", "table_type": "session",
                        "phase": 1, "session": session, "block": "1", "order": order, "exercise": exercise,
                        "sets_reps_text": f"{sets}x{reps}''" if stretch else f"{sets}x{reps}{technique}",
                        "set_type": "timed" if stretch else "straight sets", "sets": sets,
                        "reps_per_set": "" if stretch else reps, "total_reps": "" if stretch else sets * reps,
                        "tempo": "21X1", "rest_s": 90, "file": file,
                    })

            # next assessment after 8-16 weeks
            day = day + timedelta(weeks=weeks)
            arm += random.gauss(0.05, 0.6)
            thigh += random.gauss(0.05, 0.8)
            chest += random.gauss(0, 1.5)
            fat += fat_step
            waist += fat_step * 0.9 + random.gauss(0, 0.5)
            body_mass += random.gauss(0, 1)
            knee_ext += random.gauss(0.5, 1.5)

    write("measurements.csv", measurements, ["client_id", "visit", "date", "date_source", "sex", "age",
                                             "category", "measure", "side", "value", "unit", "file"])
    write("exercises.csv", exercises, ["client_id", "visit", "start_date", "date_source", "weeks", "layout",
                                       "table_type", "phase", "session", "block", "order", "exercise",
                                       "sets_reps_text", "set_type", "sets", "reps_per_set", "total_reps",
                                       "tempo", "rest_s", "file"])
    write("clients.csv", clients, ["client_id", "sex", "age_first_assessment", "first_assessment_date",
                                   "n_assessments"])
    write("client_goals.csv", goals, ["client_id", "date", "goal"])
    write("dynamometer.csv", dynamometer, ["client_id", "visit", "date", "date_source", "source", "movement",
                                           "mean_R", "mean_L", "peak_R", "peak_L", "difference_kg",
                                           "asymmetry_pct", "file"])
    print("Synthetic data written to", FOLDER)


if __name__ == "__main__":
    main()
