"""
STEP 2 - Extract the data from the anonymised files

Reads the files listed in file_index.csv and writes five CSV tables to the work folder:

  1. measurements.csv      circumferences, body composition, mobility scores
  2. dynamometer.csv       mean and peak force, right/left, for each movement
  3. exercises.csv         one row for every exercise of every training programme
  4. sessions.csv          totals per session (sets, reps, time under tension, density)
  5. extraction_log.csv    every correction, doubt or skipped file

The source documents are in Italian, so the text the script looks for inside them
(table headers, labels such as "ALLENAMENTO 1", "SETTIMANE") stays in Italian.
Everything the script writes is in English.

It never modifies the source files: it only reads them.
"""

import csv
import re
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader


# ---------------------------------------------------------------
# 1. SETTINGS
# ---------------------------------------------------------------

# Work folder: by default the example data of the repository.
# For your own data write the path, e.g. Path(r"C:\Users\Name\Desktop\client_project")
WORK_FOLDER = Path(__file__).resolve().parent.parent / "example_data"
FILES_FOLDER = WORK_FOLDER / "anonymised_clients"

# Files never to read (anonymised name, e.g. "C009_other_word_V00.docx").
# Usually not needed: only numbers from recognised tables are read,
# so free-text medical histories are skipped automatically.
FILES_TO_EXCLUDE = []

# Italian labels in the source documents -> English names in the dataset
MEASURE_NAMES = {
    "BRACCIO": "ARM", "COSCIA": "THIGH", "GAMBA": "THIGH", "TORACE": "CHEST", "VITA": "WAIST",
    "FIANCHI": "HIPS", "GLUTEI": "GLUTES", "POLPACCIO": "CALF",
    "PESO": "BODY_MASS", "MASSA GRASSA": "FAT_MASS", "MASSA MUSCOLARE": "MUSCLE_MASS",
    "MASSA OSSEA": "BONE_MASS", "ACQUA CORPOREA": "BODY_WATER",
}
JOINTS = {"Spalla": "Shoulder", "Anca": "Hip", "Ginocchio": "Knee", "Gomito": "Elbow",
          "Caviglia": "Ankle", "Polso": "Wrist", "Tronco": "Trunk", "Collo": "Neck"}
ACTIONS = {"abduzione": "Abduction", "adduzione": "Adduction", "flessione": "Flexion",
           "estensione": "Extension", "intrarotazione": "Internal Rotation",
           "extrarotazione": "External Rotation"}

# Plausible values: anything outside these limits is logged
LIMITS = {
    "ARM": (15, 60), "THIGH": (30, 95), "CHEST": (60, 170), "WAIST": (45, 170), "HIPS": (60, 180),
    "GLUTES": (60, 180), "CALF": (20, 60), "BODY_MASS": (30, 220), "FAT_MASS": (3, 65),
    "MUSCLE_MASS": (15, 75), "BONE_MASS": (0.5, 12), "BODY_WATER": (20, 80),
    "MOBILITY": (0, 3), "FORCE": (0.5, 150),
}


# ---------------------------------------------------------------
# 2. HELPERS
# ---------------------------------------------------------------

log = []


def note(file, problem, detail=""):
    log.append({"file": file, "problem": problem, "detail": detail})


def to_number(text):
    """'64,95' -> 64.95 ; '' -> None"""
    try:
        return float(str(text).replace(",", "."))
    except ValueError:
        return None


def header_text(document):
    """All the text of the Word headers (where the date is written)."""
    pieces = []
    seen = set()
    for section in document.sections:
        for part in (section.header, section.first_page_header, section.even_page_header):
            element = part._element
            if id(element) in seen:
                continue
            seen.add(id(element))
            pieces += [t.text for t in element.iter(qn("w:t")) if t.text]
    return " ".join(pieces)


def italian_date(text):
    """Finds dd/mm/yyyy, even with spaces inside ('1 7 /0 6 /2023')."""
    compact = re.sub(r"\s+", "", text)
    found = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4}|\d{2})(?!\d)", compact)
    if not found:
        return None
    d, m, y = (int(x) for x in found.groups())
    if y < 100:
        y += 2000
    try:
        return datetime(y, m, d).date()
    except ValueError:
        return None


def us_date(text):
    """The dynamometer app writes month/day/year: '6/09/22' = 9 June 2022."""
    found = re.search(r"Test\s*Summary\s*(\d{1,2})/(\d{1,2})/(\d{2,4})", text)
    if not found:
        return None
    m, d, y = (int(x) for x in found.groups())
    if y < 100:
        y += 2000
    try:
        return datetime(y, m, d).date()
    except ValueError:
        return None


def fallback_date(index_row):
    try:
        return datetime.strptime(index_row["original_modified"], "%Y-%m-%d %H:%M").date()
    except (ValueError, KeyError):
        return None


def recognised_tables(document):
    """Groups the tables by type, looking at their first cell (Italian headers)."""
    groups = {"exercises": [], "circumferences": [], "composition": [], "tests": []}
    for table in document.tables:
        if not table.rows:
            continue
        first = table.rows[0].cells[0].text.strip().upper()
        if first.startswith("ESERCIZIO"):
            groups["exercises"].append(table)
        elif first.startswith(("CIRCONFERENZ", "DIAMETRO")):
            groups["circumferences"].append(table)
        elif first.startswith("PARAMETR"):
            groups["composition"].append(table)
        elif first == "TEST":
            groups["tests"].append(table)
    return groups


def english_measure(italian_label):
    for italian, english in MEASURE_NAMES.items():
        if italian_label.startswith(italian):
            return english
    return italian_label


def visit_value(cell_text, measure, file):
    """
    In the assessment sheets each cell holds the values of previous visits followed
    by the new one: '64.45  63.4' -> the value of this visit is 63.4.
    Obvious typos are fixed and logged.
    """
    text = cell_text.replace(",", ".")
    text = re.sub(r"(?i)\b(cm|kg)\b|%", " ", text).strip()
    if not text or text in ("/", "//", "-"):
        return None

    # Typo such as '6-67' (dash instead of decimal point)
    for typo in re.findall(r"\d+-\d+", text):
        fixed = typo.replace("-", ".")
        note(file, "typo fixed", f"{measure}: '{typo}' -> {fixed}")
        text = text.replace(typo, fixed)

    values = re.findall(r"\d+(?:\.\d+)?", text)
    if not values:
        note(file, "unreadable value", f"{measure}: '{cell_text.strip()}'")
        return None
    value = float(values[-1])

    if measure in LIMITS:
        low, high = LIMITS[measure]
        if not (low <= value <= high):
            note(file, "value out of range, to check", f"{measure}: {value} (expected {low}-{high})")
    return value


# ---------------------------------------------------------------
# 3. ASSESSMENT SHEETS (Word)
# ---------------------------------------------------------------

def sex_and_age(document):
    """
    The assessment text boxes contain 'SESSO' (sex), 'M' or 'F', and the age
    (sometimes written with spaces: '2 2' = 22). Free text (goals, health issues,
    progress notes) is NOT read: it contains health data.
    """
    boxes = []
    for box in document.element.body.iter(qn("w:txbxContent")):
        text = re.sub(r"\s+", " ", " ".join(t.text or "" for t in box.iter(qn("w:t")))).strip()
        if text:
            boxes.append(text)
    if not any(b.upper() == "SESSO" for b in boxes):
        return None, None
    sex = next((b.upper() for b in boxes if b.upper() in ("M", "F")), None)
    age = None
    for b in boxes:
        compact = b.replace(" ", "")
        if re.fullmatch(r"\d{1,2}", compact) and 10 <= int(compact) <= 99:
            age = int(compact)
            break
    return sex, age


def read_assessment(document, info, measurement_rows, dynamometer_rows):
    file = info["file"]
    sex, age = sex_and_age(document)
    info["sex"], info["age"] = sex, age
    base = {"client_id": info["client_id"], "visit": info["visit"], "date": info["date"],
            "date_source": info["date_source"], "file": file, "sex": sex or "", "age": age}
    groups = recognised_tables(document)

    # 3a. Circumferences: column 1 = right, column 2 = left
    for table in groups["circumferences"]:
        for row in table.rows[1:]:
            cells = row.cells
            label = re.sub(r"\s+", " ", cells[0].text).strip().upper()
            if not label:
                continue
            measure = english_measure(label)
            sides = [("-", cells[1])] if len(cells) == 2 else [("R", cells[1]), ("L", cells[2])]
            for side, cell in sides:
                value = visit_value(cell.text, measure, file)
                if value is not None:
                    measurement_rows.append({**base, "category": "circumference", "measure": measure,
                                             "side": side, "value": value, "unit": "cm"})

    # 3b. Body composition (bioimpedance)
    for table in groups["composition"]:
        for row in table.rows[1:]:
            label = row.cells[0].text.strip().upper()
            if not label:
                continue
            unit = "%" if "%" in label else "kg"
            measure = english_measure(re.sub(r"\s*(%|KG|\(KG\))\s*$", "", label).strip())
            value = visit_value(row.cells[-1].text, measure, file)
            if value is not None:
                measurement_rows.append({**base, "category": "body_composition", "measure": measure,
                                         "side": "-", "value": value, "unit": unit})

    # 3c. TEST tables: mobility (3 columns) and transcribed dynamometer values (4 columns)
    for table in groups["tests"]:
        n_columns = len(table.rows[0].cells)
        for row in table.rows[1:]:
            cells = row.cells
            name = cells[0].text.replace("*", "").strip().upper()
            if not name:
                continue
            if n_columns == 3:
                value = visit_value(cells[1].text, "MOBILITY", file)
                if value is not None:
                    measurement_rows.append({**base, "category": "mobility", "measure": name,
                                             "side": "-", "value": value, "unit": "score 0-3"})
            else:
                right = visit_value(cells[1].text, "FORCE", file)
                left = visit_value(cells[2].text, "FORCE", file)
                if right is None and left is None:
                    continue
                words = name.title().split()          # 'ESTENSIONE ANCA' -> 'Hip Extension'
                movement = english_movement(words[1], words[0]) if len(words) == 2 else name.title()
                dynamometer_rows.append(dynamometer_row(info, "word_sheet", movement,
                                                        None, None, right, left))


# ---------------------------------------------------------------
# 4. DYNAMOMETER REPORTS (PDF)
# ---------------------------------------------------------------

MOVEMENT = re.compile(
    r"(Spalla|Anca|Ginocchio|Gomito|Caviglia|Polso|Tronco|Collo)\s+"
    r"(Abduzione|Adduzione|Flessione|Estensione|Intrarotazione|Extrarotazione)")
PIECE = re.compile(r"(Average\s*values|Forza\s*massima)|(Destra|Sinistra)\s*(\d+,\d+)\s*kg", re.I)


def english_movement(joint, action):
    """'Anca', 'Estensione' -> 'Hip Extension'"""
    return f"{JOINTS.get(joint.title(), joint.title())} {ACTIONS.get(action.lower(), action.title())}"


def dynamometer_row(info, source, movement, mean_r, mean_l, peak_r, peak_l):
    difference = asymmetry = None
    if peak_r is not None and peak_l is not None and (peak_r + peak_l) > 0:
        difference = round(abs(peak_r - peak_l), 2)
        # same formula as the app: difference / mean of the two sides
        asymmetry = round(difference / ((peak_r + peak_l) / 2) * 100, 2)
    return {"client_id": info["client_id"], "visit": info["visit"], "date": info["date"],
            "date_source": info["date_source"], "file": info["file"], "source": source,
            "movement": movement, "mean_R": mean_r, "mean_L": mean_l, "peak_R": peak_r,
            "peak_L": peak_l, "difference_kg": difference, "asymmetry_pct": asymmetry}


def read_dynamometer(text, info, dynamometer_rows):
    file = info["file"]
    results = {}
    order = []
    movement = None
    section = None
    positions = [(m.start(), "movement", m) for m in MOVEMENT.finditer(text)]
    positions += [(m.start(), "piece", m) for m in PIECE.finditer(text)]
    for _, kind, m in sorted(positions, key=lambda x: x[0]):
        if kind == "movement":
            movement = english_movement(m.group(1), m.group(2))
            if movement not in results:
                results[movement] = {"mean": {"R": [], "L": []}, "peak": {"R": [], "L": []}}
                order.append(movement)
            section = None
        elif m.group(1):
            section = "peak" if "massima" in m.group(1).lower() else "mean"
        elif movement and section:
            side = "R" if m.group(2).lower() == "destra" else "L"
            results[movement][section][side].append(to_number(m.group(3)))

    if not order:
        note(file, "no movement found in the PDF")
        return
    for mov in order:
        values = {}
        for side in ("R", "L"):
            peaks = results[mov]["peak"][side]
            means = results[mov]["mean"][side]
            # Repeated trial: keep the best one (highest peak)
            # and the highest mean that does not exceed it
            peak = max(peaks) if peaks else None
            valid = [m for m in means if peak is None or m <= peak]
            values[("mean", side)] = max(valid) if valid else None
            values[("peak", side)] = peak
            if len(peaks) > 1 or len(means) > 1:
                note(file, "repeated trial, best one kept", f"{mov} {side}: means {means}, peaks {peaks}")
        row = dynamometer_row(info, "pdf_report", mov, values[("mean", "R")], values[("mean", "L")],
                              values[("peak", "R")], values[("peak", "L")])
        if row["asymmetry_pct"] is not None and row["asymmetry_pct"] > 50:
            note(file, "very high asymmetry, possible trial error", f"{mov}: {row['asymmetry_pct']}%")
        dynamometer_rows.append(row)


# ---------------------------------------------------------------
# 5. TRAINING PROGRAMMES
# ---------------------------------------------------------------

def parse_sets_reps(text, circuit_rounds=None):
    """
    Turns the way a programme is written into numbers.
    '4x8/10'           -> 4 sets of 9 reps (middle of the range)
    '12-10-8-6'        -> 4 sets, 36 total reps (pyramid)
    '3x10+10'          -> superset: 3 sets of 20 reps
    '2x60'' per parte' -> 2 timed sets of 60 seconds
    """
    result = {"sets": None, "reps_per_set": None, "total_reps": None, "seconds_per_set": None,
              "set_type": "not parsed", "per_side": "", "set_notes": ""}
    t = text.strip().lower()
    if not t:
        return result
    t = t.replace("’’", '"').replace("''", '"').replace("”", '"').replace("″", '"')
    t = t.replace("–", "-").replace("—", "-")
    t = re.sub(r"x\s*serie\s*21", "x21", t)                    # '3xSerie21' = 3 sets of 21
    side = re.search(r"per\s+(gamba|braccio|parte|lato)", t)   # per leg / arm / side
    if side:
        result["per_side"] = {"gamba": "leg", "braccio": "arm"}.get(side.group(1), "side")
    if "rpm" in t or "\n" in t or re.search(r"\bmin\b|minut|cardio|hiit|tabata|liss|camminata|corsa|round", t):
        result["set_type"] = "cardio or free text"
        return result

    notes = []

    # '3xMax', '2xMAX per gamba', '3xMax+15': sets known, reps to failure
    failure = re.match(r"\s*(\d+)(?:\s*/\s*(\d+))?\s*x\s*max", t)
    if failure:
        sets = int(failure.group(1))
        if failure.group(2):
            sets = (sets + int(failure.group(2))) / 2
        if "+" in t:
            notes.append("superset")
        result.update(sets=sets, set_type="to failure (max)", set_notes="; ".join(notes))
        return result

    # '4 cicli completi', '4 giri di ognuna' (laps of drills)
    laps = re.match(r"\s*(\d+)\s*(cicli|giri)", t)
    if laps:
        result.update(sets=int(laps.group(1)), set_type="laps / drills")
        return result

    # Inside a circuit: 'x12' or 'x40"' -> sets = circuit rounds.
    # If the rounds are not written, reps are known but sets are not.
    no_sets = re.match(r"\s*x\s*(\d|max)", t)
    in_circuit = bool(circuit_rounds and no_sets)
    rounds_unknown = bool(no_sets and not circuit_rounds)
    if no_sets:
        if "max" in t[:6]:
            result.update(sets=circuit_rounds, set_type="to failure (max)", set_notes="circuit")
            return result
        t = "1" + t.strip()          # 'x12' becomes '1x12', then sets = circuit rounds
        notes.append("circuit" if in_circuit else "circuit, rounds not stated")

    fixed = re.match(r"\s*(\d+)(?:\s*/\s*(\d+))?\s*x\s*(\d+)(?:\s*/\s*(\d+))?\s*(\")?", t)
    pyramid = re.match(r"\s*(\d+(?:/\d+)?(?:\s*-\s*\d+(?:/\d+)?)+)", t)
    if fixed:
        sets = int(fixed.group(1))
        if fixed.group(2):                       # '2/3x10' = 2 or 3 sets -> 2.5
            sets = (sets + int(fixed.group(2))) / 2
            notes.append("variable number of sets")
        low = int(fixed.group(3))
        high = int(fixed.group(4)) if fixed.group(4) else low
        rest = t[fixed.end():]
        if fixed.group(5):                       # '2x60"' = timed
            if in_circuit:
                sets = circuit_rounds
            if rounds_unknown:
                sets = None
            result.update(sets=sets, seconds_per_set=(low + high) / 2, set_type="timed",
                          set_notes="; ".join(notes))
            return result
        reps = (low + high) / 2
        kind = "rep range" if high != low else "straight sets"
    elif pyramid:
        # '8/9-8-7/8' -> [8.5, 8, 7.5]
        values = [sum(int(n) for n in piece.split("/")) / len(piece.split("/"))
                  for piece in re.findall(r"\d+(?:/\d+)?", pyramid.group(1))]
        sets, reps = len(values), sum(values) / len(values)
        rest = t[pyramid.end():]
        kind = "pyramid"
    else:
        return result

    extra_seconds = 0
    for piece in re.findall(r"\+\s*([^+]+)", rest):
        piece = piece.strip()
        if "rp" in piece:
            notes.append("rest-pause")
        elif "max" in piece:
            notes.append("to failure")
        elif re.match(r"\d+\s*\"", piece):
            sec = int(re.match(r"\d+", piece).group())
            if "rest" in piece:
                notes.append(f"intra-set rest {sec}s")
            else:
                extra_seconds += sec
                notes.append(f"isometric hold {sec}s")
        elif re.match(r"\d+", piece):
            reps += int(re.match(r"\d+", piece).group())
            kind = "superset"
    if " / " in t:
        notes.append("several variants: only the first counted")
    if in_circuit:
        sets = circuit_rounds
    if rounds_unknown:
        result.update(reps_per_set=round(reps, 1), set_type=kind, set_notes="; ".join(notes))
        return result

    result.update(sets=sets, reps_per_set=round(reps, 1), total_reps=round(sets * reps, 1),
                  seconds_per_set=extra_seconds or None, set_type=kind, set_notes="; ".join(notes))
    return result


def seconds_per_rep(tempo):
    """'21X1' -> 2+1+1+1 = 5 seconds (X = explosive, about 1 second)."""
    code = re.sub(r"\s+", "", tempo.upper())
    if not re.fullmatch(r"[0-9X]{4}", code):
        return None
    return sum(1 if c == "X" else int(c) for c in code)


def rest_seconds(rest):
    t = rest.replace("’’", '"').replace("''", '"').replace("”", '"')
    sec = re.match(r"\s*(\d+)\s*\"", t)
    if sec:
        return int(sec.group(1))
    minutes = re.match(r"\s*(\d+)\s*[’']", t)
    if minutes:
        return int(minutes.group(1)) * 60
    return None


def percent_1rm(instructions):
    found = re.search(r"(\d{2})(?:\s*/\s*(\d{2}))?\s*%\s*1\s*RM", instructions, re.I)
    if not found:
        return None
    a = int(found.group(1))
    b = int(found.group(2)) if found.group(2) else a
    return (a + b) / 2


def table_titles(document):
    """
    Text boxes used as table titles, in order: 'ALLENAMENTO 1' (session 1),
    'ALLENAMENTO 3 bis', 'ESERCIZI POSTURALI' (postural work), 'ADDOME' (abs)...
    Long notes ('ADDOME 2 volte a settimana: plank...') are not titles.
    """
    titles = []
    for box in document.element.body.iter(qn("w:txbxContent")):
        # Word stores each text box twice (new version + 'Fallback' copy): read the new one only
        if any(ancestor.tag.endswith("}Fallback") for ancestor in box.iterancestors()):
            continue
        text = re.sub(r"\s+", " ", " ".join(t.text or "" for t in box.iter(qn("w:t")))).strip()
        upper = text.upper()
        if len(text) <= 45 and re.match(r"(ALLENAMENTO|ESERCIZI POSTURALI|POSTURAL|ADDOM|CARDIO|CIRCUITO|"
                                        r"RISCALDAMENTO|DEFATICAMENTO|A ?TTIVIT)", upper):
            titles.append(upper)
    return titles


def table_type(title):
    if "EXTRA" in title or "FUORI SEDE" in title:
        return "extra (optional)"
    if re.search(r"\bBIS\b", title):
        return "alternative (rotating)"
    if title.startswith("ALLENAMENTO"):
        return "session"
    if title.startswith("CIRCUITO"):
        return "circuit (frequency not stated)"
    return "complementary"          # postural work, abs, cardio, warm-up


def read_programme(document, info, exercise_rows):
    header = header_text(document)
    weeks = re.search(r"(\d+)\s*SETTIMAN", header.upper())       # '8 SETTIMANE' = 8 weeks
    weeks = int(weeks.group(1)) if weeks else None

    # Body text boxes: 'ALLENAMENTO 1' (sessions) or 'SETTIMANE 1-2-3' (week blocks)
    boxes = " ".join(t.text or "" for box in document.element.body.iter(qn("w:txbxContent"))
                     for t in box.iter(qn("w:t")))
    layout = "sessions"
    if re.search(r"SETTIMAN", boxes.upper()) and not re.search(r"ALLENAMENTO", boxes.upper()):
        layout = "week blocks"
        note(info["file"], "tables split by weeks, not sessions: 'session' = block of weeks")

    tables = recognised_tables(document)["exercises"]
    titles = table_titles(document)
    if len(titles) != len(tables):
        # Some boxes are notes, not titles. Attempts in order: drop titles ending with ':'
        # (notes without a table), then cardio notes, finally keep only 'ALLENAMENTO ...'
        attempts = [
            [x for x in titles if not x.endswith(":")],
            [x for x in titles if not x.endswith(":") and not re.match(r"(A ?TTIVIT|CARDIO)", x)],
            [x for x in titles if x.startswith("ALLENAMENTO")],
        ]
        for attempt in attempts:
            if len(attempt) == len(tables):
                titles = attempt
                break
    if len(titles) != len(tables):
        if titles:
            note(info["file"], "table titles not aligned: every table counted as a session",
                 f"{len(tables)} tables, {len(titles)} titles")
        titles = [f"ALLENAMENTO {i}" for i in range(1, len(tables) + 1)]

    # Phase: when a session already seen appears again (a second 'ALLENAMENTO 1'),
    # a new phase starts (week 2, part B, ...)
    phase = 1
    sessions_seen = set()
    start = len(exercise_rows)

    for n_table, (table, title) in enumerate(zip(tables, titles), start=1):
        kind = table_type(title)
        number = re.search(r"ALLENAMENTO\s*(\d+)", title)
        if kind == "session" and number:
            session = int(number.group(1))
            if session in sessions_seen:
                phase += 1
                sessions_seen = set()
            sessions_seen.add(session)
        else:
            session = n_table

        headers = [c.text.strip().upper() for c in table.rows[0].cells]
        column = {name: i for i, name in enumerate(headers)}
        table_rows = []
        previous = None
        order = 0
        circuit_rounds = None
        for row in table.rows[1:]:
            cells = [c.text.strip() for c in row.cells]
            exercise = re.sub(r"\s*\n\s*", " ", cells[0]).upper()
            if not exercise:
                continue
            # Title row 'CIRCUITO DA RIPETERE 3/4 VOLTE' (repeat 3-4 times): not an exercise
            circuit = re.search(r"RIPETERE[^0-9]{0,30}?(\d+)(?:\s*[/-]\s*(\d+))?\s*VOLTE", exercise)
            if circuit:
                a = int(circuit.group(1))
                b = int(circuit.group(2)) if circuit.group(2) else a
                circuit_rounds = (a + b) / 2
                continue
            # Same exercise on the next row = next block (e.g. weeks 5-8)
            if exercise == previous and table_rows:
                block = table_rows[-1]["block"] + 1
            else:
                block = 1
                order += 1
            previous = exercise

            def cell(name):
                i = column.get(name)
                return cells[i] if i is not None and i < len(cells) else ""

            sets_reps = parse_sets_reps(cell("SETS & REPS"), circuit_rounds)
            sec_rep = seconds_per_rep(cell("TUT"))
            if sets_reps["set_type"] == "timed":
                tut_set = sets_reps["seconds_per_set"]
            elif sec_rep and sets_reps["reps_per_set"]:
                tut_set = sec_rep * sets_reps["reps_per_set"] + (sets_reps["seconds_per_set"] or 0)
            else:
                tut_set = None
            if sets_reps["set_type"] == "not parsed" and cell("SETS & REPS"):
                note(info["file"], "sets/reps not parsed",
                     f"table {n_table}, {exercise[:40]}: '{cell('SETS & REPS')}'")

            table_rows.append({
                "client_id": info["client_id"], "visit": info["visit"], "start_date": info["date"],
                "date_source": info["date_source"], "file": info["file"], "weeks": weeks,
                "layout": layout, "table_type": kind, "phase": phase,
                "session": session, "block": block, "order": order, "exercise": exercise,
                "sets_reps_text": cell("SETS & REPS").replace("\n", " "),
                **sets_reps,
                "tempo": cell("TUT"), "seconds_per_rep": sec_rep,
                "tut_per_set_s": round(tut_set, 1) if tut_set else None,
                "rest_s": rest_seconds(cell("REST")),
                "pct_1rm": percent_1rm(cell("INDICAZIONI")),
                "kg": cell("KG") if cell("KG") not in ("//", "/") else "",
            })

        # If the table has several blocks, exercises written once apply to all of them:
        # block '1-3' = blocks 1 to 3
        last = max((r["block"] for r in table_rows), default=1)
        for r in table_rows:
            if last > 1 and len([x for x in table_rows if x["order"] == r["order"]]) == 1:
                r["block"] = f"1-{last}"
            else:
                r["block"] = str(r["block"])
        exercise_rows.extend(table_rows)

    # A "phase" with fewer sessions than the first one (e.g. 'ALLENAMENTO 4' written twice)
    # is not a new week but an alternative version of that session
    mine = exercise_rows[start:]
    sessions_per_phase = {}
    for r in mine:
        if r["table_type"] == "session":
            sessions_per_phase.setdefault(r["phase"], set()).add(r["session"])
    first = len(sessions_per_phase.get(1, ()))
    for r in mine:
        if r["phase"] > 1 and len(sessions_per_phase.get(r["phase"], ())) < first:
            r["table_type"] = "alternative (rotating)"
            r["phase"] = 1


def blocks_of(block):
    """'2' -> ['2'] ; '1-3' -> ['1', '2', '3']"""
    if "-" in str(block):
        a, b = str(block).split("-")
        return [str(i) for i in range(int(a), int(b) + 1)]
    return [str(block)]


def summarise_sessions(exercise_rows):
    """Totals per programme, phase, session and block."""
    groups = {}
    for r in exercise_rows:
        for b in blocks_of(r["block"]):
            key = (r["client_id"], r["visit"], r["file"], r["phase"], r["session"], b)
            groups.setdefault(key, []).append(r)

    sessions = []
    for (client_id, visit, file, phase, session, block), rows in groups.items():
        work = rest = 0
        total_sets = total_reps = 0
        without_tut = sum(1 for r in rows if r["sets"] and not r["tut_per_set_s"])
        for r in rows:
            sets = r["sets"] or 0
            total_sets += sets
            total_reps += r["total_reps"] or 0
            work += sets * (r["tut_per_set_s"] or 0)
            rest += sets * (r["rest_s"] or 0)
        # density = time under tension / (tension + rest); only if every exercise has a tempo
        density = round(work / (work + rest), 3) if (work + rest) and not without_tut else None
        sessions.append({
            "client_id": client_id, "visit": visit, "file": file,
            "start_date": rows[0]["start_date"], "weeks": rows[0]["weeks"],
            "table_type": rows[0]["table_type"], "phase": phase, "session": session, "block": block,
            "n_exercises": len(rows), "exercises_without_tempo": without_tut,
            "total_sets": total_sets, "total_reps": round(total_reps, 1),
            "total_tut_min": round(work / 60, 1), "total_rest_min": round(rest / 60, 1),
            "density": density,
        })
    return sessions


# ---------------------------------------------------------------
# 6. MAIN PROGRAMME
# ---------------------------------------------------------------

def write_csv(name, rows, columns):
    with open(WORK_FOLDER / name, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        for row in rows:
            clean = {}
            for k in columns:
                v = row.get(k)
                clean[k] = "" if v is None else (f"{v:g}" if isinstance(v, float) else v)
            writer.writerow(clean)


def read_date_fixes():
    """Reads dates_to_fix.csv: dates written by hand in the fixed_date column (dd/mm/yyyy)."""
    path = WORK_FOLDER / "dates_to_fix.csv"
    fixes = {}
    if not path.exists():
        return fixes
    with open(path, encoding="utf-8") as f:
        for row in csv.DictReader(f):
            day = italian_date(row.get("fixed_date", "") or "")
            if day:
                fixes[row["file"]] = day
    return fixes


def drop_copied_visits(measurement_rows):
    """A visit with the same date and values as the previous one is a copy: drop it."""
    per_file = {}
    for r in measurement_rows:
        per_file.setdefault((r["client_id"], r["visit"], r["file"]), []).append(r)
    copies = set()
    previous = {}
    for (client_id, visit, file), rows in sorted(per_file.items()):
        fingerprint = (rows[0]["date"], sorted((r["measure"], r["side"], r["value"]) for r in rows))
        if previous.get(client_id) == fingerprint:
            copies.add(file)
            note(file, "identical copy of the previous visit, removed")
        previous[client_id] = fingerprint
    return [r for r in measurement_rows if r["file"] not in copies]


def main():
    with open(WORK_FOLDER / "file_index.csv", encoding="utf-8") as f:
        index = list(csv.DictReader(f))
    print("Files in the index:", len(index))
    fixes = read_date_fixes()
    print("Dates fixed by hand:", len(fixes))

    measurement_rows, dynamometer_rows, exercise_rows = [], [], []
    demographics = []
    n_read = 0

    for entry in index:
        name = entry["anonymised_file"]
        path = FILES_FOLDER / entry["client_id"] / name
        if name in FILES_TO_EXCLUDE:
            note(name, "excluded (free text / medical history)")
            continue
        if not path.exists():
            note(name, "file not found")
            continue

        info = {"client_id": entry["client_id"], "visit": entry["visit"], "file": name}
        fallback = fallback_date(entry)
        try:
            if path.suffix == ".pdf":
                text = " ".join(p.extract_text() or "" for p in PdfReader(path).pages)
                if "Forza massima" not in text and "Test Summary" not in text:
                    note(name, "PDF skipped (not a dynamometer report)")
                    continue
                day = us_date(text)
                info["date"], info["date_source"] = (day, "report") if day else (fallback, "file date, to check")
                if name in fixes:
                    info["date"], info["date_source"] = fixes[name], "fixed by hand"
                read_dynamometer(text, info, dynamometer_rows)
            else:
                document = Document(path)
                groups = recognised_tables(document)
                day = italian_date(header_text(document))
                info["date"], info["date_source"] = (day, "header") if day else (fallback, "file date, to check")
                if name in fixes:
                    info["date"], info["date_source"] = fixes[name], "fixed by hand"
                if groups["exercises"]:
                    read_programme(document, info, exercise_rows)
                elif groups["circumferences"] or groups["composition"] or groups["tests"]:
                    read_assessment(document, info, measurement_rows, dynamometer_rows)
                    if info.get("sex") or info.get("age"):
                        demographics.append({"client_id": info["client_id"], "date": info["date"],
                                             "sex": info["sex"], "age": info["age"]})
                else:
                    note(name, "skipped: no recognised table")
                    continue
            n_read += 1
        except Exception as error:
            note(name, "read error", str(error))

    measurement_rows = drop_copied_visits(measurement_rows)

    # Repeated dates: the same date on two consecutive visits is often a header not updated
    for rows, date_column in ((measurement_rows, "date"), (exercise_rows, "start_date")):
        date_per_file = {(r["client_id"], r["visit"], r["file"]): r[date_column] for r in rows}
        previous = {}
        for (client_id, visit, file), day in sorted(date_per_file.items()):
            if day and previous.get(client_id) == day and file not in fixes:
                note(file, "same date as previous visit, maybe not updated", str(day))
            previous[client_id] = day

    sessions = summarise_sessions(exercise_rows)

    # Template to fix dates by hand (created only the first time, then left untouched)
    template = WORK_FOLDER / "dates_to_fix.csv"
    if not template.exists():
        doubtful = {}
        for r in measurement_rows + dynamometer_rows + exercise_rows:
            if r["date_source"].startswith("file date"):
                doubtful[r["file"]] = r.get("date") or r.get("start_date")
        for r in log:
            if r["problem"].startswith("same date"):
                doubtful[r["file"]] = r["detail"]
        rows = [{"file": f, "date_read": d, "fixed_date": ""} for f, d in sorted(doubtful.items())]
        write_csv("dates_to_fix.csv", rows, ["file", "date_read", "fixed_date"])
        print("Created dates_to_fix.csv with", len(rows), "files to check")

    # One row per client: sex and age at the first assessment
    clients = {}
    for a in sorted(demographics, key=lambda x: (x["client_id"], str(x["date"]))):
        c = clients.setdefault(a["client_id"], {"client_id": a["client_id"], "sexes": set(),
                                                "age_first_assessment": None,
                                                "first_assessment_date": None, "n_assessments": 0})
        c["n_assessments"] += 1
        if a["sex"]:
            c["sexes"].add(a["sex"])
        if c["age_first_assessment"] is None and a["age"]:
            c["age_first_assessment"] = a["age"]
            c["first_assessment_date"] = a["date"]
    for c in clients.values():
        if len(c["sexes"]) > 1:
            note(c["client_id"], "sex differs between assessments, to check", "/".join(sorted(c["sexes"])))
        c["sex"] = "/".join(sorted(c["sexes"]))

    write_csv("measurements.csv", measurement_rows,
              ["client_id", "visit", "date", "date_source", "sex", "age", "category", "measure",
               "side", "value", "unit", "file"])
    write_csv("clients.csv", list(clients.values()),
              ["client_id", "sex", "age_first_assessment", "first_assessment_date", "n_assessments"])
    write_csv("dynamometer.csv", dynamometer_rows,
              ["client_id", "visit", "date", "date_source", "source", "movement", "mean_R", "mean_L",
               "peak_R", "peak_L", "difference_kg", "asymmetry_pct", "file"])
    write_csv("exercises.csv", exercise_rows,
              ["client_id", "visit", "start_date", "date_source", "weeks", "layout", "table_type",
               "phase", "session", "block", "order", "exercise", "sets_reps_text", "set_type", "sets",
               "reps_per_set", "total_reps", "per_side", "seconds_per_set", "set_notes", "tempo",
               "seconds_per_rep", "tut_per_set_s", "rest_s", "pct_1rm", "kg", "file"])
    write_csv("sessions.csv", sessions,
              ["client_id", "visit", "start_date", "weeks", "table_type", "phase", "session", "block",
               "n_exercises", "exercises_without_tempo", "total_sets", "total_reps", "total_tut_min",
               "total_rest_min", "density", "file"])
    write_csv("extraction_log.csv", log, ["file", "problem", "detail"])

    print("Files read:", n_read)
    print("Clients with sex/age:", len(clients),
          "- F:", sum(1 for c in clients.values() if c["sex"] == "F"),
          "- M:", sum(1 for c in clients.values() if c["sex"] == "M"))
    print("Measurement rows:", len(measurement_rows))
    print("Dynamometer rows:", len(dynamometer_rows))
    print("Exercise rows:", len(exercise_rows))
    print("Sessions:", len(sessions))
    print("Log entries:", len(log))
    counts = {}
    for r in log:
        counts[r["problem"]] = counts.get(r["problem"], 0) + 1
    for problem, n in sorted(counts.items(), key=lambda x: -x[1]):
        print(f"   {n:4d}  {problem}")


if __name__ == "__main__":
    main()
