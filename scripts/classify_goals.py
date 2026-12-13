"""
STEP 4 - Classify each client's goal

Reads the "OBIETTIVI" (goals) or "TRASCORSO E OBIETTIVI" (history and goals) text box
of each assessment and turns it into a category by looking for (Italian) keywords.

Writes two files:
  PRIVATE_goals.xlsx   goal text + proposed category + yellow column to correct.
                       Contains free text (health data): NEVER share it.
  client_goals.csv     only client code, date and category: this is what the analysis uses.

How to correct: open PRIVATE_goals.xlsx and, where the proposed category is wrong, pick the
right one from the drop-down in the yellow column "corrected_goal". Save, close Excel and
run the script again: the file is not overwritten and your corrections are used.
"""

import csv
import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation


WORK_FOLDER = Path(__file__).resolve().parent.parent / "example_data"
FILES_FOLDER = WORK_FOLDER / "anonymised_clients"

# Categories in order of priority: if a text matches several, the first one wins.
# 'recomposition' comes last because it is the most generic.
# The patterns are Italian because the assessment notes are written in Italian.
CATEGORIES = [
    ("fat loss", r"perdit\w* (di )?peso|perdita ponderale|dimagr|perdere|da perdere|deficit|"
                 r"ridurre|riduzione (del )?(peso|grasso)|cut\b|calo (di )?peso"),
    ("hypertrophy", r"aumento (di )?(massa|passa) (muscolare|magra)|aumento ponderale|ipertrofi"),
    ("strength & performance", r"forza|prestazion|gara\b|gare\b|maratona|trazioni"),
    ("health & recovery", r"postur|fisiologia|dolor|infortun|operazion|intervento|riabilit|"
                          r"recupero funzional|prevenzion|benessere|stare bene"),
    ("recomposition", r"ricomposizione|composizione corporea|tonific|tonicit|definizion|"
                      r"proporzion|bilanciat|forma fisica"),
]
COLUMNS = ["client_id", "date", "proposed_goal", "corrected_goal", "goal_text", "file"]
WIDTHS = [10, 12, 22, 24, 110, 30]


def read_csv(name):
    with open(WORK_FOLDER / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def write_csv(name, rows, columns):
    with open(WORK_FOLDER / name, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def goal_text(path):
    """
    The goal text is the first "real" text that follows the label 'OBIETTIVI'
    (or 'TRASCORSO E OBIETTIVI'), skipping other labels and short values (code, sex, age).
    """
    document = Document(path)
    boxes = []
    for box in document.element.body.iter(qn("w:txbxContent")):
        if any(a.tag.endswith("}Fallback") for a in box.iterancestors()):
            continue                         # fallback copy of the same text box
        text = re.sub(r"\s+", " ", " ".join(t.text or "" for t in box.iter(qn("w:t")))).strip()
        if text:
            boxes.append(text)

    def label_or_value(text):
        return (text.upper() == text and len(text) <= 35) or re.fullmatch(r"C\d+|[MF]|[\d ]+", text)

    for i, text in enumerate(boxes):
        if "OBIETTIVI" in text.upper() and len(text) <= 35:
            for following in boxes[i + 1:]:
                if not label_or_value(following):
                    return following
    return None


def categorise(text):
    lower = text.lower()
    for name, pattern in CATEGORIES:
        if re.search(pattern, lower):
            return name
    return "unclear"


def write_excel(path, rows):
    """A tidy Excel file: wide columns, wrapped text, yellow column to correct with a drop-down."""
    book = Workbook()
    sheet = book.active
    sheet.title = "goals"
    sheet.append(COLUMNS)
    for r in rows:
        sheet.append([r[c] for c in COLUMNS])

    for i, width in enumerate(WIDTHS, start=1):
        sheet.column_dimensions[sheet.cell(1, i).column_letter].width = width
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    yellow = PatternFill("solid", fgColor="FFF2B3")
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        row[3].fill = yellow
    sheet["D1"].fill = yellow
    sheet.freeze_panes = "A2"            # the header row stays visible while scrolling

    choices = [name for name, _ in CATEGORIES] + ["unclear"]
    dropdown = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=True)
    sheet.add_data_validation(dropdown)
    dropdown.add(f"D2:D{len(rows) + 1}")
    book.save(path)


def read_excel(path):
    sheet = load_workbook(path).active
    header = [c.value for c in sheet[1]]
    rows = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        row = {k: ("" if v is None else str(v)) for k, v in zip(header, values)}
        if row.get("client_id"):
            rows.append(row)
    return rows


def main():
    # Date of each assessment: taken from measurements.csv (already checked)
    file_dates = {r["file"]: (r["client_id"], r["date"]) for r in read_csv("measurements.csv")}

    private = WORK_FOLDER / "PRIVATE_goals.xlsx"
    if private.exists():
        rows = read_excel(private)
        print("PRIVATE_goals.xlsx already exists: using your corrections, not overwriting it.")
    else:
        rows = []
        for file, (client_id, date) in sorted(file_dates.items(), key=lambda x: (x[1][0], x[1][1])):
            path = FILES_FOLDER / client_id / file
            if not path.exists() or path.suffix != ".docx":
                continue
            text = goal_text(path)
            if text is None:
                continue
            rows.append({"client_id": client_id, "date": date, "file": file, "goal_text": text,
                         "proposed_goal": categorise(text), "corrected_goal": ""})
        write_excel(private, rows)
        print("Created PRIVATE_goals.xlsx: open it and correct the yellow column.")

    final = [{"client_id": r["client_id"], "date": r["date"],
              "goal": (r.get("corrected_goal") or "").strip().lower() or r["proposed_goal"]} for r in rows]
    write_csv("client_goals.csv", final, ["client_id", "date", "goal"])

    print("\nAssessments with a written goal:", len(final), "- clients:", len({r["client_id"] for r in final}))
    print("Corrected by hand:", sum(1 for r in rows if (r.get("corrected_goal") or "").strip()))
    counts = {}
    for r in final:
        counts[r["goal"]] = counts.get(r["goal"], 0) + 1
    for name, n in sorted(counts.items(), key=lambda x: -x[1]):
        print(f"   {n:4d}  {name}")


if __name__ == "__main__":
    main()
