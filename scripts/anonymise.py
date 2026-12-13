"""
STEP 1 - Make an anonymous copy of the client folders

The original folder is ONLY read, never modified. The script creates:
  - anonymised_clients/    one sub-folder per code (C001, C002...) with renamed files
  - file_index.csv         list of copied files (no names), with the original modification date
  - check_log.csv          files to check by hand
  - PRIVATE_code_key.csv   code -> original folder (NEVER share it)

In Word files it replaces the client's name (any order, case or accents), e-mail addresses,
mobile numbers and the value next to the "name" label; it also clears the document metadata.
PDF text cannot be edited: a PDF that still contains the name or a contact is not copied.

The source documents are Italian, so some labels it looks for are Italian
(e.g. "COG NOME" = surname/name, "SCHEDA PARAMETRI" = assessment sheet, "WO" = workout).
"""

import csv
import re
import unicodedata
from datetime import datetime
from pathlib import Path

import docx
from docx.oxml.ns import qn
from pypdf import PdfReader, PdfWriter


# ---------------------------------------------------------------
# 1. SETTINGS (the only lines to change)
# ---------------------------------------------------------------

# Folder with one sub-folder per client (read only)
ORIGINAL_FOLDER = Path(r"C:\path\to\the\clients\folder")

# Work folder: the results are created here
WORK_FOLDER = Path(__file__).resolve().parent.parent / "example_data"

# Folders to skip (exact name, e.g. the one with blank templates)
FOLDERS_TO_SKIP = ["TEMPLATES FOLDER NAME"]

# Folders holding several already-anonymous people (file labels such as "DONNA A", "UOMO B")
GROUP_FOLDERS = ["GROUP FOLDER NAME"]

# Words in file names that mark templates to ignore (Italian: blank, template, gym timetable)
TEMPLATE_WORDS = ["VUOTA", "MODELLO", "ORARIO SALA"]

# Words in folder names that are NOT parts of a person's name
NOT_NAME_WORDS = {"WO", "SCHEDA", "PARAMETRI", "DONNA", "UOMO"}


# ---------------------------------------------------------------
# 2. HELPERS
# ---------------------------------------------------------------

def normalise(text):
    """Removes accents and upper-cases everything (Nicolò -> NICOLO)."""
    no_accents = unicodedata.normalize("NFKD", text)
    no_accents = "".join(c for c in no_accents if not unicodedata.combining(c))
    return no_accents.upper()


def name_words(folder_name):
    """The words of the folder name that make up the client's name."""
    words = re.findall(r"[A-Za-zÀ-ÿ']+", folder_name)
    result = []
    for w in words:
        w_norm = normalise(w).strip("'")
        if len(w_norm) >= 2 and w_norm not in NOT_NAME_WORDS:
            result.append(w_norm)
    return result


LETTER_VARIANTS = {
    "A": "AÀÁÂÄ", "E": "EÈÉÊË", "I": "IÌÍÎÏ", "O": "OÒÓÔÖ", "U": "UÙÚÛÜ", "C": "CÇ", "N": "NÑ",
}


def name_pattern(words):
    """A regular expression that finds the name words in any order,
    ignoring upper/lower case and accents."""
    if not words:
        return None
    alternatives = []
    for word in sorted(words, key=len, reverse=True):
        pieces = []
        for letter in word:
            if letter in LETTER_VARIANTS:
                pieces.append("[" + LETTER_VARIANTS[letter] + "]")
            else:
                pieces.append(re.escape(letter))
        alternatives.append("".join(pieces))
    return re.compile(r"(?<![A-Za-zÀ-ÿ])(" + "|".join(alternatives) + r")(?![A-Za-zÀ-ÿ])", re.IGNORECASE)


EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
# Italian mobile numbers: 3xx xxx xxxx, also with +39 and spaces, dots or dashes
PHONE = re.compile(r"(?<![\d,.])(?:\+39[\s.-]?)?3\d{2}[\s.-]?\d{3}[\s.-]?\d{3,4}(?![\d,.])")


def remove_contacts(text):
    """Removes e-mail addresses and mobile numbers."""
    text = EMAIL.sub("[email removed]", text)
    return PHONE.sub("[phone removed]", text)


def remove_name(text, pattern, code):
    """Replaces every name word with the client code, leaving the rest untouched.
    Also removes e-mails and phone numbers."""
    if not text:
        return text
    text = remove_contacts(text)
    if pattern is None:
        return text
    new = pattern.sub(code, text)
    # collapse repeated codes ("C001 C001" -> "C001")
    return re.sub(r"(" + code + r")(\s+" + code + r")+", code, new)


def visit_number(file_name):
    """Reads the leading number of the file name: '3 SCHEDA...' -> '03', '2B ...' -> '02B'."""
    m = re.match(r"\s*(\d+)\s*([A-Za-z]?)\b", file_name)
    if m is None:
        return "00"
    return f"{int(m.group(1)):02d}{m.group(2).upper()}"


def file_type(path):
    """Guesses the file type from its (Italian) name."""
    name = normalise(path.stem)
    if path.suffix.lower() == ".docx":
        if "PARAMETRI" in name or "ANALISI" in name or "VISITA" in name:
            return "assessment"
        if re.search(r"\bWO\b", name) or "ALLENAMENTO" in name:
            return "programme"
        return "other_word"
    if path.suffix.lower() == ".pdf":
        return "pdf"
    return None


def pdf_text(path):
    try:
        return " ".join((page.extract_text() or "") for page in PdfReader(path).pages)
    except Exception:
        return ""


def is_dynamometer_report(text):
    return "Test Summary" in text or "Forza massima" in text


def paragraph_texts(paragraph):
    """The text pieces that belong directly to this paragraph
    (not those of text boxes nested inside it)."""
    pieces = []
    for t in paragraph.iter(qn("w:t")):
        parent = t.getparent()
        while parent is not None and parent.tag != qn("w:p"):
            parent = parent.getparent()
        if parent is paragraph:
            pieces.append(t)
    return pieces


def anonymise_word(source, destination, pattern, code):
    """Copies the Word file replacing the name everywhere: body, tables,
    headers, footers and text boxes."""
    document = docx.Document(source)

    parts = [document.part]
    for section in document.sections:
        for block in (section.header, section.first_page_header, section.even_page_header,
                      section.footer, section.first_page_footer, section.even_page_footer):
            if block.is_linked_to_previous is False or block is section.header or block is section.footer:
                parts.append(block.part)

    seen = set()
    for part in parts:
        if id(part) in seen:
            continue
        seen.add(id(part))
        for paragraph in part.element.iter(qn("w:p")):
            pieces = paragraph_texts(paragraph)
            if not pieces:
                continue
            # Word often splits text into several pieces: join them to find the whole name
            whole = "".join(t.text or "" for t in pieces)
            new = remove_name(whole, pattern, code)
            if new != whole:
                pieces[0].text = new
                for t in pieces[1:]:
                    t.text = ""

    # The box after the label "COG NOME" (surname/name) holds the person's name:
    # always replace it with the code, even if it differs from the folder name
    boxes = []
    for box in document.element.body.iter(qn("w:txbxContent")):
        texts = list(box.iter(qn("w:t")))
        boxes.append((texts, re.sub(r"\s+", " ", "".join(t.text or "" for t in texts)).strip()))
    labels = {"COG NOME", "COGNOME", "NOME E COGNOME", "COGNOME E NOME"}
    for i, (_, text) in enumerate(boxes):
        if text.upper() not in labels:
            continue
        j = i + 1
        while j < len(boxes) and boxes[j][1] == text:        # fallback copy of the same label
            j += 1
        if j >= len(boxes):
            continue
        value = boxes[j][1]
        if value and value != code and len(value) <= 40 and value.upper() not in labels \
                and value.upper() not in ("SESSO", "ETÀ", "ETA"):
            k = j
            while k < len(boxes) and boxes[k][1] == value:   # including its fallback copy
                texts = boxes[k][0]
                texts[0].text = code
                for t in texts[1:]:
                    t.text = ""
                k += 1

    # metadata that might contain the client's name
    props = document.core_properties
    props.title = props.subject = props.keywords = props.comments = props.category = ""

    document.save(destination)


def full_word_text(path):
    """Reads back all the text of the Word file (to check the name is gone)."""
    document = docx.Document(path)
    parts = [document.part] + [s.header.part for s in document.sections] + [s.footer.part for s in document.sections]
    lines = []
    for part in parts:
        for paragraph in part.element.iter(qn("w:p")):
            lines.append("".join(t.text or "" for t in paragraph_texts(paragraph)))
    return "\n".join(lines)


def copy_pdf_without_metadata(source, destination):
    reader = PdfReader(source)
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    writer.add_metadata({"/Title": "", "/Author": "", "/Subject": ""})
    with open(destination, "wb") as f:
        writer.write(f)


def save_csv(path, rows, columns):
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)


# ---------------------------------------------------------------
# 3. MAIN PROGRAMME
# ---------------------------------------------------------------

def main():
    output_folder = WORK_FOLDER / "anonymised_clients"
    output_folder.mkdir(parents=True, exist_ok=True)

    index_rows, check_rows, key_rows = [], [], []
    code_number = 0
    folders = sorted(c for c in ORIGINAL_FOLDER.iterdir() if c.is_dir())

    for folder in folders:
        if folder.name in FOLDERS_TO_SKIP:
            continue

        # Useful files, also in sub-folders (e.g. a "programmes" folder), no temp files or templates
        files = [f for f in folder.rglob("*")
                 if f.is_file()
                 and not f.name.startswith("~$")
                 and f.suffix.lower() in (".docx", ".pdf")
                 and not any(w in normalise(f.name) for w in TEMPLATE_WORDS)]
        if not files:
            continue

        # In group folders each label (e.g. "DONNA A") is a different person
        if folder.name in GROUP_FOLDERS:
            people = {}
            for f in files:
                label = re.sub(r"^\s*\d+[A-Za-z]?\s*", "", f.stem)
                label = re.sub(r"\s*-?\s*WO\s*$", "", label, flags=re.IGNORECASE)
                people.setdefault(" ".join(label.split()), []).append(f)
            groups = [(f"{folder.name} / {label}", fs, []) for label, fs in people.items()]
        else:
            groups = [(folder.name, files, name_words(folder.name))]

        for description, person_files, words in groups:
            code_number += 1
            code = f"C{code_number:03d}"
            pattern = name_pattern(words)
            code_folder = output_folder / code
            code_folder.mkdir(exist_ok=True)
            key_rows.append({"client_id": code, "original_folder": description})

            # PDFs with the same name as a Word file are just its export
            word_stems = {f.stem.strip() for f in person_files if f.suffix.lower() == ".docx"}

            used_names = set()
            for f in sorted(person_files):
                kind = file_type(f)
                visit = visit_number(f.name)
                modified = datetime.fromtimestamp(f.stat().st_mtime).strftime("%Y-%m-%d %H:%M")

                if kind == "pdf":
                    if f.stem.strip() in word_stems:
                        continue
                    text = pdf_text(f)
                    if is_dynamometer_report(text):
                        kind = "dynamometer"
                    elif "PARAMETRI" in normalise(f.stem):
                        kind = "assessment_pdf"
                    elif re.search(r"\bWO\b", normalise(f.stem)):
                        kind = "programme_pdf"
                    else:
                        kind = "other_pdf"

                # New name: C001_assessment_V03.docx (with a suffix if it already exists)
                base = f"{code}_{kind}_V{visit}"
                new_name = base + f.suffix.lower()
                n = 2
                while new_name in used_names:
                    new_name = f"{base}_{n}{f.suffix.lower()}"
                    n += 1
                used_names.add(new_name)
                destination = code_folder / new_name

                problem = ""
                try:
                    if f.suffix.lower() == ".docx":
                        anonymise_word(f, destination, pattern, code)
                        check = full_word_text(destination)
                    else:
                        copy_pdf_without_metadata(f, destination)
                        check = pdf_text(destination)
                    name_left = pattern is not None and pattern.search(check)
                    contact_left = EMAIL.search(check) or PHONE.search(check)
                    if f.suffix.lower() == ".pdf" and (name_left or contact_left):
                        # PDF text cannot be edited: if the name is there, the file is not copied
                        destination.unlink()
                        check_rows.append({"client_id": code, "anonymised_file": new_name,
                                           "problem": "PDF NOT copied: contained name or contacts"})
                        continue
                    if name_left:
                        problem = "the name may still be present"
                    if contact_left:
                        problem = (problem + "; " if problem else "") + "e-mail or phone still present"
                except Exception as error:
                    problem = f"copy error: {error}"
                    if destination.exists():
                        destination.unlink()

                if kind.startswith("other"):
                    problem = (problem + "; " if problem else "") + "type not recognised"
                if not words and folder.name not in GROUP_FOLDERS:
                    problem = (problem + "; " if problem else "") + "no name word found in the folder name"

                index_rows.append({"client_id": code, "file_type": kind, "visit": visit,
                                   "anonymised_file": new_name, "original_modified": modified})
                if problem:
                    check_rows.append({"client_id": code, "anonymised_file": new_name, "problem": problem})

    save_csv(WORK_FOLDER / "file_index.csv", index_rows,
             ["client_id", "file_type", "visit", "anonymised_file", "original_modified"])
    save_csv(WORK_FOLDER / "check_log.csv", check_rows, ["client_id", "anonymised_file", "problem"])
    save_csv(WORK_FOLDER / "PRIVATE_code_key.csv", key_rows, ["client_id", "original_folder"])

    print("People anonymised:", code_number)
    print("Files copied:", len(index_rows))
    print("Files to check:", len(check_rows))
    counts = {}
    for r in index_rows:
        counts[r["file_type"]] = counts.get(r["file_type"], 0) + 1
    for kind, n in sorted(counts.items()):
        print("  ", kind, ":", n)


if __name__ == "__main__":
    main()
