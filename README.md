# Training volume and client outcomes: four years of real-world data

A data project built on the real archive of a kinesiology practice in Italy (2022–2026):
from hundreds of Word and PDF files to a clean dataset, and then to concrete questions:

> **Is the prescribed training volume related to changes in circumferences, strength and body composition?
> And how does the practitioner adapt programmes to the client's goal and caloric phase?**

*Riassunto in italiano in fondo alla pagina.*

## Why this project

After more than ten years of coaching and assessing clients, I had a large archive of reports sitting in folders.
I decided to analyse part of it — the people I had the chance to follow over time — as a first real step into
data analysis, the set of skills I am adding to my background to sharpen my analytical work and to move towards
sports science.

I worked on it independently, with the help of an AI assistant (Claude) for the code. The muscle-assignment rules,
the goal classification, the definition of strength-endurance work and the interpretation of the results are mine.

What came out was not just a dataset, but a picture of my own way of programming: the data are consistent with how
I actually adapt volume to a client's goal and phase — which was a nice thing to see confirmed, and a good reminder
of what the data can and cannot show.

---

## At a glance

| | |
|---|---|
| People | 100 (anonymised) |
| Documents processed | 769 Word and PDF files |
| Exercises extracted | 11,000+ rows from 412 training programmes |
| Assessments | circumferences, bioimpedance, mobility scores, handheld dynamometer |
| Tools | Python (python-docx, pypdf, csv, statistics, matplotlib, openpyxl) |

**Main findings**

1. **Volume and circumferences.** Weekly volume was not associated with changes in arm, thigh or chest circumference; most changes were within measurement noise and went up and down in similar proportions.
2. **A confounder.** An apparent association between higher volume and fat-mass increase (Spearman rho = 0.50) is consistent with the client's goal driving both: in the subgroup with repeated bioimpedance, hypertrophy clients trained with more volume and slightly gained fat (likely caloric surplus), while recomposition clients did fewer sets and lost fat.
3. **Programme structure by goal.** Across all 50 clients with a known goal, hypertrophy programmes had only ~10% more weekly strength sets than recomposition programmes (84 vs 77), consistent with a deliberately moderate volume adjustment. Strength-endurance techniques (drop sets, stripping, rest-pause, supersets, sets to failure) were used similarly across goals.
4. **Caloric phase (exploratory).** Phase was not recorded, so it was inferred from waist changes. Across several thresholds, periods with an increasing waist tended to have more weekly sets and slightly more strength-endurance work than periods with a decreasing waist, but the differences were uncertain.

![The confounder (synthetic data)](images/confounder_goal.png)

*The chart uses the synthetic data in this repository, built to reproduce the pattern found in the real data.*

---

## Pipeline

```mermaid
flowchart LR
    A[Client folders<br/>Word and PDF] --> B[anonymise.py<br/>codes instead of names,<br/>no e-mails or phones]
    B --> C[extract_data.py<br/>measurements, dynamometer,<br/>exercises]
    C --> D[compute_volume.py<br/>weekly sets<br/>per muscle]
    C --> E[classify_goals.py<br/>goal of each client]
    D --> F[analyse_volume.py<br/>SWC, Spearman,<br/>bootstrap, stratification]
    E --> F
    C --> G[analyse_programme_structure.py<br/>techniques by goal<br/>and by caloric phase]
    E --> G
```

| Step | Script | What it does |
|---|---|---|
| 1 | `anonymise.py` | Copies every file replacing name, e-mail and mobile number with a code (C001…), clears metadata, and drops PDFs where the name is still in the text. The code → person key never leaves the practice's computer. |
| 2 | `extract_data.py` | Reads tables, headers and text boxes of the Word files and the text of the dynamometer PDFs. Handles values accumulated across visits, typos, US-format dates, programmes with phases, week blocks, circuits, supersets and pyramids. Logs every correction. |
| 3 | `compute_volume.py` | Assigns every exercise to muscles with editable rules (`muscle_rules.csv`) and computes **fractional weekly sets** (primary muscle = 1, secondary = 0.5 or a custom weight). |
| 4 | `classify_goals.py` | Proposes a goal category from the assessment notes; the practitioner checks it in an Excel file with drop-down menus. |
| 5 | `analyse_volume.py` | Matches each interval between two assessments with the programmes carried out in between; computes change, SWC, client-level Spearman correlation with a bootstrap confidence interval, and compares goal groups. |
| 6 | `analyse_programme_structure.py` | Describes how programmes are built (weekly sets, set structure, strength-endurance techniques) by goal, and by caloric phase inferred from the waist, with a sensitivity analysis on the threshold. |

The source documents are in Italian, so the scripts look for Italian labels and exercise names
(e.g. `ALLENAMENTO 1` = session 1); everything they output is in English.

---

## Methods

- **Interval**: two consecutive assessments of the same client (3 weeks – 8 months) with at least one programme started in between.
- **Exposure**: mean weekly sets of the muscles related to the measure (e.g. arm ← biceps + triceps; fat mass ← total sets).
- **Outcome**: change in the measure, expressed per 4 weeks to compare intervals of different length.
- **SWC** (*smallest worthwhile change*): 0.2 × between-client standard deviation at the first measurement.
- **Spearman correlation** on ranks, **one point per client** (mean of their intervals) so nobody is counted more than once.
- **95% bootstrap CIs**: 2,000–4,000 resamples of clients.
- **Strength-endurance techniques**: drop sets, stripping, rest-pause, supersets and sets to failure, as defined by the practitioner.
- **Training intensity** (the load) is not recorded in the programmes and is **not** estimated: reps per set and rest are reported only as descriptions of the session (rest also reflects accumulated fatigue, not just load).
- **Caloric phase** (exploratory): waist up / stable / down between two assessments, with thresholds of 0, 0.5, 1 cm and the SWC, **all reported** (sensitivity analysis).
- **Quality checks**: visits copied from the previous one excluded, repeated dynamometer trials handled, implausible asymmetries flagged.

## Results on the real data (aggregated)

**Volume vs outcomes**

| Measure | Clients | SWC | rho | 95% CI |
|---|---|---|---|---|
| Arm circumference | 30 | 1.0 cm | 0.17 | -0.22 to 0.52 |
| Thigh circumference | 30 | 0.9 cm | 0.04 | -0.32 to 0.40 |
| Chest circumference | 30 | 2.2 cm | 0.10 | -0.27 to 0.47 |
| Body mass | 24 | 3.7 kg | 0.11 | -0.41 to 0.52 |
| Muscle mass % | 24 | 1.5 | -0.42 | -0.80 to 0.07 |
| Fat mass % | 24 | 2.0 | **0.50** | **0.06 to 0.82** |

Stratified by goal, subgroup with repeated bioimpedance (8 clients per group):

| Goal | Weekly sets (median) | Fat mass per 4 weeks | Muscle mass per 4 weeks |
|---|---|---|---|
| Hypertrophy | 111 | +0.2 | -0.1 |
| Recomposition | 77 | -1.2 | +1.1 |

**Programme structure by goal** (259 programmes, 50 clients; medians per client)

| | Hypertrophy (21) | Recomposition (26) | Difference, 95% CI |
|---|---|---|---|
| Weekly strength sets | 84 | 77 | -6.5 to +19 |
| Strength-endurance sets | 12% | 13% | -7 to +3 points |
| Programmes using strength-endurance work | 79% | 89% | |

**Caloric phase inferred from the waist (exploratory; 101 intervals, 30 clients)**

| Threshold | Waist up | Waist stable | Waist down | Strength-endurance, up − down (95% CI) |
|---|---|---|---|---|
| 0 cm | 19 clients · 12.5% · 81 sets | 10 · 12.2% · 87 | 25 · 12.1% · 76 | +0.4 (-6.2 to +10.2) |
| 0.5 cm | 16 · 13.1% · 84 | 18 · 9.5% · 85 | 22 · 11.7% · 75 | +1.4 (-4.9 to +12.1) |
| 1 cm | 13 · 17.4% · 84 | 23 · 7.4% · 84 | 17 · 13.8% · 72 | +3.6 (-5.1 to +10.7) |
| SWC (2.5 cm) | 4 · 17.3% · 82 | 26 · 10.5% · 82 | 9 · 21.5% · 66 | groups too small |

*Cells: clients · % strength-endurance sets · weekly strength sets (medians per client).*
The direction is consistent across thresholds (more volume, and slightly more strength-endurance work, when the
waist increases), but every confidence interval includes zero.

**Limitations.** Observational data from professional practice, not an experiment; small groups;
training loads and caloric phase not recorded; bioimpedance and tape measurements carry a large error;
many comparisons (some "significant" results can appear by chance). The results should be read as hypotheses.

**What would answer the open questions.** Recording, for every new programme, the caloric phase
(surplus / maintenance / deficit) and the loads used.

---

## Privacy

**No client data are in this repository.** It contains only code, rules, **synthetic** data
(`example_data/`, created by `scripts/make_example_data.py`) and aggregated results.
Anonymisation and analysis were run locally; the code → person key never left the practice's computer.

## Try it

```bash
pip install -r requirements.txt
python scripts/make_example_data.py            # creates the synthetic data
python scripts/compute_volume.py               # weekly sets per muscle
python scripts/analyse_volume.py               # volume vs outcomes + charts in example_data/figures
python scripts/analyse_programme_structure.py  # programme structure by goal and phase
```

To use it on your own files, set `WORK_FOLDER` (and `ORIGINAL_FOLDER` in `anonymise.py`)
and run the scripts in the order of the table above.

---

## Riassunto in italiano

Pipeline in Python costruita su quattro anni di dati reali di uno studio di chinesiologia
(100 persone, 769 file Word/PDF, oltre 11.000 esercizi prescritti). Anonimizza i file,
estrae misure, report del dinamometro e schede di allenamento, calcola le **serie settimanali
frazionarie per gruppo muscolare** e mette in relazione il volume con i cambiamenti di
circonferenze, forza e composizione corporea (SWC, correlazione di Spearman per cliente con
intervallo di confidenza bootstrap, stratificazione per obiettivo). Risultati: il volume non è
associato ai cambiamenti delle circonferenze; il legame apparente tra più volume e aumento della
massa grassa è coerente con l'obiettivo del cliente come confondente; il volume varia di circa il
10% tra gli obiettivi e le tecniche di forza resistente sono usate in modo simile; l'analisi
esplorativa della fase calorica (dedotta dalla vita, con soglie diverse) mostra una tendenza
coerente con la logica di programmazione, ma incerta. I dati dei clienti non sono inclusi.

**Author:** Andrea Battini — kinesiologist (MSc, LM-67), data analysis applied to performance.
