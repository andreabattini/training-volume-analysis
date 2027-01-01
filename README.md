# Training volume and training outcomes: an analysis pipeline shown on simulated data

A Python pipeline for the documents of a kinesiology practice: from Word and PDF files to a clean dataset,
and then to concrete questions:

> **Is the prescribed training volume related to changes in circumferences, strength and body composition?
> And how do programmes change with the person's goal and caloric phase?**

**All the data and results shown here are simulated.**

*Riassunto in italiano in fondo alla pagina.*

## Why this project

Over the last four years of my work I built an archive of about 100 clients, 412 training programmes and more than
11,000 prescribed exercises. That work gave me the idea for this project: a pipeline for the kind of documents a
kinesiologist produces every day. It is also a first real step into data analysis, the set of skills I am adding
to my background to move towards sports science.

**The data shown here do not come from that archive.** They are simulated: a script generates 40 invented people,
171 programmes and 4,275 exercise rows. I built one pattern into them on purpose, because I know it from my own work:
the goal drives both the training volume and the change in fat mass.

I worked on it independently, with the help of an AI assistant (Claude) for the code. The muscle-assignment rules,
the goal classification, the definition of strength-endurance work and the interpretation of the results are mine.

---

## At a glance

| | |
|---|---|
| Data | simulated: 40 people, 171 training programmes, 4,275 exercise rows |
| Assessments | circumferences, body composition, handheld dynamometer |
| Tools | Python (python-docx, pypdf, csv, statistics, matplotlib, openpyxl) |

**What the example shows**

1. **An apparent link.** Across the 40 simulated people, more weekly sets go with a larger increase in fat mass (Spearman rho = 0.64).
2. **A confounder.** The goal drives both: in the simulation, people training for hypertrophy are given more sets *and* a rise in fat mass. Within each goal group there is no clear upward trend.
3. **A false positive.** Chest circumference also correlates with volume (rho = 0.50, 95% CI 0.21 to 0.71), although in the simulation it changes at random. With ten measures tested, a "significant" result can appear by chance.

![The confounder (simulated data)](images/confounder_goal.png)

These are not findings about training: they show how the method works and how a confounder can mislead,
not what happens in real people.

---

## Pipeline

```mermaid
flowchart LR
    A[People folders<br/>Word and PDF] --> B[anonymise.py<br/>codes instead of names,<br/>no e-mails or phones]
    B --> C[extract_data.py<br/>measurements, dynamometer,<br/>exercises]
    C --> D[compute_volume.py<br/>weekly sets<br/>per muscle]
    C --> E[classify_goals.py<br/>goal of each person]
    D --> F[analyse_volume.py<br/>SWC, Spearman,<br/>bootstrap, stratification]
    E --> F
    C --> G[analyse_programme_structure.py<br/>techniques by goal<br/>and by caloric phase]
    E --> G
```

| Step | Script | What it does |
|---|---|---|
| 1 | `anonymise.py` | Copies every file replacing name, e-mail and mobile number with a code (P001…), clears metadata, and drops PDFs where the name is still in the text. The code → person key never leaves the practice's computer. |
| 2 | `extract_data.py` | Reads tables, headers and text boxes of the Word files and the text of the dynamometer PDFs. Handles values accumulated across visits, typos, US-format dates, programmes with phases, week blocks, circuits, supersets and pyramids. Logs every correction. |
| 3 | `compute_volume.py` | Assigns every exercise to muscles with editable rules (`muscle_rules.csv`) and computes **fractional weekly sets** (primary muscle = 1, secondary = 0.5 or a custom weight). |
| 4 | `classify_goals.py` | Proposes a goal category from the assessment notes; the practitioner checks it in an Excel file with drop-down menus. |
| 5 | `analyse_volume.py` | Matches each interval between two assessments with the programmes carried out in between; computes change, SWC, person-level Spearman correlation with a bootstrap confidence interval, and compares goal groups. |
| 6 | `analyse_programme_structure.py` | Describes how programmes are built (weekly sets, set structure, strength-endurance techniques) by goal, and by caloric phase inferred from the waist, with a sensitivity analysis on the threshold. |

The source documents are in Italian, so the scripts look for Italian labels and exercise names
(e.g. `ALLENAMENTO 1` = session 1); everything they output is in English.

---

## Methods

- **Interval**: two consecutive assessments of the same person (3 weeks – 8 months) with at least one programme started in between.
- **Exposure**: mean weekly sets of the muscles related to the measure (e.g. arm ← biceps + triceps; fat mass ← total sets).
- **Outcome**: change in the measure, expressed per 4 weeks to compare intervals of different length.
- **SWC** (*smallest worthwhile change*): 0.2 × between-person standard deviation at the first measurement.
- **Spearman correlation** on ranks, **one point per person** (mean of their intervals) so nobody is counted more than once.
- **95% bootstrap CIs**: 2,000–4,000 resamples of people.
- **Strength-endurance techniques**: drop sets, stripping, rest-pause, supersets and sets to failure, as defined by the practitioner.
- **Training intensity** (the load) is not recorded in the programmes and is **not** estimated: reps per set and rest are reported only as descriptions of the session (rest also reflects accumulated fatigue, not just load).
- **Caloric phase** (exploratory): waist up / stable / down between two assessments, with thresholds of 0, 0.5, 1 cm and the SWC, **all reported** (sensitivity analysis).
- **Quality checks**: visits copied from the previous one excluded, repeated dynamometer trials handled, implausible asymmetries flagged.

## Results on the simulated data

**Volume vs outcomes** (one point per person)

| Measure | People | SWC | rho | 95% CI |
|---|---|---|---|---|
| Arm circumference | 40 | 0.9 cm | -0.21 | -0.48 to 0.09 |
| Thigh circumference | 40 | 0.6 cm | 0.07 | -0.28 to 0.38 |
| Chest circumference | 40 | 1.7 cm | 0.50 | 0.21 to 0.71 |
| Body mass | 40 | 2.2 kg | -0.06 | -0.37 to 0.25 |
| Muscle mass % | 40 | 1.3 | -0.61 | -0.77 to -0.36 |
| Fat mass % | 40 | 1.3 | **0.64** | **0.39 to 0.78** |

Muscle mass % mirrors fat mass % because the simulation computes one from the other.
The script also reports four dynamometer measures (18 people).

**By goal** (medians)

| Goal | People | Weekly sets | Fat mass, % points per 4 weeks |
|---|---|---|---|
| Hypertrophy | 12 | 103 | +0.2 |
| Recomposition | 17 | 69 | -0.9 |
| Strength & performance | 7 | 70 | -0.1 |
| Fat loss | 4 | 76 | -0.8 |

**Limitations.** Simulated data can show that a method works, not what happens in real people. On real records the same
analysis would also be limited by its observational design, small groups, missing loads and caloric phase, and the error
of bioimpedance and tape measurements.

**What would make the analysis stronger.** Recording, for every new programme, the caloric phase
(surplus / maintenance / deficit) and the loads used.

---

## Privacy

**No client data are in this repository.** It contains only code, rules and **simulated** data
(`example_data/`, created by `scripts/make_example_data.py`).

## Try it

```bash
pip install -r requirements.txt
python scripts/make_example_data.py            # creates the simulated data
python scripts/compute_volume.py               # weekly sets per muscle
python scripts/analyse_volume.py               # volume vs outcomes + charts in example_data/figures
python scripts/analyse_programme_structure.py  # programme structure by goal and phase
```

To use it on your own files, set `WORK_FOLDER` (and `ORIGINAL_FOLDER` in `anonymise.py`)
and run the scripts in the order of the table above.

---

## Riassunto in italiano

Pipeline in Python per i documenti di uno studio di chinesiologia. Sostituisce i nomi con codici, estrae misure, report
del dinamometro e schede di allenamento, calcola le **serie settimanali frazionarie per gruppo muscolare** e mette in
relazione il volume con i cambiamenti di circonferenze, forza e composizione corporea (SWC, correlazione di Spearman per
persona con intervallo di confidenza bootstrap, confronto per obiettivo).

L'idea nasce dagli ultimi quattro anni di lavoro: circa 100 clienti, 412 programmi e oltre 11.000 esercizi prescritti.
**I dati mostrati non vengono da quell'archivio: sono simulati**, con 40 persone inventate da uno script.
Nell'esempio volume e massa grassa sembrano legati, ma è l'obiettivo a guidare entrambi. Mostra come funziona il metodo,
non cosa succede nelle persone reali.

**Author:** Andrea Battini — kinesiologist (MSc, LM-67), data analysis applied to performance.
