# Workora Healthcare & Pharmacy Data Analytics - Task 1

## Deliverables

- `output/patients_clean.csv` - the cleaned 1,200-row dataset (25 requested fields plus `CleaningNote`).
- `output/completed_cleaning_log.pdf` - completed cleaning log and descriptive analysis.
- `output/completed_cleaning_log.docx` - editable version of the log.
- `clean_patients.py` - repeatable cleaning and analysis pipeline.
- `build_cleaning_log.py` - creates the Word log and, where LibreOffice is installed, its PDF.
- `cleaning_analysis.ipynb` - notebook that profiles the raw file, runs the cleaning script and displays the audit/statistics.
- `output/` - audit tables, missingness summary, statistics, duplicate/conflict records and automated quality checks.
- `patients_admissions_raw.csv` - untouched input copy supplied with the exercise, included so the package can be rerun.

## Run on Windows, macOS or Linux

Use Python 3.10 or later. Open a terminal in this folder and install the listed packages:

```bash
python -m pip install -r requirements.txt
```

Run the cleaning pipeline:

```bash
python clean_patients.py --input patients_admissions_raw.csv --output-dir output
```

Build the completed Word log and PDF:

```bash
python build_cleaning_log.py --output-dir output
```

The PDF conversion requires LibreOffice to be installed. Without it, the editable `.docx` is still created and can be exported to PDF using Word or LibreOffice.

## Run the notebook

Open `cleaning_analysis.ipynb` in Jupyter or upload it to Google Colab. Keep `clean_patients.py` and `patients_admissions_raw.csv` in the same working folder. Run all cells in order. In Colab, upload both companion files before running the notebook.

## Cleaning decisions

The pipeline follows the supplied cleaning guide and data dictionary. It reads the CSV as text, preserves the raw file, removes exact copies, retains the first record for repeated PatientIDs, parses dates, recalculates age and stay length, maps diagnoses from ICD10, standardizes labels, splits blood pressure and dosage, converts g to mg, applies the listed plausibility ranges, and documents row-level decisions in `CleaningNote`.

Conflicting PatientID records that were removed are available in `output/patient_id_conflicts.csv` and `output/patient_id_conflict_rows_removed.csv`. Exact duplicate source rows are referenced in `output/exact_duplicate_rows_removed.csv`.

## Validation result

The final output has 1,200 rows and 1,200 unique PatientIDs. All 23 automated quality checks pass. The pipeline records the SHA-256 hash of the raw CSV and checks that the raw file was not changed.

## Exercise disclaimer

The supplied data describes fictional patients and hospitals. It is for practice only and must not be used for real clinical, operational or safety decisions. The dose ranges are simplified exercise rules, not prescribing guidance.
