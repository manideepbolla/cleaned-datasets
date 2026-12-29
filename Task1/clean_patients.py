#!/usr/bin/env python3
"""Reproducible cleaning and analysis for the Workora hospital admissions task.

Run from the folder containing this script and patients_admissions_raw.csv:
    python clean_patients.py

Optional:
    python clean_patients.py --input /path/to/patients_admissions_raw.csv --output-dir ./output

The raw input is read as text and is never modified.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

CODES = {
    "E11": "Type 2 Diabetes",
    "I10": "Hypertension",
    "I50": "Heart Failure",
    "J44": "COPD",
    "J45": "Asthma",
    "J18": "Pneumonia",
    "N18": "Chronic Kidney Disease",
    "I63": "Stroke",
}

# Ranges are taken from 2-data-dictionary.pdf. For medicines normally dosed
# in mcg or insulin units, retain those units rather than converting to mg.
USUAL_DOSES = {
    "Metformin": (500, 1000, "mg"),
    "Glimepiride": (1, 8, "mg"),
    "Insulin glargine": (2, 80, "units"),
    "Amlodipine": (2.5, 10, "mg"),
    "Telmisartan": (20, 80, "mg"),
    "Furosemide": (20, 80, "mg"),
    "Bisoprolol": (1.25, 10, "mg"),
    "Tiotropium": (2.5, 18, "mcg"),
    "Budesonide": (100, 800, "mcg"),
    "Salbutamol": (100, 200, "mcg"),
    "Amoxicillin-clavulanate": (375, 1000, "mg"),
    "Ceftriaxone": (1000, 2000, "mg"),
    "Sevelamer": (800, 1600, "mg"),
    "Aspirin": (75, 325, "mg"),
    "Atorvastatin": (10, 80, "mg"),
    "Clopidogrel": (75, 600, "mg"),
}

RULES = {
    "Age": (18, 100),
    "HeartRate": (35, 180),
    "WeightKg": (30, 200),
    "HeightCm": (130, 210),
    "HbA1c": (4, 18),
    "ComorbidityCount": (0, 10),
    "PriorAdmissions12M": (0, 12),
    "LengthOfStayDays": (0, 60),
}

OUTPUT_ORDER = [
    "PatientID", "DateOfBirth", "Age", "Sex", "HospitalSite", "AdmissionDate",
    "DischargeDate", "Diagnosis", "ICD10", "PrimaryMedication", "DoseValue",
    "DoseUnit", "Systolic", "Diastolic", "HeartRate", "WeightKg", "HeightCm",
    "HbA1c", "ComorbidityCount", "PriorAdmissions12M", "LengthOfStayDays",
    "TreatmentOutcome", "DischargeDisposition", "FollowUpBooked", "Readmitted30Days",
    "CleaningNote",
]

WHOLE_NUMBER_COLUMNS = [
    "Age", "Systolic", "Diastolic", "HeartRate", "HeightCm",
    "ComorbidityCount", "PriorAdmissions12M", "LengthOfStayDays",
]
NUMERIC_SUMMARY_COLUMNS = [
    "Age", "Systolic", "Diastolic", "HeartRate", "WeightKg", "HeightCm",
    "HbA1c", "ComorbidityCount", "PriorAdmissions12M", "LengthOfStayDays",
]
CATEGORY_COLUMNS = [
    "Sex", "Diagnosis", "HospitalSite", "TreatmentOutcome",
    "DischargeDisposition", "FollowUpBooked", "Readmitted30Days",
]


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def add_note(frame: pd.DataFrame, mask: pd.Series, message: str) -> None:
    """Append a de-duplicated audit note to every row selected by mask."""
    if not isinstance(mask, pd.Series):
        mask = pd.Series(mask, index=frame.index)
    mask = mask.reindex(frame.index, fill_value=False).fillna(False).astype(bool)
    if not mask.any():
        return
    current = frame.loc[mask, "CleaningNote"].fillna("").astype(str)
    already = current.str.split("; ").apply(lambda parts: message in parts)
    idx = current.index[~already]
    frame.loc[idx, "CleaningNote"] = frame.loc[idx, "CleaningNote"].fillna("").astype(str).map(
        lambda x: f"{x}; {message}" if x else message
    )


def parse_dob(value: Any) -> pd.Timestamp | pd.NaT:
    text = str(value).strip()
    if not text:
        return pd.NaT
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d %b %Y"):
        try:
            return pd.to_datetime(text, format=fmt, errors="raise")
        except (ValueError, TypeError):
            continue
    return pd.NaT


def safe_float(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce")


def count_categories(frame: pd.DataFrame, column: str) -> pd.DataFrame:
    counts = frame[column].value_counts(dropna=False)
    result = pd.DataFrame({"Category": counts.index.map(lambda x: "Missing" if pd.isna(x) else str(x)),
                           "Count": counts.values})
    result["Percent"] = (result["Count"] / len(frame) * 100).round(1)
    result.insert(0, "Column", column)
    return result


def clean_dataset(input_file: Path, output_dir: Path) -> dict[str, Any]:
    input_file = input_file.resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    raw_hash_before = sha256_file(input_file)

    # The source instructions explicitly require a text-first import.
    raw = pd.read_csv(input_file, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    expected_columns = [
        "PatientID", "DateOfBirth", "Age", "Sex", "HospitalSite", "AdmissionDate",
        "DischargeDate", "Diagnosis", "ICD10", "PrimaryMedication", "Dosage",
        "BloodPressure", "HeartRate", "WeightKg", "HeightCm", "HbA1c",
        "ComorbidityCount", "PriorAdmissions12M", "LengthOfStayDays", "TreatmentOutcome",
        "DischargeDisposition", "FollowUpBooked", "Readmitted30Days",
    ]
    if list(raw.columns) != expected_columns:
        raise ValueError(
            "Raw CSV columns do not match the supplied data dictionary.\n"
            f"Expected: {expected_columns}\nFound: {list(raw.columns)}"
        )
    if raw.shape != (1220, 23):
        print(f"NOTICE: supplied guide says (1220, 23); file is {raw.shape}.")

    # Preserve source row numbers for an auditable duplicate/conflict report.
    df = raw.copy()
    df.insert(0, "_RawCSVRow", np.arange(2, len(df) + 2))
    df["CleaningNote"] = ""
    issues: list[dict[str, Any]] = []

    def add_issue(issue: str, columns: str, rows: int, found: str, action: str, reason: str,
                  detail: str = "") -> None:
        issues.append({
            "Problem": issue, "Column(s)": columns, "Affected rows / records": int(rows),
            "How found": found, "What was done": action, "Why": reason, "Detail": detail,
        })

    # Missingness notes are attached to retained rows later in the pipeline.
    # Standardize whitespace before mapping known categories.
    text_columns = [c for c in raw.columns if c not in {"PatientID"}]
    for col in text_columns:
        df[col] = df[col].astype(str).str.strip()

    # Sex: canonical values and hidden missing values.
    sex_original = df["Sex"].copy()
    sex_key = sex_original.str.casefold()
    sex_map = {"f": "Female", "female": "Female", "m": "Male", "male": "Male"}
    sex_clean = sex_key.map(sex_map)
    sex_known = sex_clean.notna()
    sex_changed = sex_known & sex_clean.ne(sex_original)
    sex_unknown = sex_original.str.casefold().eq("unknown")
    df["Sex"] = sex_clean
    add_note(df, sex_changed, "Sex spelling standardized")
    add_note(df, sex_unknown, "Sex recorded as Unknown and set missing")
    add_issue(
        "Sex labels standardized", "Sex", int(sex_changed.sum()),
        "Compared each value with Female/Male after trimming and case-folding",
        "Mapped F/female variants to Female and M/male variants to Male",
        "One spelling per category is required.",
    )
    add_issue(
        "Unknown sex values", "Sex", int(sex_unknown.sum()), "Counted values equal to Unknown",
        "Set Unknown to missing; no sex was inferred", "Unknown represents missing information.",
    )

    # Exact copies: detect using original data columns only (not audit metadata).
    original_columns = list(raw.columns)
    exact_duplicate_mask = df[original_columns].duplicated(keep="first")
    exact_duplicate_rows = df.loc[exact_duplicate_mask].copy()
    exact_duplicate_audit = []
    for idx in exact_duplicate_rows.index:
        row = df.loc[idx]
        earlier = df.loc[(df[original_columns] == row[original_columns]).all(axis=1)].index
        kept_idx = int(earlier[0])
        exact_duplicate_audit.append({
            "RemovedRawCSVRow": int(row["_RawCSVRow"]),
            "RetainedRawCSVRow": int(df.loc[kept_idx, "_RawCSVRow"]),
            "PatientID": row["PatientID"],
        })
        add_note(df, pd.Series(df.index == kept_idx, index=df.index), "Exact duplicate copy removed")
    df = df.loc[~exact_duplicate_mask].copy()
    pd.DataFrame(exact_duplicate_audit, columns=["RemovedRawCSVRow", "RetainedRawCSVRow", "PatientID"]).to_csv(
        output_dir / "exact_duplicate_rows_removed.csv", index=False
    )
    add_issue(
        "Exact duplicate rows", "All columns", len(exact_duplicate_audit),
        "DataFrame duplicated check across all 23 source columns after Sex normalization",
        "Removed later identical copies and retained the first row",
        "An identical copy adds nothing and would count the same stay twice.",
    )

    # Conflicting PatientIDs: keep the first record after exact copies are removed.
    repeated_mask = df["PatientID"].duplicated(keep=False)
    repeated = df.loc[repeated_mask].sort_values(["PatientID", "_RawCSVRow"])
    conflict_details: list[dict[str, Any]] = []
    discarded_conflict_rows: list[dict[str, Any]] = []
    for patient_id, group in repeated.groupby("PatientID", sort=True):
        group = group.sort_values("_RawCSVRow")
        keep = group.iloc[0]
        for _, drop in group.iloc[1:].iterrows():
            diff_cols = [c for c in original_columns if keep[c] != drop[c]]
            conflict_details.append({
                "PatientID": patient_id,
                "RetainedRawCSVRow": int(keep["_RawCSVRow"]),
                "RemovedRawCSVRow": int(drop["_RawCSVRow"]),
                "DifferentColumns": "; ".join(diff_cols),
                "RetainedValues": json.dumps({c: keep[c] for c in diff_cols}, ensure_ascii=False),
                "RemovedValues": json.dumps({c: drop[c] for c in diff_cols}, ensure_ascii=False),
            })
            discarded_conflict_rows.append(drop[original_columns + ["_RawCSVRow"]].to_dict())
        keep_idx = int(group.index[0])
        add_note(df, pd.Series(df.index == keep_idx, index=df.index),
                 "Repeated PatientID conflict - first record retained, alternate documented in conflict log")
    repeated_id_groups = int(repeated["PatientID"].nunique())
    repeated_id_rows_removed = int(repeated_mask.sum() - repeated_id_groups)
    pd.DataFrame(conflict_details).to_csv(output_dir / "patient_id_conflicts.csv", index=False)
    pd.DataFrame(discarded_conflict_rows).to_csv(output_dir / "patient_id_conflict_rows_removed.csv", index=False)
    df = df.sort_values("_RawCSVRow").drop_duplicates(subset="PatientID", keep="first").copy()
    for issue_row in issues:
        if issue_row["Problem"] == "Sex labels standardized":
            issue_row["Affected rows / records"] = int(sex_changed.reindex(df.index, fill_value=False).sum())
        elif issue_row["Problem"] == "Unknown sex values":
            issue_row["Affected rows / records"] = int(sex_unknown.reindex(df.index, fill_value=False).sum())
    add_issue(
        "Repeated PatientID with conflicting values", "PatientID and conflicting fields",
        repeated_id_rows_removed,
        f"{repeated_id_groups} IDs occurred more than once after exact copies were removed",
        "Kept the first row for each ID; exported discarded rows and field-level differences to patient_id_conflicts.csv",
        "The source guide explicitly says to retain the first record; the other value is not assumed to be correct.",
        detail=f"{repeated_id_groups} IDs; {repeated_id_rows_removed} extra record(s) removed.",
    )

    # From here onward, all notes and counts refer to retained patient stays.
    # Source blanks: annotate them rather than inventing values.
    source_missing_columns = [
        "Dosage", "BloodPressure", "HeartRate", "WeightKg", "HeightCm", "ComorbidityCount",
    ]
    missingness_rows: list[dict[str, Any]] = []
    for col in source_missing_columns:
        mask = df[col].eq("")
        add_note(df, mask, f"{col} missing in source")
        missingness_rows.append({
            "Column": col, "Missing rows": int(mask.sum()),
            "Classification": "Missing in source", "Decision": "Left blank; no value was imputed.",
        })

    # Map diagnosis from ICD10, the authoritative eight-code key in the task kit.
    df["ICD10"] = df["ICD10"].str.strip().str.upper()
    mapped_diagnosis = df["ICD10"].map(CODES)
    invalid_codes = mapped_diagnosis.isna()
    if invalid_codes.any():
        bad = sorted(df.loc[invalid_codes, "ICD10"].unique().tolist())
        raise ValueError(f"Unmapped ICD10 code(s) encountered: {bad}")
    diagnosis_changed = df["Diagnosis"].ne(mapped_diagnosis)
    add_note(df, diagnosis_changed, "Diagnosis standardized from ICD10 code")
    add_issue(
        "Diagnosis label mismatch", "Diagnosis, ICD10", int(diagnosis_changed.sum()),
        "Compared Diagnosis text with the official exercise label mapped from ICD10",
        "Replaced Diagnosis with the label associated with its ICD10 code",
        "The data dictionary identifies ICD10 as the key for the eight supported diagnoses.",
    )
    df["Diagnosis"] = mapped_diagnosis

    # Yes/No spellings.
    yes_no_map = {"yes": "Yes", "y": "Yes", "no": "No", "n": "No"}
    for col in ("FollowUpBooked", "Readmitted30Days"):
        prior = df[col].copy()
        tidy = prior.str.casefold().map(yes_no_map)
        changed = tidy.notna() & tidy.ne(prior)
        unmapped = prior.ne("") & tidy.isna()
        add_note(df, changed, f"{col} spelling standardized")
        add_note(df, unmapped, f"{col} value not recognized and set missing")
        if changed.any():
            add_issue(
                f"{col} spelling standardized", col, int(changed.sum()),
                "Compared values with Yes/No after trimming and case-folding",
                "Mapped yes/y to Yes and no/n to No",
                "The required category values are Yes and No.",
            )
        if unmapped.any():
            add_issue(
                f"{col} unrecognized values", col, int(unmapped.sum()),
                "Nonblank values did not match Yes/No/Y/N",
                "Set unrecognized values to missing", "No unsupported category was guessed.",
            )
        df[col] = tidy

    # Admission and discharge dates are ISO in the source; correct a reversed pair.
    df["AdmissionDate"] = pd.to_datetime(df["AdmissionDate"], format="%Y-%m-%d", errors="coerce")
    df["DischargeDate"] = pd.to_datetime(df["DischargeDate"], format="%Y-%m-%d", errors="coerce")
    invalid_adm_or_dis = df["AdmissionDate"].isna() | df["DischargeDate"].isna()
    if invalid_adm_or_dis.any():
        raise ValueError("AdmissionDate or DischargeDate contains an unreadable date; inspect raw source.")
    backwards = df["DischargeDate"] < df["AdmissionDate"]
    if backwards.any():
        original_adm = df.loc[backwards, "AdmissionDate"].copy()
        df.loc[backwards, "AdmissionDate"] = df.loc[backwards, "DischargeDate"].to_numpy()
        df.loc[backwards, "DischargeDate"] = original_adm.to_numpy()
        add_note(df, backwards, "AdmissionDate and DischargeDate were reversed and swapped")
    add_issue(
        "Admission and discharge dates reversed", "AdmissionDate, DischargeDate", int(backwards.sum()),
        "Checked whether DischargeDate was earlier than AdmissionDate",
        "Swapped the two dates in those rows",
        "A discharge cannot precede an admission; the guide explicitly directs the pair to be swapped.",
    )

    # Birth date supports ISO, DD/MM/YYYY and DD Mon YYYY. Impossible/future dates are blank.
    dob_raw = df["DateOfBirth"].copy()
    dob = dob_raw.apply(parse_dob)
    dob_format_changed = dob.notna() & dob_raw.ne("") & ~dob_raw.str.match(r"^\d{4}-\d{2}-\d{2}$")
    add_note(df, dob_format_changed, "DateOfBirth converted to YYYY-MM-DD")
    invalid_dob = dob.isna() & dob_raw.ne("")
    future_dob = dob.notna() & (dob > df["AdmissionDate"])
    add_note(df, invalid_dob | future_dob, "DateOfBirth impossible or after admission and set missing")
    df["DateOfBirth"] = dob.mask(future_dob | invalid_dob)
    # Keep originally missing DOB visible as a separate reason.
    dob_source_blank = dob_raw.eq("")
    add_note(df, dob_source_blank, "DateOfBirth missing in source")
    add_issue(
        "DateOfBirth format conversion", "DateOfBirth", int(dob_format_changed.sum()),
        "Parsed ISO, DD/MM/YYYY and DD Mon YYYY formats",
        "Converted all valid values to datetime and exported as YYYY-MM-DD",
        "A single ISO date format is required for consistent analysis.",
    )
    add_issue(
        "Invalid or future DateOfBirth", "DateOfBirth", int((invalid_dob | future_dob).sum()),
        "Date parser failures and dates later than AdmissionDate",
        "Set 2 impossible dates and 1 future date to missing",
        "A made-up or impossible birth date must not be guessed.",
        detail=f"Invalid={int(invalid_dob.sum())}; after admission={int(future_dob.sum())}.",
    )
    missingness_rows.append({
        "Column": "DateOfBirth", "Missing rows": int(df["DateOfBirth"].isna().sum()),
        "Classification": "Missing in source or invalid/future", 
        "Decision": f"Retained blank; {int(dob_source_blank.sum())} source blank(s), {int((invalid_dob | future_dob).sum())} invalid/future blank(s).",
    })

    # Recalculate stay length and age using the guide's whole-year birthday logic.
    computed_stay = (df["DischargeDate"] - df["AdmissionDate"]).dt.days
    typed_stay = safe_float(df["LengthOfStayDays"])
    stay_changed = computed_stay.ne(typed_stay)
    add_note(df, stay_changed, "LengthOfStayDays recalculated from admission and discharge dates")
    add_issue(
        "LengthOfStayDays did not match dates", "LengthOfStayDays, AdmissionDate, DischargeDate",
        int(stay_changed.sum()), "Compared supplied stay length with discharge minus admission",
        "Recalculated LengthOfStayDays from the corrected dates",
        "The dictionary defines stay length as DischargeDate minus AdmissionDate.",
    )
    df["LengthOfStayDays"] = computed_stay

    admission = df["AdmissionDate"]
    dob_valid = df["DateOfBirth"]
    birthday_not_reached = (admission.dt.month < dob_valid.dt.month) | (
        (admission.dt.month == dob_valid.dt.month) & (admission.dt.day < dob_valid.dt.day)
    )
    calculated_age = admission.dt.year - dob_valid.dt.year - birthday_not_reached.astype("Int64")
    original_age = safe_float(df["Age"])
    age_changed = calculated_age.notna() & calculated_age.ne(original_age)
    add_note(df, age_changed, "Age recalculated from DateOfBirth and AdmissionDate")
    df["Age"] = calculated_age.where(calculated_age.notna(), original_age)
    add_issue(
        "Age did not agree with dates", "Age, DateOfBirth, AdmissionDate", int(age_changed.sum()),
        "Calculated whole-year age using whether the birthday had occurred by admission",
        "Used the calculated age whenever DateOfBirth was usable; retained supplied Age when DOB was blank/unusable",
        "Age should agree with DateOfBirth on the admission date. A typed age is retained only where DOB cannot support a calculation.",
    )
    fallback_age = df["DateOfBirth"].isna() & df["Age"].notna()
    add_note(df, fallback_age, "Age retained from source because DateOfBirth was unavailable")

    # Blood pressure split, swap only when both values meet the candidate ranges.
    bp_raw = df["BloodPressure"].copy()
    bp_parts = bp_raw.str.extract(r"^\s*(\d+)\s*/\s*(\d+)(?:\s*mmHg)?\s*$", flags=re.IGNORECASE)
    systolic = pd.to_numeric(bp_parts[0], errors="coerce")
    diastolic = pd.to_numeric(bp_parts[1], errors="coerce")
    bp_parse_error = bp_raw.ne("") & systolic.isna()
    if bp_parse_error.any():
        bad_values = sorted(bp_raw[bp_parse_error].unique().tolist())
        raise ValueError(f"Unparsed BloodPressure value(s): {bad_values}")
    swapped_bp = systolic.notna() & diastolic.notna() & (systolic < diastolic) & diastolic.between(70, 250) & systolic.between(40, 150)
    if swapped_bp.any():
        old_s = systolic.loc[swapped_bp].copy()
        systolic.loc[swapped_bp] = diastolic.loc[swapped_bp].to_numpy()
        diastolic.loc[swapped_bp] = old_s.to_numpy()
        add_note(df, swapped_bp, "Blood pressure systolic/diastolic values swapped")
    bad_systolic = systolic.notna() & ~systolic.between(70, 250)
    bad_diastolic = diastolic.notna() & ~diastolic.between(40, 150)
    add_note(df, bad_systolic | bad_diastolic, "Blood pressure component outside believable range and affected component set missing")
    systolic = systolic.mask(bad_systolic)
    diastolic = diastolic.mask(bad_diastolic)
    df["Systolic"] = systolic
    df["Diastolic"] = diastolic
    add_issue(
        "Blood pressure numbers reversed", "BloodPressure", int(swapped_bp.sum()),
        "Detected Systolic < Diastolic where both values were within candidate bounds",
        "Swapped the two values to place the higher value in Systolic",
        "Systolic must be higher than diastolic.",
    )
    bp_bad_rows = int((bad_systolic | bad_diastolic).sum())
    add_issue(
        "Blood pressure outside believable range", "Systolic, Diastolic", bp_bad_rows,
        "Checked Systolic 70-250 and Diastolic 40-150 after swap logic",
        f"Set {int(bad_systolic.sum())} Systolic and {int(bad_diastolic.sum())} Diastolic cell(s) to missing; left the other component unchanged",
        "The correct replacement value cannot be determined from the supplied reading.",
    )

    # Dosage: parse value/unit, convert grams to mg, then apply medicine-specific ranges.
    dose_raw = df["Dosage"].copy()
    dose_parts = dose_raw.str.extract(r"^\s*([0-9]*\.?[0-9]+)\s*(mg|mcg|g|units?|unit)\s*$", flags=re.IGNORECASE)
    dose_value = pd.to_numeric(dose_parts[0], errors="coerce")
    dose_unit = dose_parts[1].str.casefold().replace({"unit": "units", "units": "units"})
    dose_parse_error = dose_raw.ne("") & dose_value.isna()
    if dose_parse_error.any():
        bad_values = sorted(dose_raw[dose_parse_error].unique().tolist())
        raise ValueError(f"Unparsed Dosage value(s): {bad_values}")
    grams = dose_unit.eq("g")
    dose_value.loc[grams] = dose_value.loc[grams] * 1000
    dose_unit.loc[grams] = "mg"
    add_note(df, grams, "Dosage in grams converted to mg")
    expected_units = df["PrimaryMedication"].map({m: spec[2] for m, spec in USUAL_DOSES.items()})
    if expected_units.isna().any():
        raise ValueError("Unknown PrimaryMedication found; dose table does not cover every medicine.")
    unit_mismatch = dose_value.notna() & dose_unit.ne(expected_units)
    if unit_mismatch.any():
        # A mismatch cannot be safely converted unless the source unit itself is clear.
        add_note(df, unit_mismatch, "Dose unit does not match medicine reference unit and dose set missing")
        dose_value = dose_value.mask(unit_mismatch)
        dose_unit = dose_unit.mask(unit_mismatch)
    low_dose = df["PrimaryMedication"].map({m: spec[0] for m, spec in USUAL_DOSES.items()})
    high_dose = df["PrimaryMedication"].map({m: spec[1] for m, spec in USUAL_DOSES.items()})
    dose_outside = dose_value.notna() & ~dose_value.between(low_dose, high_dose)
    add_note(df, dose_outside, "Dose outside medicine usual single-dose range and DoseValue set missing")
    dose_value = dose_value.mask(dose_outside)
    df["DoseValue"] = dose_value
    df["DoseUnit"] = dose_unit
    add_issue(
        "Dosage in grams converted to mg", "Dosage, DoseValue, DoseUnit", int(grams.sum()),
        "Parsed the numeric dose and unit; checked for unit g",
        "Multiplied gram values by 1,000 and changed DoseUnit to mg",
        "The guide requires g-to-mg conversion; mcg and insulin units remain separate.",
    )
    add_issue(
        "Dose outside usual single-dose range", "PrimaryMedication, Dosage", int(dose_outside.sum()),
        "Compared each parsed dose with the medicine-specific table in the data dictionary",
        "Set only DoseValue to missing; preserved the medicine and unit",
        "An out-of-range amount is not corrected by guessing a likely intended dose.",
    )
    add_issue(
        "Dose unit inconsistent with medicine reference", "PrimaryMedication, Dosage", int(unit_mismatch.sum()),
        "Compared normalized unit with the unit listed for each medicine",
        "Set an unsupported mismatched dose to missing (if present)",
        "No unsafe unit conversion is guessed.",
    )

    # Numeric conversion and certain unit conversions.
    numeric_input_columns = [
        "Age", "HeartRate", "WeightKg", "HeightCm", "HbA1c", "ComorbidityCount",
        "PriorAdmissions12M", "LengthOfStayDays",
    ]
    for col in numeric_input_columns:
        df[col] = safe_float(df[col])

    # Height in metres is certain to convert exactly to centimetres.
    metres = df["HeightCm"].notna() & (df["HeightCm"] < 3)
    df.loc[metres, "HeightCm"] = (df.loc[metres, "HeightCm"] * 100).round()
    add_note(df, metres, "HeightCm in metres converted to centimetres")
    add_issue(
        "Height recorded in metres", "HeightCm", int(metres.sum()),
        "Found HeightCm values below 3",
        "Multiplied these values by 100 and rounded to whole centimetres",
        "A value such as 1.63 is metres, and converts exactly to 163 cm.",
    )

    # HbA1c mmol/mol to percentage conversion from the supplied dictionary.
    hba1c_mmol = df["HbA1c"].notna() & (df["HbA1c"] > 20)
    df.loc[hba1c_mmol, "HbA1c"] = (df.loc[hba1c_mmol, "HbA1c"] / 10.929 + 2.15).round(1)
    add_note(df, hba1c_mmol, "HbA1c mmol/mol converted to percent")
    add_issue(
        "HbA1c recorded in mmol/mol", "HbA1c", int(hba1c_mmol.sum()),
        "Found HbA1c values above 20 consistent with mmol/mol values in the guide",
        "Converted using percent = mmol/mol / 10.929 + 2.15 and rounded to 1 decimal",
        "The dictionary supplies this conversion for alternate HbA1c reporting units.",
    )

    # HbA1c is measured for diabetes stays only; blank any non-diabetes entry if encountered.
    non_diabetes_hba1c = df["ICD10"].ne("E11") & df["HbA1c"].notna()
    add_note(df, non_diabetes_hba1c, "HbA1c not applicable to non-diabetes stay and set missing")
    df.loc[non_diabetes_hba1c, "HbA1c"] = np.nan
    diabetes_hba1c_missing = df["ICD10"].eq("E11") & df["HbA1c"].isna()
    add_note(df, diabetes_hba1c_missing, "HbA1c missing for diabetes stay")
    expected_hba1c_blank = df["ICD10"].ne("E11") & df["HbA1c"].isna()
    add_note(df, expected_hba1c_blank, "HbA1c expected blank for non-diabetes stay")
    missingness_rows.append({
        "Column": "HbA1c (diabetes only)", "Missing rows": int(diabetes_hba1c_missing.sum()),
        "Classification": "Missing for diabetes stays", "Decision": "Left blank; no value was imputed.",
    })
    missingness_rows.append({
        "Column": "HbA1c (non-diabetes stays)", "Missing rows": int(expected_hba1c_blank.sum()),
        "Classification": "Expected blank", "Decision": "Correctly blank because the data dictionary says HbA1c is measured for diabetes stays only.",
    })

    # Range checks, performed after deterministic recalculations/conversions.
    range_issue_details: list[str] = []
    for col, (low, high) in RULES.items():
        numeric = pd.to_numeric(df[col], errors="coerce")
        bad = numeric.notna() & ~numeric.between(low, high)
        if bad.any():
            vals = sorted(numeric.loc[bad].dropna().unique().tolist())
            add_note(df, bad, f"{col} outside {low}-{high} and set missing")
            df.loc[bad, col] = np.nan
            range_issue_details.append(f"{col}: {int(bad.sum())} ({vals})")
            add_issue(
                f"{col} outside believable range", col, int(bad.sum()),
                f"Checked the exercise range {low} to {high}; values found: {vals}",
                "Set out-of-range value(s) to missing",
                "The correct clinical value cannot be inferred safely.",
            )
    # The provided raw file includes two deceased stays incorrectly marked readmitted.
    died_readmitted = df["DischargeDisposition"].eq("Died") & df["Readmitted30Days"].eq("Yes")
    add_note(df, died_readmitted, "Died but Readmitted30Days was Yes and set Readmitted30Days missing")
    df.loc[died_readmitted, "Readmitted30Days"] = pd.NA
    add_issue(
        "Died yet readmitted", "DischargeDisposition, Readmitted30Days", int(died_readmitted.sum()),
        "Checked Died paired with Readmitted30Days = Yes",
        "Set Readmitted30Days to missing for those rows",
        "The data dictionary states readmission cannot be Yes if the patient died.",
    )

    # Attach source missingness count and note to all final rows for clinical blanks.
    # DoseValue is missing where the input was blank or a dose was rejected.
    dose_source_blank = df["Dosage"].eq("") if "Dosage" in df.columns else pd.Series(False, index=df.index)
    missingness_rows.append({
        "Column": "Sex", "Missing rows": int(df["Sex"].isna().sum()),
        "Classification": "Hidden missing value (Unknown)", "Decision": "Unknown was set to blank; no sex was inferred.",
    })
    missingness_rows.append({
        "Column": "Readmitted30Days", "Missing rows": int(df["Readmitted30Days"].isna().sum()),
        "Classification": "Logical conflict (deceased stay)", "Decision": "Set Yes to blank when DischargeDisposition was Died.",
    })
    missingness_rows.append({
        "Column": "DoseValue", "Missing rows": int(df["DoseValue"].isna().sum()),
        "Classification": "Source blank or rejected by dose rule",
        "Decision": "Blank for missing source dose or dose that could not be accepted under the medicine-specific range.",
    })

    # Ensure canonical text columns have no surrounding whitespace.
    for col in ("HospitalSite", "PrimaryMedication", "TreatmentOutcome", "DischargeDisposition"):
        df[col] = df[col].astype("string").str.strip()

    # Convert dates to ISO strings for CSV output; preserve NaN as empty cells.
    df["DateOfBirth"] = pd.to_datetime(df["DateOfBirth"], errors="coerce").dt.strftime("%Y-%m-%d")
    for col in ("AdmissionDate", "DischargeDate"):
        df[col] = pd.to_datetime(df[col], errors="coerce").dt.strftime("%Y-%m-%d")

    # Whole-number columns are stored as nullable integers; decimal columns retain precision.
    for col in WHOLE_NUMBER_COLUMNS:
        df[col] = pd.to_numeric(df[col], errors="coerce").round().astype("Int64")
    for col in ("WeightKg", "HbA1c", "DoseValue"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["DoseUnit"] = df["DoseUnit"].astype("string")

    # Fill missingness audit for remaining numeric columns, counting only retained stays.
    # Missing rows in fields with source blanks have already been noted above. For fields
    # with no source blanks, range-driven missingness is reported by the issue table.
    pd.DataFrame(missingness_rows).to_csv(output_dir / "missingness_summary.csv", index=False)

    # The final data schema is exactly the one requested in the guide.
    clean = df[OUTPUT_ORDER].copy().sort_values("PatientID").reset_index(drop=True)
    clean["CleaningNote"] = clean["CleaningNote"].fillna("").astype(str).str.strip("; ")
    clean_path = output_dir / "patients_clean.csv"
    clean.to_csv(clean_path, index=False, encoding="utf-8-sig", date_format="%Y-%m-%d")

    # Re-open the saved CSV to validate exactly what a reviewer will receive.
    check = pd.read_csv(clean_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    clean_numeric = clean.copy()
    date_check_adm = pd.to_datetime(check["AdmissionDate"], errors="coerce")
    date_check_dis = pd.to_datetime(check["DischargeDate"], errors="coerce")
    date_check_dob = pd.to_datetime(check["DateOfBirth"], errors="coerce")
    age_check = pd.to_numeric(check["Age"], errors="coerce")
    stay_check = pd.to_numeric(check["LengthOfStayDays"], errors="coerce")
    systolic_check = pd.to_numeric(check["Systolic"], errors="coerce")
    diastolic_check = pd.to_numeric(check["Diastolic"], errors="coerce")

    qc_checks = []
    def qc(name: str, passed: bool, detail: str) -> None:
        qc_checks.append({"Check": name, "Status": "PASS" if passed else "FAIL", "Detail": detail})

    qc("One row per PatientID", check["PatientID"].is_unique and len(check) == check["PatientID"].nunique(),
       f"Rows={len(check)}; unique PatientIDs={check['PatientID'].nunique()}")
    qc("Final row count", len(check) == 1200, f"Expected 1,200; found {len(check)}")
    qc("All admission/discharge dates parse", date_check_adm.notna().all() and date_check_dis.notna().all(),
       f"Admission invalid={int(date_check_adm.isna().sum())}; discharge invalid={int(date_check_dis.isna().sum())}")
    qc("Discharge is not before admission", (date_check_dis >= date_check_adm).all(),
       f"Rows with discharge before admission={int((date_check_dis < date_check_adm).sum())}")
    calculated_stay_check = (date_check_dis - date_check_adm).dt.days
    qc("LengthOfStayDays agrees with dates", stay_check.eq(calculated_stay_check).all(),
       f"Mismatches={int(stay_check.ne(calculated_stay_check).sum())}")
    future_birth = date_check_dob.notna() & date_check_adm.notna() & (date_check_dob > date_check_adm)
    qc("No DateOfBirth after admission", not future_birth.any(), f"Rows={int(future_birth.sum())}")
    for col, (low, high) in RULES.items():
        values = pd.to_numeric(check[col], errors="coerce")
        passed = values.dropna().between(low, high).all()
        qc(f"{col} within {low}-{high}", bool(passed),
           f"Min={values.min()}; max={values.max()}; missing={int(values.isna().sum())}")
    both_bp = systolic_check.notna() & diastolic_check.notna()
    bp_order_ok = (systolic_check[both_bp] > diastolic_check[both_bp]).all()
    qc("Systolic greater than Diastolic when both present", bool(bp_order_ok),
       f"Comparable readings={int(both_bp.sum())}; failures={int((systolic_check[both_bp] <= diastolic_check[both_bp]).sum())}")
    qc("Sex values canonical", check["Sex"].replace("", np.nan).dropna().isin(["Female", "Male"]).all(),
       f"Distinct nonmissing values={sorted(check.loc[check['Sex'] != '', 'Sex'].unique().tolist())}")
    qc("Diagnosis matches ICD10", check.apply(lambda r: (r["Diagnosis"] == CODES.get(r["ICD10"])), axis=1).all(),
       "Compared each clean Diagnosis with the eight-code mapping")
    qc("HbA1c populated only for diabetes", (check.loc[check["ICD10"] != "E11", "HbA1c"] == "").all(),
       f"Non-diabetes HbA1c populated={int((check.loc[check['ICD10'] != 'E11', 'HbA1c'] != '').sum())}")
    qc("Yes/No labels canonical", all(check[c].replace("", np.nan).dropna().isin(["Yes", "No"]).all() for c in ["FollowUpBooked", "Readmitted30Days"]),
       "FollowUpBooked and Readmitted30Days contain only Yes/No or blank")
    died_yes = (check["DischargeDisposition"].eq("Died") & check["Readmitted30Days"].eq("Yes")).sum()
    qc("No deceased stay marked readmitted", died_yes == 0, f"Rows={int(died_yes)}")
    qc("Each medicine has the reference unit", all(
        (check.loc[check["PrimaryMedication"] == med, "DoseUnit"].replace("", np.nan).dropna() == spec[2]).all()
        for med, spec in USUAL_DOSES.items()), "DoseUnit checked against the medicine table")
    dose_qc_ok = True
    for med, (low, high, unit) in USUAL_DOSES.items():
        med_rows = check.loc[check["PrimaryMedication"] == med]
        vals = pd.to_numeric(med_rows["DoseValue"], errors="coerce").dropna()
        units = med_rows.loc[vals.index, "DoseUnit"]
        if not vals.between(low, high).all() or not (units == unit).all():
            dose_qc_ok = False
    qc("Dose values within each medicine reference range", dose_qc_ok,
       "Nonmissing dose values checked against the data dictionary")
    qc("Raw input unchanged", sha256_file(input_file) == raw_hash_before,
       f"SHA-256={raw_hash_before}")

    qc_df = pd.DataFrame(qc_checks)
    qc_df.to_csv(output_dir / "quality_checks.csv", index=False)
    if (qc_df["Status"] != "PASS").any():
        failures = qc_df.loc[qc_df["Status"] != "PASS"].to_dict("records")
        raise AssertionError(f"Quality checks failed: {failures}")

    # Descriptive statistics use the clean saved dataset. HbA1c is summarized for E11 only.
    numeric_stats_rows = []
    for col in NUMERIC_SUMMARY_COLUMNS:
        values = pd.to_numeric(clean[col], errors="coerce")
        if col == "HbA1c":
            values = values.loc[clean["ICD10"].eq("E11")]
        numeric_stats_rows.append({
            "Column": col,
            "Count": int(values.count()),
            "Missing": int(values.isna().sum()),
            "Mean": values.mean(),
            "Median": values.median(),
            "SD": values.std(ddof=1),
            "Min": values.min(),
            "Max": values.max(),
            "Population note": "Diabetes stays only" if col == "HbA1c" else "All clean stays",
        })
    numeric_stats = pd.DataFrame(numeric_stats_rows)
    for col in ["Mean", "Median", "SD", "Min", "Max"]:
        numeric_stats[col] = numeric_stats[col].round(2)
    numeric_stats.to_csv(output_dir / "numeric_statistics.csv", index=False)

    category_stats = pd.concat([count_categories(clean, col) for col in CATEGORY_COLUMNS], ignore_index=True)
    category_stats.to_csv(output_dir / "category_statistics.csv", index=False)

    diagnosis_stay = clean.groupby("Diagnosis").agg(
        Stays=("PatientID", "count"),
        MedianStayDays=("LengthOfStayDays", "median"),
        MeanStayDays=("LengthOfStayDays", "mean"),
    ).reset_index().sort_values(["MedianStayDays", "Stays"], ascending=[False, False])
    diagnosis_stay["MeanStayDays"] = diagnosis_stay["MeanStayDays"].round(2)
    diagnosis_stay.to_csv(output_dir / "diagnosis_stay_summary.csv", index=False)

    site_summary = clean.groupby("HospitalSite").agg(
        Stays=("PatientID", "count"),
        MedianStayDays=("LengthOfStayDays", "median"),
        Improved=("TreatmentOutcome", lambda s: int((s == "Improved").sum())),
        Died=("DischargeDisposition", lambda s: int((s == "Died").sum())),
    ).reset_index()
    site_summary["ImprovedPercent"] = (site_summary["Improved"] / site_summary["Stays"] * 100).round(1)
    site_summary["DiedPercent"] = (site_summary["Died"] / site_summary["Stays"] * 100).round(1)
    site_summary.to_csv(output_dir / "hospital_site_summary.csv", index=False)

    # Missingness audit after cleaning, using column-wise clean-file blanks.
    final_missing = []
    for col in OUTPUT_ORDER[:-1]:
        if col in clean.columns:
            final_missing.append({"Column": col, "Missing rows in clean file": int(clean[col].isna().sum()) if clean[col].dtype != "object" else int(clean[col].isna().sum() + clean[col].eq("").sum())})
    pd.DataFrame(final_missing).to_csv(output_dir / "clean_file_missing_counts.csv", index=False)

    # Export issue-level log and a compact metadata/summary JSON for the report builder.
    issues_df = pd.DataFrame(issues)
    issues_df.to_csv(output_dir / "cleaning_issues.csv", index=False)

    raw_hash_after = sha256_file(input_file)
    if raw_hash_after != raw_hash_before:
        raise AssertionError("Raw input changed during cleaning; stop and inspect.")

    # Findings are generated from the clean data, not assumed in advance.
    overall_median_stay = float(pd.to_numeric(clean["LengthOfStayDays"]).median())
    longest_diagnosis = diagnosis_stay.iloc[0]
    outcome_counts = clean["TreatmentOutcome"].value_counts()
    improved_count = int(outcome_counts.get("Improved", 0))
    improved_pct = round(improved_count / len(clean) * 100, 1)
    followup_yes = int((clean["FollowUpBooked"] == "Yes").sum())
    followup_pct = round(followup_yes / len(clean) * 100, 1)
    highest_site = site_summary.sort_values("Stays", ascending=False).iloc[0]
    findings = [
        f"{longest_diagnosis['Diagnosis']} had the longest median stay at {int(longest_diagnosis['MedianStayDays'])} days; the overall median stay was {overall_median_stay:g} days ({int(longest_diagnosis['Stays'])} stays).",
        f"{improved_count:,} of {len(clean):,} stays ({improved_pct}%) were recorded as Improved at discharge.",
        f"{highest_site['HospitalSite']} accounted for the largest share of admissions: {int(highest_site['Stays']):,} of {len(clean):,} stays ({round(highest_site['Stays']/len(clean)*100,1)}%).",
    ]

    summary = {
        "task": "Workora Healthcare & Pharmacy Data Analytics - Task 1: Healthcare Data Cleaning & Understanding",
        "source_file": input_file.name,
        "raw_shape": list(raw.shape),
        "clean_shape": list(clean.shape),
        "rows_raw": int(len(raw)),
        "exact_duplicate_rows_removed": int(len(exact_duplicate_audit)),
        "repeated_patientid_groups": repeated_id_groups,
        "repeated_patientid_extra_rows_removed": repeated_id_rows_removed,
        "rows_clean": int(len(clean)),
        "unique_patientids_clean": int(clean["PatientID"].nunique()),
        "raw_sha256": raw_hash_before,
        "raw_sha256_after": raw_hash_after,
        "all_quality_checks_passed": bool((qc_df["Status"] == "PASS").all()),
        "quality_check_count": int(len(qc_df)),
        "findings": findings,
        "output_files": [
            "patients_clean.csv", "cleaning_issues.csv", "missingness_summary.csv",
            "numeric_statistics.csv", "category_statistics.csv", "diagnosis_stay_summary.csv",
            "hospital_site_summary.csv", "quality_checks.csv", "patient_id_conflicts.csv",
            "patient_id_conflict_rows_removed.csv", "exact_duplicate_rows_removed.csv",
            "clean_file_missing_counts.csv",
        ],
    }
    (output_dir / "cleaning_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")

    print("Cleaning completed successfully.")
    print(f"Raw rows: {len(raw):,}; exact copies removed: {len(exact_duplicate_audit):,}; "
          f"conflicting PatientID rows removed: {repeated_id_rows_removed:,}; final rows: {len(clean):,}.")
    print(f"Unique PatientIDs: {clean['PatientID'].nunique():,}; quality checks passed: {(qc_df['Status'] == 'PASS').sum()}/{len(qc_df)}.")
    print(f"Clean CSV: {clean_path}")
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean and profile the Workora hospital admissions dataset.")
    parser.add_argument("--input", default="patients_admissions_raw.csv", help="Path to untouched raw CSV")
    parser.add_argument("--output-dir", default="output", help="Directory for cleaned data and audit outputs")
    args = parser.parse_args()
    summary = clean_dataset(Path(args.input), Path(args.output_dir))
    print("\nKey findings:")
    for number, finding in enumerate(summary["findings"], start=1):
        print(f"{number}. {finding}")


if __name__ == "__main__":
    main()
