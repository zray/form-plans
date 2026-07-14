#!/usr/bin/env python3
"""
Converts historic B&C Endurance training-plan spreadsheets into the
structured JSON format the Form app's `RemoteStructuredPlanSource`
(FormKit, in the private zray/form repo) fetches.

This lives in its own public repo, separate from the private Form app
repo, specifically so this plan data (non-sensitive) can be hosted over
plain raw.githubusercontent.com without exposing anything from the main
app repo (which has other, more sensitive fixtures — real GPS traces —
committed to it).

Run manually:

    python3 xlsx_to_structured_plan.py \\
        --input-dir ~/TrainingPlans \\
        --output-dir plans

Then commit and push `plans/` — the app fetches it over
raw.githubusercontent.com, no server or Pages setup needed.

Column layout mirrors the private Form repo's
FormKit/Sources/FormKit/PlanGeneration/XLSXPlanSource.swift exactly
(ported, not re-derived) so the two parsers can't silently disagree
about where a session's date/description live:

  - Column A: merged per month block, holding the 1st of that month (a
    "month anchor", not any individual session's actual date).
  - Column B: day name, sometimes with a note after a dash.
  - Column C: day-of-month integer.
  - Column D: location (optional).
  - Column E: "Core session" description.
  - Column G: "800/1500" alternative session description (optional).
  - Column I: "Potential Races" note (optional).

Structured-interval extraction (the one thing this script does that the
Swift importer doesn't) is best-effort: a session description is only
given a `structured_definition` when it matches a recognizable
"N x Dm" pattern. Rows that don't match keep `structured_definition: null`
and fall back to being a plain free-text planned session, same as today —
partial coverage across ~2 years of variably-worded spreadsheets is an
acceptable, non-blocking outcome.
"""

import argparse
import json
import re
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string

# Reps/rest default to 2km if a session doesn't otherwise specify one —
# most B&C track sessions start with a shared warmup/cooldown that isn't
# written out per-row.
DEFAULT_WARMUP_COOLDOWN_METERS = 2000.0

INTERVAL_PATTERN = re.compile(r"(\d+)\s*x\s*(\d+)\s*m\b", re.IGNORECASE)
RECOVERY_PATTERN = re.compile(
    r"(\d+)\s*(?:s|sec|secs|second|seconds)\s*(?:rec|recovery|rest)?\b|"
    r"(\d+)\s*(?:min|mins|minute|minutes)\s*(?:rec|recovery|rest)?\b",
    re.IGNORECASE,
)


def _cell(row, column_letter):
    index = column_index_from_string(column_letter) - 1
    return row[index] if index < len(row) else None


def cell_text(row, column_letter):
    cell = _cell(row, column_letter)
    if cell is None or cell.value is None:
        return None
    text = str(cell.value).strip()
    return text or None


def cell_date(row, column_letter):
    cell = _cell(row, column_letter)
    if cell is not None and isinstance(cell.value, (datetime, date)):
        return cell.value
    return None


def build_description(day_info, location, core_session, track_session, races):
    lines = []
    if core_session:
        lines.append(f"Core: {core_session}")
    if track_session:
        lines.append(f"800/1500: {track_session}")
    if location:
        lines.append(f"Location: {location}")
    if day_info and "-" in day_info:
        lines.append(f"Note: {day_info}")
    if races:
        lines.append(f"Races: {races}")
    return "\n".join(lines)


def extract_structured_definition(text):
    """Best-effort "N x Dm" interval extraction. Returns None if the text
    doesn't contain a recognizable rep x distance pattern."""
    if not text:
        return None

    match = INTERVAL_PATTERN.search(text)
    if not match:
        return None

    rep_count = int(match.group(1))
    rep_distance = float(match.group(2))

    recovery_seconds = None
    recovery_match = RECOVERY_PATTERN.search(text[match.end():])
    if recovery_match:
        if recovery_match.group(1):
            recovery_seconds = float(recovery_match.group(1))
        elif recovery_match.group(2):
            recovery_seconds = float(recovery_match.group(2)) * 60

    segments = [
        {"kind": "warmup", "repeat_count": 1, "target_distance_meters": DEFAULT_WARMUP_COOLDOWN_METERS},
        {"kind": "work", "repeat_count": rep_count, "target_distance_meters": rep_distance},
    ]
    if recovery_seconds is not None:
        segments.append({"kind": "rest", "repeat_count": rep_count, "target_duration_seconds": recovery_seconds})
    segments.append({"kind": "cooldown", "repeat_count": 1, "target_distance_meters": DEFAULT_WARMUP_COOLDOWN_METERS})

    return {
        "segments": segments,
        "summary": f"{rep_count} x {int(rep_distance)}m",
    }


def parse_workbook(path):
    workbook = openpyxl.load_workbook(path, data_only=True)
    sessions = []

    for worksheet in workbook.worksheets:
        rows = list(worksheet.iter_rows())

        header_row_index = None
        for index, row in enumerate(rows):
            if cell_text(row, "A") == "Date":
                header_row_index = index
                break
        if header_row_index is None:
            continue

        month_anchor = None
        for row in rows[header_row_index + 1:]:
            anchor = cell_date(row, "A")
            if anchor is not None:
                month_anchor = anchor

            if month_anchor is None:
                continue

            day_text = cell_text(row, "C")
            if day_text is None or not day_text.strip().isdigit():
                continue
            day = int(day_text)

            try:
                session_date = date(month_anchor.year, month_anchor.month, day)
            except ValueError:
                continue

            core_session = cell_text(row, "E")
            track_session = cell_text(row, "G")
            if core_session is None and track_session is None:
                continue

            description = build_description(
                day_info=cell_text(row, "B"),
                location=cell_text(row, "D"),
                core_session=core_session,
                track_session=track_session,
                races=cell_text(row, "I"),
            )

            structured_definition = extract_structured_definition(core_session) or extract_structured_definition(
                track_session
            )

            sessions.append({
                "date": session_date.isoformat(),
                "activity_type": "run",
                "target_description": description,
                "structured_definition": structured_definition,
            })

    return sessions


def write_output(sessions, output_dir):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    by_month = defaultdict(list)
    for session in sessions:
        month = session["date"][:7]  # "YYYY-MM"
        by_month[month].append(session)

    for month, month_sessions in by_month.items():
        month_sessions.sort(key=lambda s: s["date"])
        payload = {
            "schema_version": 1,
            "month": month,
            "sessions": month_sessions,
        }
        (output_dir / f"{month}.json").write_text(json.dumps(payload, indent=2))

    index = {"schema_version": 1, "months": sorted(by_month.keys())}
    (output_dir / "index.json").write_text(json.dumps(index, indent=2))

    return sorted(by_month.keys())


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input-dir", required=True, help="Directory containing historic .xlsx plan files")
    parser.add_argument("--output-dir", required=True, help="Directory to write month JSON files + index.json into")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    all_sessions = []
    for xlsx_path in sorted(input_dir.glob("*.xlsx")):
        sessions = parse_workbook(xlsx_path)
        print(f"{xlsx_path.name}: {len(sessions)} sessions "
              f"({sum(1 for s in sessions if s['structured_definition'])} structured)")
        all_sessions.extend(sessions)

    months = write_output(all_sessions, args.output_dir)
    print(f"Wrote {len(months)} month file(s) to {args.output_dir}: {', '.join(months)}")


if __name__ == "__main__":
    main()
