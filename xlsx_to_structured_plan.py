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
FormKit/Sources/FormKit/PlanGeneration/XLSXPlanSource.swift so the two
parsers can't silently disagree about where a session's date/description
live:

  - Column A: merged per month block, holding the 1st of that month (a
    "month anchor", not any individual session's actual date).
  - Column B: day name, sometimes with a note after a dash.
  - Column C: day-of-month integer.
  - A "Location" header cell: location (optional).
  - A "Core session" header cell: the session most members do.
  - An "800/1500" header cell: alternative session for members training
    for those distances — this is an *alternative* to the core session,
    not an addition to it, so it must never be presented as a second
    required workout.
  - A "Potential Races" header cell: race notes for that date. This is
    informational only — it has nothing to do with what the workout
    itself is, so it must never be folded into `target_description`
    (where matching/planned-volume logic could mistake it for part of
    the workout, or a narrative generator could mistake a race mention
    for what the day's session actually is).

The Location/Core/800-1500/Races columns are located by matching the
header row's own text (loosely — casing and exact wording have drifted
between months), not by hardcoded column letters, mirroring the Swift
importer's fix for the same club having reordered/renamed these columns
before. B and C remain positionally derived from column A rather than
header-driven, same as the Swift side.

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


def resolve_header_columns(header_row):
    """Locates each field's column by matching the header row's own cell
    text (loose, case-insensitive) instead of assuming a fixed letter —
    mirrors XLSXPlanSource.swift's `resolveColumns`."""
    columns = {"location": None, "core": None, "track": None, "races": None}
    for cell in header_row:
        if cell.value is None:
            continue
        text = str(cell.value).strip().lower()
        if not text:
            continue
        if columns["location"] is None and "location" in text:
            columns["location"] = cell.column_letter
        if columns["core"] is None and "core" in text:
            columns["core"] = cell.column_letter
        if columns["track"] is None and "800" in text and "1500" in text:
            columns["track"] = cell.column_letter
        if columns["races"] is None and "race" in text:
            columns["races"] = cell.column_letter
    return columns


def build_target_description(core_session, track_session):
    """The workout itself — core session plus, if present, the 800/1500
    session. The two are alternatives (do one or the other), never both,
    so the 800/1500 line is always labelled as such rather than reading
    like a second required workout."""
    if core_session and track_session:
        if core_session == track_session:
            # Some weeks the club puts the identical text in both columns —
            # one session for everyone, not a distinct alternative.
            return f"Core: {core_session}"
        return f"Core: {core_session}\nAlternative (800/1500): {track_session}"
    if core_session:
        return f"Core: {core_session}"
    if track_session:
        return f"800/1500: {track_session}"
    return ""


def build_instructions(day_info, location, races):
    """Everything about the session that isn't the workout itself —
    location, a same-day note, and any potential-race mention. Kept
    separate from `target_description` deliberately: race notes describe
    upcoming races members might target, not what today's workout is, so
    they must never be presented (or matched/narrated against a completed
    activity) as if they were part of the plan."""
    lines = []
    if location:
        lines.append(f"Location: {location}")
    if day_info and "-" in day_info:
        lines.append(f"Note: {day_info}")
    if races:
        lines.append(f"Races: {races}")
    return "\n".join(lines) or None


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

        columns = resolve_header_columns(rows[header_row_index])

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

            core_session = cell_text(row, columns["core"]) if columns["core"] else None
            track_session = cell_text(row, columns["track"]) if columns["track"] else None
            if core_session is None and track_session is None:
                continue

            target_description = build_target_description(core_session, track_session)
            instructions = build_instructions(
                day_info=cell_text(row, "B"),
                location=cell_text(row, columns["location"]) if columns["location"] else None,
                races=cell_text(row, columns["races"]) if columns["races"] else None,
            )

            structured_definition = extract_structured_definition(core_session) or extract_structured_definition(
                track_session
            )

            sessions.append({
                "date": session_date.isoformat(),
                "activity_type": "run",
                "target_description": target_description,
                "instructions": instructions,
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
