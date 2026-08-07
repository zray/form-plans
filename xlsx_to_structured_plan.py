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
    for those distances — an *alternative* to the core session, not an
    addition to it, and not the session this plan's athlete runs, so it's
    dropped entirely: neither its text nor its interval structure is
    extracted. It's used only on a day the club listed no core session at
    all, where it isn't an alternative to anything. (Mirrored app-side by
    FormKit's `ClubSessionDescription`, which also strips it back out of
    any plan JSON generated before this rule existed.)
  - A "Potential Races" header cell: race notes for that date —
    intentionally not extracted. It's a calendar FYI about upcoming races,
    not part of that day's workout, and folding it into
    `target_description` has previously caused a race mention to be
    narrated as if it were the day's planned session.

The Location/Core/800-1500 columns are located by matching the header
row's own text (loosely — casing and exact wording have drifted between
months), not by hardcoded column letters, since the club has reordered/
renamed these columns before. B and C remain positionally derived from
column A rather than header-driven.

Structured-interval extraction (the one thing this script does that the
Swift importer doesn't) is best-effort: a session description is only
given a `structured_definition` when it matches a recognizable "N x
<work>" pattern (distance in meters, or a duration in minutes/seconds),
including the common club-shorthand nested form "N x (<work>, <rest>)"
and "N x (M x <work>, <rest>)". Rows that don't match keep
`structured_definition: null` and fall back to being a plain free-text
planned session, same as today — partial coverage across ~2 years of
variably-worded spreadsheets is an acceptable, non-blocking outcome.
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

DISTANCE_INTERVAL_PATTERN = re.compile(r"(\d+)\s*x\s*(\d+)\s*m\b", re.IGNORECASE)
MINUTE_INTERVAL_PATTERN = re.compile(r"(\d+)\s*x\s*(\d+)\s*(?:min|mins|minute|minutes)\b", re.IGNORECASE)
SECOND_INTERVAL_PATTERN = re.compile(r"(\d+)\s*x\s*(\d+)\s*(?:s|sec|secs|second|seconds)\b", re.IGNORECASE)
# Track distances are sometimes written with the "m" dropped when a pace
# target follows, e.g. "4x400@5k" or "5 x 400 @ increasing pace" — the "@"
# is what makes "400" unambiguously a distance rather than a bare number.
DISTANCE_AT_PACE_PATTERN = re.compile(r"(\d+)\s*x\s*(\d+)\s*@", re.IGNORECASE)
# The club's shorthand for a repeated group, e.g. "5 x (600m, 1 min rec,
# 400m)" or "3 x (4x400@5k, 1 min rec), 4 min bet sets". A range like
# "3-4 x (...)" takes the lower bound — repeat_count needs one concrete
# number, and the lower bound is the conservative (never-overstated) choice.
NESTED_GROUP_PATTERN = re.compile(r"(\d+)(?:\s*-\s*\d+)?\s*x\s*\(([^)]*)\)", re.IGNORECASE)
REST_KEYWORD_PATTERN = re.compile(r"\b(?:rec|recovery|rest)\b", re.IGNORECASE)
RECOVERY_PATTERN = re.compile(
    r"(\d+)\s*(?:s|sec|secs|second|seconds)\s*(?:rec|recovery|rest)?\b|"
    r"(\d+)\s*(?:min|mins|minute|minutes)\s*(?:rec|recovery|rest)?\b",
    re.IGNORECASE,
)
# Plain "<N><unit>" work tokens with no "x" multiplier, used when
# classifying the comma-separated pieces inside a nested group (each piece
# is implicitly repeated once per outer rep unless it's itself an "N x M"
# sub-interval).
WORK_TOKEN_PATTERNS = (
    (re.compile(r"^(\d+)\s*m\b", re.IGNORECASE), "distance"),
    (re.compile(r"^(\d+)\s*(?:min|mins|minute|minutes)\b", re.IGNORECASE), "duration_minutes"),
    (re.compile(r"^(\d+)\s*(?:s|sec|secs|second|seconds)\b", re.IGNORECASE), "duration_seconds"),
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
    the club has reordered/renamed these columns before."""
    columns = {"location": None, "core": None, "track": None}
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
    return columns


def build_description(day_info, location, core_session, track_session):
    """The full session text — the core workout, plus location and same-day
    note.

    The 800/1500 column is deliberately dropped: it's an *alternative* for
    members racing those distances, not a second workout, and not the
    session this plan's athlete runs. Emitting it (previously as an
    "Alternative (800/1500):" line) put someone else's session in front of
    the app's plan generation, its editorial prose, and its intensity
    detection — which keyword-matches the whole description. It survives
    only when the club listed nothing else that day, where it isn't an
    alternative to anything.

    Race notes are likewise not included here or anywhere else in the
    output: they're a calendar FYI about upcoming races, not part of that
    day's workout.
    """
    lines = []
    if core_session:
        lines.append(f"Core: {core_session}")
    elif track_session:
        lines.append(f"800/1500: {track_session}")
    if location:
        lines.append(f"Location: {location}")
    if day_info and "-" in day_info:
        lines.append(f"Note: {day_info}")
    return "\n".join(lines)


def _earliest_flat_match(text):
    """Returns (match, unit) for the earliest "N x <work>" occurrence in
    text (distance, minutes, seconds, or an "@"-implied distance), or None."""
    candidates = []
    for pattern, unit in (
        (DISTANCE_INTERVAL_PATTERN, "distance"),
        (MINUTE_INTERVAL_PATTERN, "duration_minutes"),
        (SECOND_INTERVAL_PATTERN, "duration_seconds"),
        (DISTANCE_AT_PACE_PATTERN, "distance"),
    ):
        match = pattern.search(text)
        if match:
            candidates.append((match.start(), match, unit))
    if not candidates:
        return None
    _, match, unit = min(candidates, key=lambda candidate: candidate[0])
    return match, unit


def _work_segment_and_label(repeat_count, unit, value):
    if unit == "distance":
        return (
            {"kind": "work", "repeat_count": repeat_count, "target_distance_meters": value},
            f"{repeat_count} x {int(value)}m",
        )
    if unit == "duration_minutes":
        return (
            {"kind": "work", "repeat_count": repeat_count, "target_duration_seconds": value * 60},
            f"{repeat_count} x {int(value)} min",
        )
    return (
        {"kind": "work", "repeat_count": repeat_count, "target_duration_seconds": value},
        f"{repeat_count} x {int(value)}s",
    )


def _recovery_seconds(text):
    match = RECOVERY_PATTERN.search(text)
    if not match:
        return None
    if match.group(1):
        return float(match.group(1))
    return float(match.group(2)) * 60


def _classify_inner_token(token):
    """Classifies one comma-separated piece from inside a "N x (...)" group.
    Returns ("work", unit, value, occurrences) | ("rest", seconds) | None
    for a piece with no extractable number (e.g. "1 lap", "bet reps")."""
    nested = _earliest_flat_match(token)
    if nested:
        match, unit = nested
        return "work", unit, float(match.group(2)), int(match.group(1))

    if REST_KEYWORD_PATTERN.search(token):
        seconds = _recovery_seconds(token)
        if seconds is not None:
            return "rest", seconds
        return None

    for pattern, unit in WORK_TOKEN_PATTERNS:
        match = pattern.match(token)
        if match:
            return "work", unit, float(match.group(1)), 1

    return None


def _extract_nested_group(text):
    """Best-effort extraction for the club's repeated-group shorthand, e.g.
    "5 x (600m, 1 min rec, 400m)" or "3 x (4x400@5k, 1 min rec)". Each
    comma-separated piece inside the parens is classified as work, rest, or
    unquantifiable (dropped). Distinct work values become distinct segments
    (repeat_count = outer reps x occurrences per rep) in first-occurrence
    order, so a genuine pyramid (e.g. 600m, 600m, 400m) is represented
    faithfully. Rest is only attached when the group reduces to a single
    distinct work value — with multiple distinct work values there's no
    single rest gap left to describe, and guessing one would be more
    misleading than omitting it (rest doesn't factor into structure
    matching, only into the completed-workout distance overlay).
    """
    match = NESTED_GROUP_PATTERN.search(text)
    if not match:
        return None

    outer_count = int(match.group(1))
    tokens = [token.strip() for token in match.group(2).split(",") if token.strip()]

    work_values = []  # ordered [unit, value, occurrences_per_outer_rep]
    rest_seconds = None
    for token in tokens:
        classified = _classify_inner_token(token)
        if classified is None:
            continue
        if classified[0] == "work":
            _, unit, value, occurrences = classified
            existing = next((w for w in work_values if w[0] == unit and w[1] == value), None)
            if existing:
                existing[2] += occurrences
            else:
                work_values.append([unit, value, occurrences])
        elif rest_seconds is None:
            rest_seconds = classified[1]

    if not work_values:
        return None

    segments = [{"kind": "warmup", "repeat_count": 1, "target_distance_meters": DEFAULT_WARMUP_COOLDOWN_METERS}]
    summary_parts = []
    is_uniform = len(work_values) == 1
    for unit, value, occurrences in work_values:
        repeat_count = outer_count * occurrences
        work_segment, label = _work_segment_and_label(repeat_count, unit, value)
        segments.append(work_segment)
        summary_parts.append(label)
        if is_uniform and rest_seconds is not None:
            segments.append({"kind": "rest", "repeat_count": repeat_count, "target_duration_seconds": rest_seconds})
    segments.append({"kind": "cooldown", "repeat_count": 1, "target_distance_meters": DEFAULT_WARMUP_COOLDOWN_METERS})

    return {"segments": segments, "summary": " + ".join(summary_parts)}


def _extract_flat_definition(text):
    flat = _earliest_flat_match(text)
    if not flat:
        return None
    match, unit = flat

    rep_count = int(match.group(1))
    rep_value = float(match.group(2))
    recovery_seconds = _recovery_seconds(text[match.end():])

    work_segment, summary = _work_segment_and_label(rep_count, unit, rep_value)
    segments = [
        {"kind": "warmup", "repeat_count": 1, "target_distance_meters": DEFAULT_WARMUP_COOLDOWN_METERS},
        work_segment,
    ]
    if recovery_seconds is not None:
        segments.append({"kind": "rest", "repeat_count": rep_count, "target_duration_seconds": recovery_seconds})
    segments.append({"kind": "cooldown", "repeat_count": 1, "target_distance_meters": DEFAULT_WARMUP_COOLDOWN_METERS})

    return {"segments": segments, "summary": summary}


def extract_structured_definition(text):
    """Best-effort "N x <work>" interval extraction — see module docstring.
    Tries the nested-group shorthand first (since when parens are present
    they're the real structure), then falls back to a flat "N x <work>"
    match anywhere in the text. Returns None if neither is found."""
    if not text:
        return None
    return _extract_nested_group(text) or _extract_flat_definition(text)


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

            description = build_description(
                day_info=cell_text(row, "B"),
                location=cell_text(row, columns["location"]) if columns["location"] else None,
                core_session=core_session,
                track_session=track_session,
            )

            # Structure comes from the core session only. Falling back to
            # the 800/1500 column when the core text has no recognizable
            # "N x <work>" pattern used to hand the app a structure — and
            # therefore a distance, an intensity, and a matching target —
            # belonging to a session the athlete never runs: e.g. a core
            # "8k progression run" arriving as the alternative's "4 x 6
            # min". A core session whose prose doesn't parse is meant to
            # stay unstructured (structured_definition: null) and fall back
            # to plain free text, exactly like any other unparseable row.
            # The alternative is consulted only when the club listed no
            # core session at all, matching build_description above.
            if core_session:
                structured_definition = extract_structured_definition(core_session)
            else:
                structured_definition = extract_structured_definition(track_session)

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
