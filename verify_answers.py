#!/usr/bin/env python3
"""verify_answers.py - independent verification of QA project answers Q4 and Q5.

    Q4: All reports on build 3/12/2024.
    Q5: All users who did NOT submit a report on 3/18/2024.

The two Excel dumps are the ground truth. This script computes both answers
straight from the .xlsx files with explicit, documented rules, then (unless
--no-db is given) computes the same answers from the MongoDB collections the
main script loaded and compares them. MongoDB access is strictly read-only:
the only database operation used is find(). Finally it checks the main
script's own answer files (build.txt, notbuild.txt) and recognizes whether
build.txt came from a regular run (duplicates removed) or a --keepdups run.

It does not import or call the main script, so it is an independent check.

Examples:
    python verify_answers.py
    python verify_answers.py --no-db
    python verify_answers.py --db qa_defect_demo --collections test test2 --verbose
    python verify_answers.py --build-file build.txt --notbuild-file notbuild.txt
    python verify_answers.py --alias "testera=tester a" --output q4_q5.txt
"""

import argparse
import ast
import difflib
import os
import re
import sys
import textwrap
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_C1 = SCRIPT_DIR / "reports_a.xlsx"
DEFAULT_C2 = SCRIPT_DIR / "reports_b.xlsx"

COLUMNS = (
    "Test #",
    "Build #",
    "Category",
    "Test Case",
    "Expected Result",
    "Actual Result",
    "Repeatable?",
    "Blocker?",
    "Test Owner",
)
FINGERPRINT_COLUMNS = (
    "Category",
    "Test Case",
    "Expected Result",
    "Actual Result",
    "Test Owner",
)
NULL_WORDS = {"none", "null", "nan"}
ALIAS_RATIO = 0.85
WRAP = 100
MAX_DETAIL_LINES = 20  # longer difference lists are cut, with a "... N more" line

# How the main script prints a report: Python dict reprs with ObjectId('...')
# (and datetime.datetime(...) if a loader stored real dates).
OBJECT_ID = re.compile(r"ObjectId\('([0-9a-fA-F]+)'\)")
DATETIME_REPR = re.compile(
    r"datetime\.datetime\((\d+), (\d+), (\d+)(?:, (\d+))?(?:, (\d+))?(?:, (\d+))?[^)]*\)"
)

# The first M/D/YYYY, M/D/YY or ISO YYYY-MM-DD date in a piece of text.
# M/D/Y separators may be "/" or "-" and may repeat ("10//14/24"); the ISO
# form is exactly YYYY-MM-DD. The look-arounds stop a match from starting or
# ending in the middle of a longer number, so "14/10/24" is read as month 14
# (impossible -> None) instead of silently becoming 4/10/24.
DATE_PATTERN = re.compile(
    r"(?<!\d)(?:"
    r"(?P<iso_y>\d{4})-(?P<iso_m>\d{2})-(?P<iso_d>\d{2})"
    r"|(?P<m>\d{1,2})[/-]+(?P<d>\d{1,2})[/-]+(?P<y>\d{4}|\d{2})"
    r")(?!\d)",
    re.ASCII,
)

# Characters MongoDB does not allow in a database name.
BAD_DB_NAME_CHARS = ' /\\."$\x00'


class SetupError(Exception):
    """An expected setup problem (missing file, bad sheet, no database). Exit code 2."""


# --------------------------------------------------------------------------- #
# Normalization rules (applied identically to Excel rows and MongoDB documents)
# --------------------------------------------------------------------------- #
def parse_build_date(value):
    """Return the build date in `value` as a datetime.date, or None.

    * datetime / date -> its date.
    * text -> the first M/D/YYYY or M/D/YY match ("/" or "-", repeats allowed;
      a 2-digit year means 20YY), or an ISO YYYY-MM-DD date. An impossible
      calendar date gives None. Day/month order is never guessed.
    * anything else (None, "Feature A", "'''", "") -> None.
    """
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if value is None:
        return None
    match = DATE_PATTERN.search(str(value))
    if match is None:
        return None
    if match.group("iso_y"):
        year = int(match.group("iso_y"))
        month = int(match.group("iso_m"))
        day = int(match.group("iso_d"))
    else:
        year_text = match.group("y")
        year = int(year_text) + (2000 if len(year_text) == 2 else 0)
        month = int(match.group("m"))
        day = int(match.group("d"))
    try:
        return date(year, month, day)
    except ValueError:
        return None


def norm_text(value):
    """Collapse all whitespace (newlines included) to one space, strip and casefold.

    None, "none", "null" and "nan" all become "" so an empty Excel cell and a
    loader's "none" string compare equal.
    """
    if value is None:
        return ""
    text = " ".join(str(value).split()).casefold()
    return "" if text in NULL_WORDS else text


def normalize_owner(value):
    """Return the normalized tester name for a "Test Owner" value, or None for an empty cell.

    Uses only the course's rule: lowercase everything and clean up whitespace
    (norm_text). An empty cell, or a loader's "none", is not a user. No other
    cleanup is done, so template text or a date in the cell stays a user
    exactly as normalized. Different spellings are never merged here; see --alias.
    """
    return norm_text(value) or None


def fingerprint(record):
    """Return a report's identity: norm_text of Category, Test Case, Expected Result, Actual Result, Test Owner.

    Test #, Build #, Repeatable?, Blocker? and _id are ignored because a loader
    may have changed their type or value.
    """
    return tuple(norm_text(record.get(column)) for column in FINGERPRINT_COLUMNS)


def is_blank(record):
    """Return True when every column of the record is empty after norm_text."""
    return all(norm_text(record.get(column)) == "" for column in COLUMNS)


def resolve_owner(value, aliases):
    """normalize_owner(value), then map a --alias variant to its canonical name."""
    key = normalize_owner(value)
    if key is None:
        return None
    return aliases.get(key, key)


def clean_cell(value):
    """Whitespace-collapsed display text for a cell (original case kept)."""
    return "" if value is None else " ".join(str(value).split())


def fmt_date(value):
    """Format a date as M/D/YYYY (e.g. 3/12/2024)."""
    return f"{value.month}/{value.day}/{value.year}"


# --------------------------------------------------------------------------- #
# Loading
# --------------------------------------------------------------------------- #
def load_excel(path):
    """Read the first sheet of an Excel dump into a list of row dicts.

    Row 1 must be the header. Each dict holds the nine COLUMNS plus "_row"
    (the Excel row number; header = row 1). Completely blank rows are skipped.
    Raises SetupError for a missing, locked or malformed file.
    """
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise SetupError(
            "openpyxl is not installed - run: pip install openpyxl"
        ) from None

    path = Path(path)
    if path.is_dir():
        raise SetupError(f"{path} is a folder, not an Excel file")
    if not path.is_file():
        raise SetupError(f"Excel file not found: {path}")
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise SetupError(
            f"cannot open {path} - close it in Excel and try again"
        ) from None
    except Exception as exc:  # noqa: BLE001
        # openpyxl raises several types for a bad file
        raise SetupError(
            f"cannot read {path} as an .xlsx workbook ({type(exc).__name__}: {exc})"
        ) from None

    try:
        sheet = workbook.worksheets[0]
        if hasattr(sheet, "reset_dimensions"):
            sheet.reset_dimensions()  # do not trust a stale <dimension> tag
        rows = sheet.iter_rows(values_only=True)
        header = next(rows, None)
        if header is None:
            raise SetupError(
                f"{path.name}: the first sheet is empty (expected a header row)"
            )
        index = {}
        for position, name in enumerate(header):
            key = norm_text(name)
            if key and key not in index:
                index[key] = position
        missing = [column for column in COLUMNS if norm_text(column) not in index]
        if missing:
            raise SetupError(
                f"{path.name}: header row is missing column(s) {', '.join(missing)}; "
                f"found: {', '.join(clean_cell(h) for h in header if h is not None)}"
            )
        records = []
        for row_number, row in enumerate(rows, start=2):
            record = {}
            for column in COLUMNS:
                position = index[norm_text(column)]
                record[column] = row[position] if position < len(row) else None
            if is_blank(record):
                continue
            record["_row"] = row_number
            records.append(record)
        return records
    except SetupError:
        raise
    except Exception as exc:  # noqa: BLE001
        raise SetupError(
            f"error while reading {path.name} ({type(exc).__name__}: {exc})"
        ) from None
    finally:
        workbook.close()


def load_mongo(database, collection):
    """Read every document of `collection` with find() only (read-only).

    Returns (records, total_documents). Records use the same nine COLUMNS as
    load_excel (a missing field counts as None, "_row" is None) and blank
    documents are skipped. A collection that does not exist simply returns
    no documents.
    """
    records, total = [], 0
    for document in database[collection].find({}, {"_id": False}):
        total += 1
        by_key = {norm_text(key): value for key, value in document.items()}
        record = {
            column: document[column]
            if column in document
            else by_key.get(norm_text(column))
            for column in COLUMNS
        }
        if is_blank(record):
            continue
        record["_row"] = None
        records.append(record)
    return records, total


# --------------------------------------------------------------------------- #
# Answers
# --------------------------------------------------------------------------- #
def answer_q4(records, build_date):
    """Q4 for one source: every record whose parsed build date equals `build_date`.

    Returns a dict with rows (source order), count, unique (number of distinct
    fingerprints) and fingerprints (a Counter, i.e. a multiset).
    """
    rows = [r for r in records if parse_build_date(r.get("Build #")) == build_date]
    fingerprints = Counter(fingerprint(r) for r in rows)
    return {
        "rows": rows,
        "count": len(rows),
        "unique": len(fingerprints),
        "fingerprints": fingerprints,
    }


def answer_q5(record_lists, report_date, aliases):
    """Q5 across all given sources: users who did NOT submit a report on `report_date`.

    users      = every resolved owner in any record, on any date
    submitters = owners of records whose build date equals report_date
    answer     = users - submitters
    excluded   = Counter of owner cell values that are not users (empty cells)
    """
    users, submitters, excluded = set(), set(), Counter()
    for records in record_lists:
        for record in records:
            raw = record.get("Test Owner")
            key = resolve_owner(raw, aliases)
            if key is None:
                excluded[clean_cell(raw)] += 1
                continue
            users.add(key)
            if parse_build_date(record.get("Build #")) == report_date:
                submitters.add(key)
    return {
        "users": users,
        "submitters": submitters,
        "answer": users - submitters,
        "excluded": excluded,
    }


def display_names(record_lists, aliases):
    """Map each resolved owner to its most frequent original spelling in the Excel rows.

    Spellings are whitespace-collapsed and stripped; ties are broken
    alphabetically. An --alias
    canonical name uses its own spellings; if it never appears in the data,
    the normalized canonical name itself is shown (never a variant's spelling).
    """
    spellings = defaultdict(Counter)
    alias_targets = set()
    for records in record_lists:
        for record in records:
            raw = record.get("Test Owner")
            plain = normalize_owner(raw)
            if plain is None:
                continue
            if plain in aliases:
                alias_targets.add(aliases[plain])
                continue
            spellings[plain][clean_cell(raw)] += 1
    names = {}
    for key, counts in spellings.items():
        best = min(
            counts.items(), key=lambda item: (-item[1], item[0].casefold(), item[0])
        )
        names[key] = best[0]
    for key in alias_targets:
        names.setdefault(key, key)
    return names


def find_aliases(names, submitters, answer):
    """Flag pairs of distinct normalized owner names that may be the same person.

    A pair is flagged when any rule holds: equal once spaces are removed; one is
    a single word equal to the first word of the other; one starts with the
    other and the shorter has >= 4 characters; SequenceMatcher ratio >= 0.85.
    Only names containing a letter are compared (dates are not spelling variants).
    Returns [(a, b, affects_q5)] sorted by name. Never changes any answer.
    """
    ordered = sorted(name for name in names if any(ch.isalpha() for ch in name))
    pairs = []
    for i, a in enumerate(ordered):
        for b in ordered[i + 1 :]:
            shorter, longer = (a, b) if len(a) <= len(b) else (b, a)
            flagged = (
                a.replace(" ", "") == b.replace(" ", "")
                or (" " not in a and a == b.split(" ")[0])
                or (" " not in b and b == a.split(" ")[0])
                or (len(shorter) >= 4 and longer.startswith(shorter))
                or difflib.SequenceMatcher(None, a, b).ratio() >= ALIAS_RATIO
            )
            if flagged:
                affects = (a in submitters and b in answer) or (
                    b in submitters and a in answer
                )
                pairs.append((a, b, affects))
    return pairs


def compare(expected, actual):
    """Compare two multisets (Counter, or any iterable of hashables).

    Returns (missing, extra) as Counters: missing = in expected but not actual,
    extra = in actual but not expected. Both empty means PASS.
    """
    expected = expected if isinstance(expected, Counter) else Counter(expected)
    actual = actual if isinstance(actual, Counter) else Counter(actual)
    return expected - actual, actual - expected


# --------------------------------------------------------------------------- #
# Database cross-check
# --------------------------------------------------------------------------- #
def redact_uri(uri):
    """Hide a password in a MongoDB URI before printing it."""
    return re.sub(r"(//[^:/@]+:)[^@/]*@", r"\1***@", uri)


def _error_text(exc):
    """Short one-line description of an exception (no stack trace)."""
    lines = str(exc).splitlines()
    text = (
        lines[0].split(", full error:")[0] if lines else "no details"
    )  # pymongo appends the raw reply
    return f"{type(exc).__name__}: {text[:200]}"


def describe_fingerprint(fp):
    """One-line description of a fingerprint for diff listings."""
    category, test_case, _expected, actual, owner = fp
    return f"[{owner or '?'}] {category or '-'} | {test_case[:60] or '-'} | actual: {actual[:40] or '-'}"


class DatabaseUnavailable(Exception):
    """MongoDB could not be reached or read. Holds the SKIPPED line and a one-line reason."""

    def __init__(self, line, reason):
        """Keep the SKIPPED line to print and the one-line reason."""
        super().__init__(line)
        self.line = line
        self.reason = reason


def read_collections(args):
    """Read both collections with find() only.

    Returns {"c1": (records, total), "c2": (records, total)}. Raises
    DatabaseUnavailable when MongoDB cannot be reached or a collection cannot
    be read.
    """
    cannot_connect = (
        f"DB CHECK: SKIPPED (cannot connect to {redact_uri(args.mongo_uri)})"
    )
    try:
        import pymongo
        from pymongo.errors import ConfigurationError, ConnectionFailure, PyMongoError
    except ImportError:
        raise DatabaseUnavailable(
            cannot_connect, "pymongo is not installed - run: pip install pymongo"
        ) from None

    try:
        client = pymongo.MongoClient(args.mongo_uri, serverSelectionTimeoutMS=3000)
    except Exception as exc:  # noqa: BLE001
        # malformed URI or options
        raise DatabaseUnavailable(cannot_connect, _error_text(exc)) from None

    current = args.db
    data = {}
    try:
        database = client[args.db]
        for label, collection in zip(("c1", "c2"), args.collections):
            current = f"{args.db}.{collection}"
            data[label] = load_mongo(database, collection)
    except (
        ConnectionFailure,
        ConfigurationError,
    ) as exc:  # server down, timeout, DNS ...
        raise DatabaseUnavailable(cannot_connect, _error_text(exc)) from None
    except PyMongoError as exc:  # e.g. not authorized, name rejected by the server
        raise DatabaseUnavailable(
            f"DB CHECK: SKIPPED (cannot read {current})", _error_text(exc)
        ) from None
    finally:
        client.close()
    return data


def check_q4(label, target, excel_q4, db_records, build_date):
    """Compare the Q4 fingerprint multiset of one Excel file with its collection.

    Returns (passed, title, detail_lines).
    """
    expected = excel_q4["fingerprints"]
    actual = answer_q4(db_records, build_date)["fingerprints"]
    missing, extra = compare(expected, actual)
    n_expected, n_actual = sum(expected.values()), sum(actual.values())
    if not missing and not extra:
        return True, f"{target}: {n_expected} == {n_actual}", []

    rows_by_fp = defaultdict(list)
    for row in excel_q4["rows"]:
        rows_by_fp[fingerprint(row)].append(row["_row"])
    details = []
    if missing:
        details.append(
            f"missing (in {label} Excel, not in DB): {sum(missing.values())}"
        )
        for fp, count in sorted(missing.items()):
            rows = rows_by_fp.get(fp, [])
            where = f"Excel row{'s' if len(rows) > 1 else ''} {', '.join(str(n) for n in rows)}"
            details.append(f"  {count} x {describe_fingerprint(fp)}  ({where})")
    if extra:
        details.append(f"extra (in DB, not in {label} Excel): {sum(extra.values())}")
        for fp, count in sorted(extra.items()):
            details.append(f"  {count} x {describe_fingerprint(fp)}")
    title = (
        f"{target}: Excel {n_expected} vs DB {n_actual} "
        f"({sum(missing.values())} missing, {sum(extra.values())} extra)"
    )
    return False, title, details


def check_q5(excel_q5, db_q5, report_date):
    """Compare the Q5 answer set from both collections with the one from Excel.

    Returns [(passed, title, detail_lines), ...]: one check for the answer set
    and one for the submitters. The second catches a user whose only reports
    are on report_date (e.g. 'tester') vanishing from the DB, which would
    leave the answer set itself unchanged.
    """
    day = fmt_date(report_date)
    target = "Q5 users who did not submit"
    missing, extra = compare(excel_q5["answer"], db_q5["answer"])
    if not missing and not extra:
        answer_check = (
            True,
            f"{target}: {len(excel_q5['answer'])} == {len(db_q5['answer'])}",
            [],
        )
    else:
        details = []
        if missing:
            notes = [
                f"{name!r} ({f'DB shows a {day} report' if name in db_q5['submitters'] else 'not an owner in DB'})"
                for name in sorted(missing)
            ]
            details += _wrap_items("missing: ", notes, width=WRAP - 7)
        if extra:
            notes = [
                f"{name!r} ({f'Excel shows a {day} report' if name in excel_q5['submitters'] else 'not an owner in Excel'})"
                for name in sorted(extra)
            ]
            details += _wrap_items("extra: ", notes, width=WRAP - 7)
        answer_check = (
            False,
            f"{target}: {len(missing)} missing, {len(extra)} extra",
            details,
        )

    target = f"Q5 users who submitted on {day}"
    missing, extra = compare(excel_q5["submitters"], db_q5["submitters"])
    if not missing and not extra:
        submitter_check = (
            True,
            f"{target}: {len(excel_q5['submitters'])} == {len(db_q5['submitters'])}",
            [],
        )
    else:
        details = []
        if missing:
            details += _wrap_items(
                "missing: ", [repr(name) for name in sorted(missing)], width=WRAP - 7
            )
        if extra:
            details += _wrap_items(
                "extra: ", [repr(name) for name in sorted(extra)], width=WRAP - 7
            )
        submitter_check = (
            False,
            f"{target}: {len(missing)} missing, {len(extra)} extra",
            details,
        )
    return [answer_check, submitter_check]


def check_database(args, q4, q5, aliases):
    """Run the read-only MongoDB cross-check for Q4 (per collection) and Q5 (both together).

    Returns {"status": "ok", "checks": [(passed, title, detail_lines), ...]} or
    {"status": "skipped", "line": ..., "reason": ...} when the server cannot
    be reached or read.
    """
    try:
        data = read_collections(args)
    except DatabaseUnavailable as exc:
        return {"status": "skipped", "line": exc.line, "reason": exc.reason}

    checks, problems = [], {}
    for label, collection in zip(("c1", "c2"), args.collections):
        records, total = data[label]
        if not records:
            state = (
                f"has only blank documents ({total})"
                if total
                else "is missing or empty"
            )
            problems[label] = (
                f"collection {args.db}.{collection} {state} - did you load {label}?"
            )

    for label, collection in zip(("c1", "c2"), args.collections):
        target = f"Q4 {label} vs {args.db}.{collection}"
        if label in problems:
            checks.append((False, f"{target}: {problems[label]}", []))
        else:
            checks.append(
                check_q4(label, target, q4[label], data[label][0], args.build_date)
            )

    if problems:
        checks.append(
            (
                False,
                "Q4 both collections: cannot compare - " + "; ".join(problems.values()),
                [],
            )
        )
        checks.append(
            (
                False,
                "Q5 users who did not submit: cannot compare - "
                + "; ".join(problems.values()),
                [],
            )
        )
    else:
        db_q4 = {
            label: answer_q4(data[label][0], args.build_date) for label in ("c1", "c2")
        }
        checks += check_q4_combined(q4, db_q4)
        db_q5 = answer_q5([data["c1"][0], data["c2"][0]], args.no_report_date, aliases)
        checks += check_q5(q5, db_q5, args.no_report_date)
    return {"status": "ok", "checks": checks}


def check_q4_combined(q4, db_q4):
    """Check both collections together, in both of the main script's modes.

    Duplicates kept (a --keepdups run) compares the combined multisets of
    fingerprints; duplicates removed (a regular run) compares the combined sets.
    Returns [(passed, title, detail_lines), ...].
    """
    kept_excel = q4["c1"]["fingerprints"] + q4["c2"]["fingerprints"]
    kept_db = db_q4["c1"]["fingerprints"] + db_q4["c2"]["fingerprints"]
    modes = (
        ("Q4 both collections, duplicates kept (--keepdups run)", kept_excel, kept_db),
        (
            "Q4 both collections, duplicates removed (regular run)",
            Counter(set(kept_excel)),
            Counter(set(kept_db)),
        ),
    )
    checks = []
    for title, expected, actual in modes:
        missing, extra = compare(expected, actual)
        n_expected, n_actual = sum(expected.values()), sum(actual.values())
        if not missing and not extra:
            checks.append((True, f"{title}: {n_expected} == {n_actual}", []))
        else:
            checks.append(
                (
                    False,
                    (
                        f"{title}: Excel {n_expected} vs DB {n_actual} "
                        f"({sum(missing.values())} missing, {sum(extra.values())} extra)"
                    ),
                    _diff_lines(missing, extra, "Excel", "DB"),
                )
            )
    return checks


def _diff_lines(missing, extra, expected_name, actual_name):
    """Detail lines listing missing and extra reports (fingerprint Counters), capped at MAX_DETAIL_LINES."""
    lines = []
    if missing:
        lines.append(
            f"missing (in {expected_name}, not in {actual_name}): {sum(missing.values())}"
        )
        lines += [
            f"  {count} x {describe_fingerprint(fp)}"
            for fp, count in sorted(missing.items())
        ]
    if extra:
        lines.append(
            f"extra (in {actual_name}, not in {expected_name}): {sum(extra.values())}"
        )
        lines += [
            f"  {count} x {describe_fingerprint(fp)}"
            for fp, count in sorted(extra.items())
        ]
    return _cap(lines)


def _cap(lines, limit=MAX_DETAIL_LINES):
    """Keep the first `limit` lines and say how many were left out (never cut silently)."""
    if len(lines) <= limit:
        return lines
    return lines[:limit] + [f"... and {len(lines) - limit} more"]


# --------------------------------------------------------------------------- #
# Answer-file check (the main script's build.txt and notbuild.txt)
# --------------------------------------------------------------------------- #
class AnswerFileError(Exception):
    """An answer file that cannot be read or does not start with 'Total: N'."""


def read_answer_file(path):
    """Read a main-script answer file: a 'Total: N' line, then one result per line.

    Returns (total, result_lines); blank lines are ignored. Raises
    AnswerFileError if the file cannot be read or the first line is wrong.
    The text is read as UTF-8 (a leading BOM is allowed); if that fails it is
    read as cp1252, Windows' default when a script gives no encoding.
    """
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise AnswerFileError(
            f"{path.name}: cannot read the file ({exc.strerror or exc})"
        ) from None
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("cp1252", errors="replace")
    lines = text.splitlines()
    match = re.fullmatch(r"\s*Total:\s*(\d+)\s*", lines[0]) if lines else None
    if match is None:
        raise AnswerFileError(f"{path.name}: the first line should be 'Total: N'")
    return int(match.group(1)), [line for line in lines[1:] if line.strip()]


def parse_report_line(line):
    """Turn one build.txt line (a printed Python dict) back into a dict, or None if it is not one.

    ObjectId('...') becomes the quoted id and datetime.datetime(...) becomes
    the same text str() gives ('2024-03-12 00:00:00'), so ast.literal_eval can
    read the line safely and dates compare like they do in norm_text.
    """
    try:
        text = OBJECT_ID.sub(r"'\1'", line)
        text = DATETIME_REPR.sub(
            lambda m: repr(str(datetime(*(int(part) for part in m.groups() if part)))),
            text,
        )
        value = ast.literal_eval(text)
    except (
        ValueError,
        OverflowError,
        SyntaxError,
        TypeError,
        MemoryError,
        RecursionError,
    ):
        return None  # not a printed dict (or one literal_eval cannot rebuild)
    return value if isinstance(value, dict) else None


def check_build_file(path, q4, build_date):
    """Check the main script's Q4 answer file and work out which run produced it.

    Regular run: every fingerprint once, and the set equals the Excel set.
    --keepdups run: the multiset equals the Excel multiset across both files.
    Returns (passed, title, detail_lines); passed is None when the file is missing.
    """
    unusable = _unusable_file(path)
    if unusable:
        return unusable
    try:
        total, lines = read_answer_file(path)
    except AnswerFileError as exc:
        return False, str(exc), []

    reports, problems = [], []
    for number, line in enumerate(lines, start=2):
        report = parse_report_line(line)
        if report is None:
            problems.append(f"line {number} is not a report: {line[:60]}")
        elif parse_build_date(report.get("Build #")) != build_date:
            problems.append(
                f"line {number} is not on build {fmt_date(build_date)}: "
                f"Build # = {report.get('Build #')!r}"
            )
        else:
            reports.append(report)
    if total != len(lines):
        problems.insert(
            0, f"the first line says Total: {total}, but the file lists {len(lines)}"
        )
    if problems:
        return False, f"{path.name}: {len(problems)} problem(s)", _cap(problems)

    found = Counter(fingerprint(report) for report in reports)
    kept = q4["c1"]["fingerprints"] + q4["c2"]["fingerprints"]
    unique = Counter(set(kept))
    if found == unique:
        return (
            True,
            f"{path.name}: {len(reports)} reports - matches a regular run (duplicates removed)",
            [],
        )
    if found == kept:
        return (
            True,
            f"{path.name}: {len(reports)} reports - matches a --keepdups run (duplicates kept)",
            [],
        )

    has_repeats = any(count > 1 for count in found.values())
    expected, mode = (
        (kept, "--keepdups run") if has_repeats else (unique, "regular run")
    )
    missing, extra = compare(expected, found)
    title = (
        f"{path.name}: {len(reports)} reports - does not match a {mode} "
        f"({sum(expected.values())} expected; {sum(missing.values())} missing, {sum(extra.values())} extra)"
    )
    return False, title, _diff_lines(missing, extra, "Excel", path.name)


def check_notbuild_file(path, q5, aliases):
    """Check the main script's Q5 answer file (one name per line) against the Excel answer.

    Returns (passed, title, detail_lines); passed is None when the file is missing.
    """
    unusable = _unusable_file(path)
    if unusable:
        return unusable
    try:
        total, lines = read_answer_file(path)
    except AnswerFileError as exc:
        return False, str(exc), []

    listed = Counter(resolve_owner(line, aliases) for line in lines)
    not_users = listed.pop(None, 0)
    names = set(listed)
    problems = []
    if total != len(lines):
        problems.append(
            f"the first line says Total: {total}, but the file lists {len(lines)}"
        )
    if not_users:
        problems.append(f"{not_users} line(s) are not users (empty or 'none')")
    repeated = sorted(name for name, count in listed.items() if count > 1)
    if repeated:
        problems += _wrap_items(
            "listed more than once: ", [repr(name) for name in repeated], width=WRAP - 7
        )
    missing, extra = compare(q5["answer"], names)
    if missing:
        problems += _wrap_items(
            "missing: ", [repr(name) for name in sorted(missing)], width=WRAP - 7
        )
    if extra:
        problems += _wrap_items(
            "extra: ", [repr(name) for name in sorted(extra)], width=WRAP - 7
        )
    if problems:
        title = (
            f"{path.name}: {len(names)} names - does not match the Q5 answer "
            f"(which has {len(q5['answer'])} names)"
        )
        return False, title, _cap(problems)
    return True, f"{path.name}: {len(names)} names - matches the Q5 answer", []


def _unusable_file(path):
    """A ready check result for a missing answer file (skipped) or a folder (failed); None if the file exists."""
    if path.is_dir():
        return False, f"{path.name} is a folder, not an answer file", []
    if not path.is_file():
        return None, f"{path.name} not found", []
    return None


def check_answer_files(args, q4, q5, aliases):
    """Check the main script's answer files for Q4 and Q5 (a missing file is skipped, not failed).

    Returns [(passed, title, detail_lines), ...] with passed True, False or None (skipped).
    """
    return [
        check_build_file(args.build_file, q4, args.build_date),
        check_notbuild_file(args.notbuild_file, q5, aliases),
    ]


# --------------------------------------------------------------------------- #
# Report
# --------------------------------------------------------------------------- #
def _wrap_items(prefix, items, empty="(none)", indent="  ", width=WRAP):
    """Render 'prefix item, item, ...' wrapped only between items, never inside one."""
    if not items:
        return [prefix + empty]
    pieces = [item + "," for item in items[:-1]] + [items[-1]]
    lines, current = [], prefix + pieces[0]
    for piece in pieces[1:]:
        if len(current) + 1 + len(piece) > width:
            lines.append(current)
            current = indent + piece
        else:
            current += " " + piece
    lines.append(current)
    return lines


def _owner_value_text(value):
    """How an excluded Test Owner value is shown: quoted, or (empty) for a blank cell."""
    return repr(value) if value else "(empty)"


def render_report(ctx, console=False):
    """Build the full report text.

    console=True omits the per-row Q4 tables unless --verbose was given; the
    text written to --output always contains every row.
    """
    args = ctx["args"]
    names = ctx["display"]

    def show(key):
        """Display spelling of a normalized owner name."""
        return names.get(key, key)

    lines = [f"QA ANSWER VERIFICATION - generated {ctx['generated']:%Y-%m-%d %H:%M}"]
    db_part = (
        "db=not checked (--no-db)"
        if args.no_db
        else f"db={args.db} ({args.collections[0]}, {args.collections[1]})"
    )
    inputs = f"Inputs: c1={args.c1.name}  c2={args.c2.name}  {db_part}"
    if ctx["aliases"]:
        inputs += "  aliases=" + ", ".join(
            f"{v!r}->{c!r}" for v, c in sorted(ctx["aliases"].items())
        )
    lines.append(inputs)
    lines.append("")

    # Q4
    build_day = fmt_date(args.build_date)
    lines.append(f"=== Q4: All reports on build {build_day} ===")
    show_rows = args.verbose or not console
    for label, path in (("c1", args.c1), ("c2", args.c2)):
        q = ctx["q4"][label]
        lines.append(f"{label} ({path.name}): {q['count']} rows ({q['unique']} unique)")
        if not show_rows:
            lines.append(
                f"  (all {q['count']} rows are listed in {args.output}; add --verbose to print them here)"
            )
            continue
        lines.append(
            f"  {'Row':<5} {'Test #':<7} {'Category':<20}  {'Test Case (first 60 chars)':<60}  Test Owner"
        )
        for row in q["rows"]:
            owner = clean_cell(row["Test Owner"]) or "(blank)"
            lines.append(
                f"  {row['_row']:<5} {clean_cell(row['Test #']):<7} {clean_cell(row['Category']):<20.20}  "
                f"{clean_cell(row['Test Case']):<60.60}  {owner}"
            )
    lines.append(
        f"Both files, duplicates kept (--keepdups run): {ctx['q4_combined_all']}"
    )
    lines.append(
        f"Both files, duplicates removed (regular run): {ctx['q4_combined_unique']}"
    )
    lines.append("")

    # Q5
    q5 = ctx["q5"]
    report_day = fmt_date(args.no_report_date)
    lines.append(f"=== Q5: Users who did NOT submit a report on {report_day} ===")
    lines.append(
        f"Total users: {len(q5['users'])}   Submitted on {report_day}: {len(q5['submitters'])}   "
        f"Did NOT submit: {len(q5['answer'])}"
    )
    by_display = sorted(q5["answer"], key=lambda k: (show(k).casefold(), k))
    for number, key in enumerate(by_display, start=1):
        lines.append(f"{number:>4}. {show(key)}")
    submitters = sorted(q5["submitters"], key=lambda k: (show(k).casefold(), k))
    lines += _wrap_items(
        f"Submitted on {report_day}: ", [show(k) for k in submitters], empty="(nobody)"
    )
    lines.append("")
    excluded = sorted(q5["excluded"].items(), key=lambda item: (-item[1], item[0]))
    lines += _wrap_items(
        "Excluded owner values (not users): ",
        [f"{_owner_value_text(value)} x {count}" for value, count in excluded],
    )
    lines.append("Possible aliases (review manually):")
    if not ctx["alias_pairs"]:
        lines.append("  (none)")
    for a, b, affects in ctx["alias_pairs"]:
        lines.append(f"  {a!r} ~ {b!r}{'  [AFFECTS Q5]' if affects else ''}")

    # Database (left out entirely with --no-db)
    db = ctx["db"]
    if db is not None:
        lines.append("")
        lines.append(f"=== Database cross-check ({args.db}) ===")
        if db["status"] == "skipped":
            lines.append(db["line"])
            lines.append(f"       reason: {db['reason']}")
        else:
            lines += _check_lines(db["checks"])

    # The main script's answer files
    lines.append("")
    lines.append("=== Answer files ===")
    lines += _check_lines(ctx["files"])
    lines.append(f"OVERALL: {overall_status(ctx)}")
    return "\n".join(line.rstrip() for line in lines) + "\n"


def _check_lines(checks):
    """Render (passed, title, detail_lines) checks as [PASS]/[FAIL]/[SKIP] lines."""
    lines = []
    for passed, title, details in checks:
        status = "SKIP" if passed is None else "PASS" if passed else "FAIL"
        lines.append(f"[{status}] {title}")
        lines += [f"       {detail}" for detail in details]
    return lines


def overall_status(ctx):
    """PASS or FAIL over every check that ran (database and answer files).

    If the database could not be reached, a failed answer file still makes it
    FAIL; otherwise it is INCOMPLETE, because the database part is unchecked.
    """
    db = ctx["db"]
    db_skipped = db is not None and db["status"] == "skipped"
    ran = [passed for passed, _title, _details in ctx["files"] if passed is not None]
    if db is not None and not db_skipped:
        ran += [passed for passed, _title, _details in db["checks"]]
    if not all(ran):
        return "FAIL (the database could not be checked)" if db_skipped else "FAIL"
    if db_skipped:
        return "INCOMPLETE (the database could not be checked)"
    if not ran:
        return "NOTHING CHECKED (--no-db and no answer files found)"
    return "PASS"


# --------------------------------------------------------------------------- #
# Command line
# --------------------------------------------------------------------------- #
def _date_arg(text):
    """argparse type: a date that parse_build_date understands."""
    parsed = parse_build_date(text)
    if parsed is None:
        raise argparse.ArgumentTypeError(
            f"not a valid date: {text!r} (use M/D/YYYY, e.g. 3/12/2024)"
        )
    return parsed


def _db_name_arg(text):
    """argparse type: a MongoDB database name (not empty, no space or / \\ . \" $ characters)."""
    if not text or any(ch in BAD_DB_NAME_CHARS for ch in text):
        raise argparse.ArgumentTypeError(
            f'invalid database name {text!r}: it cannot be empty or contain a space or any of / \\ . " $'
        )
    return text


def _collection_arg(text):
    """argparse type: a MongoDB collection name (not empty, no '$', no leading/trailing or double '.').

    A name starting with '-' is rejected too, so a forgotten second name
    (--collections test --verbose) is a usage error instead of a silent typo.
    """
    if (
        not text
        or "$" in text
        or "\x00" in text
        or ".." in text
        or text.startswith((".", "-"))
        or text.endswith(".")
    ):
        raise argparse.ArgumentTypeError(
            f"invalid collection name {text!r}: it cannot be empty, contain '$' or '..', "
            "start with '.' or '-', or end with '.'"
        )
    return text


def _alias_arg(text):
    """argparse type: VARIANT=CANONICAL, both sides run through normalize_owner."""
    if "=" not in text:
        raise argparse.ArgumentTypeError(f"expected VARIANT=CANONICAL, got {text!r}")
    left, right = text.split("=", 1)
    variant, canonical = normalize_owner(left), normalize_owner(right)
    if variant is None or canonical is None:
        raise argparse.ArgumentTypeError(
            f"{text!r}: both sides must be non-empty user names"
        )
    return variant, canonical


def build_alias_map(pairs):
    """Turn --alias pairs into {variant: final canonical}, following chains (a=b, b=c).

    Raises ValueError for conflicting aliases or a loop (a=b, b=a).
    """
    direct = {}
    for variant, canonical in pairs:
        if variant == canonical:
            continue
        if variant in direct and direct[variant] != canonical:
            raise ValueError(
                f"conflicting --alias values for {variant!r}: "
                f"{direct[variant]!r} and {canonical!r}"
            )
        direct[variant] = canonical
    resolved = {}
    for variant, target in direct.items():
        seen = {variant}
        while target in direct:
            if target in seen:
                raise ValueError(f"--alias loop involving {variant!r}")
            seen.add(target)
            target = direct[target]
        resolved[variant] = target
    return resolved


class _HelpFormatter(argparse.RawDescriptionHelpFormatter):
    """Keep the description/epilog layout and never split a flag like --no-report-date at a hyphen."""

    def _split_lines(self, text, width):
        """Wrap help text on spaces only."""
        return textwrap.wrap(" ".join(text.split()), width, break_on_hyphens=False)


def build_parser():
    """Create the argparse parser (every flag has a description and an example)."""
    parser = argparse.ArgumentParser(
        prog="verify_answers.py",
        formatter_class=_HelpFormatter,
        description=(
            "Independently verify QA answers Q4 (all reports on a build date) and Q5 (users who\n"
            "did NOT submit a report on a date). Answers are computed from the two Excel dumps,\n"
            "then compared with the MongoDB collections your main script loaded (read-only)."
        ),
        epilog=(
            "examples:\n"
            "  python verify_answers.py\n"
            "  python verify_answers.py --no-db --verbose\n"
            "  python verify_answers.py --db qa_defect_demo --collections test test2 --output results.txt\n"
            "  python verify_answers.py --build-file build.txt --notbuild-file notbuild.txt\n"
            '  python verify_answers.py --alias "testera=tester a" --alias "tester=tester a"\n'
            "\n"
            "exit codes: 0 = every check that ran passed, 1 = a check failed,\n"
            "            2 = setup error (missing Excel file, cannot connect to MongoDB)"
        ),
    )
    parser.add_argument(
        "--c1",
        type=Path,
        default=DEFAULT_C1,
        metavar="XLSX",
        help=f"c1 Excel dump (default: {DEFAULT_C1.name} in the script's folder). "
        "Example: --c1 reports_a.xlsx",
    )
    parser.add_argument(
        "--c2",
        type=Path,
        default=DEFAULT_C2,
        metavar="XLSX",
        help=f"c2 Excel dump (default: {DEFAULT_C2.name} in the script's folder). "
        "Example: --c2 reports_b.xlsx",
    )
    parser.add_argument(
        "--build-date",
        type=_date_arg,
        default="3/12/2024",
        metavar="DATE",
        help="build date for Q4 (default: 3/12/2024). Example: --build-date 3/12/2024",
    )
    parser.add_argument(
        "--no-report-date",
        type=_date_arg,
        default="3/18/2024",
        metavar="DATE",
        help="date for Q5 (default: 3/18/2024). Example: --no-report-date 3/18/2024",
    )
    parser.add_argument(
        "--mongo-uri",
        default=os.getenv("MONGO_URI", "mongodb://localhost:27017/"),
        metavar="URI",
        help="MongoDB connection string (defaults to MONGO_URI or localhost). "
        "Example: --mongo-uri mongodb://localhost:27017/",
    )
    parser.add_argument(
        "--db",
        type=_db_name_arg,
        default="qa_defect_demo",
        metavar="NAME",
        help="database name (default: %(default)s). Example: --db qa_defect_demo",
    )
    parser.add_argument(
        "--collections",
        type=_collection_arg,
        nargs=2,
        default=["test", "test2"],
        metavar=("C1", "C2"),
        help="collection holding c1, collection holding c2 (default: test test2). "
        "Example: --collections test test2",
    )
    parser.add_argument(
        "--no-db",
        action="store_true",
        help="skip the database cross-check (answer files are still checked). Example: --no-db",
    )
    parser.add_argument(
        "--alias",
        type=_alias_arg,
        action="append",
        default=[],
        metavar="VARIANT=CANONICAL",
        help="repeatable; count VARIANT as the user CANONICAL (both normalized). "
        'Example: --alias "testera=tester a"',
    )
    parser.add_argument(
        "--build-file",
        type=Path,
        default=Path("build.txt"),
        metavar="FILE",
        help="your main script's Q4 answer file, checked if it exists; regular and "
        "--keepdups runs are both recognized (default: %(default)s). "
        "Example: --build-file build.txt",
    )
    parser.add_argument(
        "--notbuild-file",
        type=Path,
        default=Path("notbuild.txt"),
        metavar="FILE",
        help="your main script's Q5 answer file, checked if it exists "
        "(default: %(default)s). Example: --notbuild-file notbuild.txt",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("verify_results.txt"),
        metavar="FILE",
        help="report file, UTF-8, overwritten (default: %(default)s). "
        "Example: --output verify_results.txt",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="also print every Q4 row to the console (the file always has them). "
        "Example: --verbose",
    )
    return parser


def _configure_console():
    """Never crash on a name the Windows console code page cannot show."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(errors="replace")
        except (AttributeError, ValueError):
            pass


def main(argv=None):
    """Parse arguments, compute Q4/Q5 from Excel, cross-check MongoDB and the answer files, write the report.

    Returns the exit code: 0 every check that ran passed, 1 a check failed,
    2 setup error (missing/unreadable Excel file, cannot connect to MongoDB).
    """
    _configure_console()
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        aliases = build_alias_map(args.alias)
    except ValueError as exc:
        parser.error(str(exc))

    excel = {}
    for label, path in (("c1", args.c1), ("c2", args.c2)):
        try:
            excel[label] = load_excel(path)
        except SetupError as exc:
            print(f"ERROR ({label}): {exc}", file=sys.stderr)
            return 2

    q4 = {label: answer_q4(excel[label], args.build_date) for label in ("c1", "c2")}
    q5 = answer_q5([excel["c1"], excel["c2"]], args.no_report_date, aliases)
    ctx = {
        "args": args,
        "generated": datetime.now(),
        "aliases": aliases,
        "q4": q4,
        "q4_combined_all": q4["c1"]["count"] + q4["c2"]["count"],
        "q4_combined_unique": len(
            set(q4["c1"]["fingerprints"]) | set(q4["c2"]["fingerprints"])
        ),
        "q5": q5,
        "display": display_names([excel["c1"], excel["c2"]], aliases),
        "alias_pairs": find_aliases(q5["users"], q5["submitters"], q5["answer"]),
        "db": None if args.no_db else check_database(args, q4, q5, aliases),
        "files": check_answer_files(args, q4, q5, aliases),
    }

    print(render_report(ctx, console=True), end="")
    exit_code = 0
    try:
        args.output.write_text(render_report(ctx, console=False), encoding="utf-8")
        print(f"\nReport written to {args.output.resolve()}")
    except OSError as exc:
        print(f"\nERROR: cannot write report to {args.output}: {exc}", file=sys.stderr)
        exit_code = 2

    db = ctx["db"]
    if db is not None and db["status"] == "skipped":
        exit_code = 2
    elif overall_status(ctx).startswith("FAIL") and exit_code == 0:
        exit_code = 1
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
