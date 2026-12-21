#!/usr/bin/env python3
"""
tidy.py - clean up a messy spreadsheet in one go.

Reads a CSV or Excel file and:
  * finds the real header row (skips titles and blank rows above it)
  * removes empty rows and columns, trims stray spaces
  * fixes names, emails, UK phone numbers, postcodes, dates, money and yes/no columns
  * removes duplicate rows (exact copies, and repeats of the same email)
  * sorts the rows
  * writes a formatted Excel file with three sheets:
      Clean data - the tidied table, ready to filter
      Changes    - every value changed or removed, and anything that needs a human to check
      Summary    - what was done, in numbers

Usage:
  python tidy.py customers.xlsx
  python tidy.py export.csv -o tidy.xlsx --sort "Last name" --sort "Total spent:desc"
  python tidy.py export.csv --dedupe-on "Customer ID" --us-dates
"""

from __future__ import annotations

import argparse
import io
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
from dateutil import parser as dateparser
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


class TidyError(ValueError):
    """A problem with the input that the person can fix (shown to them as-is)."""


# ---------------------------------------------------------------- column types

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[a-z]{2,}$")
POSTCODE_RE = re.compile(r"^[A-Z]{1,2}\d[A-Z\d]? ?\d[A-Z]{2}$")
MONEY_RE = re.compile(r"^\(?-?\s*[£$€]?\s*-?[\d,]+(\.\d+)?\)?$")
BLANKS = {"", "n/a", "na", "none", "null", "nil", "-", "--", "?", "unknown", "#n/a"}
YES = {"y", "yes", "true", "1", "✓", "✔", "x", "subscribed"}
NO = {"n", "no", "false", "0", "unsubscribed"}

# Header words that tell us what a column holds. Checked before looking at the values.
HEADER_HINTS = [
    ("email", ("email", "e-mail")),
    ("phone", ("phone", "mobile", "tel", "contact number")),
    ("postcode", ("postcode", "post code", "zip")),
    ("date", ("date", "joined", "signed up", "dob", "birthday", "created", "last order", "last visit")),
    ("money", ("spent", "price", "cost", "total", "amount", "revenue", "£", "balance", "value")),
    ("yesno", ("newsletter", "subscribed", "opt in", "opt-in", "consent", "active", "paid")),
    ("name", ("first name", "last name", "surname", "full name", "customer name", "contact name", "name")),
]
# Name-like headers that are not people's names, so their capitals are left alone.
NOT_PERSON = ("company", "business", "product", "item", "file", "user")


# The column types a person can pick from in the web page (label shown → internal name).
KIND_LABELS = {
    "text": "Text",
    "name": "Name",
    "email": "Email",
    "phone": "UK phone",
    "postcode": "Postcode",
    "date": "Date",
    "money": "Money (£)",
    "yesno": "Yes / no",
}


def guess_type(header: str, values: list[str]) -> str:
    h = header.lower()
    if h.strip() in ("customer", "client", "contact", "guest", "member", "employee", "staff"):
        return "name"
    for kind, words in HEADER_HINTS:
        if any(w in h for w in words):
            if kind == "name" and any(w in h for w in NOT_PERSON):
                return "text"
            return kind
    # No hint in the header: look at the values themselves.
    sample = [v for v in values if v and v.lower() not in BLANKS][:200]
    if not sample:
        return "text"

    def share(test) -> float:
        return sum(1 for v in sample if test(v)) / len(sample)

    if share(lambda v: "@" in v) > 0.6:
        return "email"
    if share(lambda v: POSTCODE_RE.match(v.upper().strip()) is not None) > 0.6:
        return "postcode"
    if share(lambda v: v.lower() in YES | NO) > 0.8:
        return "yesno"
    if share(lambda v: MONEY_RE.match(v.replace(" ", "")) is not None and any(c in v for c in "£$€")) > 0.6:
        return "money"
    return "text"


# ---------------------------------------------------------------- fixers
# Each fixer takes the original text and returns (new value, problem or None).
# A problem means "a person should look at this"; the value is kept as it was.


def fix_text(v: str):
    return re.sub(r"\s+", " ", v).strip(), None


def fix_name(v: str):
    v = re.sub(r"\s+", " ", v).strip()
    # Only re-case names typed all lower or ALL UPPER, so "DeShawn" or "van der Berg" are left alone.
    if v != v.lower() and v != v.upper():
        return v, None

    def word(w: str) -> str:
        w = "-".join(p.capitalize() for p in w.lower().split("-"))
        w = re.sub(r"^(O')(\w)", lambda m: m.group(1) + m.group(2).upper(), w)
        w = re.sub(r"^(Mc)(\w)", lambda m: m.group(1) + m.group(2).upper(), w)
        return w

    return " ".join(word(w) for w in v.split(" ")), None


def fix_email(v: str):
    e = v.strip().lower().removeprefix("mailto:").strip()
    if re.search(r"\s", e):
        return v.strip(), "Email has a space in it, so it can't be fixed safely"
    e = e.replace(",com", ".com").replace(",co.uk", ".co.uk").rstrip(".")
    e = re.sub(r"\.{2,}", ".", e)
    if not EMAIL_RE.match(e):
        return v.strip(), "Not a valid email address"
    return e, None


def fix_phone(v: str):
    raw = v.strip()
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("0044"):
        digits = "0" + digits[4:]
    elif digits.startswith("44") and len(digits) == 12:
        digits = "0" + digits[2:]
    elif len(digits) == 10 and digits[0] in "1237":  # leading 0 lost, e.g. Excel turned it into a number
        digits = "0" + digits
    if len(digits) != 11 or not digits.startswith("0"):
        return raw, "Not a UK phone number (expected 11 digits starting 0)"
    if digits.startswith("02"):  # London, Cardiff etc: 020 7946 0123
        return f"{digits[:3]} {digits[3:7]} {digits[7:]}", None
    if digits.startswith("01") and (digits[3] == "1" or digits[2] == "1"):  # 0114 496 0123, 0161 ...
        return f"{digits[:4]} {digits[4:7]} {digits[7:]}", None
    if digits[:2] in ("03", "08"):
        return f"{digits[:4]} {digits[4:7]} {digits[7:]}", None
    return f"{digits[:5]} {digits[5:]}", None  # mobiles 07700 900123 and other 01xxx numbers


def fix_postcode(v: str):
    p = re.sub(r"\s+", "", v.upper())
    if len(p) >= 5:
        p = p[:-3] + " " + p[-3:]
    if not POSTCODE_RE.match(p):
        return v.strip(), "Not a valid UK postcode"
    return p, None


def make_date_fixer(day_first: bool):
    def fix_date(v: str):
        s = v.strip()
        # Excel sometimes hands dates over as serial numbers (days since 1899-12-30).
        if re.fullmatch(r"\d{5}(\.0+)?", s):
            return (datetime(1899, 12, 30) + timedelta(days=int(float(s)))).date(), None
        iso = re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}(?:[ T].*)?", s) is not None  # 2024-12-01 is always year-month-day
        try:
            d = dateparser.parse(
                s, dayfirst=day_first and not iso, yearfirst=iso, fuzzy=False, default=datetime(2000, 1, 1)
            )
        except (ValueError, OverflowError):
            return s, "Couldn't read this as a date"
        if not 1900 <= d.year <= datetime.now().year + 5:
            return s, "Date looks wrong (year out of range)"
        return d.date(), None

    return fix_date


def fix_money(v: str):
    s = v.strip().replace(" ", "")
    negative = (s.startswith("(") and s.endswith(")")) or s.startswith("-") or "-" in s[:3]
    s = re.sub(r"[£$€,()\-]", "", s).removesuffix("gbp").removesuffix("GBP")
    try:
        amount = round(float(s), 2)
    except ValueError:
        return v.strip(), "Couldn't read this as an amount"
    return -amount if negative else amount, None


def fix_yesno(v: str):
    s = v.strip().lower()
    if s in YES:
        return "Yes", None
    if s in NO:
        return "No", None
    return v.strip(), "Expected yes or no"


# ---------------------------------------------------------------- the clean-up


@dataclass
class Change:
    row: int  # row number in the original file, so people can find it
    column: str
    before: str
    after: str
    note: str
    needs_check: bool = False


@dataclass
class Report:
    source: str
    rows_in: int = 0
    rows_out: int = 0
    header_row: int = 1
    empty_rows: int = 0
    empty_columns: list[str] = field(default_factory=list)
    exact_duplicates: int = 0
    key_duplicates: int = 0
    dedupe_key: str | None = None
    sorted_by: list[str] = field(default_factory=list)
    column_types: dict[str, str] = field(default_factory=dict)
    changes: list[Change] = field(default_factory=list)


Source = Path | bytes  # a file on disk, or an uploaded file's contents


def is_excel(name: str) -> bool:
    return Path(name).suffix.lower() in (".xlsx", ".xlsm")


def sheet_names(source: Source, name: str) -> list[str]:
    """Sheet names of an Excel file (empty for CSV)."""
    if not is_excel(name):
        return []
    with pd.ExcelFile(io.BytesIO(source) if isinstance(source, bytes) else source) as xl:
        return [str(s) for s in xl.sheet_names]


def read_table(source: Source, name: str, sheet: str | None) -> pd.DataFrame:
    suffix = Path(name).suffix.lower()
    if suffix not in (".xlsx", ".xlsm", ".csv", ".txt"):
        raise TidyError(f"{name} isn't a spreadsheet this tool can read. Use a .xlsx or .csv file.")
    data = io.BytesIO(source) if isinstance(source, bytes) else source
    if is_excel(name):
        try:
            return pd.read_excel(data, sheet_name=sheet or 0, header=None, dtype=object)
        except ValueError as e:
            raise TidyError(f"Couldn't open {name} as an Excel file: {e}") from e
    for enc in ("utf-8-sig", "cp1252"):  # Excel's own CSVs are often cp1252 on Windows
        try:
            if isinstance(data, io.BytesIO):
                data.seek(0)
            return pd.read_csv(data, header=None, dtype=str, keep_default_na=False, encoding=enc)
        except UnicodeDecodeError:
            continue
        except pd.errors.EmptyDataError as e:
            raise TidyError(f"{name} is empty.") from e
    raise TidyError(f"Couldn't read {name}: unknown text encoding")


@dataclass
class Table:
    headers: list[str]
    raw_headers: list[str]
    body: list[list[str]]
    file_rows: list[int]
    header_row: int  # 1-based


def load_table(source: Source, name: str, sheet: str | None = None) -> Table:
    """Read the file, find the real header row and give every column a unique name."""
    raw = read_table(source, name, sheet)
    grid = [[as_text(v) for v in row] for row in raw.itertuples(index=False)]
    if not grid or not any(c.strip() for r in grid for c in r):
        raise TidyError(f"{name} is empty.")
    h = find_header(grid)
    headers = [tidy_heading(c) for c in grid[h]]
    seen: dict[str, int] = {}
    for i, col in enumerate(headers):  # name unnamed columns, and make repeats unique so nothing is merged
        col = col or f"Column {i + 1}"
        seen[col] = seen.get(col, 0) + 1
        headers[i] = col if seen[col] == 1 else f"{col} ({seen[col]})"
    body = grid[h + 1 :]
    return Table(headers, grid[h], body, list(range(h + 2, h + 2 + len(body))), h + 1)


def preview(source: Source, name: str, sheet: str | None = None, rows: int = 5) -> dict:
    """What the web page shows before tidying: columns, guessed types and the first few rows."""
    t = load_table(source, name, sheet)

    def filled(v: str) -> bool:
        return v.strip().lower() not in BLANKS

    cols = [i for i, c in enumerate(t.headers) if any(filled(r[i]) for r in t.body if i < len(r))]
    data_rows = [r for r in t.body if any(filled(c) for c in r)]
    return {
        "sheets": sheet_names(source, name),
        "header_row": t.header_row,
        "row_count": len(data_rows),
        "columns": [
            {"name": t.headers[i], "type": guess_type(t.headers[i], [r[i] for r in t.body if i < len(r)])} for i in cols
        ],
        "rows": [[r[i] if i < len(r) else "" for i in cols] for r in data_rows[:rows]],
    }


def as_text(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def find_header(grid: list[list[str]]) -> int:
    """Index of the first row that looks like column headings: mostly filled with short text, not numbers."""
    widest = max((sum(1 for c in r if c.strip()) for r in grid[:30]), default=0)
    for i, r in enumerate(grid[:30]):
        filled = [c for c in r if c.strip()]
        texty = [c for c in filled if not re.fullmatch(r"[\d.,£$€\-/ ]+", c) and len(c) < 60]
        if widest and len(filled) >= max(2, widest * 0.6) and len(texty) == len(filled):
            return i
    return 0


def tidy(
    source: Source,
    sheet: str | None = None,
    sort: list[str] | None = None,
    dedupe_on: str | None = None,
    day_first: bool = True,
    *,
    name: str | None = None,
    types: dict[str, str] | None = None,
) -> tuple[pd.DataFrame, Report]:
    """Tidy a file. `source` is a path, or the file's bytes with `name` given.
    `types` overrides the guessed type of any column, e.g. {"Mobile": "phone"}."""
    name = name or (source.name if isinstance(source, Path) else "upload.csv")
    report = Report(source=name)
    t = load_table(source, name, sheet)
    report.header_row = t.header_row
    for before, after in zip(t.raw_headers, t.headers, strict=True):
        if before.strip() and before.strip() != after:
            report.changes.append(Change(t.header_row, "(heading)", before, after, "Heading tidied"))
    headers, body, file_rows = t.headers, t.body, t.file_rows

    width = len(headers)
    df = pd.DataFrame([(r + [""] * width)[:width] for r in body], columns=headers)
    df.insert(0, "_row", file_rows)
    report.rows_in = len(df)

    def blank(v: str) -> bool:
        return v.strip().lower() in BLANKS

    # Drop columns and rows with nothing in them.
    cols = [c for c in headers if not all(blank(v) for v in df[c])]
    report.empty_columns = [c if not c.startswith("Column ") else f"{c} (no heading)" for c in headers if c not in cols]
    df = df[["_row", *cols]]
    keep = ~df[cols].apply(lambda r: all(blank(v) for v in r), axis=1)
    report.empty_rows = int((~keep).sum())
    df = df[keep].copy()

    fixers = {
        "text": fix_text,
        "name": fix_name,
        "email": fix_email,
        "phone": fix_phone,
        "postcode": fix_postcode,
        "date": make_date_fixer(day_first),
        "money": fix_money,
        "yesno": fix_yesno,
    }

    types = types or {}
    for wanted, kind in types.items():
        if wanted not in cols:
            raise TidyError(f'No column called "{wanted}". Columns are: {", ".join(cols)}')
        if kind not in KIND_LABELS:
            raise TidyError(f'Unknown column type "{kind}". Use one of: {", ".join(KIND_LABELS)}')
    for col in cols:
        kind = types.get(col) or guess_type(col, list(df[col]))
        report.column_types[col] = kind
        fixer = fixers[kind]
        new_values = []
        for row_no, v in zip(df["_row"], df[col], strict=True):
            if blank(v):
                if v.strip():
                    report.changes.append(Change(row_no, col, v, "", "Placeholder removed"))
                new_values.append(None)
                continue
            new, problem = fixer(v)
            if problem:
                report.changes.append(Change(row_no, col, v, v.strip(), problem, needs_check=True))
            elif display(new, kind) != v:
                shown = display(new, kind)
                note = (
                    "Extra spaces removed"
                    if shown == re.sub(r"\s+", " ", v).strip()
                    else f"Tidied ({kind_label(kind)})"
                )
                report.changes.append(Change(row_no, col, v, shown, note))
            new_values.append(new)
        df[col] = new_values

    # Duplicates: exact copies first, then repeats of the key (email by default), keeping the fullest row.
    data_cols = cols
    dupes = df.duplicated(subset=data_cols, keep="first")
    firsts = df[~dupes]
    for row_no in df.loc[dupes, "_row"]:
        same = df.loc[df["_row"] == row_no, data_cols].iloc[0]
        twin = firsts[firsts[data_cols].apply(lambda r, same=same: r.equals(same), axis=1)]["_row"].iloc[0]
        report.changes.append(Change(int(row_no), "(whole row)", "", "", f"Exact duplicate of row {int(twin)} removed"))
    report.exact_duplicates = int(dupes.sum())
    df = df[~dupes]

    # dedupe_on: a column name, None to use the email column if there is one, or "" to only remove exact copies.
    key = dedupe_on if dedupe_on is not None else next((c for c in cols if report.column_types[c] == "email"), None)
    if key:
        if key not in df.columns:
            raise TidyError(f'No column called "{key}" to find duplicates by. Columns are: {", ".join(cols)}')
        report.dedupe_key = key
        df = df.assign(_filled=df[data_cols].notna().sum(axis=1))
        has_key = df[key].notna()
        ordered = df[has_key].sort_values(["_filled", "_row"], ascending=[False, True])
        repeat = ordered.duplicated(subset=[key], keep="first")
        for _, r in ordered[repeat].iterrows():
            kept = ordered[(ordered[key] == r[key]) & ~repeat]["_row"].iloc[0]
            report.changes.append(
                Change(
                    int(r["_row"]),
                    key,
                    display(r[key]),
                    "",
                    f"Duplicate {key.lower()} removed (kept row {int(kept)}, which had more filled in)",
                )
            )
        report.key_duplicates = int(repeat.sum())
        df = pd.concat([ordered[~repeat], df[~has_key]]).drop(columns="_filled")

    # Sort: what was asked for, or by surname/name, or by the first column.
    sort = sort or [default_sort(cols, report.column_types)]
    by, ascending = [], []
    for s in sort:
        sort_col, _, direction = s.partition(":")
        match = next((c for c in cols if c.lower() == sort_col.strip().lower()), None)
        if not match:
            raise TidyError(f'No column called "{sort_col}" to sort by. Columns are: {", ".join(cols)}')
        by.append(match)
        ascending.append(direction.strip().lower() not in ("desc", "descending", "z-a"))
        report.sorted_by.append(f"{match} ({'A to Z / lowest first' if ascending[-1] else 'Z to A / highest first'})")
    df = df.sort_values(by=by, ascending=ascending, key=sort_key, na_position="last", kind="stable")

    removed = {c.row for c in report.changes if "duplicate" in c.note.lower()}
    report.changes = [c for c in report.changes if c.row not in removed or "duplicate" in c.note.lower()]
    report.changes.sort(key=lambda c: (c.row, c.column != "(heading)", c.column))
    report.rows_out = len(df)
    return df.reset_index(drop=True), report


def tidy_heading(h: str) -> str:
    h = re.sub(r"\s+", " ", h).strip()
    words = h.split(" ")
    odd = h == h.lower() or h == h.upper() or any(w.isupper() and len(w) > 2 for w in words[1:])
    return h[:1].upper() + h[1:].lower() if h and odd else h


def default_sort(cols: list[str], types: dict[str, str]) -> str:
    for want in ("last name", "surname"):
        for c in cols:
            if c.lower() == want:
                return c
    return next((c for c in cols if types[c] == "name"), cols[0])


def sort_key(series: pd.Series) -> pd.Series:
    # Text sorts ignoring capitals; numbers and dates sort as themselves. A column that mixes kinds
    # (e.g. dates plus one unreadable date kept as text) sorts as text, with dates written year-first.
    values = [v for v in series if v is not None and not (isinstance(v, float) and pd.isna(v))]
    kinds = {type(v) for v in values}
    if kinds <= {str}:
        return series.map(lambda v: v.lower() if isinstance(v, str) else v)
    if len(kinds) > 1:
        # e.g. dates plus one unreadable date kept as text: sort the real values, and send the
        # odd ones to the bottom with the blanks, whichever direction is asked for.
        main = max(kinds, key=lambda k: sum(isinstance(v, k) for v in values))
        return series.map(lambda v: v if isinstance(v, main) else None)
    return series


def display(v, kind: str = "") -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, date):
        return v.strftime("%d/%m/%Y")
    if isinstance(v, float):
        if kind == "money":
            return f"-£{-v:,.2f}" if v < 0 else f"£{v:,.2f}"
        return f"{v:.2f}"
    return str(v)


def kind_label(kind: str) -> str:
    return {
        "name": "name",
        "email": "email",
        "phone": "phone number",
        "postcode": "postcode",
        "date": "date",
        "money": "amount",
        "yesno": "yes/no",
        "text": "text",
    }[kind]


# ---------------------------------------------------------------- output

HEAD_FILL = PatternFill("solid", fgColor="1F3A68")
HEAD_FONT = Font(bold=True, color="FFFFFF")
CHECK_FILL = PatternFill("solid", fgColor="FFF2CC")


def write_excel(df: pd.DataFrame, report: Report, out: Path | io.BytesIO) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Clean data"
    data = df.drop(columns="_row")
    write_table(ws, list(data.columns), data.itertuples(index=False))
    # Amber cells: values the tool couldn't fix, so a person should check them.
    out_row = {int(r): i + 2 for i, r in enumerate(df["_row"])}
    col_no = {c: i + 1 for i, c in enumerate(data.columns)}
    for c in report.changes:
        if c.needs_check and c.row in out_row and c.column in col_no:
            ws.cell(out_row[c.row], col_no[c.column]).fill = CHECK_FILL
    for i, col in enumerate(data.columns, start=1):
        kind = report.column_types.get(col)
        fmt = {"date": "DD/MM/YYYY", "money": "£#,##0.00"}.get(kind)
        for column in ws.iter_cols(min_col=i, max_col=i, min_row=2):
            for c in column:
                if fmt:
                    c.number_format = fmt
                if kind == "yesno":
                    c.alignment = Alignment(horizontal="center")

    ch = wb.create_sheet("Changes")
    rows = [(c.row, c.column, c.before, c.after, c.note, "Yes" if c.needs_check else "") for c in report.changes]
    write_table(ch, ["Original row", "Column", "Before", "After", "What happened", "Needs checking"], rows)
    for r in range(2, ch.max_row + 1):
        if ch.cell(r, 6).value == "Yes":
            for c in range(1, 7):
                ch.cell(r, c).fill = CHECK_FILL

    sm = wb.create_sheet("Summary")
    needs = sum(c.needs_check for c in report.changes)
    fixed = sum(1 for c in report.changes if not c.needs_check and "removed" not in c.note.lower())
    lines = [
        ("Source file", report.source),
        ("Header row found on", f"row {report.header_row}"),
        ("Rows in", report.rows_in),
        ("Empty rows removed", report.empty_rows),
        ("Exact duplicates removed", report.exact_duplicates),
        (f"Duplicate {report.dedupe_key or 'key'} rows removed", report.key_duplicates),
        ("Rows out", report.rows_out),
        ("Values tidied", fixed),
        ("Values that need checking", needs),
        ("Empty columns removed", ", ".join(report.empty_columns) or "none"),
        ("Sorted by", "; ".join(report.sorted_by)),
        ("", ""),
        ("Column", "Treated as"),
        *[(c, kind_label(k)) for c, k in report.column_types.items()],
    ]
    for r, (a, b) in enumerate(lines, start=1):
        sm.cell(r, 1, a).font = Font(bold=True)
        sm.cell(r, 2, b)
    sm.cell(13, 1).font = HEAD_FONT
    sm.cell(13, 1).fill = HEAD_FILL
    sm.cell(13, 2).font = HEAD_FONT
    sm.cell(13, 2).fill = HEAD_FILL
    sm.column_dimensions["A"].width = 32
    sm.column_dimensions["B"].width = 60
    if needs:
        sm.cell(9, 2).fill = CHECK_FILL

    wb.save(out)


def write_table(ws, headers, rows) -> None:
    ws.append(headers)
    for r in rows:
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in r])
    for c in ws[1]:
        c.font, c.fill = HEAD_FONT, HEAD_FILL
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    # Prints landscape, one page wide, with the heading row repeated on every page.
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"
    for i, col in enumerate(ws.iter_cols(values_only=True), start=1):
        width = max((len(display(v)) for v in col), default=8)
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 50)


def tidy_bytes(
    data: bytes,
    name: str,
    sheet: str | None = None,
    sort: list[str] | None = None,
    dedupe_on: str | None = None,
    day_first: bool = True,
    types: dict[str, str] | None = None,
) -> dict:
    """For the web page: tidy an uploaded file and return the workbook plus a summary to show."""
    df, report = tidy(data, sheet, sort, dedupe_on, day_first, name=name, types=types)
    buf = io.BytesIO()
    write_excel(df, report, buf)
    checks = [c for c in report.changes if c.needs_check]
    return {
        "xlsx": buf.getvalue(),
        "file_name": Path(name).stem + "_tidy.xlsx",
        "rows_in": report.rows_in,
        "rows_out": report.rows_out,
        "empty_rows": report.empty_rows,
        "duplicates": report.exact_duplicates + report.key_duplicates,
        "changes": sum(not c.needs_check for c in report.changes),
        "sorted_by": report.sorted_by,
        "needs_check": [{"row": c.row, "column": c.column, "value": c.before, "problem": c.note} for c in checks],
        "column_types": {c: kind_label(k) for c, k in report.column_types.items()},
    }


# ---------------------------------------------------------------- command line


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Clean, de-duplicate and sort a messy spreadsheet.")
    ap.add_argument("input", type=Path, help="CSV or Excel file to tidy")
    ap.add_argument("-o", "--output", type=Path, help="where to save (default: <input>_tidy.xlsx)")
    ap.add_argument("--sheet", help="sheet name, for Excel files with more than one")
    ap.add_argument(
        "--sort",
        action="append",
        metavar='"COLUMN[:desc]"',
        help="sort by this column (repeat for tie-breaks); add :desc for highest/Z first",
    )
    ap.add_argument("--dedupe-on", metavar="COLUMN", help="column that identifies a record (default: the email column)")
    ap.add_argument("--us-dates", action="store_true", help="read 03/04/2025 as 4 March (default: UK, 3 April)")
    args = ap.parse_args(argv)

    if not args.input.exists():
        print(f"Can't find {args.input}", file=sys.stderr)
        return 1
    out = args.output or args.input.with_name(args.input.stem + "_tidy.xlsx")
    try:
        df, report = tidy(args.input, args.sheet, args.sort, args.dedupe_on, day_first=not args.us_dates)
    except TidyError as e:
        print(e, file=sys.stderr)
        return 1

    if out.suffix.lower() == ".csv":
        data = df.drop(columns="_row")
        data.apply(lambda col: col.map(lambda v: display(v, report.column_types.get(col.name, "")))).to_csv(
            out, index=False, encoding="utf-8-sig"
        )  # BOM so Excel on Windows shows £ correctly
    else:
        write_excel(df, report, out)

    needs = sum(c.needs_check for c in report.changes)
    print(f"Tidied {report.source}: {report.rows_in} rows in, {report.rows_out} rows out")
    print(
        f"  {report.empty_rows} empty rows, {report.exact_duplicates} exact duplicates and "
        f"{report.key_duplicates} repeated {report.dedupe_key or 'records'} removed"
    )
    print(f"  {sum(not c.needs_check for c in report.changes)} changes made, {needs} values need checking")
    print(f"  sorted by {'; '.join(report.sorted_by)}")
    print(f"Saved {out}" + (" (see the Changes sheet for every edit)" if out.suffix.lower() != ".csv" else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
