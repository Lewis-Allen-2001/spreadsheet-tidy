"""Run with:  python -m pytest"""

import csv
import sys
from datetime import date
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import tidy

# ---------------------------------------------------------------- single values


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("  sarah ", "Sarah"),
        ("JAMES", "James"),
        ("o'brien", "O'Brien"),
        ("MCDONALD", "McDonald"),
        ("hughes-jones", "Hughes-Jones"),
        ("DeShawn", "DeShawn"),  # mixed case is left alone
        ("van der Berg", "van der Berg"),
    ],
)
def test_names(raw, expected):
    assert tidy.fix_name(raw) == (expected, None)


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("Sarah.OBrien@Example.com ", "sarah.obrien@example.com"),
        ("mailto:james@example.com", "james@example.com"),
        ("tom@example,com", "tom@example.com"),
        ("amy@example.co.uk.", "amy@example.co.uk"),
    ],
)
def test_emails_fixed(raw, expected):
    assert tidy.fix_email(raw) == (expected, None)


@pytest.mark.parametrize("raw", ["deshawn@example", "no-at-sign.com", "priya patel@example.com"])
def test_emails_flagged_not_guessed(raw):
    value, problem = tidy.fix_email(raw)
    assert problem and value == raw.strip()


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("07700900123", "07700 900123"),
        ("+44 7700 900456", "07700 900456"),
        ("0044 7700 900456", "07700 900456"),
        ("7700900789", "07700 900789"),  # leading zero lost by Excel
        ("0114-496-0123", "0114 496 0123"),  # Sheffield
        ("02079460999", "020 7946 0999"),  # London
        ("0161 496 0000", "0161 496 0000"),  # Manchester
        ("01632 960 001", "01632 960001"),
        ("0300 123 4567", "0300 123 4567"),
    ],
)
def test_uk_phones(raw, expected):
    assert tidy.fix_phone(raw) == (expected, None)


def test_bad_phone_flagged():
    assert tidy.fix_phone("12345")[1]


@pytest.mark.parametrize(
    "raw, expected", [("s3 8bd", "S3 8BD"), ("S11  9AB", "S11 9AB"), ("cf101aa", "CF10 1AA"), ("SW1A1AA", "SW1A 1AA")]
)
def test_postcodes(raw, expected):
    assert tidy.fix_postcode(raw) == (expected, None)


def test_bad_postcode_flagged():
    assert tidy.fix_postcode("not known")[1]


@pytest.mark.parametrize(
    "raw, expected",
    [
        ("03/04/2025", date(2025, 4, 3)),  # UK: 3 April
        ("2024-12-01", date(2024, 12, 1)),  # ISO is always year-month-day
        ("3 Feb 2025", date(2025, 2, 3)),
        ("45678", date(2025, 1, 21)),  # Excel serial number
    ],
)
def test_uk_dates(raw, expected):
    assert tidy.make_date_fixer(day_first=True)(raw) == (expected, None)


def test_us_dates():
    assert tidy.make_date_fixer(day_first=False)("03/04/2025") == (date(2025, 3, 4), None)
    assert tidy.make_date_fixer(day_first=False)("2024-12-01") == (date(2024, 12, 1), None)


@pytest.mark.parametrize("raw", ["31/13/2024", "next tuesday-ish", "01/01/1066"])
def test_bad_dates_flagged(raw):
    assert tidy.make_date_fixer(True)(raw)[1]


@pytest.mark.parametrize(
    "raw, expected", [("£1,204.50", 1204.5), ("£ 45", 45.0), ("89.9", 89.9), ("(15.00)", -15.0), ("-£3", -3.0)]
)
def test_money(raw, expected):
    assert tidy.fix_money(raw) == (expected, None)


def test_yes_no():
    assert [tidy.fix_yesno(v)[0] for v in ["Y", "yes", "TRUE", "1", "n", "No", "FALSE"]] == ["Yes"] * 4 + ["No"] * 3
    assert tidy.fix_yesno("maybe")[1]


def test_headings():
    assert tidy.tidy_heading("  last NAME ") == "Last name"
    assert tidy.tidy_heading("EMAIL") == "Email"
    assert tidy.tidy_heading("Total spent") == "Total spent"


# ---------------------------------------------------------------- whole files

SAMPLE = Path(__file__).resolve().parents[1] / "samples" / "customers_messy.xlsx"


@pytest.fixture(scope="module")
def sample_result():
    if not SAMPLE.exists():
        import runpy

        runpy.run_path(str(SAMPLE.with_name("make_sample.py")))
    return tidy.tidy(SAMPLE)


def test_sample_rows_and_duplicates(sample_result):
    df, report = sample_result
    assert report.header_row == 3  # title and blank row skipped
    assert (report.rows_in, report.rows_out) == (10, 7)
    assert report.empty_rows == 1
    assert report.exact_duplicates == 1
    assert report.key_duplicates == 1  # Sarah appears twice with different capitals
    assert list(df["Email"]).count("sarah.obrien@example.com") == 1
    assert "Column 5 (no heading)" in report.empty_columns


def test_sample_kept_the_fuller_duplicate(sample_result):
    df, _ = sample_result
    sarah = df[df["Email"] == "sarah.obrien@example.com"].iloc[0]
    assert sarah["Total spent"] == 1204.5  # the copy with more filled in was kept


def test_sample_sorted_by_surname(sample_result):
    df, report = sample_result
    assert list(df["Last name"]) == ["Chen", "Evans", "Hughes-Jones", "McDonald", "O'Brien", "Patel", "Williams"]
    assert report.sorted_by[0].startswith("Last name")


def test_sample_problems_are_flagged_not_changed(sample_result):
    df, report = sample_result
    flagged = {(c.row, c.column) for c in report.changes if c.needs_check}
    assert (10, "Signed up") in flagged and (11, "Postcode") in flagged and (13, "Phone") in flagged
    assert df.loc[df["Last name"] == "Evans", "Signed up"].iloc[0] == "31/13/2024"


def test_sort_descending_and_mixed_types(sample_result):
    df, _ = tidy.tidy(SAMPLE, sort=["Signed up:desc"])
    # newest date at the top; the unreadable "31/13/2024" goes to the bottom, never crashes
    assert df["Signed up"].iloc[0] == date(2025, 4, 3)
    assert df["Signed up"].iloc[-1] == "31/13/2024"


def test_unknown_sort_column_explains():
    with pytest.raises(tidy.TidyError, match="No column called"):
        tidy.tidy(SAMPLE, sort=["Favourite cake"])


def test_excel_output(tmp_path, sample_result):
    out = tmp_path / "out.xlsx"
    assert tidy.main([str(SAMPLE), "-o", str(out)]) == 0
    wb = load_workbook(out)
    assert wb.sheetnames == ["Clean data", "Changes", "Summary"]
    ws = wb["Clean data"]
    assert ws.freeze_panes == "A2" and ws.auto_filter.ref
    assert ws.max_row == 8  # header + 7 rows
    money_col = [c.value for c in ws[1]].index("Total spent") + 1
    assert ws.cell(2, money_col).number_format == "£#,##0.00"
    amber = [c for row in ws.iter_rows(min_row=2) for c in row if c.fill.fgColor.rgb == "00FFF2CC"]
    assert len(amber) == 7


def test_csv_in_and_out(tmp_path):
    src = tmp_path / "orders.csv"
    src.write_text(
        "ORDER ID,Customer,Email,Order date,Amount\n"
        "A1,ann lee,Ann@Example.com,01/02/2025,£10\n"
        "A2,BOB KAY,bob@example.com,2025-03-01,5.5\n"
        "A1,ann lee,Ann@Example.com,01/02/2025,£10\n",
        encoding="utf-8",
    )
    out = tmp_path / "orders_tidy.csv"
    assert tidy.main([str(src), "-o", str(out), "--sort", "Amount:desc"]) == 0
    assert out.read_bytes().startswith(b"\xef\xbb\xbf")  # BOM, so Excel on Windows reads £ correctly
    rows = list(csv.DictReader(out.open(encoding="utf-8-sig")))
    assert [r["Customer"] for r in rows] == ["Ann Lee", "Bob Kay"]
    assert rows[0]["Amount"] == "£10.00" and rows[0]["Order date"] == "01/02/2025"
    assert list(rows[0]) == ["Order id", "Customer", "Email", "Order date", "Amount"]


# ---------------------------------------------------------------- web page functions


def test_preview_from_bytes():
    p = tidy.preview(SAMPLE.read_bytes(), SAMPLE.name)
    assert p["sheets"] == ["Customers"] and p["header_row"] == 3
    names = [c["name"] for c in p["columns"]]
    assert names[:3] == ["First name", "Last name", "Email"]
    assert "Column 5" not in names  # the empty column is left out
    assert {c["name"]: c["type"] for c in p["columns"]}["Phone"] == "phone"
    assert p["row_count"] == 9 and len(p["rows"]) == 5  # rows with data (the blank row is not counted)


def test_tidy_bytes_returns_workbook_and_summary():
    out = tidy.tidy_bytes(SAMPLE.read_bytes(), SAMPLE.name)
    assert out["file_name"] == "customers_messy_tidy.xlsx"
    assert (out["rows_in"], out["rows_out"], out["duplicates"]) == (10, 7, 2)
    assert len(out["needs_check"]) == 7
    assert out["xlsx"][:2] == b"PK"  # a real .xlsx (zip) file
    wb = load_workbook(__import__("io").BytesIO(out["xlsx"]))
    assert wb.sheetnames == ["Clean data", "Changes", "Summary"]


def test_type_override():
    src = b"Ref,Contact\n07700900123,ann\n"
    guessed = {c["name"]: c["type"] for c in tidy.preview(src, "x.csv")["columns"]}
    assert guessed["Ref"] == "text"
    df, _ = tidy.tidy(src, name="x.csv", types={"Ref": "phone", "Contact": "name"})
    assert list(df["Ref"]) == ["07700 900123"] and list(df["Contact"]) == ["Ann"]


@pytest.mark.parametrize(
    "data, name, message",
    [
        (b"", "empty.csv", "empty"),
        (b"hello", "notes.pdf", "isn't a spreadsheet"),
        (b"not really excel", "fake.xlsx", "Couldn't open"),
    ],
)
def test_friendly_errors(data, name, message):
    with pytest.raises(tidy.TidyError, match=message):
        tidy.preview(data, name)


def test_bad_type_override_explains():
    with pytest.raises(tidy.TidyError, match="Unknown column type"):
        tidy.tidy(b"A,B\n1,2\n", name="x.csv", types={"A": "colour"})
