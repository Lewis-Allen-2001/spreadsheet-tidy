"""Makes samples/customers_messy.xlsx: a deliberately messy customer export for a fictional café.
All names, emails (example.com) and phone numbers (Ofcom's drama ranges) are made up."""

from pathlib import Path

from openpyxl import Workbook

rows = [
    ["Proof Bakery - customer list (exported from till)", None, None, None, None, None, None, None, None],
    [None] * 9,
    ["First name", "  last NAME ", "Email", "Phone", "Postcode", "Signed up", "Total spent", "Newsletter", "Notes"],
    ["  sarah", "o'brien", "Sarah.OBrien@Example.com ", "07700 900123", "s3 8bd", "03/04/2025", "£1,204.50", "Y", None],
    [
        "JAMES",
        "MCDONALD",
        "mailto:james.mcd@example.com",
        "+44 7700 900456",
        "S11  9AB",
        "2025-01-15",
        "89.9",
        "yes",
        "Prefers oat milk",
    ],
    ["priya", "patel", "priya patel@example.com", "0114-496-0123", "s1 2hh", "3 Feb 2025", "£ 45", "TRUE", "N/A"],
    ["Tom", "Hughes-Jones", "tom.hughes@example,com", 7700900789, "M1 1AE", 45678, "£312.00", "no", "-"],
    ["sarah", "O'Brien", "sarah.obrien@example.com", "07700 900123", "S3 8BD", None, None, None, None],
    [None] * 9,
    [
        "Aled",
        "Evans",
        "aled.evans@example.com",
        "020 7946 0999",
        "CF10 1AA",
        "31/13/2024",
        "twelve pounds",
        "maybe",
        None,
    ],
    [
        "mei",
        "chen",
        "mei.chen@example.com",
        "01632 960 001",
        "not known",
        "12/11/2024",
        "£2,050",
        "N",
        "Birthday cake order, Dec",
    ],
    ["Tom", "Hughes-Jones", "tom.hughes@example,com", 7700900789, "M1 1AE", 45678, "£312.00", "no", "-"],
    [
        "DeShawn",
        "Williams",
        "deshawn.w@example",
        "12345",
        "LS1 4AP",
        "2024-12-01",
        "(15.00)",
        "yes",
        "Refund for burnt toast",
    ],
]
wb = Workbook()
ws = wb.active
ws.title = "Customers"
for r in rows:
    ws.append(r)
ws.insert_cols(5)  # an empty column in the middle, like the ones Excel exports leave behind
out = Path(__file__).with_name("customers_messy.xlsx")
wb.save(out)
print("wrote", out)
