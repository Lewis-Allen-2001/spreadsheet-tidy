# Spreadsheet tidy

[![Tests](https://github.com/Lewis-Allen-2001/spreadsheet-tidy/actions/workflows/tests.yml/badge.svg)](https://github.com/Lewis-Allen-2001/spreadsheet-tidy/actions/workflows/tests.yml)

Clean up a messy spreadsheet in one command. Point it at a CSV or Excel export, and get back a tidy, sorted,
de-duplicated Excel file, plus a list of every change it made and anything a person needs to check.

Built for the exports small businesses actually deal with: customer lists from a till, mailing lists, order
histories, booking sheets.

| Before | After |
| --- | --- |
| ![Messy customer export](docs/before.png) | ![Tidied, sorted and de-duplicated](docs/after.png) |

*Sample data is fictional: example.com emails and phone numbers from Ofcom's range for drama.*

## Use it in your browser

**[Open Spreadsheet tidy](https://lewis-allen-2001.github.io/spreadsheet-tidy/)**: drop in a file, check the columns,
press Tidy, and download the result. There's nothing to install, and **your file never leaves your computer**: the
same Python code runs inside your browser with [Pyodide](https://pyodide.org), so nothing is uploaded anywhere.

1. **Choose your spreadsheet:** drag it in, browse for it, or try the sample file
2. **Check the columns:** each column's type (Email, UK phone, Date…) is guessed, and you can change any that's wrong
3. **Choose how to tidy it:** sort order, how to spot repeated customers, and UK or US dates
4. **Download** the tidy workbook, with anything that needs checking listed on screen

The first visit takes around 10 seconds to load the Python engine; after that it's quick.

## What it fixes

| Column | What happens | Example |
| --- | --- | --- |
| Any | Extra spaces trimmed, placeholders like `N/A`, `-` and `null` emptied | `"  sarah "` → `Sarah` |
| Names | Capitalised properly when typed ALL CAPS or all lower; mixed case is left alone | `MCDONALD` → `McDonald`, `o'brien` → `O'Brien` |
| Emails | Lower-cased; `mailto:` and comma typos fixed | `Sarah.OBrien@Example.com` → `sarah.obrien@example.com` |
| UK phone numbers | Standard spacing; `+44` and lost leading zeros fixed | `+44 7700 900456` → `07700 900456`, `0114-496-0123` → `0114 496 0123` |
| Postcodes | Upper-case with the space in the right place | `s3 8bd` → `S3 8BD` |
| Dates | Mixed formats and Excel date numbers become real dates (UK day-first; `--us-dates` to change) | `3 Feb 2025`, `2025-01-15`, `45678` → `03/02/2025`… |
| Money | Real numbers, shown as £; `(15.00)` read as negative | `£1,204.50` → 1204.50 |
| Yes/no | `Y`, `TRUE`, `1`, `✓` → `Yes`; `N`, `FALSE`, `0` → `No` | |
| Headings | Tidied, so `last NAME` → `Last name` | |

It also:

- **Finds the real header row**, skipping report titles and blank rows above the table
- **Removes empty rows and columns**
- **Removes duplicates**: exact copies, and repeats of the same email (or any column you choose), keeping the
  copy with the most filled in
- **Sorts** by surname (or the first column) by default, or by whatever you choose
- **Never guesses**: a value it can't fix safely (an email with a space in it, `31/13/2024`, a phone number
  that's too short) is left as it was, highlighted in amber and listed under "Needs checking"

Column types are worked out from the headings (Email, Mobile, Postcode, Signed up, Total spent…), and from the
values when a heading doesn't say.

## The output

An Excel file with three sheets:

- **Clean data**: the tidied table, with a frozen header row, filters, proper date and £ formats, and amber
  highlighting on anything to check. It's set up to print landscape, one page wide.
- **Changes**: every edit, with the original row number, before and after, and why
- **Summary**: rows in and out, duplicates removed, how many values were tidied or need checking, and what type
  each column was treated as

Ask for a `.csv` output instead if the data is going into another system.

## Use it

Needs Python 3.10 or newer.

```bash
pip install -r requirements.txt

python tidy.py customers.xlsx                                   # → customers_tidy.xlsx
python tidy.py export.csv -o clean.xlsx
python tidy.py export.csv --sort "Last name" --sort "Total spent:desc"
python tidy.py orders.xlsx --sheet "March" --dedupe-on "Order ID"
python tidy.py us_export.csv --us-dates -o clean.csv
```

| Option | Does |
| --- | --- |
| `-o`, `--output` | Where to save. Ends `.xlsx` for the full workbook, `.csv` for data only |
| `--sort "Column[:desc]"` | Sort order. Repeat for tie-breaks; `:desc` puts highest or Z first |
| `--dedupe-on "Column"` | The column that identifies a record (default: the email column) |
| `--sheet "Name"` | Which sheet to read, for workbooks with more than one |
| `--us-dates` | Read `03/04/2025` as 4 March instead of 3 April |

Try it on the sample:

```bash
python tidy.py samples/customers_messy.xlsx
```

```
Tidied customers_messy.xlsx: 10 rows in, 7 rows out
  1 empty rows, 1 exact duplicates and 1 repeated Email removed
  36 changes made, 7 values need checking
  sorted by Last name (A to Z / lowest first)
Saved samples/customers_messy_tidy.xlsx (see the Changes sheet for every edit)
```

## Tests

```bash
pip install pytest
python -m pytest
```

There are 59 tests, covering each fixer (names, emails, UK phone formats, postcodes, UK/US/ISO/Excel dates, money,
yes/no) and whole-file runs: header detection, duplicates, sorting (including mixed columns), and the Excel and
CSV output, plus the functions the web page uses (preview, type overrides, friendly errors).

## The web version

The page lives in `web/` and is written in TypeScript (`web/src/`). `worker.ts` loads Pyodide and runs `tidy.py` in a
background worker, so the page stays responsive; `messages.d.ts` types everything the page and the worker send each
other, and what `tidy.py` sends back. `openpyxl` isn't part of Pyodide, so its wheels are shipped in `web/wheels/`. To try it locally:

```bash
npm install          # once: installs TypeScript
npm run build        # compiles the TypeScript and assembles _site/ with tidy.py and the sample file
npm run serve        # then open http://localhost:8000
```

`npm run check` type-checks without building; the Tests workflow does this on every push. Publishing to GitHub Pages
(`.github/workflows/pages.yml`) is run by hand from the Actions tab for now.

## Files

```
tidy.py                  the tool (one file, easy to hand over), used by both the command line and the web page
web/                     the in-browser version (index.html, style.css, wheels/, src/*.ts, tsconfig files)
scripts/build_site.mjs   copies the page into _site/ (npm run build also compiles the TypeScript)
package.json             the web version's build scripts
samples/make_sample.py   builds the messy sample workbook
samples/customers_messy.xlsx
tests/test_tidy.py
docs/before.png, docs/after.png
```
