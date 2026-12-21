"""Glue between the web worker and tidy.py, run inside the browser by Pyodide.

The demo only ever works on the bundled sample file. The worker writes it to SAMPLE_PATH once, and every
call reads it from there, so there's no way to hand the page a file of your own.
"""

import json

import tidy

SAMPLE_NAME = "customers_messy.xlsx"
SAMPLE_PATH = "/tmp/" + SAMPLE_NAME
OUTPUT_PATH = "/tmp/output.xlsx"


def _ok(data: dict) -> str:
    return json.dumps({"ok": True, **data})


def _fail(message: str) -> str:
    return json.dumps({"ok": False, "error": message})


def run(action: str, options_json: str) -> str:
    """Run "preview" or "tidy" on the sample and return the result as JSON for the page."""
    options = json.loads(options_json)
    with open(SAMPLE_PATH, "rb") as f:
        data = f.read()
    try:
        if action == "preview":
            return _ok(tidy.preview(data, SAMPLE_NAME))
        if action == "tidy":
            result = tidy.tidy_bytes(
                data,
                SAMPLE_NAME,
                sort=options.get("sort"),
                dedupe_on=options.get("dedupe_on"),
                day_first=options.get("day_first", True),
                types=options.get("types"),
            )
            with open(OUTPUT_PATH, "wb") as f:
                f.write(result.pop("xlsx"))
            return _ok(result)
        return _fail(f"Unknown action: {action}")
    except tidy.TidyError as e:
        return _fail(str(e))
    except Exception as e:  # anything unexpected: say so plainly rather than leave the page waiting
        return _fail(f"Something went wrong ({type(e).__name__}: {e}).")
