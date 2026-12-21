"""Glue between the web worker and tidy.py, run inside the browser by Pyodide.

The worker writes the visitor's file (or the sample) to INPUT_PATH, then calls run(). Nothing leaves the browser.
"""

import json

import tidy

INPUT_PATH = "/tmp/input"
OUTPUT_PATH = "/tmp/output.xlsx"


def _ok(data: dict) -> str:
    return json.dumps({"ok": True, **data})


def _fail(message: str) -> str:
    return json.dumps({"ok": False, "error": message})


def run(action: str, name: str, options_json: str) -> str:
    """Run "preview" or "tidy" on the file at INPUT_PATH and return the result as JSON for the page."""
    options = json.loads(options_json)
    with open(INPUT_PATH, "rb") as f:
        data = f.read()
    try:
        if action == "preview":
            return _ok(tidy.preview(data, name, options.get("sheet")))
        if action == "tidy":
            result = tidy.tidy_bytes(
                data,
                name,
                sheet=options.get("sheet"),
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
        return _fail(f"Something went wrong reading this file ({type(e).__name__}: {e}).")
