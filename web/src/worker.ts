// Runs Python (tidy.py) inside the browser with Pyodide, off the main thread so the page never freezes.
// Nothing is uploaded: the file goes from the page to this worker and back, all on the visitor's computer.

import type { FromWorker, ToWorker } from "./messages";

declare const self: DedicatedWorkerGlobalScope;

const PYODIDE_VERSION = "314.0.8";
const PYODIDE_URL = `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`;
const WHEELS = ["wheels/et_xmlfile-2.0.0-py3-none-any.whl", "wheels/openpyxl-3.1.5-py2.py3-none-any.whl"];

/** The small part of Pyodide's API this worker uses. */
interface Pyodide {
  loadPackage(names: string[]): Promise<unknown>;
  runPythonAsync(code: string): Promise<unknown>;
  FS: {
    writeFile(path: string, data: string | Uint8Array): void;
    readFile(path: string): Uint8Array;
  };
  globals: { get(name: "run"): (action: string, name: string, optionsJson: string) => string };
}

interface PyodideModule {
  loadPyodide(options: { indexURL: string }): Promise<Pyodide>;
}

let ready: Promise<Pyodide> | null = null;

async function start(): Promise<Pyodide> {
  post({ type: "progress", text: "Downloading the tidy engine…", step: 1 });
  const { loadPyodide } = (await import(PYODIDE_URL + "pyodide.mjs")) as PyodideModule;
  const py = await loadPyodide({ indexURL: PYODIDE_URL });

  post({ type: "progress", text: "Loading spreadsheet tools…", step: 2 });
  const base = new URL(".", self.location.href);
  await py.loadPackage(["pandas", "python-dateutil", ...WHEELS.map((w) => new URL(w, base).href)]);

  post({ type: "progress", text: "Almost ready…", step: 3 });
  const code = await (await fetch(new URL("tidy.py", base))).text();
  py.FS.writeFile("/home/pyodide/tidy.py", code);
  await py.runPythonAsync(`
import json, sys
sys.path.insert(0, "/home/pyodide")
import tidy

def run(action, name, opts_json):
    opts = json.loads(opts_json)
    data = open("/tmp/input", "rb").read()
    try:
        if action == "preview":
            return json.dumps({"ok": True, **tidy.preview(data, name, opts.get("sheet"))})
        out = tidy.tidy_bytes(data, name, sheet=opts.get("sheet"), sort=opts.get("sort"),
                              dedupe_on=opts.get("dedupe_on"), day_first=opts.get("day_first", True),
                              types=opts.get("types"))
        open("/tmp/output.xlsx", "wb").write(out.pop("xlsx"))
        return json.dumps({"ok": True, **out})
    except tidy.TidyError as e:
        return json.dumps({"ok": False, "error": str(e)})
    except Exception as e:  # anything unexpected: say so plainly rather than hang
        return json.dumps({"ok": False, "error": "Something went wrong reading this file (" + type(e).__name__ + ": " + str(e) + ")."})
`);
  post({ type: "ready" });
  return py;
}

function post(message: FromWorker, transfer: Transferable[] = []): void {
  self.postMessage(message, transfer);
}

self.onmessage = async ({ data: msg }: MessageEvent<ToWorker>) => {
  const id = msg.type === "init" ? 0 : msg.id;
  try {
    ready ??= start();
    const py = await ready;
    if (msg.type === "init") return;

    py.FS.writeFile("/tmp/input", new Uint8Array(msg.bytes));
    const result = JSON.parse(py.globals.get("run")(msg.type, msg.name, JSON.stringify(msg.options)));
    if (msg.type === "tidy" && result.ok) {
      const xlsx = py.FS.readFile("/tmp/output.xlsx").slice().buffer; // a standalone copy we can hand over
      post({ type: "result", id, result, xlsx }, [xlsx]);
    } else {
      post({ type: "result", id, result });
    }
  } catch (err) {
    ready = null; // let the next attempt start again, e.g. after a network blip
    post({
      type: "result",
      id,
      result: { ok: false, error: "The tidy engine couldn't load. Check your internet connection and try again." },
      detail: String(err),
    });
  }
};
