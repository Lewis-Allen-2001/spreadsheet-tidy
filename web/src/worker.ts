// Runs Python (tidy.py) inside the browser with Pyodide, off the main thread so the page never freezes.
// It only ever works on the bundled sample file, which it loads itself.

import type { FromWorker, PreviewResult, TidyResult, ToWorker } from "./messages";

declare const self: DedicatedWorkerGlobalScope;

const PYODIDE_VERSION = "314.0.8";
const PYODIDE_URL = `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`;
const WHEELS = ["wheels/et_xmlfile-2.0.0-py3-none-any.whl", "wheels/openpyxl-3.1.5-py2.py3-none-any.whl"];
const PYTHON_FILES = ["tidy.py", "engine.py"];
const SAMPLE = "customers_messy.xlsx";
const HOME = "/home/pyodide";

/** The small part of Pyodide's API this worker uses. */
interface Pyodide {
  loadPackage(names: string[]): Promise<unknown>;
  runPython(code: string): unknown;
  FS: {
    writeFile(path: string, data: string | Uint8Array): void;
    readFile(path: string): Uint8Array;
  };
  pyimport(name: "engine"): { run(action: string, optionsJson: string): string };
}

interface PyodideModule {
  loadPyodide(options: { indexURL: string }): Promise<Pyodide>;
}

const base = new URL(".", self.location.href);
let engine: Promise<Pyodide> | null = null;

function post(message: FromWorker, transfer: Transferable[] = []): void {
  self.postMessage(message, transfer);
}

async function download(path: string): Promise<Response> {
  const res = await fetch(new URL(path, base));
  if (!res.ok) throw new Error(`Couldn't download ${path} (${res.status})`);
  return res;
}

async function start(): Promise<Pyodide> {
  post({ type: "progress", text: "Downloading the tidy engine…", step: 1 });
  const { loadPyodide } = (await import(`${PYODIDE_URL}pyodide.mjs`)) as PyodideModule;
  const py = await loadPyodide({ indexURL: PYODIDE_URL });

  post({ type: "progress", text: "Loading spreadsheet tools…", step: 2 });
  await py.loadPackage(["pandas", "python-dateutil", ...WHEELS.map((w) => new URL(w, base).href)]);

  post({ type: "progress", text: "Almost ready…", step: 3 });
  for (const file of PYTHON_FILES) py.FS.writeFile(`${HOME}/${file}`, await (await download(file)).text());
  py.FS.writeFile(`/tmp/${SAMPLE}`, new Uint8Array(await (await download(SAMPLE)).arrayBuffer()));
  py.runPython(`import sys; sys.path.insert(0, "${HOME}")`);

  post({ type: "ready" });
  return py;
}

self.onmessage = async ({ data: msg }: MessageEvent<ToWorker>) => {
  let py: Pyodide;
  try {
    engine ??= start();
    py = await engine;
  } catch (err) {
    engine = null; // let the next attempt start again, e.g. after a network blip
    post({ type: "failed", detail: String(err) });
    if (msg.type !== "init") {
      const error = "The tidy engine couldn't load. Check your internet connection and try again.";
      post({ type: "result", id: msg.id, result: { ok: false, error } });
    }
    return;
  }
  if (msg.type === "init") return;

  const options = msg.type === "tidy" ? msg.options : {};
  const result = JSON.parse(py.pyimport("engine").run(msg.type, JSON.stringify(options))) as PreviewResult | TidyResult;
  if (msg.type === "tidy" && result.ok) {
    const xlsx = py.FS.readFile("/tmp/output.xlsx").slice().buffer; // a standalone copy we can hand over
    post({ type: "result", id: msg.id, result, xlsx }, [xlsx]);
  } else {
    post({ type: "result", id: msg.id, result });
  }
};
