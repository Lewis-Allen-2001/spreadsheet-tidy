// Spreadsheet tidy: the page. The Python work happens in worker.ts, inside this browser.

import type {
  ColumnType,
  FromWorker,
  Preview,
  PreviewOptions,
  PreviewResult,
  ResultMessage,
  TidyOptions,
  TidyResult,
  TidySummary,
} from "./messages";

/** Finds an element on the page by id, typed as the kind of element it is. */
function $<T extends HTMLElement = HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`The page is missing #${id}`);
  return el as T;
}

const TYPES: Record<ColumnType, string> = {
  text: "Text",
  name: "Name",
  email: "Email",
  phone: "UK phone",
  postcode: "Postcode",
  date: "Date",
  money: "Money (£)",
  yesno: "Yes / no",
};

const ESCAPES: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
const esc = (s: unknown): string => String(s).replace(/[&<>"']/g, (c) => ESCAPES[c]);

// ---------------------------------------------------------------- state
interface State {
  bytes: ArrayBuffer | null;
  name: string;
  sheet: string | null;
  preview: Preview | null;
  download: string | null;
}

const state: State = { bytes: null, name: "", sheet: null, preview: null, download: null };

// ---------------------------------------------------------------- worker
const worker = new Worker(new URL("worker.js", import.meta.url), { type: "module" });
const waiting = new Map<number, (msg: ResultMessage) => void>();
let nextId = 1;

worker.onmessage = ({ data }: MessageEvent<FromWorker>) => {
  switch (data.type) {
    case "progress":
      return setEngine(`${data.text} (step ${data.step} of 3, only slow the first time)`);
    case "ready":
      return setEngine("Ready. Everything runs on your computer.", "ok");
    case "result":
      if (!data.result.ok && data.detail) setEngine("Couldn't load. Check your connection and try again.", "bad");
      waiting.get(data.id)?.(data);
      waiting.delete(data.id);
  }
};
worker.postMessage({ type: "init" });

function ask(type: "preview", options: PreviewOptions): Promise<{ result: PreviewResult }>;
function ask(type: "tidy", options: TidyOptions): Promise<{ result: TidyResult; xlsx?: ArrayBuffer }>;
function ask(
  type: "preview" | "tidy",
  options: PreviewOptions | TidyOptions,
): Promise<{ result: PreviewResult | TidyResult; xlsx?: ArrayBuffer }> {
  if (!state.bytes) return Promise.reject(new Error("No file chosen yet"));
  const id = nextId++;
  const bytes = state.bytes.slice(0); // the worker gets its own copy
  worker.postMessage({ type, id, name: state.name, options, bytes }, [bytes]);
  return new Promise((resolve) => waiting.set(id, resolve));
}

function setEngine(text: string, cls = ""): void {
  $("engine").textContent = text;
  $("engine").className = "engine " + cls;
}

function show(...ids: string[]): void {
  for (const id of ids) $(id).hidden = false;
}

function hide(...ids: string[]): void {
  for (const id of ids) $(id).hidden = true;
}

async function useFile(name: string, bytes: ArrayBuffer): Promise<void> {
  Object.assign(state, { bytes, name, sheet: null, preview: null });
  $("file-error").textContent = "";
  show("file-name");
  $("file-name").textContent = `${name} (${(bytes.byteLength / 1024).toFixed(0)} KB)`;
  hide("step2", "step3", "step4", "sheet-pick");
  await loadPreview();
}

async function loadPreview(): Promise<void> {
  $("file-name").textContent = `${state.name}: reading…`;
  const { result } = await ask("preview", { sheet: state.sheet });
  $("file-name").textContent = state.name;
  if (!result.ok) {
    $("file-error").textContent = result.error;
    return;
  }
  state.preview = result;
  renderSheets(result.sheets);
  renderPreview(result);
  renderOptions(result);
  show("step2", "step3");
}

// ---------------------------------------------------------------- step 1: file
const fileInput = $<HTMLInputElement>("file");

fileInput.addEventListener("change", async () => {
  const f = fileInput.files?.[0];
  if (f) await useFile(f.name, await f.arrayBuffer());
});

$("sample").addEventListener("click", async () => {
  const res = await fetch("customers_messy.xlsx");
  await useFile("customers_messy.xlsx", await res.arrayBuffer());
});

const drop = $("drop");
for (const ev of ["dragenter", "dragover"] as const) {
  drop.addEventListener(ev, (e) => {
    e.preventDefault();
    drop.classList.add("over");
  });
}
for (const ev of ["dragleave", "drop"] as const) drop.addEventListener(ev, () => drop.classList.remove("over"));
drop.addEventListener("drop", async (e) => {
  e.preventDefault();
  const f = e.dataTransfer?.files[0];
  if (f) await useFile(f.name, await f.arrayBuffer());
});

const sheetSelect = $<HTMLSelectElement>("sheet");

function renderSheets(sheets: string[]): void {
  $("sheet-pick").hidden = sheets.length < 2;
  sheetSelect.innerHTML = sheets.map((s) => `<option${s === state.sheet ? " selected" : ""}>${esc(s)}</option>`).join("");
}

sheetSelect.addEventListener("change", async () => {
  state.sheet = sheetSelect.value;
  await loadPreview();
});

// ---------------------------------------------------------------- step 2: columns
const previewTable = $<HTMLTableElement>("preview");

function renderPreview(p: Preview): void {
  $("preview-note").textContent =
    `Found ${p.columns.length} columns and ${p.row_count} rows (headings on row ${p.header_row}). ` +
    "Here are the first few. If a column's type looks wrong, change it.";
  const options = (selected: ColumnType) =>
    Object.entries(TYPES)
      .map(([k, label]) => `<option value="${k}"${k === selected ? " selected" : ""}>${label}</option>`)
      .join("");
  const head = p.columns
    .map(
      (c, i) => `
    <th scope="col"><span>${esc(c.name)}</span>
      <label class="sr-only" for="type-${i}">Type of the ${esc(c.name)} column</label>
      <select id="type-${i}" data-col="${esc(c.name)}">${options(c.type)}</select>
    </th>`,
    )
    .join("");
  const body = p.rows.map((r) => `<tr>${r.map((v) => `<td title="${esc(v)}">${esc(v)}</td>`).join("")}</tr>`).join("");
  previewTable.innerHTML = `<thead><tr>${head}</tr></thead><tbody>${body}</tbody>`;
}

/** Only the column types the person changed from tidy.py's guess. */
function chosenTypes(): Record<string, ColumnType> {
  const types: Record<string, ColumnType> = {};
  for (const sel of previewTable.querySelectorAll<HTMLSelectElement>("select")) {
    const col = sel.dataset.col ?? "";
    const guessed = state.preview?.columns.find((c) => c.name === col)?.type;
    if (sel.value !== guessed) types[col] = sel.value as ColumnType;
  }
  return types;
}

// ---------------------------------------------------------------- step 3: options
const sortSelect = $<HTMLSelectElement>("sort");
const sortDir = $<HTMLSelectElement>("sort-dir");
const dedupeSelect = $<HTMLSelectElement>("dedupe");
const datesUk = $<HTMLInputElement>("dates-uk");
const goButton = $<HTMLButtonElement>("go");

function renderOptions(p: Preview): void {
  const names = p.columns.map((c) => c.name);
  const surname =
    names.find((n) => /^(last name|surname)$/i.test(n)) ?? p.columns.find((c) => c.type === "name")?.name ?? names[0];
  sortSelect.innerHTML = names.map((n) => `<option${n === surname ? " selected" : ""}>${esc(n)}</option>`).join("");
  const email = p.columns.find((c) => c.type === "email")?.name;
  dedupeSelect.innerHTML =
    names.map((n) => `<option${n === email ? " selected" : ""}>${esc(n)}</option>`).join("") +
    `<option value=""${email ? "" : " selected"}>Only remove exact copies</option>`;
}

goButton.addEventListener("click", async () => {
  goButton.disabled = true;
  goButton.textContent = "Tidying…";
  const options: TidyOptions = {
    sheet: state.sheet,
    sort: [`${sortSelect.value}:${sortDir.value}`],
    dedupe_on: dedupeSelect.value,
    day_first: datesUk.checked,
    types: chosenTypes(),
  };
  const { result, xlsx } = await ask("tidy", options);
  goButton.disabled = false;
  goButton.textContent = "Tidy my spreadsheet";
  if (!result.ok || !xlsx) {
    $("file-error").textContent = result.ok ? "The tidied file didn't come back. Please try again." : result.error;
    $("file-error").scrollIntoView({ block: "center" });
    return;
  }
  renderResults(result, xlsx);
});

// ---------------------------------------------------------------- step 4: results
const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

function renderResults(r: TidySummary, xlsx: ArrayBuffer): void {
  if (state.download) URL.revokeObjectURL(state.download);
  state.download = URL.createObjectURL(new Blob([xlsx], { type: XLSX_TYPE }));
  const link = $<HTMLAnchorElement>("download");
  link.href = state.download;
  link.download = r.file_name;
  link.textContent = `Download ${r.file_name}`;

  const stats: [label: string, value: number, cls?: string][] = [
    ["Rows in", r.rows_in],
    ["Rows out", r.rows_out],
    ["Duplicates removed", r.duplicates],
    ["Values tidied", r.changes],
    ["Need checking", r.needs_check.length, r.needs_check.length ? "warn" : ""],
  ];
  $("stats").innerHTML = stats.map(([k, v, cls]) => `<div class="${cls ?? ""}"><dt>${k}</dt><dd>${v}</dd></div>`).join("");

  const checks = $("checks");
  checks.className = "checks";
  checks.innerHTML = r.needs_check.length
    ? `<h3>Please check these ${r.needs_check.length} values</h3>
       <p class="hint">They couldn't be fixed safely, so they were left as they were and are highlighted in the file.</p>
       <div class="scroll"><table><thead><tr><th>Row</th><th>Column</th><th>Value</th><th>Why</th></tr></thead><tbody>
       ${r.needs_check
         .map(
           (c) =>
             `<tr><td data-l="Row">${c.row}</td><td data-l="Column">${esc(c.column)}</td><td class="v" data-l="Value">${esc(c.value)}</td><td data-l="Why">${esc(c.problem)}</td></tr>`,
         )
         .join("")}
       </tbody></table></div>`
    : `<h3>Nothing needs checking</h3><p class="hint">Every value was either fine or fixed.</p>`;

  const step4 = $("step4");
  step4.hidden = false;
  step4.focus();
  step4.scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
}

$("again").addEventListener("click", () => {
  hide("step2", "step3", "step4", "file-name");
  fileInput.value = "";
  window.scrollTo({ top: 0 });
  fileInput.focus();
});
