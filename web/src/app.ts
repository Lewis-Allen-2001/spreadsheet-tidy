// Spreadsheet tidy: tidy your own spreadsheet, or try the sample.
// The Python runs in a worker (worker.ts), inside the visitor's browser. Nothing is uploaded.

import { $, esc, hide, options, prefersReducedMotion, show } from "./dom.js";
import { Engine } from "./engine.js";
import type { ColumnType, Preview, SpreadsheetFile, TidyOptions, TidySummary } from "./messages";

const TYPE_LABELS: Record<ColumnType, string> = {
  text: "Text",
  name: "Name",
  email: "Email",
  phone: "UK phone",
  postcode: "Postcode",
  date: "Date",
  money: "Money (£)",
  yesno: "Yes / no",
};

const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const SAMPLE = "customers_messy.xlsx";

// ---------------------------------------------------------------- elements
const engineStatus = $("engine");
const fileInput = $<HTMLInputElement>("file");
const sampleButton = $<HTMLButtonElement>("sample");
const dropZone = $("drop");
const fileName = $("file-name");
const sheetSelect = $<HTMLSelectElement>("sheet");
const errorBox = $("error");
const previewNote = $("preview-note");
const previewTable = $<HTMLTableElement>("preview");
const sortSelect = $<HTMLSelectElement>("sort");
const sortDir = $<HTMLSelectElement>("sort-dir");
const dedupeSelect = $<HTMLSelectElement>("dedupe");
const datesUk = $<HTMLInputElement>("dates-uk");
const goButton = $<HTMLButtonElement>("go");
const step4 = $("step4");
const downloadLink = $<HTMLAnchorElement>("download");

let file: SpreadsheetFile | null = null;
let sheet: string | null = null;
let preview: Preview | null = null;
let downloadUrl: string | null = null;

// ---------------------------------------------------------------- engine
const engine = new Engine((status) => {
  engineStatus.className = `engine ${status.state === "ready" ? "ok" : status.state === "failed" ? "bad" : ""}`;
  engineStatus.textContent =
    status.state === "loading"
      ? status.text
      : status.state === "ready"
        ? "Ready. Everything runs in your browser."
        : "Couldn't load. Check your connection and try again.";
});

function showError(message: string): void {
  errorBox.textContent = message;
  errorBox.scrollIntoView({ block: "center" });
}

/** Shows a "working" label on a button while `work` runs. */
async function busy<T>(button: HTMLButtonElement, label: string, work: () => Promise<T>): Promise<T> {
  const original = button.textContent;
  button.disabled = true;
  button.textContent = label;
  try {
    return await work();
  } finally {
    button.disabled = false;
    button.textContent = original;
  }
}

// ---------------------------------------------------------------- step 1: choose a file
async function useFile(name: string, bytes: ArrayBuffer): Promise<void> {
  file = { name, bytes };
  sheet = null;
  preview = null;
  errorBox.textContent = "";
  hide("step2", "step3", "step4", "sheet-pick");
  show("file-name");
  fileName.textContent = `${name} (${Math.max(1, Math.round(bytes.byteLength / 1024))} KB)`;
  await loadPreview();
}

async function loadPreview(): Promise<void> {
  if (!file) return;
  const shown = fileName.textContent;
  fileName.textContent = `${file.name}: reading…`;
  const result = await engine.preview(file, { sheet });
  fileName.textContent = shown;
  if (!result.ok) return showError(result.error);
  preview = result;
  sheet ??= result.sheets[0] ?? null;
  renderSheets(result.sheets);
  renderPreview(result);
  renderOptions(result);
  show("step2", "step3");
}

fileInput.addEventListener("change", async () => {
  const chosen = fileInput.files?.[0];
  if (chosen) await useFile(chosen.name, await chosen.arrayBuffer());
});

sampleButton.addEventListener("click", async () => {
  const res = await busy(sampleButton, "Loading…", () => fetch(SAMPLE));
  if (!res.ok) return showError("Couldn't load the sample file. Please try again.");
  await useFile(SAMPLE, await res.arrayBuffer());
});

for (const type of ["dragenter", "dragover"] as const) {
  dropZone.addEventListener(type, (e) => {
    e.preventDefault();
    dropZone.classList.add("over");
  });
}
for (const type of ["dragleave", "drop"] as const) {
  dropZone.addEventListener(type, () => dropZone.classList.remove("over"));
}
dropZone.addEventListener("drop", async (e) => {
  e.preventDefault();
  const dropped = e.dataTransfer?.files[0];
  if (dropped) await useFile(dropped.name, await dropped.arrayBuffer());
});

function renderSheets(sheets: string[]): void {
  $("sheet-pick").hidden = sheets.length < 2;
  sheetSelect.innerHTML = options(sheets, sheet ?? undefined);
}

sheetSelect.addEventListener("change", async () => {
  sheet = sheetSelect.value;
  hide("step4");
  await loadPreview();
});

// ---------------------------------------------------------------- step 2: columns
function renderPreview(p: Preview): void {
  previewNote.textContent =
    `Found ${p.columns.length} columns and ${p.row_count} rows (headings on row ${p.header_row}). ` +
    "Here are the first few. If a column's type looks wrong, change it.";

  const typeOptions = (selected: ColumnType) =>
    Object.entries(TYPE_LABELS)
      .map(([value, label]) => `<option value="${value}"${value === selected ? " selected" : ""}>${label}</option>`)
      .join("");
  const head = p.columns
    .map(
      (c, i) => `
      <th scope="col"><span>${esc(c.name)}</span>
        <label class="sr-only" for="type-${i}">Type of the ${esc(c.name)} column</label>
        <select id="type-${i}" data-col="${esc(c.name)}">${typeOptions(c.type)}</select>
      </th>`,
    )
    .join("");
  const body = p.rows
    .map((row) => `<tr>${row.map((v) => `<td title="${esc(v)}">${esc(v)}</td>`).join("")}</tr>`)
    .join("");
  previewTable.innerHTML = `<thead><tr>${head}</tr></thead><tbody>${body}</tbody>`;
}

/** Only the column types the person changed from the guess. */
function changedTypes(): Record<string, ColumnType> {
  const changed: Record<string, ColumnType> = {};
  for (const select of previewTable.querySelectorAll<HTMLSelectElement>("select")) {
    const column = select.dataset.col ?? "";
    const guessed = preview?.columns.find((c) => c.name === column)?.type;
    if (select.value !== guessed) changed[column] = select.value as ColumnType;
  }
  return changed;
}

// ---------------------------------------------------------------- step 3: options
function renderOptions(p: Preview): void {
  const names = p.columns.map((c) => c.name);
  const surname =
    names.find((n) => /^(last name|surname)$/i.test(n)) ?? p.columns.find((c) => c.type === "name")?.name ?? names[0];
  const email = p.columns.find((c) => c.type === "email")?.name;

  sortSelect.innerHTML = options(names, surname);
  dedupeSelect.innerHTML = `${options(names, email)}<option value=""${email ? "" : " selected"}>Only remove exact copies</option>`;
}

goButton.addEventListener("click", async () => {
  if (!file) return;
  const current = file;
  errorBox.textContent = "";
  const choices: TidyOptions = {
    sheet,
    sort: [`${sortSelect.value}:${sortDir.value}`],
    dedupe_on: dedupeSelect.value,
    day_first: datesUk.checked,
    types: changedTypes(),
  };
  const { result, xlsx } = await busy(goButton, "Tidying…", () => engine.tidy(current, choices));
  if (!result.ok) return showError(result.error);
  if (!xlsx) return showError("The tidy file didn't come back. Please try again.");
  renderResults(result, xlsx);
});

// ---------------------------------------------------------------- step 4: results
function renderResults(r: TidySummary, xlsx: ArrayBuffer): void {
  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = URL.createObjectURL(new Blob([xlsx], { type: XLSX_TYPE }));
  downloadLink.href = downloadUrl;
  downloadLink.download = r.file_name;
  downloadLink.textContent = `Download ${r.file_name}`;

  const toCheck = r.needs_check.length;
  const stats: [label: string, value: number, cls?: string][] = [
    ["Rows in", r.rows_in],
    ["Rows out", r.rows_out],
    ["Duplicates removed", r.duplicates],
    ["Values tidied", r.changes],
    ["Need checking", toCheck, toCheck ? "warn" : ""],
  ];
  $("stats").innerHTML = stats
    .map(([label, value, cls]) => `<div class="${cls ?? ""}"><dt>${label}</dt><dd>${value}</dd></div>`)
    .join("");

  const rows = r.needs_check
    .map(
      (c) =>
        `<tr><td data-l="Row">${c.row}</td><td data-l="Column">${esc(c.column)}</td>` +
        `<td class="v" data-l="Value">${esc(c.value)}</td><td data-l="Why">${esc(c.problem)}</td></tr>`,
    )
    .join("");
  $("checks").innerHTML = toCheck
    ? `<h3>Please check these ${toCheck} values</h3>
       <p class="hint">They couldn't be fixed safely, so they were left as they were and are highlighted in the file.</p>
       <div class="scroll"><table><thead><tr><th>Row</th><th>Column</th><th>Value</th><th>Why</th></tr></thead>
       <tbody>${rows}</tbody></table></div>`
    : `<h3>Nothing needs checking</h3><p class="hint">Every value was either fine or fixed.</p>`;

  step4.hidden = false;
  step4.focus();
  step4.scrollIntoView({ behavior: prefersReducedMotion() ? "auto" : "smooth" });
}

$("again").addEventListener("click", () => {
  hide("step2", "step3", "step4", "file-name", "sheet-pick");
  fileInput.value = "";
  file = null;
  window.scrollTo({ top: 0 });
  fileInput.focus();
});
