// Spreadsheet tidy: the page. The Python work happens in worker.js, inside this browser.
const $ = (id) => document.getElementById(id);

const TYPES = { text: "Text", name: "Name", email: "Email", phone: "UK phone", postcode: "Postcode", date: "Date", money: "Money (£)", yesno: "Yes / no" };
const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

// ---------------------------------------------------------------- worker
const worker = new Worker(new URL("worker.js", import.meta.url), { type: "module" });
const waiting = new Map();
let nextId = 1;

worker.onmessage = ({ data }) => {
  if (data.type === "progress") return setEngine(`${data.text} (step ${data.step} of 3, only slow the first time)`);
  if (data.type === "ready") return setEngine("Ready. Everything runs on your computer.", "ok");
  if (data.type === "result") {
    if (!data.result.ok && data.detail) setEngine("Couldn't load. Check your connection and try again.", "bad");
    waiting.get(data.id)?.(data);
    waiting.delete(data.id);
  }
};
worker.postMessage({ type: "init" });

function ask(type, options = {}) {
  const id = nextId++;
  const bytes = state.bytes.slice(0); // the worker gets its own copy
  worker.postMessage({ type, id, name: state.name, options, bytes }, [bytes]);
  return new Promise((resolve) => waiting.set(id, resolve));
}

function setEngine(text, cls = "") {
  $("engine").textContent = text;
  $("engine").className = "engine " + cls;
}

// ---------------------------------------------------------------- state
const state = { bytes: null, name: "", sheet: null, preview: null, download: null };

async function useFile(name, bytes) {
  Object.assign(state, { bytes, name, sheet: null, preview: null });
  $("file-error").textContent = "";
  $("file-name").hidden = false;
  $("file-name").textContent = `${name} (${(bytes.byteLength / 1024).toFixed(0)} KB)`;
  for (const s of ["step2", "step3", "step4"]) $(s).hidden = true;
  $("sheet-pick").hidden = true;
  await loadPreview();
}

async function loadPreview() {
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
  $("step2").hidden = $("step3").hidden = false;
}

// ---------------------------------------------------------------- step 1: file
$("file").addEventListener("change", async (e) => {
  const f = e.target.files[0];
  if (f) await useFile(f.name, await f.arrayBuffer());
});

$("sample").addEventListener("click", async () => {
  const res = await fetch("customers_messy.xlsx");
  await useFile("customers_messy.xlsx", await res.arrayBuffer());
});

const drop = $("drop");
for (const ev of ["dragenter", "dragover"]) drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); });
for (const ev of ["dragleave", "drop"]) drop.addEventListener(ev, () => drop.classList.remove("over"));
drop.addEventListener("drop", async (e) => {
  e.preventDefault();
  const f = e.dataTransfer.files[0];
  if (f) await useFile(f.name, await f.arrayBuffer());
});

function renderSheets(sheets) {
  $("sheet-pick").hidden = sheets.length < 2;
  $("sheet").innerHTML = sheets.map((s) => `<option${s === state.sheet ? " selected" : ""}>${esc(s)}</option>`).join("");
}
$("sheet").addEventListener("change", async (e) => {
  state.sheet = e.target.value;
  await loadPreview();
});

// ---------------------------------------------------------------- step 2: columns
function renderPreview(p) {
  $("preview-note").textContent =
    `Found ${p.columns.length} columns and ${p.row_count} rows (headings on row ${p.header_row}). ` +
    "Here are the first few. If a column's type looks wrong, change it.";
  const head = p.columns.map((c, i) => `
    <th scope="col"><span>${esc(c.name)}</span>
      <label class="sr-only" for="type-${i}">Type of the ${esc(c.name)} column</label>
      <select id="type-${i}" data-col="${esc(c.name)}">
        ${Object.entries(TYPES).map(([k, label]) => `<option value="${k}"${k === c.type ? " selected" : ""}>${label}</option>`).join("")}
      </select>
    </th>`).join("");
  const body = p.rows.map((r) => `<tr>${r.map((v) => `<td title="${esc(v)}">${esc(v)}</td>`).join("")}</tr>`).join("");
  $("preview").innerHTML = `<thead><tr>${head}</tr></thead><tbody>${body}</tbody>`;
}

function chosenTypes() {
  const types = {};
  for (const sel of $("preview").querySelectorAll("select")) {
    const guessed = state.preview.columns.find((c) => c.name === sel.dataset.col)?.type;
    if (sel.value !== guessed) types[sel.dataset.col] = sel.value; // only send what the person changed
  }
  return types;
}

// ---------------------------------------------------------------- step 3: options
function renderOptions(p) {
  const names = p.columns.map((c) => c.name);
  const surname = names.find((n) => /^(last name|surname)$/i.test(n)) || names.find((n, i) => p.columns[i].type === "name") || names[0];
  $("sort").innerHTML = names.map((n) => `<option${n === surname ? " selected" : ""}>${esc(n)}</option>`).join("");
  const email = p.columns.find((c) => c.type === "email")?.name;
  $("dedupe").innerHTML =
    names.map((n) => `<option${n === email ? " selected" : ""}>${esc(n)}</option>`).join("") +
    `<option value=""${email ? "" : " selected"}>Only remove exact copies</option>`;
}

$("go").addEventListener("click", async () => {
  const go = $("go");
  go.disabled = true;
  go.textContent = "Tidying…";
  const options = {
    sheet: state.sheet,
    sort: [`${$("sort").value}:${$("sort-dir").value}`],
    dedupe_on: $("dedupe").value,
    day_first: $("dates-uk").checked,
    types: chosenTypes(),
  };
  const { result, xlsx } = await ask("tidy", options);
  go.disabled = false;
  go.textContent = "Tidy my spreadsheet";
  if (!result.ok) {
    $("file-error").textContent = result.error;
    $("file-error").scrollIntoView({ block: "center" });
    return;
  }
  renderResults(result, xlsx);
});

// ---------------------------------------------------------------- step 4: results
function renderResults(r, xlsx) {
  if (state.download) URL.revokeObjectURL(state.download);
  state.download = URL.createObjectURL(new Blob([xlsx], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
  const link = $("download");
  link.href = state.download;
  link.download = r.file_name;
  link.textContent = `Download ${r.file_name}`;

  const stats = [
    ["Rows in", r.rows_in],
    ["Rows out", r.rows_out],
    ["Duplicates removed", r.duplicates],
    ["Values tidied", r.changes],
    ["Need checking", r.needs_check.length, r.needs_check.length ? "warn" : ""],
  ];
  $("stats").innerHTML = stats.map(([k, v, cls]) => `<div class="${cls || ""}"><dt>${k}</dt><dd>${v}</dd></div>`).join("");

  $("checks").className = "checks";
  $("checks").innerHTML = r.needs_check.length
    ? `<h3>Please check these ${r.needs_check.length} values</h3>
       <p class="hint">They couldn't be fixed safely, so they were left as they were and are highlighted in the file.</p>
       <div class="scroll"><table><thead><tr><th>Row</th><th>Column</th><th>Value</th><th>Why</th></tr></thead><tbody>
       ${r.needs_check.map((c) => `<tr><td data-l="Row">${c.row}</td><td data-l="Column">${esc(c.column)}</td><td class="v" data-l="Value">${esc(c.value)}</td><td data-l="Why">${esc(c.problem)}</td></tr>`).join("")}
       </tbody></table></div>`
    : `<h3>Nothing needs checking</h3><p class="hint">Every value was either fine or fixed.</p>`;

  $("step4").hidden = false;
  $("step4").focus();
  $("step4").scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
}

$("again").addEventListener("click", () => {
  for (const s of ["step2", "step3", "step4"]) $(s).hidden = true;
  $("file-name").hidden = true;
  $("file").value = "";
  window.scrollTo({ top: 0 });
  $("file").focus();
});
