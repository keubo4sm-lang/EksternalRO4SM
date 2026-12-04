import { COLUMNS, parseRows, worksheetRows } from "./parser.js";
import "./style.css";

const elements = {
  fileInput: document.querySelector("#file-input"),
  fileName: document.querySelector("#file-name"),
  error: document.querySelector("#import-error"),
  workspace: document.querySelector("#workspace"),
  sheetSelect: document.querySelector("#sheet-select"),
  sheetNote: document.querySelector("#sheet-note"),
  search: document.querySelector("#search-input"),
  status: document.querySelector("#status-select"),
  head: document.querySelector("#table-head"),
  body: document.querySelector("#table-body"),
  empty: document.querySelector("#empty-state"),
  emptyTitle: document.querySelector("#empty-title"),
  emptyCopy: document.querySelector("#empty-copy"),
  recordCount: document.querySelector("#record-count"),
  invoiceTotal: document.querySelector("#invoice-total"),
  statusCount: document.querySelector("#status-count"),
  visibleCount: document.querySelector("#visible-count"),
};

const currencyFormatter = new Intl.NumberFormat("id-ID", {
  style: "currency",
  currency: "IDR",
  maximumFractionDigits: 0,
});
let workbook = null;
let currentRecords = [];
let currentFileName = "";

function displayValue(value, column) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return new Intl.DateTimeFormat("id-ID", { dateStyle: "medium" }).format(value);
  }
  if (column.currency && typeof value === "number") return currencyFormatter.format(value);
  return value == null ? "" : String(value);
}

function setSheetOptions() {
  elements.sheetSelect.replaceChildren();
  for (const sheet of workbook.worksheets) {
    const option = document.createElement("option");
    option.value = sheet.name;
    option.textContent = sheet.name;
    elements.sheetSelect.append(option);
  }
  const candidates = workbook.worksheets
    .map((sheet) => ({ sheet, parsed: parseRows(worksheetRows(sheet)) }))
    .filter(({ parsed }) => parsed.header)
    .sort((a, b) => b.parsed.header.matches - a.parsed.header.matches);
  if (candidates.length > 0) elements.sheetSelect.value = candidates[0].sheet.name;
  renderSheet();
}

function updateStatusOptions(records) {
  const selectedStatus = elements.status.value;
  elements.status.replaceChildren(new Option("Semua status", ""));
  const statuses = [...new Set(records.map(({ values }) => values.status)
    .filter((status) => status != null && String(status).trim() !== "")
    .map(String))].sort((a, b) => a.localeCompare(b, "id"));
  for (const status of statuses) elements.status.add(new Option(status, status));
  if (statuses.includes(selectedStatus)) elements.status.value = selectedStatus;
}

function renderSheet() {
  const worksheet = workbook?.getWorksheet(elements.sheetSelect.value);
  if (!worksheet) return;
  const { header, records } = parseRows(worksheetRows(worksheet));
  currentRecords = records;
  elements.sheetNote.textContent = header
    ? `Header ditemukan di baris ${header.rowIndex + 1} · ${header.matches} dari ${COLUMNS.length} kolom cocok`
    : "Header tabel rekap tidak ditemukan pada sheet ini.";
  updateStatusOptions(records);
  elements.search.value = "";
  renderRecords();
}

function updateSummary(records) {
  elements.recordCount.textContent = new Intl.NumberFormat("id-ID").format(records.length);
  const total = records.reduce((sum, { values }) => {
    const amount = values.totalTagihan;
    return typeof amount === "number" && Number.isFinite(amount) ? sum + amount : sum;
  }, 0);
  elements.invoiceTotal.textContent = currencyFormatter.format(total);
  elements.statusCount.textContent = String(new Set(
    records.map(({ values }) => values.status).filter((value) => !isBlank(value)).map(String),
  ).size);
}

function isBlank(value) {
  return value == null || (typeof value === "string" && value.trim() === "");
}

function renderRecords() {
  const query = elements.search.value.trim().toLocaleLowerCase("id");
  const selectedStatus = elements.status.value;
  const filtered = currentRecords.filter(({ values }) => {
    const matchesQuery = !query || COLUMNS.some((column) =>
      displayValue(values[column.key], column).toLocaleLowerCase("id").includes(query));
    const matchesStatus = !selectedStatus || String(values.status) === selectedStatus;
    return matchesQuery && matchesStatus;
  });

  elements.head.replaceChildren(...COLUMNS.map((column) => {
    const th = document.createElement("th");
    th.scope = "col";
    th.textContent = column.label;
    if (column.currency) th.className = "numeric";
    return th;
  }));
  elements.body.replaceChildren(...filtered.map(({ values, sourceRow }) => {
    const tr = document.createElement("tr");
    tr.dataset.sourceRow = String(sourceRow);
    for (const column of COLUMNS) {
      const td = document.createElement("td");
      const value = values[column.key];
      td.textContent = displayValue(value, column);
      if (column.currency) td.className = "numeric";
      if (column.key === "status" && !isBlank(value)) {
        const badge = document.createElement("span");
        badge.className = "status-badge";
        badge.textContent = String(value);
        td.replaceChildren(badge);
      }
      tr.append(td);
    }
    return tr;
  }));
  updateSummary(currentRecords);
  elements.visibleCount.textContent = `${new Intl.NumberFormat("id-ID").format(filtered.length)} baris`;
  elements.empty.hidden = filtered.length !== 0;
  elements.emptyTitle.textContent = currentRecords.length === 0 ? "Data belum tersedia" : "Tidak ada hasil";
  elements.emptyCopy.textContent = currentRecords.length === 0
    ? "Pilih sheet yang berisi tabel rekap piutang."
    : "Coba ubah kata pencarian atau filter status.";
}

async function importFile(file) {
  elements.error.hidden = true;
  if (!file) return;
  if (!/\.xlsx$/i.test(file.name)) {
    elements.error.textContent = "Format file tidak didukung. Pilih file Excel .xlsx.";
    elements.error.hidden = false;
    return;
  }
  elements.fileName.textContent = `Membaca ${file.name}...`;
  try {
    const { default: ExcelJS } = await import("exceljs");
    const nextWorkbook = new ExcelJS.Workbook();
    await nextWorkbook.xlsx.load(await file.arrayBuffer());
    if (nextWorkbook.worksheets.length === 0) throw new Error("Workbook tidak memiliki sheet.");
    workbook = nextWorkbook;
    currentFileName = file.name;
    elements.fileName.textContent = currentFileName;
    elements.workspace.hidden = false;
    elements.status.value = "";
    setSheetOptions();
  } catch (error) {
    elements.fileName.textContent = "Pilih workbook Excel .xlsx dari perangkat Anda.";
    elements.error.textContent = `File tidak dapat dibaca. ${error instanceof Error ? error.message : "Periksa kembali file Excel Anda."}`;
    elements.error.hidden = false;
    elements.workspace.hidden = true;
  }
}

elements.fileInput.addEventListener("change", (event) => importFile(event.currentTarget.files?.[0]));
elements.sheetSelect.addEventListener("change", renderSheet);
elements.search.addEventListener("input", renderRecords);
elements.status.addEventListener("change", renderRecords);

const importCard = document.querySelector(".import-card");
importCard.addEventListener("dragover", (event) => {
  event.preventDefault();
  importCard.classList.add("is-dragging");
});
importCard.addEventListener("dragleave", () => importCard.classList.remove("is-dragging"));
importCard.addEventListener("drop", (event) => {
  event.preventDefault();
  importCard.classList.remove("is-dragging");
  importFile(event.dataTransfer?.files?.[0]);
});
