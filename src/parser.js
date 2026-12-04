export const COLUMNS = [
  { key: "ditujukan", label: "Ditujukan", aliases: ["ditujukan", "ditujukan kepada", "kepada"] },
  { key: "kategori", label: "Kategori", aliases: ["kategori"] },
  { key: "namaKegiatan", label: "Nama kegiatan", aliases: ["nama kegiatan", "nama kegiatan acara", "kegiatan"] },
  { key: "dpp", label: "DPP", aliases: ["dpp"], currency: true },
  { key: "ppn", label: "PPN", aliases: ["ppn"], currency: true },
  { key: "pb1", label: "PB1", aliases: ["pb1"], currency: true },
  { key: "totalTagihan", label: "Total tagihan", aliases: ["total tagihan", "total tagihan rp"], currency: true },
  { key: "pph", label: "PPh", aliases: ["pph", "pajak penghasilan"], currency: true },
  { key: "pembayaran", label: "Pembayaran", aliases: ["pembayaran"], currency: true },
  { key: "noInvoice", label: "No invoice", aliases: ["no inv", "no invoice", "nomor invoice"] },
  { key: "status", label: "Status", aliases: ["status"] },
];

const MINIMUM_HEADER_MATCHES = 8;

export function normalizeHeader(value) {
  return String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, "");
}

function findHeaderColumns(row) {
  const normalized = row.map(normalizeHeader);
  const indexes = {};
  for (const column of COLUMNS) {
    const aliases = column.aliases.map(normalizeHeader);
    const index = normalized.findIndex((value) => aliases.includes(value));
    if (index >= 0) indexes[column.key] = index;
  }
  return indexes;
}

export function detectHeader(rows) {
  let best = null;
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const indexes = findHeaderColumns(rows[rowIndex] ?? []);
    const matches = Object.keys(indexes).length;
    if (matches >= MINIMUM_HEADER_MATCHES && (!best || matches > best.matches)) {
      best = { rowIndex, indexes, matches };
    }
  }
  return best;
}

function isBlank(value) {
  return value == null || (typeof value === "string" && value.trim() === "");
}

export function parseRows(rows) {
  const header = detectHeader(rows);
  if (!header) return { header: null, records: [] };

  const records = [];
  for (let rowIndex = header.rowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] ?? [];
    const values = {};
    for (const column of COLUMNS) {
      const sourceIndex = header.indexes[column.key];
      values[column.key] = sourceIndex === undefined ? "" : (row[sourceIndex] ?? "");
    }
    if (Object.values(values).every(isBlank)) continue;
    records.push({ sourceRow: rowIndex + 1, values });
  }
  return { header, records };
}

export function cellValue(value) {
  if (value == null || value instanceof Date || typeof value !== "object") return value ?? "";
  if ("richText" in value && Array.isArray(value.richText)) {
    return value.richText.map((part) => part.text ?? "").join("");
  }
  if ("text" in value && typeof value.text === "string") return value.text;
  if ("result" in value) return value.result ?? "";
  return "";
}

export function worksheetRows(worksheet) {
  const rows = [];
  worksheet.eachRow({ includeEmpty: true }, (row) => {
    const values = [];
    for (let column = 1; column <= worksheet.columnCount; column += 1) {
      values.push(cellValue(row.getCell(column).value));
    }
    rows.push(values);
  });
  return rows;
}
