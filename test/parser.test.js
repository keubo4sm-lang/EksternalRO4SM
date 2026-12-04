import test from "node:test";
import assert from "node:assert/strict";
import ExcelJS from "exceljs";
import { COLUMNS, cellValue, detectHeader, parseRows, worksheetRows } from "../src/parser.js";

const headers = [
  "DITUJUKAN", "KATEGORI", "NAMA KEGIATAN", "DPP", "PPN", "PB1",
  "TOTAL TAGIHAN", "PPh", "PEMBAYARAN", "NO INV", "STATUS",
];

test("finds the complete table header after title and note rows", () => {
  const result = detectHeader([["Rekap Piutang"], [], headers]);
  assert.equal(result.rowIndex, 2);
  assert.equal(result.matches, COLUMNS.length);
});

test("keeps partially populated source rows, their values and source row numbers", () => {
  const input = [
    ["Laporan tahun 2026"],
    headers,
    ["PT Contoh", "Hotel", "Rapat tahunan", 100000, 11000, "", 111000, 0, "", "INV-26-01", "Belum Lunas"],
    [],
    ["", "", "Kegiatan tanpa invoice", "", "", "", "", "", "", "", "Pending"],
  ];
  const { records } = parseRows(input);
  assert.equal(records.length, 2);
  assert.equal(records[0].sourceRow, 3);
  assert.equal(records[0].values.totalTagihan, 111000);
  assert.equal(records[0].values.status, "Belum Lunas");
  assert.equal(records[1].sourceRow, 5);
  assert.equal(records[1].values.namaKegiatan, "Kegiatan tanpa invoice");
  assert.equal(records[1].values.status, "Pending");
});

test("recognizes header punctuation and common invoice-name variations", () => {
  const row = ["Ditujukan kepada", "Kategori", "Nama Kegiatan/Acara", "DPP", "PPN", "PB1", "Total Tagihan (Rp)", "PPh", "Pembayaran", "No. Invoice", "Status"];
  const { header } = parseRows([row]);
  assert.equal(header.matches, COLUMNS.length);
  assert.equal(header.indexes.noInvoice, 9);
});

test("does not mistake unrelated rows for a data table", () => {
  assert.equal(detectHeader([["No", "Nama", "Tanggal", "Jumlah"]]), null);
});

test("converts spreadsheet rich text and cached formula values without altering primitives", () => {
  assert.equal(cellValue({ richText: [{ text: "Belum " }, { text: "Lunas" }] }), "Belum Lunas");
  assert.equal(cellValue({ formula: "A1+B1", result: 42 }), 42);
  assert.equal(cellValue(123), 123);
});

test("reads an Excel workbook with a delayed header and date cells", async () => {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("update");
  worksheet.addRow(["Rekap Piutang 2026"]);
  worksheet.addRow(headers);
  worksheet.addRow(["PT Contoh", "Hotel", "Rapat", 100, 11, 0, 111, 0, 50, "INV-26", "Lunas"]);
  worksheet.getCell("L3").value = new Date("2026-03-15T00:00:00.000Z");
  worksheet.getCell("L3").numFmt = "dd/mm/yyyy";
  const buffer = await workbook.xlsx.writeBuffer();
  const reopened = new ExcelJS.Workbook();
  await reopened.xlsx.load(buffer);
  const rows = worksheetRows(reopened.getWorksheet("update"));
  const { header, records } = parseRows(rows);
  assert.equal(header.rowIndex, 1);
  assert.equal(records[0].values.totalTagihan, 111);
  assert.equal(records[0].values.status, "Lunas");
  assert.ok(rows[2][11] instanceof Date);
});
