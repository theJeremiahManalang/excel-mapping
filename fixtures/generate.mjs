import { writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const FIXTURES_DIR = dirname(fileURLToPath(import.meta.url));
const require = createRequire(join(FIXTURES_DIR, "../packages/core/package.json"));
const XLSX = require("xlsx");

function writeXlsx(filename, wb) {
  const bytes = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  writeFileSync(join(FIXTURES_DIR, filename), bytes);
}

function writeJson(filename, data) {
  writeFileSync(join(FIXTURES_DIR, filename), `${JSON.stringify(data, null, 2)}\n`, "utf8");
}

// 1. Clean table
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["SKU", "Description", "Qty", "Price"],
    ["W-001", "Widget A", 10, 25],
    ["W-002", "Widget B", 5, 40],
    ["W-003", "Widget C", 2, 100],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Items");
  writeXlsx("clean-table.xlsx", wb);
  writeJson("clean-table.config.json", {
    specVersion: 1,
    sheet: "Items",
    mappings: [
      {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "D1" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["SKU", "Description", "Qty", "Price"],
      },
    ],
  });
  writeJson("clean-table.expected.json", {
    items: [
      { SKU: "W-001", Description: "Widget A", Qty: "10", Price: "25" },
      { SKU: "W-002", Description: "Widget B", Qty: "5", Price: "40" },
      { SKU: "W-003", Description: "Widget C", Qty: "2", Price: "100" },
    ],
  });
}

// 2. Merged-header report
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["Quarterly Sales Report", null, null, null],
    [null, null, null, null],
    ["Region", "Product", "Q1", "Q2"],
    [null, null, "Units", "Units"],
    ["North", "Alpha", 120, 150],
    ["South", "Beta", 90, 110],
  ]);
  ws["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } }, // A1:D1 title
    { s: { r: 2, c: 0 }, e: { r: 3, c: 0 } }, // A3:A4 Region
    { s: { r: 2, c: 1 }, e: { r: 3, c: 1 } }, // B3:B4 Product
  ];
  XLSX.utils.book_append_sheet(wb, ws, "Report");
  writeXlsx("merged-header-report.xlsx", wb);
  writeJson("merged-header-report.config.json", {
    specVersion: 1,
    sheet: null,
    mappings: [
      {
        key: "report_rows",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A3", end: "D3" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["Region", "Product", "Q1", "Q2"],
      },
    ],
  });
  writeJson("merged-header-report.expected.json", {
    report_rows: [
      { Region: "North", Product: "Alpha", Q1: "120", Q2: "150" },
      { Region: "South", Product: "Beta", Q1: "90", Q2: "110" },
    ],
  });
}

// 3. Key/value block ("Invoice No: ...")
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["Invoice No:", "INV-2026-0042"],
    ["Customer:", "Acme Corp"],
    ["Status:", "Paid"],
    [null, null],
    ["Item", "Amount"],
    ["Consulting", 1500],
    ["Hosting", 300],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Invoice");
  writeXlsx("invoice-kv.xlsx", wb);
  writeJson("invoice-kv.config.json", {
    specVersion: 1,
    sheet: 0,
    mappings: [
      {
        key: "invoice_no",
        direction: "right",
        occurrence: "single",
        header: { start: "A1", end: "A1" },
        rangeType: null,
        rangeValue: null,
        expectedHeaderText: ["Invoice No:"],
      },
      {
        key: "customer",
        direction: "right",
        occurrence: "single",
        header: { start: "A2", end: "A2" },
        rangeType: null,
        rangeValue: null,
        expectedHeaderText: ["Customer:"],
      },
      {
        key: "line_items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A5", end: "B5" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["Item", "Amount"],
      },
    ],
  });
  writeJson("invoice-kv.expected.json", {
    invoice_no: "INV-2026-0042",
    customer: "Acme Corp",
    line_items: [
      { Item: "Consulting", Amount: "1500" },
      { Item: "Hosting", Amount: "300" },
    ],
  });
}

// 4. Multiple tables on one sheet
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["Rep", "Sales"],
    ["Alice", 500],
    ["Bob", 700],
    [null, null],
    ["Category", "Cost"],
    ["Travel", 200],
    ["Software", 450],
    ["TOTAL", 650],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Dashboard");
  writeXlsx("multiple-tables.xlsx", wb);
  writeJson("multiple-tables.config.json", {
    specVersion: 1,
    sheet: "Dashboard",
    mappings: [
      {
        key: "sales",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "B1" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["Rep", "Sales"],
      },
      {
        key: "expenses",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A5", end: "B5" },
        rangeType: "untilValue",
        rangeValue: "TOTAL",
        expectedHeaderText: ["Category", "Cost"],
      },
    ],
  });
  writeJson("multiple-tables.expected.json", {
    sales: [
      { Rep: "Alice", Sales: "500" },
      { Rep: "Bob", Sales: "700" },
    ],
    expenses: [
      { Category: "Travel", Cost: "200" },
      { Category: "Software", Cost: "450" },
    ],
  });
}

// 5. Dates & percentages (with explicit Excel number formats)
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([["Date", "Rate", "Amount"]]);
  ws["A2"] = { t: "d", v: new Date(Date.UTC(2026, 0, 15)), z: "yyyy-mm-dd" };
  ws["B2"] = { t: "n", v: 0.15, z: "0.0%" };
  ws["C2"] = { t: "n", v: 1234.5, z: "$#,##0.00" };
  ws["A3"] = { t: "d", v: new Date(Date.UTC(2026, 5, 30)), z: "yyyy-mm-dd" };
  ws["B3"] = { t: "n", v: 0.075, z: "0.0%" };
  ws["C3"] = { t: "n", v: 99.95, z: "$#,##0.00" };
  ws["!ref"] = "A1:C3";
  XLSX.utils.book_append_sheet(wb, ws, "Metrics");
  writeXlsx("dates-percentages.xlsx", wb);
  writeJson("dates-percentages.config.json", {
    specVersion: 1,
    sheet: "Metrics",
    mappings: [
      {
        key: "metrics",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["Date", "Rate", "Amount"],
      },
    ],
  });
  writeJson("dates-percentages.expected.json", {
    metrics: [
      { Date: "2026-01-15", Rate: "15.0%", Amount: "$1,234.50" },
      { Date: "2026-06-30", Rate: "7.5%", Amount: "$99.95" },
    ],
  });
}

// 6. Hidden rows
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["ID", "Name"],
    ["1", "Visible Row 1"],
    ["2", "Hidden Row 2"],
    ["3", "Visible Row 3"],
  ]);
  ws["!rows"] = [{}, {}, { hidden: true }, {}];
  XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
  writeXlsx("hidden-rows.xlsx", wb);
  writeJson("hidden-rows.config.json", {
    specVersion: 1,
    sheet: null,
    mappings: [
      {
        key: "records",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "B1" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["ID", "Name"],
      },
    ],
  });
  writeJson("hidden-rows.expected.json", {
    records: [
      { ID: "1", Name: "Visible Row 1" },
      { ID: "2", Name: "Hidden Row 2" },
      { ID: "3", Name: "Visible Row 3" },
    ],
  });
}

// 7. CSV
{
  const csv = "Code,Label,Count\nA10,Alpha,4\nB20,Beta,9\nC30,Gamma,12\n";
  writeFileSync(join(FIXTURES_DIR, "sample.csv"), csv, "utf8");
  writeJson("sample.config.json", {
    specVersion: 1,
    sheet: null,
    mappings: [
      {
        key: "entries",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["Code", "Label", "Count"],
      },
    ],
  });
  writeJson("sample.expected.json", {
    entries: [
      { Code: "A10", Label: "Alpha", Count: "4" },
      { Code: "B20", Label: "Beta", Count: "9" },
      { Code: "C30", Label: "Gamma", Count: "12" },
    ],
  });
}

// 8. Drifted copy (for HEADER_MISMATCH)
{
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet([
    ["SKU", "Description", "Qty", "Unit Cost"],
    ["W-001", "Widget A", 10, 25],
    ["W-002", "Widget B", 5, 40],
  ]);
  XLSX.utils.book_append_sheet(wb, ws, "Items");
  writeXlsx("drifted-table.xlsx", wb);
  writeJson("drifted-table.config.json", {
    specVersion: 1,
    sheet: "Items",
    mappings: [
      {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "D1" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["SKU", "Description", "Qty", "Price"],
      },
    ],
  });
  writeJson("drifted-table.expected.json", {
    items: [
      { SKU: "W-001", Description: "Widget A", Qty: "10", "Unit Cost": "25" },
      { SKU: "W-002", Description: "Widget B", Qty: "5", "Unit Cost": "40" },
    ],
  });
}
