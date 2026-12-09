# `@jeremiahmanalang/excel-mapping`

[![npm version](https://img.shields.io/npm/v/@jeremiahmanalang/excel-mapping.svg)](https://www.npmjs.com/package/@jeremiahmanalang/excel-mapping)
[![license](https://img.shields.io/npm/l/@jeremiahmanalang/excel-mapping.svg)](./LICENSE)
[![node](https://img.shields.io/node/v/@jeremiahmanalang/excel-mapping.svg)](https://nodejs.org)

Extract clean, structured JSON from messy, real-world Excel (`.xlsx`, `.xls`, `.ods`) and CSV layouts — like invoices, financial reports, and horizontal KPI matrices — using reusable **declarative JSON mapping configs** instead of brittle cell-loop code. Runs in **Node.js**, **the browser**, and **any language via the built-in CLI** (with SheetJS `0.20.3` bundled for zero runtime setup).

> **Don't write mapping JSON by hand!**
> Use **[Excel Map Studio](https://excelmapping.dev)** to visually click & drag cells on your spreadsheet, preview extracted JSON live, and export a validated `.mapping.json` config. _(Runs 100% locally in your browser — your files are never uploaded.)_

## Before → After

```text
Messy Spreadsheet (Invoice.xlsx)              Extracted JSON
┌──────────────────┬───────────────┐          {
│ A1: Invoice No:  │ B1: INV-0042  │            "invoice_no": "INV-0042",
│ A5: Item         │ B5: Amount    │   ───▶     "line_items": [
│ A6: Consulting   │ B6: 1500      │              { "Item": "Consulting", "Amount": "1500" },
│ A7: Hosting      │ B7: 300       │              { "Item": "Hosting", "Amount": "300" }
└──────────────────┴───────────────┘            ]
                                              }
```

## Installation

```bash
npm install @jeremiahmanalang/excel-mapping
# or
pnpm add @jeremiahmanalang/excel-mapping
```

## How It Works

1. **Map visually** — Open [Excel Map Studio](https://excelmapping.dev), drop in a sample `.xlsx` / `.csv`, click or drag header cells, and verify the live JSON preview.
2. **Export the config** — Download your declarative `*.mapping.json` (`specVersion: 1`). _(You can also write or edit this JSON manually.)_
3. **Extract anywhere** — Run that config in **Node.js** (`@jeremiahmanalang/excel-mapping/node`), **the browser** (`@jeremiahmanalang/excel-mapping`), or **any language via CLI** (`npx @jeremiahmanalang/excel-mapping extract`).

## Features

- **Purely declarative JSON config (`specVersion: 1`)** — pass inline, store anywhere, validate with Zod or Draft 2020-12 JSON Schema.
- **Messy layout support** — mix `single` key-value fields (`above`, `below`, `right`, `left`, fixed A1, `exact` self-cell, or dynamic `top`/`bottom` text search) and `continuous` tables (`below`, `right`, `left`) with custom column key aliases on the same sheet.
- **Plain-English stopping rules**:
  - `untilBlank` — stop at the first blank row/column (ideal for skipping `TOTAL` / footer rows)
  - `untilValue` — stop when a sentinel cell value is encountered
  - `limiter` — read a fixed number of rows/columns
  - `cellRange` — read an explicit A1 cell range
  - `exact` — read the value directly from the header anchor cell itself (`single` occurrence)
- **Browser + Node portable** — the main entry accepts `ArrayBuffer | Uint8Array` with zero `fs`, `Buffer`, or DOM dependencies; Node path helpers live in `@jeremiahmanalang/excel-mapping/node`.
- **Swappable parser adapter** — SheetJS `0.20.3` (official CDN tarball) is isolated behind `WorkbookAdapter`. Formulas are never evaluated (cached values only).
- **Designer-ready primitives** — `parseWorkbook`, `resolveRanges`, `extractFromGrid`, `extractHeaderColumns`, `suggestKey`, and `validateConfig` live in the library so UI tools never reimplement extraction logic.
- **Safe for untrusted uploads** — upfront `maxFileBytes`, `maxRows`, and `maxCells` limits throw `LimitExceededError`.

## Where You Can Use It

- **JavaScript & TypeScript** — Import directly in Node.js (20+), browsers (React, Next.js, Vue, etc.), Bun, or Deno.
- **Other languages (Python, Go, Java, C#, PHP, etc.)** — Run the built-in CLI (`npx @jeremiahmanalang/excel-mapping extract ...`) and read the JSON output (requires Node.js 20+).
- **Mapping config files (`*.mapping.json`)** — Plain JSON, so you can store and share them anywhere.

---

## Quickstart

### 1. Extract from an `ArrayBuffer` or `Uint8Array` (Node & Browser)

```ts
import { extract, type MappingConfig } from "@jeremiahmanalang/excel-mapping";

const config: MappingConfig = {
  specVersion: 1,
  sheet: "Invoice",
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
      key: "line_items",
      direction: "below",
      occurrence: "continuous",
      header: { start: "A5", end: "B5" },
      rangeType: "untilBlank",
      rangeValue: null,
      expectedHeaderText: ["Item", "Amount"],
    },
  ],
};

const result = await extract(fileBytes, config, {
  valueMode: "formatted", // default; or "raw" for numbers/Dates
  strict: false, // set true to throw StrictModeError on warnings
  limits: {
    maxFileBytes: 10 * 1024 * 1024,
    maxRows: 50_000,
    maxCells: 500_000,
  },
});

console.log(result.fields);
// {
//   invoice_no: "INV-2026-0042",
//   line_items: [
//     { Item: "Consulting", Amount: "1500" },
//     { Item: "Hosting", Amount: "300" }
//   ]
// }
console.log(result.warnings); // []
console.log(result.meta); // { sheet: "Invoice", rowsRead: 7, specVersion: 1 }
```

### 2. Extract from a File Path (Node only)

```ts
import { readFile } from "node:fs/promises";
import { extractFromPath } from "@jeremiahmanalang/excel-mapping/node";

const config = JSON.parse(await readFile("./invoice.mapping.json", "utf8"));
const result = await extractFromPath("./fixtures/invoice-kv.xlsx", config);
```

`extractFromPath` checks `fs.stat()` against `maxFileBytes` before reading the file into memory.

### 3. Preview Ranges in a Web Designer

```ts
import {
  parseWorkbook,
  resolveRanges,
  extractFromGrid,
  suggestKey,
} from "@jeremiahmanalang/excel-mapping";

const workbook = parseWorkbook(uploadedArrayBuffer);
const grid = workbook.grid(workbook.sheets[0]!);

// Highlight header & data cells in your UI
const { header, data } = resolveRanges(grid, config.mappings[1]!);

// Run live test extraction without re-parsing the file
const preview = extractFromGrid(grid, config, { sheetName: workbook.sheets[0] });

// Normalize user-entered label text into a valid mapping key
const key = suggestKey("Invoice No."); // "invoice_no"
```

### 4. Config Validation & JSON Schema

```ts
import { validateConfig, mappingConfigJsonSchema } from "@jeremiahmanalang/excel-mapping";

const check = validateConfig(untrustedJson);
if (!check.ok) {
  for (const issue of check.errors) {
    console.error(issue.mappingKey, issue.path, issue.message);
  }
}

// Draft 2020-12 JSON Schema for editor autocomplete or external validators
console.log(mappingConfigJsonSchema);
```

---

## Warnings & Errors

| Warning Code           | Meaning                                                                                      |
| ---------------------- | -------------------------------------------------------------------------------------------- |
| `HEADER_MISMATCH`      | Sheet header text drifted from `expectedHeaderText` (`details.expected` vs `details.found`). |
| `HEADER_NOT_FOUND`     | `single` dynamic search (`top` / `bottom`) found no cell matching `rangeValue`.              |
| `RANGE_TRUNCATED`      | Configured `cellRange` or `single` target extended past sheet bounds.                        |
| `EMPTY_RESULT`         | Target single cell is blank or continuous mapping extracted 0 records.                       |
| `MERGED_CELL_ADJUSTED` | Data start shifted past a merged header region.                                              |

When `strict: true` is passed to `extract` / `extractFromGrid`, any warning throws `StrictModeError`.

Typed error classes:

- `InvalidConfigError` — config failed validation (`err.issues`)
- `UnsupportedFileError` — empty/corrupted/unsupported file or missing sheet
- `LimitExceededError` — exceeded `maxFileBytes`, `maxRows`, or `maxCells` (`err.limit`, `err.actual`, `err.max`)
- `StrictModeError` — one or more warnings occurred in `strict: true` mode (`err.warnings`)

---

## CLI Usage

```bash
# Extract a workbook using a mapping config
npx @jeremiahmanalang/excel-mapping extract fixtures/clean-table.xlsx fixtures/clean-table.config.json --pretty

# Override sheet index (e.g. for CSV files) or fail on any warning
npx @jeremiahmanalang/excel-mapping extract report.csv report.mapping.json --sheet 0 --strict

# Validate a config file
npx @jeremiahmanalang/excel-mapping validate fixtures/clean-table.config.json
```

---

## Documentation

- Full configuration & extraction specification: [docs/SPEC.md](./docs/SPEC.md)
- Versioning & compatibility policy: [docs/VERSIONING.md](./docs/VERSIONING.md)
- Changelog: [CHANGELOG.md](./CHANGELOG.md)
- Minimal Node HTTP upload backend example: [examples/node-http-upload/](./examples/node-http-upload/)
