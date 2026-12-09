# `@jeremiahmanalang/excel-mapping`

[![npm version](https://img.shields.io/npm/v/@jeremiahmanalang/excel-mapping.svg)](https://www.npmjs.com/package/@jeremiahmanalang/excel-mapping)
[![license](https://img.shields.io/npm/l/@jeremiahmanalang/excel-mapping.svg)](https://github.com/theJeremiahManalang/excel-mapping/blob/main/LICENSE)
[![node](https://img.shields.io/node/v/@jeremiahmanalang/excel-mapping.svg)](https://nodejs.org)

Turn messy, non-tabular Excel (`.xlsx`, `.xls`, `.ods`) and CSV spreadsheets into structured JSON using reusable declarative mapping configs. Runs in **Node.js**, **the browser**, and **any language via the built-in CLI** — with SheetJS `0.20.3` bundled for zero runtime setup.

> **Don't write mapping JSON by hand!**
> Use **[Excel Map Studio](https://excelmapping.dev)** to click & drag cells on a sample spreadsheet, preview extracted JSON live, and export a validated `*.mapping.json` config. _(Runs 100% locally in your browser — files are never uploaded.)_

## Before → After

```text
Messy Spreadsheet (Invoice.xlsx)              Extracted JSON
┌──────────────────┬───────────────┐          {
│ A1: Invoice No:  │ B1: INV-0042  │            "invoice_no": "INV-0042",
│ A3: Item         │ B3: Amount    │   ───▶     "line_items": [
│ A4: Consulting   │ B4: 1500      │              { "Item": "Consulting", "Amount": "1500" },
│ A5: Hosting      │ B5: 300       │              { "Item": "Hosting", "Amount": "300" }
└──────────────────┴───────────────┘            ]
                                              }
```

## Installation

```bash
npm install @jeremiahmanalang/excel-mapping
# or
pnpm add @jeremiahmanalang/excel-mapping
```

## Quickstart

### Node.js (from a file path)

```ts
import { extractFromPath, type MappingConfig } from "@jeremiahmanalang/excel-mapping/node";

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
      header: { start: "A3", end: "B3" },
      rangeType: "untilBlank",
      rangeValue: null,
      expectedHeaderText: ["Item", "Amount"],
    },
  ],
};

const { fields, warnings, meta } = await extractFromPath("./invoice.xlsx", config);
// fields: { invoice_no: "INV-0042", line_items: [{ Item: "Consulting", Amount: "1500" }, ...] }
// warnings: []
// meta: { sheet: "Invoice", rowsRead: 5, specVersion: 1 }
```

To load a saved config exported from Excel Map Studio:

```ts
import { readFile } from "node:fs/promises";
import { extractFromPath } from "@jeremiahmanalang/excel-mapping/node";

const config = JSON.parse(await readFile("./invoice.mapping.json", "utf8"));
const { fields, warnings } = await extractFromPath("./invoice.xlsx", config);
```

### Browser & Edge (from `ArrayBuffer` / `Uint8Array`)

The main entry has zero `fs`, `Buffer`, or DOM dependencies:

```ts
import { extract } from "@jeremiahmanalang/excel-mapping";

const bytes = new Uint8Array(await file.arrayBuffer());
const { fields, warnings } = await extract(bytes, config, {
  valueMode: "formatted", // or "raw" for native numbers/Dates
  strict: false, // set true to throw StrictModeError on any warning
});
```

### CLI (Python, Go, Java, C#, PHP, Ruby, Rust, Shell)

Requires Node.js 20+. Outputs structured JSON to `stdout`:

```bash
# Extract data from a spreadsheet
npx @jeremiahmanalang/excel-mapping extract ./invoice.xlsx ./invoice.mapping.json --pretty

# Override sheet (useful for CSV files) or fail on warnings
npx @jeremiahmanalang/excel-mapping extract ./report.csv ./report.mapping.json --sheet 0 --strict

# Validate a config file
npx @jeremiahmanalang/excel-mapping validate ./invoice.mapping.json
```

## Key Features

- **Handles messy layouts** — Mix single key-value fields (`above`, `below`, `right`, `left`, fixed A1, `exact` self-cell, or dynamic `top`/`bottom` text search) and multi-direction tables (`below`, `right`, `left`) with custom column key aliases on the same sheet.
- **Plain-English stopping rules**:
  - `untilBlank` — stop at the first blank row/column (great for skipping `TOTAL` / footer rows)
  - `untilValue` — stop when a sentinel cell value is reached (e.g., `"Total"`)
  - `limiter` — read a fixed number of rows/columns
  - `cellRange` — read an explicit A1 cell range (e.g., `A6:D25`)
  - `exact` — read the value directly from the header anchor cell itself (for `single` fields)
- **Production safeguards** — Cached values only (never evaluates formulas), merged-header adjustment, hidden-row skipping, upfront `maxFileBytes` / `maxRows` / `maxCells` limits (`LimitExceededError`), and drift warnings (`HEADER_MISMATCH`, `HEADER_NOT_FOUND`, `RANGE_TRUNCATED`, `EMPTY_RESULT`, `MERGED_CELL_ADJUSTED`).
- **Portable JSON spec** — `specVersion: 1` format with built-in Zod validation (`validateConfig`) and Draft 2020-12 JSON Schema (`mappingConfigJsonSchema`).

## Documentation & Links

- [Full Guide & API Reference](https://github.com/theJeremiahManalang/excel-mapping#readme)
- [Configuration & Extraction Spec (`docs/SPEC.md`)](https://github.com/theJeremiahManalang/excel-mapping/blob/main/docs/SPEC.md)
- [Changelog](https://github.com/theJeremiahManalang/excel-mapping/blob/main/CHANGELOG.md)
- [Node HTTP Upload Example](https://github.com/theJeremiahManalang/excel-mapping/tree/main/examples/node-http-upload)
- [Visual Mapper — Excel Map Studio](https://excelmapping.dev)

## License

MIT (bundles SheetJS Community Edition `0.20.3`, Apache-2.0 — see `NOTICE`).
