# `@jeremiahmanalang/excel-mapping`

[![npm version](https://img.shields.io/npm/v/@jeremiahmanalang/excel-mapping.svg)](https://www.npmjs.com/package/@jeremiahmanalang/excel-mapping)
[![license](https://img.shields.io/npm/l/@jeremiahmanalang/excel-mapping.svg)](https://github.com/theJeremiahManalang/excel-mapping/blob/main/LICENSE)
[![node](https://img.shields.io/node/v/@jeremiahmanalang/excel-mapping.svg)](https://nodejs.org)

Turn messy, non-tabular Excel (`.xlsx`, `.xls`, `.ods`) and CSV spreadsheets into structured JSON using reusable declarative mapping configs. Use it natively in **TypeScript / JavaScript** (Node.js, browsers, Edge) or from **any language** (**Python, Go, PHP, Java, C#, Ruby, Rust, Shell**) via the built-in JSON CLI — with SheetJS `0.20.3` bundled for zero runtime setup.

> **Don't write mapping JSON by hand!**
> Use **[Excel Map Studio](https://excelmapping.dev)** to click & drag cells on a sample spreadsheet, preview extracted JSON live, test new uploads locally, and export a validated `*.mapping.json` config. _(100% client-side — your files never leave your browser.)_

---

## Before → After

Standard `sheet_to_json()` parsers break on merged banners, blank spacer rows, scattered metadata, and subtotal footers (`__EMPTY_1`, `__EMPTY_2`). `@jeremiahmanalang/excel-mapping` extracts clean JSON from the exact same messy layout:

```text
Messy Spreadsheet (invoice.xlsx)              Extracted JSON
┌──────────────────┬───────────────┐          {
│ A3: Invoice No:  │ B3: INV-2048  │            "invoice_no": "INV-2048",
│ A5: Item         │ B5: Amount    │   ───▶     "line_items": [
│ A6: Consulting   │ B6: 1500      │              { "Item": "Consulting", "Amount": "1500" },
│ A7: Hosting      │ B7: 300       │              { "Item": "Hosting", "Amount": "300" }
│ A8: Subtotal:    │ B8: 1800      │            ]
└──────────────────┴───────────────┘          }
```

### Why use `@jeremiahmanalang/excel-mapping`?

- **Built for messy layouts** — Extract scattered single key-value fields and multi-row/multi-column tables from the same sheet, even with merged banners, blank rows, or footer totals.
- **No brittle cell-loop code** — Define or visually generate a portable `specVersion: 1` JSON config once and reuse it across TypeScript/JavaScript, Python, Go, PHP, and CI/CLI pipelines.
- **Template validation built in** — Catch wrong file uploads immediately with `primary: true` (`PrimaryKeyValidationError`) and detect shifting headers with drift warnings (`HEADER_MISMATCH`, `HEADER_NOT_FOUND`).
- **Safe by default** — Reads cached cell values only (never evaluates formulas) and enforces upfront file/row/cell limits (`LimitExceededError`).

---

## Installation

```bash
npm install @jeremiahmanalang/excel-mapping
# or
pnpm add @jeremiahmanalang/excel-mapping
# or
yarn add @jeremiahmanalang/excel-mapping
```

---

## Quickstart (3 Lines with a Studio Config)

Export a `*.mapping.json` file from **[Excel Map Studio](https://excelmapping.dev)**, then pass it straight into `extractFromPath`:

```ts
import { readFile } from "node:fs/promises";
import { extractFromPath } from "@jeremiahmanalang/excel-mapping/node";

const config = JSON.parse(await readFile("./invoice.mapping.json", "utf8"));
const { fields, warnings, meta } = await extractFromPath("./invoice.xlsx", config);

console.log(fields);
// { invoice_no: "INV-2048", line_items: [{ item: "Consulting", amount: "1500" }, ...] }
```

---

## Usage by Language

### 1. TypeScript / JavaScript (Server / Node.js)

Use `@jeremiahmanalang/excel-mapping/node` when reading directly from disk:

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
      header: { start: "A3", end: "A3" },
      rangeType: null,
      rangeValue: null,
      expectedHeaderText: ["Invoice No:"],
    },
    {
      key: "line_items",
      direction: "below",
      occurrence: "continuous",
      header: { start: "A5", end: "B5" },
      rangeType: "untilValue",
      rangeValue: "Subtotal:",
      expectedHeaderText: ["Item", "Amount"],
    },
  ],
};

const { fields, warnings, meta } = await extractFromPath("./invoice.xlsx", config);
// fields:   { invoice_no: "INV-2048", line_items: [{ Item: "Consulting", Amount: "1500" }, ...] }
// warnings: []
// meta:     { sheet: "Invoice", rowsRead: 8, specVersion: 1 }
```

### 2. TypeScript / JavaScript (Browser & Edge)

The default entry `@jeremiahmanalang/excel-mapping` works with `ArrayBuffer` / `Uint8Array` and has **zero `fs`, `Buffer`, or DOM dependencies**:

```html
<input type="file" id="sheet-input" accept=".xlsx,.xls,.ods,.csv" />
```

```ts
import { extract } from "@jeremiahmanalang/excel-mapping";

const input = document.getElementById("sheet-input") as HTMLInputElement;

input.addEventListener("change", async () => {
  const file = input.files?.[0];
  if (!file) return;

  const bytes = new Uint8Array(await file.arrayBuffer());
  const { fields, warnings } = await extract(bytes, config, {
    valueMode: "formatted", // or "raw" for native numbers & Dates
    strict: false,          // set true to throw StrictModeError on any warning
  });

  console.log(fields, warnings);
});
```

### 3. Python (via CLI)

Any language can call the built-in CLI and parse its JSON `stdout` (requires Node.js 20+ installed):

```python
import json
import subprocess

proc = subprocess.run(
    ["npx", "-y", "@jeremiahmanalang/excel-mapping", "extract", "./invoice.xlsx", "./invoice.mapping.json"],
    capture_output=True,
    text=True,
    check=True,
)
result = json.loads(proc.stdout)
print(result["fields"])   # {"invoice_no": "INV-2048", "line_items": [...]}
print(result["warnings"]) # []
```

### 4. Go, PHP, Java, C#, Ruby, Rust & Shell (CLI)

Install globally (`npm i -g @jeremiahmanalang/excel-mapping`) or invoke via `npx`. Outputs structured JSON to `stdout`:

```bash
# Extract data from a spreadsheet
npx @jeremiahmanalang/excel-mapping extract ./invoice.xlsx ./invoice.mapping.json --pretty

# Override sheet (useful for CSV files) or fail on any warning
npx @jeremiahmanalang/excel-mapping extract ./report.csv ./report.mapping.json --sheet 0 --strict

# Validate a config file
npx @jeremiahmanalang/excel-mapping validate ./invoice.mapping.json
```

---

## Common Recipes

### Extract a Single Rule or Subset of Columns

Skip extracting the entire workbook when you only need one field or specific table columns:

```ts
// Extract only one mapping rule
const { fields } = await extract(bytes, config, {
  mappingKey: "line_items",
  columns: ["item", "amount"], // keep only these column keys (continuous mappings only)
});

// Or extract multiple specific rules
const partial = await extract(bytes, config, {
  mappingKey: ["invoice_no", "line_items"],
});
```

### Validate Uploaded Templates (`primary: true`)

Mark a headered continuous mapping with `primary: true` to reject wrong or mismatched spreadsheets before processing:

```ts
import { extract, PrimaryKeyValidationError } from "@jeremiahmanalang/excel-mapping";

try {
  const { fields } = await extract(bytes, config);
} catch (err) {
  if (err instanceof PrimaryKeyValidationError) {
    console.error(`Wrong template for "${err.mappingKey}":`, err.missingColumns);
    // missingColumns: [{ key: "item", labels: ["Item", "Description"] }]
  }
}
```

### Headerless Tables, Connected Sections & Skipping Blanks

Handle sheets with no header row (`hasHeader: false`), split multi-block tables merged into a parent (`parentKey`), or blank spacer rows inside a range (`skipBlank: true`):

```ts
const config: MappingConfig = {
  specVersion: 1,
  sheet: 0,
  mappings: [
    {
      key: "entries",
      direction: "below",
      occurrence: "continuous",
      hasHeader: false,
      header: { start: "A2", end: "B2" },
      rangeType: "untilValue",
      rangeValue: "END",
      skipBlank: true,
      columns: [
        { key: "sku", labels: [], position: "A" },
        { key: "qty", labels: [], position: "B" },
      ],
    },
  ],
};
```

> Use `parentKey: "<parent_rule_key>"` on a headerless continuous rule to merge its rows directly into a parent headered continuous mapping.

---

## API & Options Reference

### `ExtractOptions` (`extract` / `extractFromPath`)

| Option | Type | Default | Description |
| --- | --- | --- | --- |
| `sheet` | `string \| number \| null` | `config.sheet` | Override target sheet by name or 0-based index. |
| `valueMode` | `"formatted" \| "raw"` | `"formatted"` | `"formatted"` returns display strings; `"raw"` returns native primitives (`number`, `boolean`, `Date`, `null`). |
| `trim` | `boolean` | `true` | Trim and collapse surrounding whitespace on cell text. |
| `skipHiddenRows` | `boolean` | `false` | Ignore rows marked hidden in the workbook. |
| `strict` | `boolean` | `false` | Throw `StrictModeError` if extraction emits any warning. |
| `mappingKey` | `string \| string[]` | `"*"` | Extract only specific top-level mapping key(s) instead of all rules. |
| `columns` | `string[]` | `["*"]` | Keep only specific column keys for continuous mappings. |
| `limits` | `ParseLimits` | `{ maxFileBytes, maxRows, maxCells }` | Upfront safety limits before parsing (`LimitExceededError`). |

### `MappingRule` Stopping Rules (`rangeType`)

| `occurrence` | `rangeType` | Description |
| --- | --- | --- |
| `single` | `null` | Read the adjacent cell in `direction` (`above`, `below`, `right`, `left`). |
| `single` | `"exact"` | Read the value directly from the `header` anchor cell itself. |
| `single` | `"top"` / `"bottom"` | Dynamically search for the first (`top`) or last (`bottom`) cell matching `rangeValue`. |
| `continuous` | `"untilBlank"` | Stop at the first blank row/column (great for skipping footer totals). |
| `continuous` | `"untilValue"` | Stop when a sentinel value (`rangeValue`, e.g. `"Subtotal:"`) is reached. |
| `continuous` | `"limiter"` | Read a fixed number of rows/columns (`rangeValue: number`). |
| `continuous` | `"cellRange"` | Read an explicit A1 range (`rangeValue: "A6:D25"`). |

### Return Shape & Warnings

`extract()` and `extractFromPath()` resolve to `{ fields, warnings, meta }`:

- `fields` — `Record<string, unknown>` keyed by each rule's `key`.
- `meta` — `{ sheet: string, rowsRead: number, specVersion: 1 }`.
- `warnings` — Array of `{ code, mappingKey, message, details? }` with codes:
  - `HEADER_MISMATCH` · `HEADER_NOT_FOUND` · `RANGE_TRUNCATED` · `EMPTY_RESULT` · `MERGED_CELL_ADJUSTED`

### Error Classes

All errors extend `ExcelMappingError` (with `.code`):

| Class | Code | When it's thrown |
| --- | --- | --- |
| `InvalidConfigError` | `INVALID_CONFIG` | Config fails Zod schema validation (`.issues`). |
| `UnsupportedFileError` | `UNSUPPORTED_FILE` | Corrupted or unsupported spreadsheet bytes. |
| `LimitExceededError` | `LIMIT_EXCEEDED` | File exceeds `maxFileBytes`, `maxRows`, or `maxCells` (`.limit`, `.actual`, `.max`). |
| `PrimaryKeyValidationError` | `PRIMARY_KEY_VALIDATION_FAILED` | A `primary: true` mapping is missing required header columns (`.mappingKey`, `.missingColumns`). |
| `StrictModeError` | `STRICT_MODE_VIOLATION` | `strict: true` and one or more warnings occurred (`.warnings`). |

---

## Documentation & Links

- [Visual Mapper — Excel Map Studio](https://excelmapping.dev)
- [Full Guide & Repository](https://github.com/theJeremiahManalang/excel-mapping#readme)
- [Configuration & Extraction Spec (`docs/SPEC.md`)](https://github.com/theJeremiahManalang/excel-mapping/blob/main/docs/SPEC.md)
- [Changelog](https://github.com/theJeremiahManalang/excel-mapping/blob/main/CHANGELOG.md)
- [Node HTTP Upload Example](https://github.com/theJeremiahManalang/excel-mapping/tree/main/examples/node-http-upload)

## License

MIT (bundles SheetJS Community Edition `0.20.3`, Apache-2.0 — see `NOTICE`).
