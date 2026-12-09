# `excel-mapping` Configuration Specification (v1)

This document defines the declarative JSON configuration format (`specVersion: 1`), validation rules, and extraction semantics for `excel-mapping`.

## Design Principles

- **Purely declarative JSON**: no expressions, scripts, formulas, or templates.
- **Portable**: configs are self-contained values passed inline at runtime — no registry, mapping IDs, or network calls.
- **Single source of truth**: key normalization (`suggestKey`), validation (`validateConfig`), and range resolution live in the library so future UI designers never reimplement them.

---

## Top-Level Schema

```json
{
  "specVersion": 1,
  "sheet": null,
  "mappings": [
    {
      "key": "invoice_no",
      "direction": "right",
      "occurrence": "single",
      "header": { "start": "A2", "end": "A2" },
      "rangeType": null,
      "rangeValue": null,
      "expectedHeaderText": ["Invoice No"]
    },
    {
      "key": "line_items",
      "direction": "below",
      "occurrence": "continuous",
      "header": { "start": "A5", "end": "D5" },
      "rangeType": "untilBlank",
      "rangeValue": null,
      "expectedHeaderText": ["Item", "Qty", "Unit Price", "Total"]
    }
  ]
}
```

### Fields

| Field         | Type                       | Required | Description                                                                                                              |
| ------------- | -------------------------- | -------- | ------------------------------------------------------------------------------------------------------------------------ |
| `specVersion` | `1`                        | Yes      | Schema version. Unknown or newer versions are rejected with a clear error.                                               |
| `sheet`       | `string \| number \| null` | No       | Target sheet by name (non-empty string) or 0-based index (`0` = first sheet). `null` or omitted selects the first sheet. |
| `mappings`    | `MappingRule[]`            | Yes      | Ordered list of extraction rules.                                                                                        |

### `MappingRule` Fields

| Field                | Type                                                                                    | Required | Description                                                                                                                                                                         |
| -------------------- | --------------------------------------------------------------------------------------- | -------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `key`                | `string`                                                                                | Yes      | Output field name in `ExtractResult.fields`. Must be unique within `mappings` and match `/^[a-z0-9]+(?:_[a-z0-9]+)*$/`.                                                             |
| `direction`          | `"above" \| "below" \| "right" \| "left"`                                               | Yes      | Direction from the header cell/range in which data cells are read (`"above"` is supported for `single` only).                                                                       |
| `occurrence`         | `"single" \| "continuous"`                                                              | Yes      | Whether the rule extracts a single scalar value or a continuous series of records.                                                                                                  |
| `header`             | `{ start: string, end: string } \| null`                                                | Yes      | Uppercase A1 cell references (e.g. `"A5"`, `"AA10"`, up to `"XFD1048576"`). Must be `null` for `single` search mode (`top` / `bottom`).                                             |
| `rangeType`          | `"top" \| "bottom" \| "cellRange" \| "limiter" \| "untilValue" \| "untilBlank" \| null` | Yes      | For `single`: `null` (Fixed Cell), `"top"`, or `"bottom"` (dynamic sheet search). For `continuous`: stopping strategy (`"cellRange"`, `"limiter"`, `"untilValue"`, `"untilBlank"`). |
| `rangeValue`         | `string \| number \| null`                                                              | Yes      | Parameter for `rangeType`: search string for `single` `top`/`bottom`; range argument for `continuous`; `null` for `single` Fixed Cell and `untilBlank`.                             |
| `columns`            | `Array<{ key: string, labels: string[] }> \| null`                                      | No       | Optional custom column definitions for `continuous` mappings (output `key` in `snake_case` + case-insensitive header `labels` aliases). Must be `null` or omitted for `single`.     |
| `expectedHeaderText` | `string[] \| null`                                                                      | No       | Optional expected text of each header cell (in order) for layout drift detection (`HEADER_MISMATCH`).                                                                               |

---

## Key Normalization (`suggestKey`)

`suggestKey(text)` converts arbitrary human-readable labels into valid `snake_case` keys:

1. Trim leading and trailing whitespace.
2. Lowercase the string.
3. Replace whitespace runs with `"_"`.
4. Strip all characters outside `[a-z0-9_]`.
5. Collapse consecutive underscores into a single `"_"` and trim leading/trailing underscores.

Examples:

- `"Invoice No"` -> `"invoice_no"`
- `"Total (USD)"` -> `"total_usd"`
- `"  Line  Items #1 "` -> `"line_items_1"`

---

## Validation Rules (`validateConfig`)

1. **Versioning**: `specVersion` must be a supported integer version (`1`).
2. **Sheet selector**: when provided and non-null, `sheet` must be either a non-empty string or a non-negative integer (0-based).
3. **Unique keys**: every mapping `key` must match `/^[a-z0-9]+(?:_[a-z0-9]+)*$/` and be unique within `mappings`.
4. **A1 references**: `header.start` and `header.end` must be valid uppercase A1 cell references within Excel bounds (`A1`..`XFD1048576`).
5. **`occurrence: "single"`**:
   - Supports `direction`: `"above" | "below" | "right" | "left"`.
   - **Fixed Cell (`rangeType: null`)**:
     - `header` must be non-null with `header.start === header.end`.
     - `rangeValue` must be `null`.
   - **Dynamic Search (`rangeType: "top" | "bottom"`)**:
     - `header` must be `null`.
     - `rangeValue` must be a non-empty string (after trimming).
6. **`occurrence: "continuous"`**:
   - `direction: "above"` is not allowed (only `"below"`, `"right"`, `"left"`).
   - `header` must be non-null.
   - `direction: "below"`: `header.start` and `header.end` must be on the **same row** with `start.col <= end.col`.
   - `direction: "left" | "right"`: `header.start` and `header.end` must be in the **same column** with `start.row <= end.row`.
   - `rangeType` must be one of `"cellRange"`, `"limiter"`, `"untilValue"`, `"untilBlank"` (not `null`, `"top"`, or `"bottom"`).
   - `rangeType: "cellRange"`:
     - `below`: `rangeValue` must be an integer end row strictly greater than the header row (`<= 1048576`).
     - `right`: `rangeValue` must be uppercase column letter(s) (`A`..`XFD`) strictly to the right of the header column.
     - `left`: `rangeValue` must be uppercase column letter(s) (`A`..`XFD`) strictly to the left of the header column.
   - `rangeType: "limiter"`: `rangeValue` must be a positive integer (`>= 1`).
   - `rangeType: "untilValue"`: `rangeValue` must be a non-empty string (after trimming).
   - `rangeType: "untilBlank"`: `rangeValue` must be `null`.
   - `columns`: optional; when provided, each entry's `key` must be unique and match `KEY_PATTERN`, and `labels` must be a `string[]` (rejected on `single` mappings).
7. **`expectedHeaderText`**: when provided and non-null, its length must equal the number of cells in `header.start..header.end`.
8. **Strict objects**: unrecognized properties on the config, mapping rules, or header objects are rejected.

---

## Extraction Semantics

- **Adjacent start**: data starts at the cell immediately adjacent to the header cell in `direction` (`above`, `below`, `right`, or `left`). If a header cell is part of a merged region, the adjacent data cell begins immediately outside that merged region in `direction` (emitting `MERGED_CELL_ADJUSTED` when adjusted).
- **`single` (Fixed Cell)**: extracts one scalar value from the adjacent cell in `direction` relative to `header.start`.
- **`single` (Dynamic Search — `top` / `bottom`)**: scans the sheet top-down (`top`) or bottom-up (`bottom`), left-to-right across each row (skipping non-anchor cells of merged regions and hidden rows when `skipHiddenRows: true`), for the first cell whose trimmed text matches `rangeValue` case-insensitively. Extracts the adjacent cell in `direction` from that matched cell; if no cell matches, emits `HEADER_NOT_FOUND` and returns `null`.
- **`continuous` + `below`**: for each visible header cell in `header.start..header.end` (skipping merged-hidden continuation cells along the header row), collects values down its column according to `rangeType`. Output is `Array<Record<string, unknown>>` (one record per data row). When `columns` is omitted/`null`, keys are each header cell's trimmed text; when `columns` is provided, headers are matched case-insensitively against each column's `labels` aliases (with positional fallback for empty `labels`) and output under `col.key` (emitting `HEADER_MISMATCH` if no header matches a column's labels).
- **`continuous` + `left` / `right`**: symmetric with `below` — skips merged-hidden continuation cells along the header column, collects values across each header cell's row in `direction`, and supports the same `columns` alias mapping.
- **Header column helper (`extractHeaderColumns`)**: builds default `ColumnField[]` from a continuous header range, skipping merged-hidden cells and generating `snake_case` keys via `suggestKey()` with lowercase column-letter (`below`) or `row_<n>` (`left`/`right`) fallbacks.
- **Stopping conditions**:
  - `untilBlank`: stops at the first row (for `below`) or column (for `left`/`right`) where every cell across the header span is blank.
  - `untilValue`: stops before the first row/column where any cell across the header span equals `rangeValue` (exact match after trimming).
- **Merged cells**: every cell address inside a merged region reads as the top-left cell's value.
- **Trailing empty trimming (SheetJS adapter)**: scans populated cells and populated merges to trim trailing empty rows/columns and clamp/drop empty merges outside trimmed bounds, while keeping `A1` (`{ r: 0, c: 0 }`) and interior blank rows/columns intact for 1-to-1 coordinate alignment and `untilBlank`.
- **Values**: default `valueMode: "formatted"` (Excel display string); option `"raw"` for underlying typed values. Strings are trimmed by default (configurable). Formulas are never evaluated (cached values only).
- **Blank**: empty string `""` or `null` after trimming.

---

## JSON Schema Export

The package exports a Draft 2020-12 JSON Schema via `mappingConfigJsonSchema` and `getMappingConfigJsonSchema()` for editor autocomplete, external validators, and the future web designer.
