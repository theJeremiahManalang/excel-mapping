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

| Field                | Type                                                               | Required | Description                                                                                                             |
| -------------------- | ------------------------------------------------------------------ | -------- | ----------------------------------------------------------------------------------------------------------------------- |
| `key`                | `string`                                                           | Yes      | Output field name in `ExtractResult.fields`. Must be unique within `mappings` and match `/^[a-z0-9]+(?:_[a-z0-9]+)*$/`. |
| `direction`          | `"below" \| "right" \| "left"`                                     | Yes      | Direction from the header range in which data cells are read.                                                           |
| `occurrence`         | `"single" \| "continuous"`                                         | Yes      | Whether the rule extracts a single scalar value or a continuous series of records.                                      |
| `header`             | `{ start: string, end: string }`                                   | Yes      | Uppercase A1 cell references (e.g. `"A5"`, `"AA10"`, up to `"XFD1048576"`).                                             |
| `rangeType`          | `"cellRange" \| "limiter" \| "untilValue" \| "untilBlank" \| null` | Yes      | Stopping strategy for `continuous` mappings; must be `null` for `single`.                                               |
| `rangeValue`         | `string \| number \| null`                                         | Yes      | Parameter for `rangeType`; must be `null` for `single` and `untilBlank`.                                                |
| `expectedHeaderText` | `string[] \| null`                                                 | No       | Optional expected text of each header cell (in order) for layout drift detection (`HEADER_MISMATCH`).                   |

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
   - `header.start` must equal `header.end`.
   - `rangeType` must be `null`.
   - `rangeValue` must be `null`.
6. **`occurrence: "continuous"`**:
   - `direction: "below"`: `header.start` and `header.end` must be on the **same row** with `start.col <= end.col`.
   - `direction: "left" | "right"`: `header.start` and `header.end` must be in the **same column** with `start.row <= end.row`.
   - `rangeType` must be one of `"cellRange"`, `"limiter"`, `"untilValue"`, `"untilBlank"` (not `null`).
   - `rangeType: "cellRange"`:
     - `below`: `rangeValue` must be an integer end row strictly greater than the header row (`<= 1048576`).
     - `right`: `rangeValue` must be uppercase column letter(s) (`A`..`XFD`) strictly to the right of the header column.
     - `left`: `rangeValue` must be uppercase column letter(s) (`A`..`XFD`) strictly to the left of the header column.
   - `rangeType: "limiter"`: `rangeValue` must be a positive integer (`>= 1`).
   - `rangeType: "untilValue"`: `rangeValue` must be a non-empty string (after trimming).
   - `rangeType: "untilBlank"`: `rangeValue` must be `null`.
7. **`expectedHeaderText`**: when provided and non-null, its length must equal the number of cells in `header.start..header.end`.
8. **Strict objects**: unrecognized properties on the config, mapping rules, or header objects are rejected.

---

## Extraction Semantics

- **Adjacent start**: data starts at the cell immediately adjacent to the header cell in `direction`. If a header cell is part of a merged region, the adjacent data cell begins immediately outside that merged region in `direction` (emitting `MERGED_CELL_ADJUSTED` when adjusted).
- **`single`**: extracts one scalar value from the adjacent cell in `direction`.
- **`continuous` + `below`**: for each header cell in `header.start..header.end`, collects values down its column according to `rangeType`. Output is `Array<Record<string, unknown>>` (one record per data row), keyed by each header cell's trimmed text.
- **`continuous` + `left` / `right`**: symmetric with `below` — collects values across each header cell's row in `direction`. Output is `Array<Record<string, unknown>>` (one record per data column), keyed by each header cell's trimmed text.
- **Stopping conditions**:
  - `untilBlank`: stops at the first row (for `below`) or column (for `left`/`right`) where every cell across the header span is blank.
  - `untilValue`: stops before the first row/column where any cell across the header span equals `rangeValue` (exact match after trimming).
- **Merged cells**: every cell address inside a merged region reads as the top-left cell's value.
- **Values**: default `valueMode: "formatted"` (Excel display string); option `"raw"` for underlying typed values. Strings are trimmed by default (configurable). Formulas are never evaluated (cached values only).
- **Blank**: empty string `""` or `null` after trimming.

---

## JSON Schema Export

The package exports a Draft 2020-12 JSON Schema via `mappingConfigJsonSchema` and `getMappingConfigJsonSchema()` for editor autocomplete, external validators, and the future web designer.
