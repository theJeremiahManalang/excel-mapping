import { describe, expect, it } from "vitest";
import {
  ExcelMappingError,
  PrimaryKeyValidationError,
  createGridFromArray,
  extractFromGrid,
  extractHeaderColumns,
  resolveDataRange,
  resolveRanges,
  validateConfig,
  type MappingConfig,
  type MappingRule,
} from "../../src/index.js";

describe("validateConfig: advanced mapping modes", () => {
  it("validates skipBlank rules correctly", () => {
    const valid: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "cellRange",
          rangeValue: 10,
          skipBlank: true,
        },
      ],
    };
    expect(validateConfig(valid).ok).toBe(true);

    const invalidUntilBlank: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
          skipBlank: true,
        },
      ],
    };
    expect(validateConfig(invalidUntilBlank).ok).toBe(false);

    const invalidSingle: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "invoice_no",
          direction: "right",
          occurrence: "single",
          header: { start: "A1", end: "A1" },
          rangeType: null,
          rangeValue: null,
          skipBlank: true,
        },
      ],
    };
    expect(validateConfig(invalidSingle).ok).toBe(false);
  });

  it("allows inclusive cellRange bounds for headerless continuous mappings", () => {
    const validBelow: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "raw_rows",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          header: { start: "A1", end: "C1" },
          rangeType: "cellRange",
          rangeValue: 1, // inclusive start row 1
          columns: [
            { key: "col_a", position: "A", labels: [] },
            { key: "col_c", position: "C", labels: [] },
          ],
        },
      ],
    };
    expect(validateConfig(validBelow).ok).toBe(true);

    const validRight: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "raw_cols",
          direction: "right",
          occurrence: "continuous",
          hasHeader: false,
          header: { start: "B1", end: "B3" },
          rangeType: "cellRange",
          rangeValue: "B", // inclusive start col B
          columns: [
            { key: "row_1_value", position: "1", labels: [] },
            { key: "row_3_value", position: "3", labels: [] },
          ],
        },
      ],
    };
    expect(validateConfig(validRight).ok).toBe(true);
  });

  it("rejects invalid column positions and duplicate positions", () => {
    const invalidPos: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "raw_rows",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [{ key: "col_1", position: "1", labels: [] }],
        },
      ],
    };
    expect(validateConfig(invalidPos).ok).toBe(false);

    const dupPos: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "raw_rows",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [
            { key: "first", position: "A", labels: [] },
            { key: "second", position: "A", labels: [] },
          ],
        },
      ],
    };
    expect(validateConfig(dupPos).ok).toBe(false);
  });

  it("validates parentKey and primary constraints across config", () => {
    const validConnected: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "items",
          direction: "below",
          occurrence: "continuous",
          primary: true,
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
        {
          key: "extra_notes",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          parentKey: "items",
          header: { start: "C1", end: "C1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [{ key: "remarks", position: "C", labels: [] }],
        },
      ],
    };
    expect(validateConfig(validConnected).ok).toBe(true);

    // Connected mapping with hasHeader: true is invalid
    const invalidHasHeader: MappingConfig = {
      specVersion: 1,
      mappings: [
        validConnected.mappings[0]!,
        { ...validConnected.mappings[1]!, hasHeader: true },
      ],
    };
    expect(validateConfig(invalidHasHeader).ok).toBe(false);

    // Connected mapping referencing missing parent is invalid
    const missingParent: MappingConfig = {
      specVersion: 1,
      mappings: [
        { ...validConnected.mappings[1]!, parentKey: "does_not_exist" },
      ],
    };
    expect(validateConfig(missingParent).ok).toBe(false);

    // Two primary mappings in same config is invalid
    const twoPrimaries: MappingConfig = {
      specVersion: 1,
      mappings: [
        validConnected.mappings[0]!,
        {
          key: "other_table",
          direction: "below",
          occurrence: "continuous",
          primary: true,
          header: { start: "D1", end: "E1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };
    expect(validateConfig(twoPrimaries).ok).toBe(false);

    // Headerless mapping cannot be primary
    const headerlessPrimary: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "raw_rows",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          primary: true,
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };
    expect(validateConfig(headerlessPrimary).ok).toBe(false);
  });
});

describe("extractFromGrid: skipBlank, case-insensitive untilValue, limiter trim, whitespace collapse", () => {
  it("skips blank rows in cellRange, window-based limiter, and untilValue (case-insensitive)", () => {
    const grid = createGridFromArray([
      ["Item", "Qty"],
      ["Apple", 2],
      ["", ""],
      ["Banana", 5],
      ["", ""],
      ["SUBTOTAL", 7],
    ]);

    // cellRange with skipBlank
    const cellRangeRes = extractFromGrid(grid, {
      specVersion: 1,
      mappings: [
        {
          key: "items",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "cellRange",
          rangeValue: 5,
          skipBlank: true,
        },
      ],
    });
    expect(cellRangeRes.fields.items).toEqual([
      { Item: "Apple", Qty: "2" },
      { Item: "Banana", Qty: "5" },
    ]);

    // limiter window-based (window = 3 rows: row2 Apple, row3 blank, row4 Banana -> skips blank inside window)
    const limiterRes = extractFromGrid(grid, {
      specVersion: 1,
      mappings: [
        {
          key: "items",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "limiter",
          rangeValue: 3,
          skipBlank: true,
        },
      ],
    });
    expect(limiterRes.fields.items).toEqual([
      { Item: "Apple", Qty: "2" },
      { Item: "Banana", Qty: "5" },
    ]);

    // untilValue case-insensitive ("subtotal" matches "SUBTOTAL") + skipBlank
    const untilValRes = extractFromGrid(grid, {
      specVersion: 1,
      mappings: [
        {
          key: "items",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "untilValue",
          rangeValue: "subtotal",
          skipBlank: true,
        },
      ],
    });
    expect(untilValRes.fields.items).toEqual([
      { Item: "Apple", Qty: "2" },
      { Item: "Banana", Qty: "5" },
    ]);
  });

  it("trims trailing blank rows for limiter and collapses repeated whitespace", () => {
    const grid = createGridFromArray([
      ["Name", "Note"],
      ["  Alice   Smith  ", "Hello   \t  World"],
      ["", ""],
      ["", ""],
    ]);

    const res = extractFromGrid(grid, {
      specVersion: 1,
      mappings: [
        {
          key: "people",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "limiter",
          rangeValue: 3,
        },
      ],
    });

    expect(res.fields.people).toEqual([{ Name: "Alice Smith", Note: "Hello World" }]);
  });
});

describe("SQL-style % wildcard column matching", () => {
  it("prefers exact match first, then most-specific % wildcard", () => {
    const grid = createGridFromArray([
      ["ITEM", "ITEM CODE 2026", "ITEM DESCRIPTION"],
      ["Widget", "SKU-100", "A fine widget"],
    ]);

    const res = extractFromGrid(grid, {
      specVersion: 1,
      mappings: [
        {
          key: "products",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "C1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [
            { key: "item_name", labels: ["ITEM"] },
            { key: "item_code", labels: ["ITEM CODE%", "ITEM%"] },
            { key: "item_desc", labels: ["ITEM%DESC%"] },
          ],
        },
      ],
    });

    expect(res.warnings).toEqual([]);
    expect(res.fields.products).toEqual([
      {
        item_name: "Widget",
        item_code: "SKU-100",
        item_desc: "A fine widget",
      },
    ]);
  });
});

describe("Standalone Headerless & Connected Headerless continuous modes", () => {
  it("auto-generates a_row_value / row_1_value columns including blank cells when hasHeader is false", () => {
    const grid = createGridFromArray([
      ["A1", "", "C1"],
      ["A2", "B2", "C2"],
    ]);

    const belowCols = extractHeaderColumns(
      grid,
      { start: "A1", end: "C1" },
      "below",
      { hasHeader: false },
    );
    expect(belowCols).toEqual([
      { key: "a_row_value", position: "A", labels: [] },
      { key: "b_row_value", position: "B", labels: [] },
      { key: "c_row_value", position: "C", labels: [] },
    ]);

    const rightCols = extractHeaderColumns(
      grid,
      { start: "A1", end: "A2" },
      "right",
      { hasHeader: false },
    );
    expect(rightCols).toEqual([
      { key: "row_1_value", position: "1", labels: [] },
      { key: "row_2_value", position: "2", labels: [] },
    ]);
  });

  it("extracts standalone headerless data starting inclusively at row 1 and supports positional column selection", () => {
    const grid = createGridFromArray([
      ["INV-1", "", "100"],
      ["INV-2", "", "250"],
      ["", "", ""],
    ]);

    const rule: MappingRule = {
      key: "raw_invoices",
      direction: "below",
      occurrence: "continuous",
      hasHeader: false,
      header: { start: "A1", end: "C1" },
      rangeType: "untilBlank",
      rangeValue: null,
      columns: [
        { key: "invoice_no", position: "A", labels: [] },
        { key: "amount", position: "C", labels: [] },
      ],
    };

    const ranges = resolveRanges(grid, rule);
    expect(ranges.header).toEqual([]);
    expect(resolveDataRange(grid, rule).steps).toEqual([0, 1]);

    const res = extractFromGrid(grid, { specVersion: 1, mappings: [rule] });
    expect(res.fields.raw_invoices).toEqual([
      { invoice_no: "INV-1", amount: "100" },
      { invoice_no: "INV-2", amount: "250" },
    ]);
  });

  it("merges connected headerless child columns into parent rows sorted by Excel column index", () => {
    const grid = createGridFromArray([
      ["", "Model", "", "Price"],
      ["NOTE-A", "X1", "URGENT", "500"],
      ["NOTE-B", "X2", "NORMAL", "750"],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "inventory",
          direction: "below",
          occurrence: "continuous",
          header: { start: "B1", end: "D1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [
            { key: "model", labels: ["Model"] },
            { key: "price", labels: ["Price"] },
          ],
        },
        {
          key: "inventory_extra",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          parentKey: "inventory",
          header: { start: "A1", end: "C1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [
            { key: "prefix_note", position: "A", labels: [] },
            { key: "priority", position: "C", labels: [] },
          ],
        },
      ],
    };

    const res = extractFromGrid(grid, config);
    // Connected child is NOT emitted as a top-level field
    expect(Object.keys(res.fields)).toEqual(["inventory"]);
    expect(res.fields.inventory).toEqual([
      { prefix_note: "NOTE-A", model: "X1", priority: "URGENT", price: "500" },
      { prefix_note: "NOTE-B", model: "X2", priority: "NORMAL", price: "750" },
    ]);
    // Verify ksort Excel column index order (A -> B -> C -> D)
    const firstRow = (res.fields.inventory as Record<string, unknown>[])[0]!;
    expect(Object.keys(firstRow)).toEqual(["prefix_note", "model", "priority", "price"]);
  });

  it("throws DUPLICATE_CONNECTED_HEADER when a connected child overlaps parent key or position", () => {
    const grid = createGridFromArray([
      ["Model", "Price"],
      ["X1", "500"],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "inventory",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [
            { key: "model", labels: ["Model"] },
            { key: "price", labels: ["Price"] },
          ],
        },
        {
          key: "overlap_child",
          direction: "below",
          occurrence: "continuous",
          hasHeader: false,
          parentKey: "inventory",
          header: { start: "A1", end: "A1" },
          rangeType: "untilBlank",
          rangeValue: null,
          columns: [{ key: "extra_a", position: "A", labels: [] }],
        },
      ],
    };

    expect(() => extractFromGrid(grid, config)).toThrow(ExcelMappingError);
  });
});

describe("Primary key validation & runtime mappingKey / columns filtering", () => {
  const grid = createGridFromArray([
    ["Invoice No:", "INV-99"],
    ["", ""],
    ["Item Code", "Qty", "Amount"],
    ["SKU-1", "2", "100"],
    ["SKU-2", "3", "150"],
  ]);

  const config: MappingConfig = {
    specVersion: 1,
    mappings: [
      {
        key: "invoice_no",
        direction: "right",
        occurrence: "single",
        header: { start: "A1", end: "A1" },
        rangeType: null,
        rangeValue: null,
      },
      {
        key: "line_items",
        direction: "below",
        occurrence: "continuous",
        primary: true,
        header: { start: "A3", end: "C3" },
        rangeType: "untilBlank",
        rangeValue: null,
        columns: [
          { key: "item_code", labels: ["ITEM%"] },
          { key: "qty", labels: ["QTY"] },
          { key: "amount", labels: ["AMOUNT"] },
        ],
      },
    ],
  };

  it("passes primary key validation when required headers exist and throws PrimaryKeyValidationError on wrong file", () => {
    const ok = extractFromGrid(grid, config);
    expect(ok.fields.invoice_no).toBe("INV-99");
    expect(ok.fields.line_items).toHaveLength(2);

    const wrongGrid = createGridFromArray([
      ["Wrong", "Headers", "Here"],
      ["1", "2", "3"],
      ["Foo", "Bar", "Baz"],
    ]);

    expect(() => extractFromGrid(wrongGrid, config)).toThrow(PrimaryKeyValidationError);
  });

  it("supports mappingKey and columns runtime filtering and rejects invalid combinations", () => {
    const filtered = extractFromGrid(grid, config, {
      mappingKey: "line_items",
      columns: ["item_code", "amount"],
    });
    expect(Object.keys(filtered.fields)).toEqual(["line_items"]);
    expect(filtered.fields.line_items).toEqual([
      { item_code: "SKU-1", amount: "100" },
      { item_code: "SKU-2", amount: "150" },
    ]);

    // Rejects columns filter on single mapping
    expect(() =>
      extractFromGrid(grid, config, {
        mappingKey: "invoice_no",
        columns: ["invoice_no"],
      }),
    ).toThrow(ExcelMappingError);

    // Rejects unknown mappingKey
    expect(() =>
      extractFromGrid(grid, config, {
        mappingKey: "nonexistent",
      }),
    ).toThrow(ExcelMappingError);
  });
});
