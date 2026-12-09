import { describe, expect, it } from "vitest";
import {
  InvalidConfigError,
  StrictModeError,
  UnsupportedFileError,
  createGridFromArray,
  extract,
  extractFromGrid,
  extractHeaderColumns,
  type MappingConfig,
} from "../../src/index.js";

describe("extractFromGrid & extract edge cases", () => {
  it("extracts continuous right and left records in reading order", () => {
    const grid = createGridFromArray([
      ["Jan", "Feb", "Metric", "Q1", "Q2"],
      [10, 20, "Sales", 30, 40],
      [5, 8, "Cost", 13, 15],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "quarters_right",
          direction: "right",
          occurrence: "continuous",
          header: { start: "C1", end: "C3" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
        {
          key: "months_left",
          direction: "left",
          occurrence: "continuous",
          header: { start: "C1", end: "C3" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    const result = extractFromGrid(grid, config, { sheetName: "P&L" });
    expect(result.warnings).toEqual([]);
    expect(result.meta).toEqual({ sheet: "P&L", rowsRead: 3, specVersion: 1 });

    expect(result.fields["quarters_right"]).toEqual([
      { Metric: "Q1", Sales: "30", Cost: "13" },
      { Metric: "Q2", Sales: "40", Cost: "15" },
    ]);
    // Reading order for direction "left" moves leftward from column C -> B ("Feb"), then A ("Jan")
    expect(result.fields["months_left"]).toEqual([
      { Metric: "Feb", Sales: "20", Cost: "8" },
      { Metric: "Jan", Sales: "10", Cost: "5" },
    ]);
  });

  it("emits RANGE_TRUNCATED and EMPTY_RESULT warnings appropriately", () => {
    const grid = createGridFromArray([
      ["Code", "BlankTarget"],
      ["A1", null],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "truncated_list",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "A1" },
          rangeType: "cellRange",
          rangeValue: 10,
        },
        {
          key: "empty_single",
          direction: "below",
          occurrence: "single",
          header: { start: "B1", end: "B1" },
          rangeType: null,
          rangeValue: null,
        },
      ],
    };

    const result = extractFromGrid(grid, config);
    expect(result.warnings.map((w) => ({ code: w.code, key: w.mappingKey }))).toEqual([
      { code: "RANGE_TRUNCATED", key: "truncated_list" },
      { code: "EMPTY_RESULT", key: "empty_single" },
    ]);

    expect(() => extractFromGrid(grid, config, { strict: true })).toThrow(StrictModeError);
  });

  it("skips blank header cells and disambiguates duplicate header names", () => {
    const grid = createGridFromArray([
      ["Item", "", "Qty", "Qty"],
      ["Bolt", "ignored", 10, 20],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "D1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    const result = extractFromGrid(grid, config);
    expect(result.fields["rows"]).toEqual([{ Item: "Bolt", Qty: "10", Qty_2: "20" }]);
  });

  it("rejects invalid configs with InvalidConfigError", async () => {
    const badConfig = { specVersion: 99, mappings: [] } as unknown as MappingConfig;
    await expect(extract(new Uint8Array([65, 44, 66]), badConfig)).rejects.toThrow(
      InvalidConfigError,
    );
  });

  it("rejects out-of-bounds sheet index with UnsupportedFileError and honors options.sheet override", async () => {
    const csv = new TextEncoder().encode("A,B\n1,2\n");
    const config: MappingConfig = {
      specVersion: 1,
      sheet: 5,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    await expect(extract(csv, config)).rejects.toThrow(UnsupportedFileError);

    // Overriding sheet to 0 succeeds
    const ok = await extract(csv, config, { sheet: 0 });
    expect(ok.fields["rows"]).toEqual([{ A: "1", B: "2" }]);
  });

  it("prevents prototype pollution when a sheet header is __proto__", () => {
    const grid = createGridFromArray([
      ["__proto__", "Name"],
      ["polluted", "Alice"],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "B1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    const result = extractFromGrid(grid, config);
    const rows = result.fields["rows"] as Record<string, unknown>[];
    expect(rows).toHaveLength(1);
    const first = rows[0];
    expect(first).toBeDefined();
    if (first) {
      expect(Object.getPrototypeOf(first)).toBe(Object.prototype);
      expect(Object.prototype.hasOwnProperty.call(first, "__proto__")).toBe(true);
      expect(first["__proto__"]).toBe("polluted");
      expect(first["Name"]).toBe("Alice");
    }
  });

  it("avoids column overwrite when headers contain both duplicates and pre-suffixed names", () => {
    const grid = createGridFromArray([
      ["Qty", "Qty", "Qty_2"],
      [1, 2, 3],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "C1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    const result = extractFromGrid(grid, config);
    expect(result.fields["rows"]).toEqual([{ Qty: "1", Qty_2: "2", Qty_2_2: "3" }]);
  });

  it("respects trim: false in expectedHeaderText drift detection", () => {
    const grid = createGridFromArray([[" SKU "], ["A-1"]]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "rows",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "A1" },
          rangeType: "untilBlank",
          rangeValue: null,
          expectedHeaderText: [" SKU "],
        },
      ],
    };

    const result = extractFromGrid(grid, config, { trim: false });
    expect(result.warnings).toEqual([]);
  });

  it("applies skipHiddenRows consistently with limiter and untilBlank", () => {
    const grid = createGridFromArray(
      [
        ["Item"],
        ["Row 1"], // row 1 (visible)
        [null], // row 2 (hidden blank row)
        ["Row 3"], // row 3 (visible)
        ["Row 4"], // row 4 (visible)
      ],
      { hiddenRows: [2] },
    );

    const limiterConfig: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "top_two",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "A1" },
          rangeType: "limiter",
          rangeValue: 2,
        },
      ],
    };

    const limiterRes = extractFromGrid(grid, limiterConfig, { skipHiddenRows: true });
    expect(limiterRes.fields["top_two"]).toEqual([{ Item: "Row 1" }, { Item: "Row 3" }]);

    const untilBlankConfig: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "all_visible",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "A1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    const untilBlankRes = extractFromGrid(grid, untilBlankConfig, { skipHiddenRows: true });
    expect(untilBlankRes.fields["all_visible"]).toEqual([
      { Item: "Row 1" },
      { Item: "Row 3" },
      { Item: "Row 4" },
    ]);
  });

  it("extracts single occurrence with direction `above` and top/bottom dynamic search", () => {
    const grid = createGridFromArray([
      ["Summary", "500", null],
      ["Total", "100", null],
      ["Item 1", "40", null],
      ["Item 2", "60", null],
      ["Approved By", "999", null],
      ["  total  ", "250", null],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "first_total",
          direction: "right",
          occurrence: "single",
          header: null,
          rangeType: "top",
          rangeValue: "TOTAL",
        },
        {
          key: "last_total",
          direction: "right",
          occurrence: "single",
          header: null,
          rangeType: "bottom",
          rangeValue: "Total",
        },
        {
          key: "above_last_total",
          direction: "above",
          occurrence: "single",
          header: null,
          rangeType: "bottom",
          rangeValue: "total",
        },
        {
          key: "above_fixed",
          direction: "above",
          occurrence: "single",
          header: { start: "B2", end: "B2" },
          rangeType: null,
          rangeValue: null,
        },
      ],
    };

    const result = extractFromGrid(grid, config);
    expect(result.warnings).toEqual([]);
    expect(result.fields).toEqual({
      first_total: "100",
      last_total: "250",
      above_last_total: "Approved By",
      above_fixed: "500",
    });
  });

  it("extracts the exact cell value when single uses rangeType exact", () => {
    const grid = createGridFromArray([
      ["ACME CONSULTING", "INV-2026-0042"],
      [null, 6116],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "banner",
          direction: "right",
          occurrence: "single",
          header: { start: "A1", end: "A1" },
          rangeType: "exact",
          rangeValue: null,
        },
        {
          key: "total_amount",
          direction: "below",
          occurrence: "single",
          header: { start: "B2", end: "B2" },
          rangeType: "exact",
          rangeValue: null,
        },
        {
          key: "blank_cell",
          direction: "right",
          occurrence: "single",
          header: { start: "A2", end: "A2" },
          rangeType: "exact",
          rangeValue: null,
        },
      ],
    };

    const formatted = extractFromGrid(grid, config);
    expect(formatted.fields).toEqual({
      banner: "ACME CONSULTING",
      total_amount: "6116",
      blank_cell: null,
    });
    expect(
      formatted.warnings.some((w) => w.code === "EMPTY_RESULT" && w.mappingKey === "blank_cell"),
    ).toBe(true);

    const raw = extractFromGrid(grid, config, { valueMode: "raw" });
    expect(raw.fields["total_amount"]).toBe(6116);
  });

  it("emits HEADER_NOT_FOUND warning when single top/bottom search finds no match", () => {
    const grid = createGridFromArray([
      ["Invoice No:", "INV-1"],
      ["Amount:", "100"],
    ]);

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "missing_total",
          direction: "right",
          occurrence: "single",
          header: null,
          rangeType: "bottom",
          rangeValue: "Grand Total:",
        },
      ],
    };

    const result = extractFromGrid(grid, config);
    expect(result.fields["missing_total"]).toBeNull();
    expect(result.warnings).toHaveLength(1);
    expect(result.warnings[0]?.code).toBe("HEADER_NOT_FOUND");
    expect(result.warnings[0]?.mappingKey).toBe("missing_total");

    expect(() => extractFromGrid(grid, config, { strict: true })).toThrow(StrictModeError);
  });

  it("extractHeaderColumns skips merged-hidden cells and applies snake_case + fallbacks", () => {
    const belowGrid = createGridFromArray(
      [
        ["Item Code", "Description", null, "", "Qty"],
        ["SKU-1", "Widget", null, "Note", 5],
      ],
      { merges: ["B1:C1"] },
    );

    expect(extractHeaderColumns(belowGrid, { start: "A1", end: "E1" }, "below")).toEqual([
      { key: "item_code", labels: ["Item Code"] },
      { key: "description", labels: ["Description"] },
      { key: "d", labels: [] },
      { key: "qty", labels: ["Qty"] },
    ]);

    const rightGrid = createGridFromArray(
      [
        ["Revenue ($k)", 100],
        [null, 200],
        ["", 300],
      ],
      { merges: ["A1:A2"] },
    );

    expect(extractHeaderColumns(rightGrid, { start: "A1", end: "A3" }, "right")).toEqual([
      { key: "revenue_k", labels: ["Revenue ($k)"] },
      { key: "row_3", labels: [] },
    ]);
  });

  it("skips merged-hidden header cells in continuous extraction even without columns", () => {
    const grid = createGridFromArray(
      [
        ["SKU", "Item Name", null, "Qty"],
        ["A-1", "Bolt", null, 10],
      ],
      { merges: ["B1:C1", "B2:C2"] },
    );

    const config: MappingConfig = {
      specVersion: 1,
      mappings: [
        {
          key: "items",
          direction: "below",
          occurrence: "continuous",
          header: { start: "A1", end: "D1" },
          rangeType: "untilBlank",
          rangeValue: null,
        },
      ],
    };

    const res = extractFromGrid(grid, config);
    expect(res.warnings).toEqual([]);
    expect(res.fields["items"]).toEqual([{ SKU: "A-1", "Item Name": "Bolt", Qty: "10" }]);
  });

  it("maps continuous records via custom columns with alias labels and emits HEADER_MISMATCH for missing labels", () => {
    const grid = createGridFromArray([
      ["BARCODE", "Unit Price", "Notes"],
      ["BC-001", "12.50", "Rush"],
      ["BC-002", "8.00", "Standard"],
    ]);

    const config: MappingConfig = {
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
            { key: "item_code", labels: ["ITEM CODE", "barcode"] },
            { key: "price", labels: ["Unit Price"] },
            { key: "missing_col", labels: ["NON_EXISTENT"] },
          ],
        },
      ],
    };

    const res = extractFromGrid(grid, config);
    expect(res.fields["products"]).toEqual([
      { item_code: "BC-001", price: "12.50", missing_col: null },
      { item_code: "BC-002", price: "8.00", missing_col: null },
    ]);
    expect(res.warnings).toHaveLength(1);
    expect(res.warnings[0]?.code).toBe("HEADER_MISMATCH");
    expect(res.warnings[0]?.details?.["columnKey"]).toBe("missing_col");
  });
});
