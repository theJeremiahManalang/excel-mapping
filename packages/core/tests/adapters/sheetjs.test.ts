import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import * as XLSX from "xlsx";
import {
  LimitExceededError,
  UnsupportedFileError,
  createGridFromArray,
  formatRangeRef,
  parseWorkbook,
  resolveDataRange,
  validateConfig,
  type MappingConfig,
  type WorkbookAdapter,
} from "../../src/index.js";

const FIXTURES_DIR = fileURLToPath(new URL("../../../../fixtures/", import.meta.url));

function readFixtureBytes(filename: string): Uint8Array {
  const buf = readFileSync(`${FIXTURES_DIR}${filename}`);
  return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
}

function readFixtureConfig(filename: string): MappingConfig {
  const raw: unknown = JSON.parse(readFileSync(`${FIXTURES_DIR}${filename}`, "utf8"));
  const res = validateConfig(raw);
  if (!res.ok) {
    throw new Error(`Fixture config ${filename} is invalid: ${JSON.stringify(res.errors)}`);
  }
  return res.value;
}

describe("SheetJS adapter & parseWorkbook", () => {
  it("parses clean-table.xlsx from both Uint8Array and ArrayBuffer", () => {
    const bytes = readFixtureBytes("clean-table.xlsx");
    const wb = parseWorkbook(bytes);
    expect(wb.sheets).toEqual(["Items"]);

    const grid = wb.grid("Items");
    expect(grid.rowCount).toBe(4);
    expect(grid.colCount).toBe(4);
    expect(grid.getValue(0, 0)).toBe("SKU");
    expect(grid.getValue(1, 0)).toBe("W-001");
    expect(grid.getValue(1, 2)).toBe("10");
    expect(grid.getValue(1, 2, { valueMode: "raw" })).toBe(10);

    // ArrayBuffer input works identically
    const ab = new ArrayBuffer(bytes.byteLength);
    new Uint8Array(ab).set(bytes);
    const wbFromAb = parseWorkbook(ab);
    expect(wbFromAb.grid("Items").getValue(3, 1)).toBe("Widget C");

    // Config validates cleanly
    const cfg = readFixtureConfig("clean-table.config.json");
    expect(cfg.mappings).toHaveLength(1);
  });

  it("parses formatted and raw values for dates, percentages, and currency", () => {
    const wb = parseWorkbook(readFixtureBytes("dates-percentages.xlsx"));
    const grid = wb.grid("Metrics");

    // Formatted mode (default)
    expect(grid.getValue(1, 0)).toBe("2026-01-15");
    expect(grid.getValue(1, 1)).toBe("15.0%");
    expect(grid.getValue(1, 2)).toBe("$1,234.50");

    // Raw mode
    const rawDate = grid.getValue(1, 0, { valueMode: "raw" });
    expect(rawDate).toBeInstanceOf(Date);
    expect((rawDate as Date).toISOString().slice(0, 10)).toBe("2026-01-15");
    expect(grid.getValue(1, 1, { valueMode: "raw" })).toBeCloseTo(0.15, 6);
    expect(grid.getValue(1, 2, { valueMode: "raw" })).toBe(1234.5);
  });

  it("preserves merged cells and adjusts data start past vertically merged headers", () => {
    const wb = parseWorkbook(readFixtureBytes("merged-header-report.xlsx"));
    const grid = wb.grid("Report");

    // Title merged across A1:D1 reads identically at D1
    expect(grid.getValue(0, 0)).toBe("Quarterly Sales Report");
    expect(grid.getValue(0, 3)).toBe("Quarterly Sales Report");

    // Vertically merged headers A3:A4 and B3:B4
    expect(grid.getValue(3, 0)).toBe("Region");
    expect(grid.getValue(3, 1)).toBe("Product");

    const cfg = readFixtureConfig("merged-header-report.config.json");
    const mapping = cfg.mappings[0];
    expect(mapping).toBeDefined();
    if (mapping) {
      const resolved = resolveDataRange(grid, mapping);
      expect(resolved.mergedHeaderAdjusted).toBe(true);
      expect(resolved.ranges.map(formatRangeRef)).toEqual(["A5:D6"]);
    }
  });

  it("captures hidden row metadata from !rows", () => {
    const wb = parseWorkbook(readFixtureBytes("hidden-rows.xlsx"));
    const grid = wb.grid("Sheet1");

    expect(grid.hiddenRows.has(2)).toBe(true);
    expect(grid.hiddenRows.has(1)).toBe(false);
    expect(grid.getValue(2, 1)).toBe("Hidden Row 2");
  });

  it("parses CSV files into a Grid", () => {
    const wb = parseWorkbook(readFixtureBytes("sample.csv"));
    expect(wb.sheets.length).toBe(1);
    const firstSheet = wb.sheets[0];
    expect(firstSheet).toBeDefined();
    if (firstSheet) {
      const grid = wb.grid(firstSheet);
      expect(grid.getValue(0, 0)).toBe("Code");
      expect(grid.getValue(1, 1)).toBe("Alpha");
      expect(grid.getValue(3, 2, { valueMode: "raw" })).toBe(12);
    }
  });

  it("parses invoice-kv, multiple-tables, and drifted-table fixtures", () => {
    const inv = parseWorkbook(readFixtureBytes("invoice-kv.xlsx"));
    expect(inv.grid("Invoice").getValue(0, 1)).toBe("INV-2026-0042");

    const multi = parseWorkbook(readFixtureBytes("multiple-tables.xlsx"));
    expect(multi.grid("Dashboard").getValue(7, 0)).toBe("TOTAL");

    const drifted = parseWorkbook(readFixtureBytes("drifted-table.xlsx"));
    expect(drifted.grid("Items").getValue(0, 3)).toBe("Unit Cost");
  });

  it("uses cached formula values only and never evaluates formulas", () => {
    const wb = XLSX.utils.book_new();
    const ws: XLSX.WorkSheet = {
      A1: { t: "s", v: "Total" },
      B1: { t: "n", f: "SUM(A2:A10)", v: 999, w: "999" },
      "!ref": "A1:B1",
    };
    XLSX.utils.book_append_sheet(wb, ws, "Calc");
    const rawBytes = XLSX.write(wb, { type: "array", bookType: "xlsx" }) as ArrayBuffer;

    const parsed = parseWorkbook(rawBytes);
    const grid = parsed.grid("Calc");
    // Cached value 999 is preserved (even though A2:A10 are empty)
    expect(grid.getValue(0, 1)).toBe("999");
    expect(grid.getValue(0, 1, { valueMode: "raw" })).toBe(999);
  });

  it("supports swapping the parser via a custom WorkbookAdapter", () => {
    const mockAdapter: WorkbookAdapter = {
      name: "mock",
      parse() {
        return {
          sheets: ["Custom"],
          grid: () => createGridFromArray([["Header"], ["Value"]]),
        };
      },
    };

    const wb = parseWorkbook(new Uint8Array([1, 2, 3]), { adapter: mockAdapter });
    expect(wb.sheets).toEqual(["Custom"]);
    expect(wb.grid("Custom").getValue(1, 0)).toBe("Value");
  });

  describe("safety limits (LimitExceededError)", () => {
    it("throws LimitExceededError when input exceeds maxFileBytes before parsing", () => {
      const bytes = readFixtureBytes("clean-table.xlsx");
      expect(() => parseWorkbook(bytes, { limits: { maxFileBytes: 100 } })).toThrow(
        LimitExceededError,
      );

      try {
        parseWorkbook(bytes, { limits: { maxFileBytes: 100 } });
      } catch (err) {
        expect(err).toBeInstanceOf(LimitExceededError);
        if (err instanceof LimitExceededError) {
          expect(err.limit).toBe("maxFileBytes");
          expect(err.max).toBe(100);
          expect(err.actual).toBe(bytes.byteLength);
        }
      }
    });

    it("throws LimitExceededError when sheet exceeds maxRows", () => {
      const bytes = readFixtureBytes("clean-table.xlsx"); // 4 rows
      const wb = parseWorkbook(bytes, { limits: { maxRows: 2 } });
      expect(() => wb.grid("Items")).toThrow(LimitExceededError);
    });

    it("throws LimitExceededError when sheet exceeds maxCells", () => {
      const bytes = readFixtureBytes("clean-table.xlsx"); // 4 * 4 = 16 cells
      const wb = parseWorkbook(bytes, { limits: { maxCells: 10 } });
      expect(() => wb.grid("Items")).toThrow(LimitExceededError);
    });
  });

  describe("error handling (UnsupportedFileError)", () => {
    it("rejects empty input, PDF binaries, and NUL-byte binary garbage", () => {
      expect(() => parseWorkbook(new Uint8Array([]))).toThrow(UnsupportedFileError);
      expect(() =>
        parseWorkbook(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37])),
      ).toThrow(UnsupportedFileError);
      expect(() => parseWorkbook(new Uint8Array([0x01, 0x02, 0x00, 0x04, 0x05]))).toThrow(
        UnsupportedFileError,
      );
    });

    it("throws UnsupportedFileError when requesting a non-existent sheet", () => {
      const wb = parseWorkbook(readFixtureBytes("clean-table.xlsx"));
      expect(() => wb.grid("DoesNotExist")).toThrow(UnsupportedFileError);
    });
  });

  describe("trailing empty row/column trimming & empty merge clamping", () => {
    function buildXlsxBytes(ws: XLSX.WorkSheet, sheetName = "Sheet1"): ArrayBuffer {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
      return XLSX.write(wb, { type: "array", bookType: "xlsx" }) as ArrayBuffer;
    }

    it("trims trailing empty rows/columns while keeping A1 origin and interior blanks", () => {
      const ws: XLSX.WorkSheet = {
        B2: { t: "s", v: "Header" },
        C2: { t: "s", v: "Amount" },
        // Row 3 is an interior blank row
        B4: { t: "s", v: "Item" },
        C4: { t: "n", v: 42, w: "42" },
        // Trailing blank/whitespace cells far past real data
        Z20: { t: "s", v: "   " },
        AA50: { t: "z" },
        "!ref": "A1:AA50",
      };
      const bytes = buildXlsxBytes(ws);

      // Should not trip maxRows=10 / maxCells=50 because trimmed bounds are 4x3 = 12 cells
      const parsed = parseWorkbook(bytes, { limits: { maxRows: 10, maxCells: 50 } });
      const grid = parsed.grid("Sheet1");

      expect(grid.rowCount).toBe(4);
      expect(grid.colCount).toBe(3);
      expect(grid.getValue(1, 1)).toBe("Header");
      expect(grid.isBlank(2, 1)).toBe(true); // interior blank preserved
      expect(grid.getValue(3, 2)).toBe("42");
    });

    it("preserves populated merge bounds and drops empty merges outside trimmed bounds", () => {
      const ws: XLSX.WorkSheet = {
        A1: { t: "s", v: "Banner" },
        A2: { t: "s", v: "Val" },
        "!merges": [
          { s: { r: 0, c: 0 }, e: { r: 0, c: 3 } }, // populated banner A1:D1 -> colCount = 4
          { s: { r: 10, c: 0 }, e: { r: 12, c: 5 } }, // empty merge far below -> dropped
        ],
        "!ref": "A1:F13",
      };
      const grid = parseWorkbook(buildXlsxBytes(ws)).grid("Sheet1");

      expect(grid.rowCount).toBe(2);
      expect(grid.colCount).toBe(4);
      expect(grid.merges).toHaveLength(1);
      expect(grid.getValue(0, 3)).toBe("Banner");
    });

    it("treats falsy trailing values (0 and false) as populated and returns 0x0 for blank sheets", () => {
      const falsyWs: XLSX.WorkSheet = {
        A1: { t: "s", v: "Flag" },
        B2: { t: "n", v: 0, w: "0" },
        C3: { t: "b", v: false, w: "FALSE" },
        "!ref": "A1:F10",
      };
      const falsyGrid = parseWorkbook(buildXlsxBytes(falsyWs)).grid("Sheet1");
      expect(falsyGrid.rowCount).toBe(3);
      expect(falsyGrid.colCount).toBe(3);
      expect(falsyGrid.getValue(1, 1, { valueMode: "raw" })).toBe(0);
      expect(falsyGrid.getValue(2, 2, { valueMode: "raw" })).toBe(false);

      const blankWs: XLSX.WorkSheet = {
        A1: { t: "z" },
        B5: { t: "s", v: "   " },
        "!ref": "A1:D10",
      };
      const blankGrid = parseWorkbook(buildXlsxBytes(blankWs)).grid("Sheet1");
      expect(blankGrid.rowCount).toBe(0);
      expect(blankGrid.colCount).toBe(0);
    });
  });
});
