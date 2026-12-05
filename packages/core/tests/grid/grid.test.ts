import { describe, expect, it } from "vitest";
import { createGrid, createGridFromArray } from "../../src/index.js";

describe("Grid", () => {
  it("reads formatted and raw values with default and disabled trimming", () => {
    const grid = createGrid({
      rows: [
        [
          { raw: "  Invoice No  ", formatted: "  Invoice No  " },
          { raw: 0.15, formatted: "15.0%" },
          { raw: 0, formatted: "0" },
          { raw: false, formatted: "FALSE" },
        ],
      ],
    });

    expect(grid.rowCount).toBe(1);
    expect(grid.colCount).toBe(4);

    expect(grid.getValue(0, 0)).toBe("Invoice No");
    expect(grid.getValue(0, 0, { trim: false })).toBe("  Invoice No  ");
    expect(grid.getValue(0, 1)).toBe("15.0%");
    expect(grid.getValue(0, 1, { valueMode: "raw" })).toBe(0.15);
    expect(grid.getValue(0, 2, { valueMode: "raw" })).toBe(0);
    expect(grid.getValue(0, 3, { valueMode: "raw" })).toBe(false);
    expect(grid.isBlank(0, 2)).toBe(false);
    expect(grid.isBlank(0, 3)).toBe(false);
  });

  it("treats null, empty string, whitespace-only strings, and out-of-bounds cells as blank", () => {
    const grid = createGridFromArray([[null, "", "   ", undefined, "ok"]]);

    expect(grid.isBlank(0, 0)).toBe(true);
    expect(grid.isBlank(0, 1)).toBe(true);
    expect(grid.isBlank(0, 2)).toBe(true);
    expect(grid.isBlank(0, 3)).toBe(true);
    expect(grid.isBlank(0, 4)).toBe(false);

    // Out-of-bounds
    expect(grid.isBlank(-1, 0)).toBe(true);
    expect(grid.isBlank(99, 99)).toBe(true);
    expect(grid.getValue(99, 99)).toBeNull();
    expect(grid.getText(99, 99)).toBe("");
  });

  it("resolves merged cells to the top-left cell value", () => {
    const grid = createGridFromArray(
      [
        ["Merged Title", null, "Other"],
        [null, null, "Row 2"],
      ],
      { merges: ["A1:B2"] },
    );

    expect(grid.getValue(0, 0)).toBe("Merged Title");
    expect(grid.getValue(0, 1)).toBe("Merged Title");
    expect(grid.getValue(1, 0)).toBe("Merged Title");
    expect(grid.getValue(1, 1)).toBe("Merged Title");
    expect(grid.getValue(0, 2)).toBe("Other");

    expect(grid.getMergeAt(1, 1)).toEqual({
      start: { row: 0, col: 0 },
      end: { row: 1, col: 1 },
    });
    expect(grid.getMergeAt(0, 2)).toBeNull();
  });

  it("handles overlapping merges deterministically (first declared merge wins)", () => {
    const grid = createGridFromArray(
      [
        ["First", "Second", null],
        [null, null, null],
      ],
      { merges: ["A1:B2", "B1:C2"] },
    );

    // B1 is inside both merges; first declared merge (A1:B2) takes precedence
    expect(grid.getValue(0, 1)).toBe("First");
    expect(grid.getValue(1, 1)).toBe("First");
    // C1 is only in the second merge (B1:C2)
    expect(grid.getValue(0, 2)).toBe("Second");
  });
});
