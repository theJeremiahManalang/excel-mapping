import { describe, expect, it } from "vitest";
import {
  createGridFromArray,
  formatRangeRef,
  resolveDataRange,
  resolveRanges,
  type MappingRule,
} from "../../src/index.js";

function toA1List(
  ranges: readonly { start: { row: number; col: number }; end: { row: number; col: number } }[],
) {
  return ranges.map(formatRangeRef);
}

describe("resolveRanges & resolveDataRange", () => {
  describe("single occurrence (below, right, left)", () => {
    const grid = createGridFromArray([
      ["Top", "Label", "RightVal"],
      ["BelowVal", "Center", "R2"],
      ["L3", "LeftHeader", "R3"],
    ]);

    it("resolves single + below", () => {
      const rule: MappingRule = {
        key: "top_val",
        direction: "below",
        occurrence: "single",
        header: { start: "A1", end: "A1" },
        rangeType: null,
        rangeValue: null,
      };
      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["A1"]);
      expect(toA1List(res.data)).toEqual(["A2"]);
    });

    it("resolves single + right", () => {
      const rule: MappingRule = {
        key: "right_val",
        direction: "right",
        occurrence: "single",
        header: { start: "B1", end: "B1" },
        rangeType: null,
        rangeValue: null,
      };
      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["B1"]);
      expect(toA1List(res.data)).toEqual(["C1"]);
    });

    it("resolves single + left", () => {
      const rule: MappingRule = {
        key: "left_val",
        direction: "left",
        occurrence: "single",
        header: { start: "B3", end: "B3" },
        rangeType: null,
        rangeValue: null,
      };
      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["B3"]);
      expect(toA1List(res.data)).toEqual(["A3"]);
    });

    it("returns empty data and truncated=true when single target is out of sheet bounds", () => {
      // Header at column A with direction left -> col -1
      const leftAtColA: MappingRule = {
        key: "left_oob",
        direction: "left",
        occurrence: "single",
        header: { start: "A1", end: "A1" },
        rangeType: null,
        rangeValue: null,
      };
      const leftData = resolveDataRange(grid, leftAtColA);
      expect(leftData.ranges).toEqual([]);
      expect(leftData.truncated).toBe(true);

      // Header at last row with direction below
      const belowOob: MappingRule = {
        key: "below_oob",
        direction: "below",
        occurrence: "single",
        header: { start: "A3", end: "A3" },
        rangeType: null,
        rangeValue: null,
      };
      const belowData = resolveDataRange(grid, belowOob);
      expect(belowData.ranges).toEqual([]);
      expect(belowData.truncated).toBe(true);
    });

    it("resolves single + above, handles top-row truncation and merged header shift", () => {
      const aboveRule: MappingRule = {
        key: "above_val",
        direction: "above",
        occurrence: "single",
        header: { start: "B2", end: "B2" },
        rangeType: null,
        rangeValue: null,
      };
      const res = resolveRanges(grid, aboveRule);
      expect(toA1List(res.header)).toEqual(["B2"]);
      expect(toA1List(res.data)).toEqual(["B1"]);

      // Top row -> row -1 truncated
      const topRowOob: MappingRule = {
        ...aboveRule,
        header: { start: "B1", end: "B1" },
      };
      const oobData = resolveDataRange(grid, topRowOob);
      expect(oobData.ranges).toEqual([]);
      expect(oobData.truncated).toBe(true);

      // Merged header B2:B3 addressed at B3 shifts upward past merge start B2 -> B1
      const mergedGrid = createGridFromArray(
        [
          ["X", "AboveMerged"],
          ["Y", "MergedLabel"],
          ["Z", null],
        ],
        { merges: ["B2:B3"] },
      );
      const mergedData = resolveDataRange(mergedGrid, {
        ...aboveRule,
        header: { start: "B3", end: "B3" },
      });
      expect(toA1List(mergedData.ranges)).toEqual(["B1"]);
      expect(mergedData.mergedHeaderAdjusted).toBe(true);
    });
  });

  describe("single occurrence search mode (top / bottom)", () => {
    const searchGrid = createGridFromArray(
      [
        ["Header", "Total", "100"], // row 0 (A1, B1, C1)
        ["Item A", "Qty", "5"], // row 1
        ["Total", "200", "Total"], // row 2 (A3, B3, C3) -> duplicate "Total" on same row
        ["Hidden", "  total  ", "999"], // row 3 (hidden)
        ["Footer", "  TOTAL  ", "300"], // row 4 (A5, B5, C5)
      ],
      { hiddenRows: [3] },
    );

    it("scans top-down left-to-right (case-insensitive, trimmed) for rangeType `top`", () => {
      const rule: MappingRule = {
        key: "first_total",
        direction: "right",
        occurrence: "single",
        header: null,
        rangeType: "top",
        rangeValue: "  total ",
      };
      const res = resolveRanges(searchGrid, rule);
      expect(toA1List(res.header)).toEqual(["B1"]);
      expect(toA1List(res.data)).toEqual(["C1"]);
    });

    it("scans bottom-up left-to-right for rangeType `bottom`", () => {
      const rule: MappingRule = {
        key: "last_total",
        direction: "right",
        occurrence: "single",
        header: null,
        rangeType: "bottom",
        rangeValue: "total",
      };
      const res = resolveRanges(searchGrid, rule);
      expect(toA1List(res.header)).toEqual(["B5"]);
      expect(toA1List(res.data)).toEqual(["C5"]);
    });

    it("tie-breaks duplicates on the same row left-to-right when scanning from bottom", () => {
      const gridSameRow = createGridFromArray([
        ["Header", "Val"],
        ["Total", "LeftMatch", "Total", "RightMatch"],
      ]);
      const rule: MappingRule = {
        key: "bottom_tie",
        direction: "right",
        occurrence: "single",
        header: null,
        rangeType: "bottom",
        rangeValue: "Total",
      };
      const res = resolveRanges(gridSameRow, rule);
      expect(toA1List(res.header)).toEqual(["A2"]);
      expect(toA1List(res.data)).toEqual(["B2"]);
    });

    it("respects skipHiddenRows when searching top/bottom", () => {
      const hiddenBottomGrid = createGridFromArray(
        [
          ["Total", "100"],
          ["Total", "999"],
        ],
        { hiddenRows: [1] },
      );
      const rule: MappingRule = {
        key: "visible_total",
        direction: "right",
        occurrence: "single",
        header: null,
        rangeType: "bottom",
        rangeValue: "Total",
      };
      expect(
        toA1List(resolveRanges(hiddenBottomGrid, rule, { skipHiddenRows: false }).data),
      ).toEqual(["B2"]);
      expect(
        toA1List(resolveRanges(hiddenBottomGrid, rule, { skipHiddenRows: true }).data),
      ).toEqual(["B1"]);
    });

    it("returns empty header and data ranges when search value is not found", () => {
      const rule: MappingRule = {
        key: "missing_label",
        direction: "right",
        occurrence: "single",
        header: null,
        rangeType: "top",
        rangeValue: "Does Not Exist",
      };
      const res = resolveRanges(searchGrid, rule);
      expect(res.header).toEqual([]);
      expect(res.data).toEqual([]);
    });
  });

  describe("continuous + below (all 4 rangeTypes)", () => {
    const grid = createGridFromArray([
      ["SKU", "Name", "Qty"], // row 1 (index 0)
      ["A1", "Widget", 5], // row 2 (index 1)
      ["A2", null, 3], // row 3 (index 2) - partial blank, NOT a blank row
      [null, null, null], // row 4 (index 3) - full blank row
      ["A3", "TOTAL", 8], // row 5 (index 4)
      ["A4", "Extra", 1], // row 6 (index 5)
    ]);

    it("cellRange within bounds and truncated past end of sheet", () => {
      const inBounds: MappingRule = {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "cellRange",
        rangeValue: 4,
      };
      const res = resolveDataRange(grid, inBounds);
      expect(toA1List(res.ranges)).toEqual(["A2:C4"]);
      expect(res.steps).toEqual([1, 2, 3]);
      expect(res.truncated).toBe(false);

      const pastEnd: MappingRule = { ...inBounds, rangeValue: 20 };
      const resPast = resolveDataRange(grid, pastEnd);
      expect(toA1List(resPast.ranges)).toEqual(["A2:C6"]);
      expect(resPast.truncated).toBe(true);
    });

    it("limiter caps rows and stops cleanly at grid end", () => {
      const limited: MappingRule = {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "limiter",
        rangeValue: 2,
      };
      const res = resolveDataRange(grid, limited);
      expect(toA1List(res.ranges)).toEqual(["A2:C3"]);
      expect(res.steps).toEqual([1, 2]);
      expect(res.truncated).toBe(false);

      const largeLimit: MappingRule = { ...limited, rangeValue: 50 };
      const resLarge = resolveDataRange(grid, largeLimit);
      expect(toA1List(resLarge.ranges)).toEqual(["A2:C6"]);
      expect(resLarge.truncated).toBe(false);
    });

    it("untilBlank stops at the first completely blank row across the header span", () => {
      const rule: MappingRule = {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["A1:C1"]);
      expect(toA1List(res.data)).toEqual(["A2:C3"]);
    });

    it("untilValue stops before the first row where any cell in the header span matches", () => {
      const rule: MappingRule = {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "untilValue",
        rangeValue: "TOTAL",
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["A2:C4"]);
      expect(res.steps).toEqual([1, 2, 3]);
    });
  });

  describe("continuous + right (all 4 rangeTypes)", () => {
    const grid = createGridFromArray([
      ["Metric", "Jan", "Feb", null, "STOP", "May"],
      ["Revenue", 100, null, null, 400, 500],
    ]);

    it("cellRange within bounds and truncated past sheet edge", () => {
      const rule: MappingRule = {
        key: "months",
        direction: "right",
        occurrence: "continuous",
        header: { start: "A1", end: "A2" },
        rangeType: "cellRange",
        rangeValue: "D",
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["B1:D2"]);
      expect(res.steps).toEqual([1, 2, 3]);
      expect(res.truncated).toBe(false);

      const past: MappingRule = { ...rule, rangeValue: "AA" };
      const resPast = resolveDataRange(grid, past);
      expect(toA1List(resPast.ranges)).toEqual(["B1:F2"]);
      expect(resPast.truncated).toBe(true);
    });

    it("limiter", () => {
      const rule: MappingRule = {
        key: "months",
        direction: "right",
        occurrence: "continuous",
        header: { start: "A1", end: "A2" },
        rangeType: "limiter",
        rangeValue: 3,
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["B1:D2"]);
      expect(res.steps).toEqual([1, 2, 3]);
    });

    it("untilBlank stops at the first all-blank column", () => {
      const rule: MappingRule = {
        key: "months",
        direction: "right",
        occurrence: "continuous",
        header: { start: "A1", end: "A2" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["A1:A2"]);
      expect(toA1List(res.data)).toEqual(["B1:C2"]);
    });

    it("untilValue stops before the first matching column", () => {
      const rule: MappingRule = {
        key: "months",
        direction: "right",
        occurrence: "continuous",
        header: { start: "A1", end: "A2" },
        rangeType: "untilValue",
        rangeValue: "STOP",
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["B1:D2"]);
      expect(res.steps).toEqual([1, 2, 3]);
    });
  });

  describe("continuous + left (all 4 rangeTypes)", () => {
    const grid = createGridFromArray([
      ["END", null, "Feb", "Jan", "Metric"],
      [50, null, 200, 100, "Revenue"],
    ]);

    it("cellRange walks leftward with normalized CellRange and right-to-left steps", () => {
      const rule: MappingRule = {
        key: "rev_left",
        direction: "left",
        occurrence: "continuous",
        header: { start: "E1", end: "E2" },
        rangeType: "cellRange",
        rangeValue: "B",
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["B1:D2"]);
      expect(res.steps).toEqual([3, 2, 1]);
      expect(res.truncated).toBe(false);
    });

    it("limiter walks leftward up to col A", () => {
      const rule: MappingRule = {
        key: "rev_left",
        direction: "left",
        occurrence: "continuous",
        header: { start: "E1", end: "E2" },
        rangeType: "limiter",
        rangeValue: 2,
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["C1:D2"]);
      expect(res.steps).toEqual([3, 2]);
    });

    it("untilBlank walks leftward and stops at column B (all blank)", () => {
      const rule: MappingRule = {
        key: "rev_left",
        direction: "left",
        occurrence: "continuous",
        header: { start: "E1", end: "E2" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["C1:D2"]);
      expect(res.steps).toEqual([3, 2]);
    });

    it("untilValue walks leftward and stops before column A ('END')", () => {
      const rule: MappingRule = {
        key: "rev_left",
        direction: "left",
        occurrence: "continuous",
        header: { start: "E1", end: "E2" },
        rangeType: "untilValue",
        rangeValue: "END",
      };
      const res = resolveDataRange(grid, rule);
      expect(toA1List(res.ranges)).toEqual(["B1:D2"]);
      expect(res.steps).toEqual([3, 2, 1]);
    });

    it("header at column A with direction left yields empty data without negative coordinates", () => {
      const rule: MappingRule = {
        key: "at_col_a",
        direction: "left",
        occurrence: "continuous",
        header: { start: "A1", end: "A2" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const res = resolveDataRange(grid, rule);
      expect(res.ranges).toEqual([]);
      expect(res.steps).toEqual([]);
    });

    it("does not emit out-of-bounds phantom columns when left + untilValue starts past grid edge", () => {
      const rule: MappingRule = {
        key: "past_edge",
        direction: "left",
        occurrence: "continuous",
        header: { start: "Z1", end: "Z2" },
        rangeType: "untilValue",
        rangeValue: "END",
      };
      const res = resolveDataRange(grid, rule);
      // Grid has 5 columns (indices 0..4); stops before col 0 ("END"), so steps are [4, 3, 2, 1]
      expect(res.steps).toEqual([4, 3, 2, 1]);
      expect(toA1List(res.ranges)).toEqual(["B1:E2"]);
    });
  });

  describe("edge cases: blank headers & merged headers", () => {
    it("resolves ranges normally even when some header cells are blank", () => {
      const grid = createGridFromArray([
        ["Col A", null, "Col C"],
        [1, 2, 3],
        [4, 5, 6],
      ]);
      const rule: MappingRule = {
        key: "with_blank_header",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "C1" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["A1:C1"]);
      expect(toA1List(res.data)).toEqual(["A2:C3"]);
    });

    it("adjusts data start past a vertically merged header for direction below", () => {
      const grid = createGridFromArray(
        [
          ["Item", "Qty"], // A1:A2 merged vertically
          [null, "Units"],
          ["Bolt", 10],
          ["Nut", 20],
        ],
        { merges: ["A1:A2"] },
      );

      const rule: MappingRule = {
        key: "merged_hdr",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "B1" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const res = resolveDataRange(grid, rule);
      expect(res.mergedHeaderAdjusted).toBe(true);
      expect(toA1List(res.ranges)).toEqual(["A3:B4"]);
      expect(res.steps).toEqual([2, 3]);
    });

    it("adjusts data start past a horizontally merged header for single + right and left", () => {
      const grid = createGridFromArray([["LeftVal", "Invoice No", null, "INV-001"]], {
        merges: ["B1:C1"],
      });

      const rightRule: MappingRule = {
        key: "inv_right",
        direction: "right",
        occurrence: "single",
        header: { start: "B1", end: "B1" },
        rangeType: null,
        rangeValue: null,
      };
      const rightRes = resolveDataRange(grid, rightRule);
      expect(rightRes.mergedHeaderAdjusted).toBe(true);
      expect(toA1List(rightRes.ranges)).toEqual(["D1"]);

      const leftRule: MappingRule = {
        key: "inv_left",
        direction: "left",
        occurrence: "single",
        header: { start: "C1", end: "C1" },
        rangeType: null,
        rangeValue: null,
      };
      const leftRes = resolveDataRange(grid, leftRule);
      expect(leftRes.mergedHeaderAdjusted).toBe(true);
      expect(toA1List(leftRes.ranges)).toEqual(["A1"]);
    });

    it("splits data ranges around skipped hidden rows when skipHiddenRows is true", () => {
      const grid = createGridFromArray(
        [
          ["Item", "Qty"], // row 1 (idx 0)
          ["Bolt", 10], // row 2 (idx 1)
          ["Hidden1", 99], // row 3 (idx 2) - hidden
          ["Nut", 20], // row 4 (idx 3)
          ["Washer", 30], // row 5 (idx 4)
        ],
        { hiddenRows: [2] },
      );

      const belowRule: MappingRule = {
        key: "parts",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A1", end: "B1" },
        rangeType: "untilBlank",
        rangeValue: null,
      };

      const withHidden = resolveDataRange(grid, belowRule, { skipHiddenRows: false });
      expect(toA1List(withHidden.ranges)).toEqual(["A2:B5"]);
      expect(withHidden.steps).toEqual([1, 2, 3, 4]);

      const skipped = resolveDataRange(grid, belowRule, { skipHiddenRows: true });
      expect(toA1List(skipped.ranges)).toEqual(["A2:B2", "A4:B5"]);
      expect(skipped.steps).toEqual([1, 3, 4]);

      const rightRule: MappingRule = {
        key: "series",
        direction: "right",
        occurrence: "continuous",
        header: { start: "A1", end: "A5" },
        rangeType: "untilBlank",
        rangeValue: null,
      };
      const rightSkipped = resolveDataRange(grid, rightRule, { skipHiddenRows: true });
      expect(toA1List(rightSkipped.ranges)).toEqual(["B1:B2", "B4:B5"]);
    });
  });

  describe("single + exact", () => {
    it("resolves the exact header cell as the data cell without direction offset", () => {
      const grid = createGridFromArray([
        ["ACME CORP", "Invoice"],
        ["Total", 500],
      ]);

      const rule: MappingRule = {
        key: "company_name",
        direction: "right",
        occurrence: "single",
        header: { start: "A1", end: "A1" },
        rangeType: "exact",
        rangeValue: null,
      };

      const res = resolveRanges(grid, rule);
      expect(toA1List(res.header)).toEqual(["A1"]);
      expect(toA1List(res.data)).toEqual(["A1"]);

      const outOfBounds: MappingRule = {
        ...rule,
        header: { start: "Z99", end: "Z99" },
      };
      const oobData = resolveDataRange(grid, outOfBounds);
      expect(oobData.ranges).toEqual([]);
      expect(oobData.truncated).toBe(true);
    });
  });
});
