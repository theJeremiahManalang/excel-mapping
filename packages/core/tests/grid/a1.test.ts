import { describe, expect, it } from "vitest";
import {
  MAX_EXCEL_COLUMN,
  colLettersToIndex,
  formatA1Ref,
  formatRangeRef,
  indexToColLetters,
  normalizeRange,
  parseCellAddress,
  parseRangeRef,
} from "../../src/index.js";

describe("A1 utilities", () => {
  it("converts column letters to 0-based index and back (A..XFD)", () => {
    const cases: readonly [string, number][] = [
      ["A", 0],
      ["Z", 25],
      ["AA", 26],
      ["AZ", 51],
      ["BA", 52],
      ["ZZ", 701],
      ["AAA", 702],
      ["XFD", MAX_EXCEL_COLUMN],
    ];

    for (const [letters, idx] of cases) {
      expect(colLettersToIndex(letters)).toBe(idx);
      expect(indexToColLetters(idx)).toBe(letters);
    }
  });

  it("rejects invalid column letters and out-of-bounds indices", () => {
    expect(colLettersToIndex("")).toBeNull();
    expect(colLettersToIndex("a")).toBeNull();
    expect(colLettersToIndex("XFE")).toBeNull();
    expect(colLettersToIndex("1A")).toBeNull();

    expect(() => indexToColLetters(-1)).toThrow(RangeError);
    expect(() => indexToColLetters(MAX_EXCEL_COLUMN + 1)).toThrow(RangeError);
    expect(() => indexToColLetters(1.5)).toThrow(RangeError);
  });

  it("parses and formats A1 cell references", () => {
    expect(parseCellAddress("A1")).toEqual({ row: 0, col: 0 });
    expect(parseCellAddress("AA10")).toEqual({ row: 9, col: 26 });
    expect(parseCellAddress("a1")).toBeNull();
    expect(parseCellAddress("A0")).toBeNull();

    expect(formatA1Ref({ row: 0, col: 0 })).toBe("A1");
    expect(formatA1Ref({ row: 9, col: 26 })).toBe("AA10");
    expect(() => formatA1Ref({ row: -1, col: 0 })).toThrow(RangeError);
  });

  it("parses, normalizes, and formats cell ranges", () => {
    expect(parseRangeRef("B2:D5")).toEqual({
      start: { row: 1, col: 1 },
      end: { row: 4, col: 3 },
    });
    expect(parseRangeRef("D5:B2")).toEqual({
      start: { row: 1, col: 1 },
      end: { row: 4, col: 3 },
    });
    expect(parseRangeRef("C3")).toEqual({
      start: { row: 2, col: 2 },
      end: { row: 2, col: 2 },
    });
    expect(parseRangeRef("bad:range")).toBeNull();

    const reversed = { start: { row: 5, col: 4 }, end: { row: 1, col: 2 } };
    expect(normalizeRange(reversed)).toEqual({
      start: { row: 1, col: 2 },
      end: { row: 5, col: 4 },
    });

    expect(formatRangeRef({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })).toBe("A1");
    expect(formatRangeRef({ start: { row: 1, col: 1 }, end: { row: 4, col: 3 } })).toBe("B2:D5");
  });
});
