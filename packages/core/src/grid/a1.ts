import {
  A1_REF_REGEX,
  COL_LETTERS_REGEX,
  MAX_EXCEL_COLUMN,
  MAX_EXCEL_ROW,
  colLettersToIndex,
  parseA1Ref,
} from "../spec/a1.js";
import type { CellAddress, CellRange } from "./types.js";

export { A1_REF_REGEX, COL_LETTERS_REGEX, MAX_EXCEL_COLUMN, MAX_EXCEL_ROW, colLettersToIndex };

/**
 * Converts a 0-based column index (0 = "A", 25 = "Z", 26 = "AA", 16383 = "XFD")
 * to uppercase Excel column letters. Throws RangeError if out of Excel bounds.
 */
export function indexToColLetters(col: number): string {
  if (!Number.isInteger(col) || col < 0 || col > MAX_EXCEL_COLUMN) {
    throw new RangeError(
      `Column index ${String(col)} is out of Excel bounds (0..${String(MAX_EXCEL_COLUMN)})`,
    );
  }

  let n = col + 1;
  let result = "";
  while (n > 0) {
    const remainder = (n - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

/**
 * Parses an uppercase A1 cell reference (e.g. "A1", "AA10") into a 0-based CellAddress,
 * or returns null if invalid.
 */
export function parseCellAddress(ref: string): CellAddress | null {
  const parsed = parseA1Ref(ref);
  if (parsed === null) {
    return null;
  }
  return {
    row: parsed.row - 1,
    col: parsed.col,
  };
}

/**
 * Formats a 0-based CellAddress into an uppercase A1 reference (e.g. { row: 0, col: 0 } -> "A1").
 */
export function formatA1Ref(addr: CellAddress): string {
  if (!Number.isInteger(addr.row) || addr.row < 0 || addr.row >= MAX_EXCEL_ROW) {
    throw new RangeError(
      `Row index ${String(addr.row)} is out of Excel bounds (0..${String(MAX_EXCEL_ROW - 1)})`,
    );
  }
  return `${indexToColLetters(addr.col)}${String(addr.row + 1)}`;
}

/**
 * Normalizes a CellRange so that start.row <= end.row and start.col <= end.col.
 */
export function normalizeRange(range: CellRange): CellRange {
  return {
    start: {
      row: Math.min(range.start.row, range.end.row),
      col: Math.min(range.start.col, range.end.col),
    },
    end: {
      row: Math.max(range.start.row, range.end.row),
      col: Math.max(range.start.col, range.end.col),
    },
  };
}

/**
 * Parses an A1 range reference (e.g. "A1:C5" or single cell "B2") into a normalized 0-based CellRange,
 * or returns null if invalid.
 */
export function parseRangeRef(rangeRef: string): CellRange | null {
  const parts = rangeRef.split(":");
  if (parts.length === 1) {
    const single = parseCellAddress(parts[0] ?? "");
    if (single === null) {
      return null;
    }
    return { start: single, end: single };
  }
  if (parts.length === 2) {
    const start = parseCellAddress(parts[0] ?? "");
    const end = parseCellAddress(parts[1] ?? "");
    if (start === null || end === null) {
      return null;
    }
    return normalizeRange({ start, end });
  }
  return null;
}

/**
 * Formats a 0-based CellRange as an A1 range string ("A1:C5" or "A1" if single cell).
 */
export function formatRangeRef(range: CellRange): string {
  const norm = normalizeRange(range);
  const startRef = formatA1Ref(norm.start);
  const endRef = formatA1Ref(norm.end);
  return startRef === endRef ? startRef : `${startRef}:${endRef}`;
}
