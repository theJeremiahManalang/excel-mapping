export const MAX_EXCEL_COLUMN = 16383; // 0-based index for XFD (16,384 columns)
export const MAX_EXCEL_ROW = 1_048_576; // 1-based Excel max row

export const A1_REF_REGEX = /^([A-Z]{1,3})([1-9][0-9]*)$/;
export const COL_LETTERS_REGEX = /^[A-Z]{1,3}$/;

export interface ParsedA1Ref {
  /** 0-based column index (A = 0, Z = 25, AA = 26). */
  readonly col: number;
  /** 1-based row number (row 1 = 1). */
  readonly row: number;
}

/**
 * Converts uppercase Excel column letters (e.g. "A", "Z", "AA", "XFD")
 * to a 0-based column index, or returns null if invalid or out of Excel bounds.
 */
export function colLettersToIndex(letters: string): number | null {
  if (!COL_LETTERS_REGEX.test(letters)) {
    return null;
  }

  let col = 0;
  for (let i = 0; i < letters.length; i += 1) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  const zeroBased = col - 1;
  if (zeroBased < 0 || zeroBased > MAX_EXCEL_COLUMN) {
    return null;
  }
  return zeroBased;
}

/**
 * Parses an uppercase A1 cell reference (e.g. "A5", "AA10") into its
 * 0-based column index and 1-based row number, or returns null if invalid.
 */
export function parseA1Ref(ref: string): ParsedA1Ref | null {
  const match = A1_REF_REGEX.exec(ref);
  if (!match) {
    return null;
  }
  const colLetters = match[1];
  const rowStr = match[2];
  if (colLetters === undefined || rowStr === undefined) {
    return null;
  }
  const col = colLettersToIndex(colLetters);
  const row = Number(rowStr);
  if (col === null || !Number.isSafeInteger(row) || row < 1 || row > MAX_EXCEL_ROW) {
    return null;
  }
  return { col, row };
}
