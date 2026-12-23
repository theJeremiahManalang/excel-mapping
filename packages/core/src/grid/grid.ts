import { normalizeRange, parseRangeRef } from "./a1.js";
import type { CellData, CellRange, CellValue, Grid, GridReadOptions } from "./types.js";

const EMPTY_CELL: CellData = Object.freeze({ raw: null, formatted: null });

export interface CreateGridOptions {
  readonly rows: readonly (readonly CellData[])[];
  readonly merges?: readonly (CellRange | string)[] | undefined;
  readonly hiddenRows?: Iterable<number> | undefined;
}

export interface CreateGridFromArrayOptions {
  readonly merges?: readonly (CellRange | string)[] | undefined;
  readonly hiddenRows?: Iterable<number> | undefined;
}

function parseMerges(merges: readonly (CellRange | string)[] | undefined): readonly CellRange[] {
  if (!merges || merges.length === 0) {
    return [];
  }
  const result: CellRange[] = [];
  for (const merge of merges) {
    if (typeof merge === "string") {
      const parsed = parseRangeRef(merge);
      if (parsed === null) {
        throw new Error(`Invalid merge range reference: "${merge}"`);
      }
      result.push(parsed);
    } else {
      result.push(normalizeRange(merge));
    }
  }
  return result;
}

function formatCellValue(value: CellValue): string | null {
  if (value === null) {
    return null;
  }
  if (typeof value === "string") {
    return value;
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  return String(value);
}

/**
 * Creates an immutable Grid from a 2D array of CellData objects.
 */
export function createGrid(options: CreateGridOptions): Grid {
  const merges = parseMerges(options.merges);
  const hiddenRows = new Set<number>(options.hiddenRows ?? []);

  let rowCount = options.rows.length;
  let colCount = 0;
  for (const row of options.rows) {
    if (row.length > colCount) {
      colCount = row.length;
    }
  }
  for (const merge of merges) {
    if (merge.end.row + 1 > rowCount) {
      rowCount = merge.end.row + 1;
    }
    if (merge.end.col + 1 > colCount) {
      colCount = merge.end.col + 1;
    }
  }

  // Bucket merges by row for fast lookup while preserving first-declared merge precedence
  const mergesByRow = new Map<number, CellRange[]>();
  for (const merge of merges) {
    for (let r = merge.start.row; r <= merge.end.row; r += 1) {
      let bucket = mergesByRow.get(r);
      if (!bucket) {
        bucket = [];
        mergesByRow.set(r, bucket);
      }
      bucket.push(merge);
    }
  }

  function getMergeAt(row: number, col: number): CellRange | null {
    if (row < 0 || col < 0 || mergesByRow.size === 0) {
      return null;
    }
    const bucket = mergesByRow.get(row);
    if (!bucket) {
      return null;
    }
    for (const merge of bucket) {
      if (col >= merge.start.col && col <= merge.end.col) {
        return merge;
      }
    }
    return null;
  }

  function getRawCellDirect(row: number, col: number): CellData {
    if (row < 0 || col < 0 || row >= options.rows.length) {
      return EMPTY_CELL;
    }
    const r = options.rows[row];
    if (!r || col >= r.length) {
      return EMPTY_CELL;
    }
    return r[col] ?? EMPTY_CELL;
  }

  function getCell(row: number, col: number): CellData {
    if (row < 0 || col < 0) {
      return EMPTY_CELL;
    }
    const merge = getMergeAt(row, col);
    if (merge !== null) {
      return getRawCellDirect(merge.start.row, merge.start.col);
    }
    return getRawCellDirect(row, col);
  }

function normalizeString(value: string, trim: boolean): string {
  return trim ? value.trim().replace(/\s+/g, " ") : value;
}

  function getValue(row: number, col: number, readOptions?: GridReadOptions): CellValue {
    const mode = readOptions?.valueMode ?? "formatted";
    const trim = readOptions?.trim ?? true;
    const cell = getCell(row, col);

    if (mode === "raw") {
      if (typeof cell.raw === "string") {
        return normalizeString(cell.raw, trim);
      }
      return cell.raw;
    }

    // formatted mode
    const formatted = cell.formatted ?? formatCellValue(cell.raw);
    if (formatted === null) {
      return null;
    }
    return normalizeString(formatted, trim);
  }

  function getText(
    row: number,
    col: number,
    readOptions?: { readonly trim?: boolean | undefined },
  ): string {
    const trim = readOptions?.trim ?? true;
    const cell = getCell(row, col);
    const text = cell.formatted ?? formatCellValue(cell.raw) ?? "";
    return normalizeString(text, trim);
  }

  function isBlank(row: number, col: number, readOptions?: GridReadOptions): boolean {
    const value = getValue(row, col, readOptions);
    if (value === null) {
      return true;
    }
    if (typeof value === "string") {
      return value.trim().length === 0;
    }
    return false;
  }

  return {
    rowCount,
    colCount,
    merges,
    hiddenRows,
    getCell,
    getValue,
    getText,
    isBlank,
    getMergeAt,
  };
}

/**
 * Convenience helper that builds a Grid from a plain 2D array of scalar values.
 */
export function createGridFromArray(
  rows: readonly (readonly (CellValue | undefined)[])[],
  options?: CreateGridFromArrayOptions,
): Grid {
  const cellRows: CellData[][] = rows.map((row) =>
    row.map((val) => {
      const raw: CellValue = val === undefined ? null : val;
      return {
        raw,
        formatted: formatCellValue(raw),
      };
    }),
  );

  return createGrid({
    rows: cellRows,
    merges: options?.merges,
    hiddenRows: options?.hiddenRows,
  });
}
