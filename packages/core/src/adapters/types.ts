import type { Grid } from "../grid/types.js";

export interface ParseLimits {
  /** Maximum input file size in bytes. Default: 25 MiB. */
  readonly maxFileBytes?: number | undefined;
  /** Maximum number of rows per sheet. Default: 100,000. */
  readonly maxRows?: number | undefined;
  /** Maximum number of cells (rows * cols) per sheet. Default: 1,000,000. */
  readonly maxCells?: number | undefined;
}

export interface ResolvedParseLimits {
  readonly maxFileBytes: number;
  readonly maxRows: number;
  readonly maxCells: number;
}

export const DEFAULT_PARSE_LIMITS: ResolvedParseLimits = Object.freeze({
  maxFileBytes: 25 * 1024 * 1024,
  maxRows: 100_000,
  maxCells: 1_000_000,
});

export interface ParsedWorkbook {
  readonly sheets: readonly string[];
  grid(sheetName: string): Grid;
}

export interface WorkbookAdapter {
  readonly name: string;
  parse(bytes: Uint8Array, limits: ResolvedParseLimits): ParsedWorkbook;
}

export interface ParseWorkbookOptions {
  readonly limits?: ParseLimits | undefined;
  readonly adapter?: WorkbookAdapter | undefined;
}
