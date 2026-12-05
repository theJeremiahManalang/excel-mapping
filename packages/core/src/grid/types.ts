export interface CellAddress {
  /** 0-based row index (0 = Excel row 1). */
  readonly row: number;
  /** 0-based column index (0 = Excel column A). */
  readonly col: number;
}

export interface CellRange {
  /** Top-left corner (inclusive, 0-based). */
  readonly start: CellAddress;
  /** Bottom-right corner (inclusive, 0-based). */
  readonly end: CellAddress;
}

export type CellValue = string | number | boolean | Date | null;

export interface CellData {
  readonly raw: CellValue;
  readonly formatted: string | null;
}

export type ValueMode = "formatted" | "raw";

export interface GridReadOptions {
  readonly valueMode?: ValueMode | undefined;
  readonly trim?: boolean | undefined;
}

export interface Grid {
  readonly rowCount: number;
  readonly colCount: number;
  readonly merges: readonly CellRange[];
  readonly hiddenRows: ReadonlySet<number>;
  getCell(row: number, col: number): CellData;
  getValue(row: number, col: number, options?: GridReadOptions): CellValue;
  getText(row: number, col: number, options?: { readonly trim?: boolean | undefined }): string;
  isBlank(row: number, col: number, options?: GridReadOptions): boolean;
  getMergeAt(row: number, col: number): CellRange | null;
}
