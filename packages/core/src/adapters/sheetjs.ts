import * as XLSX from "xlsx";
import { LimitExceededError, UnsupportedFileError } from "../errors.js";
import { parseCellAddress } from "../grid/a1.js";
import { createGrid } from "../grid/grid.js";
import type { CellData, CellRange, CellValue, Grid } from "../grid/types.js";
import type { ParsedWorkbook, ResolvedParseLimits, WorkbookAdapter } from "./types.js";

const EMPTY_CELL: CellData = Object.freeze({ raw: null, formatted: null });

function startsWithBytes(bytes: Uint8Array, prefix: readonly number[]): boolean {
  if (bytes.length < prefix.length) {
    return false;
  }
  for (let i = 0; i < prefix.length; i += 1) {
    if (bytes[i] !== prefix[i]) {
      return false;
    }
  }
  return true;
}

function assertSupportedBytes(bytes: Uint8Array): void {
  if (bytes.byteLength === 0) {
    throw new UnsupportedFileError("Input file is empty");
  }

  // Reject well-known non-spreadsheet binary formats explicitly
  const forbiddenSignatures: readonly {
    readonly name: string;
    readonly bytes: readonly number[];
  }[] = [
    { name: "PDF", bytes: [0x25, 0x50, 0x44, 0x46, 0x2d] }, // %PDF-
    { name: "PNG", bytes: [0x89, 0x50, 0x4e, 0x47] },
    { name: "JPEG", bytes: [0xff, 0xd8, 0xff] },
    { name: "GIF", bytes: [0x47, 0x49, 0x46, 0x38] },
    { name: "ELF", bytes: [0x7f, 0x45, 0x4c, 0x46] },
  ];

  for (const sig of forbiddenSignatures) {
    if (startsWithBytes(bytes, sig.bytes)) {
      throw new UnsupportedFileError(`Unsupported file format: detected ${sig.name} binary`);
    }
  }

  // Known spreadsheet container signatures: ZIP (xlsx/xlsm/xlsb/ods), CFB/OLE2 (xls), UTF-16 BOM
  const isZip = startsWithBytes(bytes, [0x50, 0x4b, 0x03, 0x04]);
  const isCfb = startsWithBytes(bytes, [0xd0, 0xcf, 0x11, 0xe0]);
  const isUtf16Le = startsWithBytes(bytes, [0xff, 0xfe]);
  const isUtf16Be = startsWithBytes(bytes, [0xfe, 0xff]);

  if (!isZip && !isCfb && !isUtf16Le && !isUtf16Be) {
    // For text-based formats (CSV/TSV/XML/HTML), NUL bytes indicate unsupported binary garbage
    const inspectLen = Math.min(bytes.length, 512);
    for (let i = 0; i < inspectLen; i += 1) {
      if (bytes[i] === 0x00) {
        throw new UnsupportedFileError(
          "Unsupported file format: unrecognized binary data (expected .xlsx, .xls, or .csv)",
        );
      }
    }
  }
}

function normalizeRawValue(cell: XLSX.CellObject): CellValue {
  if (cell.t === "z") {
    return null;
  }
  if (cell.t === "e") {
    return typeof cell.w === "string" ? cell.w : null;
  }
  const value: unknown = cell.v;
  if (
    value === null ||
    value === undefined ||
    typeof value === "string" ||
    typeof value === "number" ||
    typeof value === "boolean" ||
    value instanceof Date
  ) {
    return value ?? null;
  }
  return null;
}

function convertCell(cell: XLSX.CellObject | undefined): CellData {
  if (!cell || cell.t === "z") {
    return EMPTY_CELL;
  }
  const raw = normalizeRawValue(cell);
  let formatted: string | null;
  if (typeof cell.w === "string") {
    formatted = cell.w;
  } else {
    const formattedFromUtils = XLSX.utils.format_cell(cell);
    formatted = formattedFromUtils.length > 0 || raw === "" ? formattedFromUtils : null;
  }
  return { raw, formatted };
}

function isCellDataPopulated(cell: CellData): boolean {
  if (cell.raw !== null) {
    if (typeof cell.raw === "string") {
      return (
        cell.raw.trim().length > 0 || (cell.formatted !== null && cell.formatted.trim().length > 0)
      );
    }
    return true;
  }
  return cell.formatted !== null && cell.formatted.trim().length > 0;
}

function sheetToGrid(sheet: XLSX.WorkSheet, limits: ResolvedParseLimits): Grid {
  let maxRow = -1;
  let maxCol = -1;

  // Scan populated cell keys to compute true bounds, trimming trailing empty rows/columns
  for (const key of Object.keys(sheet)) {
    if (key.startsWith("!")) {
      continue;
    }
    const addr = parseCellAddress(key);
    if (addr === null) {
      continue;
    }
    const cellData = convertCell(sheet[key] as XLSX.CellObject | undefined);
    if (isCellDataPopulated(cellData)) {
      if (addr.row > maxRow) maxRow = addr.row;
      if (addr.col > maxCol) maxCol = addr.col;
    }
  }

  // Expand bounds to cover populated merged regions
  const rawMerges = sheet["!merges"] ?? [];
  for (const m of rawMerges) {
    const anchorAddr = XLSX.utils.encode_cell(m.s);
    const anchorData = convertCell(sheet[anchorAddr] as XLSX.CellObject | undefined);
    if (isCellDataPopulated(anchorData)) {
      if (m.e.r > maxRow) maxRow = m.e.r;
      if (m.e.c > maxCol) maxCol = m.e.c;
    }
  }

  if (maxRow < 0 || maxCol < 0) {
    return createGrid({ rows: [] });
  }

  // Keep A1 ({ r: 0, c: 0 }) as origin for 1-to-1 coordinate alignment and interior blanks
  const rowCount = maxRow + 1;
  const colCount = maxCol + 1;

  if (rowCount > limits.maxRows) {
    throw new LimitExceededError("maxRows", rowCount, limits.maxRows);
  }

  const totalCells = rowCount * colCount;
  if (totalCells > limits.maxCells) {
    throw new LimitExceededError("maxCells", totalCells, limits.maxCells);
  }

  // Clamp/drop empty merges outside trimmed bounds
  const merges: CellRange[] = [];
  for (const m of rawMerges) {
    if (m.s.r > maxRow || m.s.c > maxCol) {
      continue;
    }
    merges.push({
      start: { row: m.s.r, col: m.s.c },
      end: { row: Math.min(m.e.r, maxRow), col: Math.min(m.e.c, maxCol) },
    });
  }

  const hiddenRows: number[] = [];
  const rowInfos = sheet["!rows"];
  if (Array.isArray(rowInfos)) {
    for (let r = 0; r < Math.min(rowInfos.length, rowCount); r += 1) {
      if (rowInfos[r]?.hidden === true) {
        hiddenRows.push(r);
      }
    }
  }

  const mutableRows: (readonly CellData[])[] = [];
  for (let r = 0; r < rowCount; r += 1) {
    const rowCells: CellData[] = [];
    for (let c = 0; c < colCount; c += 1) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr] as XLSX.CellObject | undefined;
      rowCells.push(Object.freeze(convertCell(cell)));
    }
    mutableRows.push(Object.freeze(rowCells));
  }

  return createGrid({
    rows: Object.freeze(mutableRows),
    merges: Object.freeze(merges),
    hiddenRows,
  });
}

/**
 * SheetJS-backed WorkbookAdapter. Isolated behind WorkbookAdapter so the
 * spreadsheet parser can be swapped without touching Grid, Resolver, or Extractor.
 */
export const sheetJsAdapter: WorkbookAdapter = {
  name: "sheetjs",

  parse(bytes: Uint8Array, limits: ResolvedParseLimits): ParsedWorkbook {
    if (bytes.byteLength > limits.maxFileBytes) {
      throw new LimitExceededError("maxFileBytes", bytes.byteLength, limits.maxFileBytes);
    }

    assertSupportedBytes(bytes);

    let workbook: XLSX.WorkBook;
    try {
      const sheetRows = limits.maxRows < Number.MAX_SAFE_INTEGER ? limits.maxRows + 1 : 0;
      workbook = XLSX.read(bytes, {
        type: "array",
        cellDates: true,
        cellNF: true,
        cellStyles: true,
        cellFormula: false,
        sheetRows,
      });
    } catch (err) {
      throw new UnsupportedFileError(
        `Failed to parse spreadsheet: ${err instanceof Error ? err.message : String(err)}`,
        { cause: err },
      );
    }

    if (workbook.SheetNames.length === 0) {
      throw new UnsupportedFileError("Workbook contains no sheets");
    }

    const sheets: readonly string[] = [...workbook.SheetNames];
    const cache = new Map<string, Grid>();

    return {
      sheets,
      grid(sheetName: string): Grid {
        const cached = cache.get(sheetName);
        if (cached !== undefined) {
          return cached;
        }
        const sheet = workbook.Sheets[sheetName];
        if (!sheet) {
          throw new UnsupportedFileError(
            `Sheet "${sheetName}" not found. Available sheets: ${sheets.join(", ")}`,
          );
        }
        const grid = sheetToGrid(sheet, limits);
        cache.set(sheetName, grid);
        return grid;
      },
    };
  },
};
