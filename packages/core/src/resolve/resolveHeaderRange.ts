import { parseCellAddress } from "../grid/a1.js";
import type { CellAddress, CellRange, Grid } from "../grid/types.js";
import type { MappingRule } from "../spec/types.js";
import type { ResolveOptions, ResolvedHeader } from "./types.js";

function findSingleSearchHeader(
  grid: Grid,
  searchValue: string,
  scanFrom: "top" | "bottom",
  skipHiddenRows: boolean,
): CellAddress | null {
  const target = searchValue.trim().toLowerCase();
  if (target.length === 0) {
    return null;
  }

  const startRow = scanFrom === "top" ? 0 : grid.rowCount - 1;
  const endRow = scanFrom === "top" ? grid.rowCount : -1;
  const rowStep = scanFrom === "top" ? 1 : -1;

  for (let row = startRow; row !== endRow; row += rowStep) {
    if (skipHiddenRows && grid.hiddenRows.has(row)) {
      continue;
    }
    for (let col = 0; col < grid.colCount; col += 1) {
      const merge = grid.getMergeAt(row, col);
      if (merge !== null && (merge.start.row !== row || merge.start.col !== col)) {
        continue;
      }
      if (grid.getText(row, col, { trim: true }).toLowerCase() === target) {
        return { row, col };
      }
    }
  }

  return null;
}

/**
 * Resolves the header range and ordered header cell addresses for a mapping rule.
 */
export function resolveHeaderRange(
  grid: Grid,
  mapping: MappingRule,
  options?: ResolveOptions,
): ResolvedHeader {
  if (
    mapping.occurrence === "single" &&
    (mapping.rangeType === "top" || mapping.rangeType === "bottom")
  ) {
    const searchValue = typeof mapping.rangeValue === "string" ? mapping.rangeValue : "";
    const skipHiddenRows = options?.skipHiddenRows ?? false;
    const found = findSingleSearchHeader(grid, searchValue, mapping.rangeType, skipHiddenRows);
    if (found === null) {
      return {
        range: null,
        ranges: [],
        cells: [],
      };
    }
    const range: CellRange = { start: found, end: found };
    return {
      range,
      ranges: [range],
      cells: [found],
    };
  }

  if (mapping.header === null) {
    throw new Error(`mapping \`${mapping.key}\`: missing header cell reference`);
  }

  const start = parseCellAddress(mapping.header.start);
  const end = parseCellAddress(mapping.header.end);

  if (start === null || end === null) {
    throw new Error(
      `mapping \`${mapping.key}\`: invalid header cell reference (${mapping.header.start}..${mapping.header.end})`,
    );
  }

  const cells: CellAddress[] = [];
  if (mapping.occurrence === "single") {
    cells.push(start);
  } else if (mapping.direction === "below") {
    for (let col = start.col; col <= end.col; col += 1) {
      cells.push({ row: start.row, col });
    }
  } else {
    for (let row = start.row; row <= end.row; row += 1) {
      cells.push({ row, col: start.col });
    }
  }

  const range: CellRange = { start, end };
  return {
    range,
    ranges: [range],
    cells,
  };
}
