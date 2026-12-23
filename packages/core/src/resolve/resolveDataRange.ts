import { colLettersToIndex } from "../grid/a1.js";
import type { CellAddress, CellRange, Grid } from "../grid/types.js";
import type { MappingRule } from "../spec/types.js";
import { resolveHeaderRange } from "./resolveHeaderRange.js";
import type { ResolveOptions, ResolvedDataRange } from "./types.js";

function computeStartCoordinate(
  grid: Grid,
  direction: MappingRule["direction"],
  headerRange: CellRange,
  headerCells: readonly CellAddress[],
): { start: number; mergedHeaderAdjusted: boolean } {
  if (direction === "above") {
    let minRow = headerRange.start.row;
    for (const cell of headerCells) {
      const merge = grid.getMergeAt(cell.row, cell.col);
      if (merge !== null && merge.start.row < minRow) {
        minRow = merge.start.row;
      }
    }
    return {
      start: minRow - 1,
      mergedHeaderAdjusted: minRow < headerRange.start.row,
    };
  }

  if (direction === "below") {
    let maxRow = headerRange.end.row;
    for (const cell of headerCells) {
      const merge = grid.getMergeAt(cell.row, cell.col);
      if (merge !== null && merge.end.row > maxRow) {
        maxRow = merge.end.row;
      }
    }
    return {
      start: maxRow + 1,
      mergedHeaderAdjusted: maxRow > headerRange.end.row,
    };
  }

  if (direction === "right") {
    let maxCol = headerRange.end.col;
    for (const cell of headerCells) {
      const merge = grid.getMergeAt(cell.row, cell.col);
      if (merge !== null && merge.end.col > maxCol) {
        maxCol = merge.end.col;
      }
    }
    return {
      start: maxCol + 1,
      mergedHeaderAdjusted: maxCol > headerRange.end.col,
    };
  }

  // left
  let minCol = headerRange.start.col;
  for (const cell of headerCells) {
    const merge = grid.getMergeAt(cell.row, cell.col);
    if (merge !== null && merge.start.col < minCol) {
      minCol = merge.start.col;
    }
  }
  return {
    start: minCol - 1,
    mergedHeaderAdjusted: minCol < headerRange.start.col,
  };
}

function isRowSpanBlank(
  grid: Grid,
  row: number,
  minCol: number,
  maxCol: number,
  trim: boolean,
): boolean {
  for (let col = minCol; col <= maxCol; col += 1) {
    if (!grid.isBlank(row, col, { trim })) {
      return false;
    }
  }
  return true;
}

function rowSpanMatchesValue(
  grid: Grid,
  row: number,
  minCol: number,
  maxCol: number,
  targetLower: string,
  trim: boolean,
): boolean {
  for (let col = minCol; col <= maxCol; col += 1) {
    if (grid.getText(row, col, { trim }).toLowerCase() === targetLower) {
      return true;
    }
  }
  return false;
}

function isColSpanBlank(
  grid: Grid,
  col: number,
  minRow: number,
  maxRow: number,
  trim: boolean,
): boolean {
  for (let row = minRow; row <= maxRow; row += 1) {
    if (!grid.isBlank(row, col, { trim })) {
      return false;
    }
  }
  return true;
}

function colSpanMatchesValue(
  grid: Grid,
  col: number,
  minRow: number,
  maxRow: number,
  targetLower: string,
  trim: boolean,
): boolean {
  for (let row = minRow; row <= maxRow; row += 1) {
    if (grid.getText(row, col, { trim }).toLowerCase() === targetLower) {
      return true;
    }
  }
  return false;
}

function buildContiguousColRuns(cols: readonly number[]): readonly { start: number; end: number }[] {
  if (cols.length === 0) {
    return [];
  }
  const sorted = [...cols].sort((a, b) => a - b);
  const first = sorted[0];
  if (first === undefined) {
    return [];
  }
  const runs: { start: number; end: number }[] = [];
  let runStart = first;
  let runEnd = first;
  for (let i = 1; i < sorted.length; i += 1) {
    const col = sorted[i];
    if (col === undefined) continue;
    if (col === runEnd + 1) {
      runEnd = col;
    } else {
      runs.push({ start: runStart, end: runEnd });
      runStart = col;
      runEnd = col;
    }
  }
  runs.push({ start: runStart, end: runEnd });
  return runs;
}

function buildContiguousRowRanges(
  rows: readonly number[],
  minCol: number,
  maxCol: number,
): CellRange[] {
  const firstRow = rows[0];
  if (firstRow === undefined) {
    return [];
  }
  const ranges: CellRange[] = [];
  let runStart = firstRow;
  let runEnd = firstRow;

  for (let i = 1; i < rows.length; i += 1) {
    const row = rows[i];
    if (row === undefined) {
      continue;
    }
    if (row === runEnd + 1) {
      runEnd = row;
    } else {
      ranges.push({
        start: { row: runStart, col: minCol },
        end: { row: runEnd, col: maxCol },
      });
      runStart = row;
      runEnd = row;
    }
  }

  ranges.push({
    start: { row: runStart, col: minCol },
    end: { row: runEnd, col: maxCol },
  });
  return ranges;
}

function getVisibleRowsInSpan(
  grid: Grid,
  minRow: number,
  maxRow: number,
  skipHiddenRows: boolean,
): number[] {
  const rows: number[] = [];
  for (let r = minRow; r <= maxRow; r += 1) {
    if (skipHiddenRows && grid.hiddenRows.has(r)) {
      continue;
    }
    rows.push(r);
  }
  return rows;
}

/**
 * Resolves the data range(s) and ordered step indices for a validated mapping rule on a Grid.
 */
export function resolveDataRange(
  grid: Grid,
  mapping: MappingRule,
  options?: ResolveOptions,
): ResolvedDataRange {
  const trim = options?.trim ?? true;
  const skipHiddenRows = options?.skipHiddenRows ?? false;
  const header = resolveHeaderRange(grid, mapping, options);
  if (header.range === null) {
    return {
      ranges: [],
      steps: [],
      truncated: false,
      mergedHeaderAdjusted: false,
    };
  }
  if (mapping.occurrence === "single") {
    if (mapping.rangeType === "exact") {
      const target = header.range.start;
      if (
        target.row < 0 ||
        target.col < 0 ||
        target.row >= grid.rowCount ||
        target.col >= grid.colCount
      ) {
        return {
          ranges: [],
          steps: [],
          truncated: true,
          mergedHeaderAdjusted: false,
        };
      }

      return {
        ranges: [{ start: target, end: target }],
        steps: [target.row],
        truncated: false,
        mergedHeaderAdjusted: false,
      };
    }

    const { start, mergedHeaderAdjusted } = computeStartCoordinate(
      grid,
      mapping.direction,
      header.range,
      header.cells,
    );
    const isVertical = mapping.direction === "below" || mapping.direction === "above";
    const target: CellAddress = isVertical
      ? { row: start, col: header.range.start.col }
      : { row: header.range.start.row, col: start };

    if (
      target.row < 0 ||
      target.col < 0 ||
      target.row >= grid.rowCount ||
      target.col >= grid.colCount
    ) {
      return {
        ranges: [],
        steps: [],
        truncated: true,
        mergedHeaderAdjusted,
      };
    }

    return {
      ranges: [{ start: target, end: target }],
      steps: [isVertical ? target.row : target.col],
      truncated: false,
      mergedHeaderAdjusted,
    };
  }

  const hasHeader = mapping.hasHeader ?? true;
  const skipBlank = mapping.skipBlank === true;

  const { start, mergedHeaderAdjusted } = hasHeader
    ? computeStartCoordinate(grid, mapping.direction, header.range, header.cells)
    : {
        start: mapping.direction === "below" ? header.range.start.row : header.range.start.col,
        mergedHeaderAdjusted: false,
      };

  // continuous
  if (mapping.direction === "below") {
    const minCol = header.range.start.col;
    const maxCol = header.range.end.col;
    const steps: number[] = [];
    let truncated = false;

    if (mapping.rangeType === "cellRange") {
      if (typeof mapping.rangeValue !== "number" || !Number.isInteger(mapping.rangeValue)) {
        throw new Error(`mapping \`${mapping.key}\`: expected numeric end row for cellRange below`);
      }
      const requestedEndRow = mapping.rangeValue - 1;
      if (start >= grid.rowCount) {
        return { ranges: [], steps: [], truncated: true, mergedHeaderAdjusted };
      }
      if (requestedEndRow >= grid.rowCount) {
        truncated = true;
      }
      const clampedEndRow = Math.min(requestedEndRow, grid.rowCount - 1);
      for (let r = start; r <= clampedEndRow; r += 1) {
        if (skipHiddenRows && grid.hiddenRows.has(r)) {
          continue;
        }
        if (skipBlank && isRowSpanBlank(grid, r, minCol, maxCol, trim)) {
          continue;
        }
        steps.push(r);
      }
    } else if (mapping.rangeType === "limiter") {
      if (typeof mapping.rangeValue !== "number" || !Number.isInteger(mapping.rangeValue)) {
        throw new Error(`mapping \`${mapping.key}\`: expected positive integer for limiter`);
      }
      let windowSeen = 0;
      for (let r = start; r < grid.rowCount && windowSeen < mapping.rangeValue; r += 1) {
        if (skipHiddenRows && grid.hiddenRows.has(r)) {
          continue;
        }
        windowSeen += 1;
        if (skipBlank && isRowSpanBlank(grid, r, minCol, maxCol, trim)) {
          continue;
        }
        steps.push(r);
      }
    } else if (mapping.rangeType === "untilBlank") {
      for (let r = start; r < grid.rowCount; r += 1) {
        if (skipHiddenRows && grid.hiddenRows.has(r)) {
          continue;
        }
        if (isRowSpanBlank(grid, r, minCol, maxCol, trim)) {
          break;
        }
        steps.push(r);
      }
    } else if (mapping.rangeType === "untilValue") {
      if (typeof mapping.rangeValue !== "string") {
        throw new Error(`mapping \`${mapping.key}\`: expected string for untilValue`);
      }
      const targetLower = (trim ? mapping.rangeValue.trim() : mapping.rangeValue).toLowerCase();
      for (let r = start; r < grid.rowCount; r += 1) {
        if (skipHiddenRows && grid.hiddenRows.has(r)) {
          continue;
        }
        if (rowSpanMatchesValue(grid, r, minCol, maxCol, targetLower, trim)) {
          break;
        }
        if (skipBlank && isRowSpanBlank(grid, r, minCol, maxCol, trim)) {
          continue;
        }
        steps.push(r);
      }
    }

    const ranges = buildContiguousRowRanges(steps, minCol, maxCol);

    return { ranges, steps, truncated, mergedHeaderAdjusted };
  }

  if (mapping.direction === "right") {
    const minRow = header.range.start.row;
    const maxRow = header.range.end.row;
    const steps: number[] = [];
    let truncated = false;

    if (mapping.rangeType === "cellRange") {
      if (typeof mapping.rangeValue !== "string") {
        throw new Error(`mapping \`${mapping.key}\`: expected column letters for cellRange right`);
      }
      const requestedEndCol = colLettersToIndex(mapping.rangeValue);
      if (requestedEndCol === null) {
        throw new Error(
          `mapping \`${mapping.key}\`: invalid column letters "${mapping.rangeValue}"`,
        );
      }
      if (start >= grid.colCount) {
        return { ranges: [], steps: [], truncated: true, mergedHeaderAdjusted };
      }
      if (requestedEndCol >= grid.colCount) {
        truncated = true;
      }
      const clampedEndCol = Math.min(requestedEndCol, grid.colCount - 1);
      for (let c = start; c <= clampedEndCol; c += 1) {
        if (skipBlank && isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          continue;
        }
        steps.push(c);
      }
    } else if (mapping.rangeType === "limiter") {
      if (typeof mapping.rangeValue !== "number" || !Number.isInteger(mapping.rangeValue)) {
        throw new Error(`mapping \`${mapping.key}\`: expected positive integer for limiter`);
      }
      const endCol = Math.min(start + mapping.rangeValue - 1, grid.colCount - 1);
      for (let c = start; c <= endCol; c += 1) {
        if (skipBlank && isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          continue;
        }
        steps.push(c);
      }
    } else if (mapping.rangeType === "untilBlank") {
      for (let c = start; c < grid.colCount; c += 1) {
        if (isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          break;
        }
        steps.push(c);
      }
    } else if (mapping.rangeType === "untilValue") {
      if (typeof mapping.rangeValue !== "string") {
        throw new Error(`mapping \`${mapping.key}\`: expected string for untilValue`);
      }
      const targetLower = (trim ? mapping.rangeValue.trim() : mapping.rangeValue).toLowerCase();
      for (let c = start; c < grid.colCount; c += 1) {
        if (colSpanMatchesValue(grid, c, minRow, maxRow, targetLower, trim)) {
          break;
        }
        if (skipBlank && isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          continue;
        }
        steps.push(c);
      }
    }

    const visibleRows = getVisibleRowsInSpan(grid, minRow, maxRow, skipHiddenRows);
    const ranges: CellRange[] = [];
    for (const colRun of buildContiguousColRuns(steps)) {
      ranges.push(...buildContiguousRowRanges(visibleRows, colRun.start, colRun.end));
    }

    return { ranges, steps, truncated, mergedHeaderAdjusted };
  }

  // direction === "left"
  const minRow = header.range.start.row;
  const maxRow = header.range.end.row;
  const steps: number[] = [];
  let truncated = false;

  if (mapping.rangeType === "cellRange") {
    if (typeof mapping.rangeValue !== "string") {
      throw new Error(`mapping \`${mapping.key}\`: expected column letters for cellRange left`);
    }
    const requestedEndCol = colLettersToIndex(mapping.rangeValue);
    if (requestedEndCol === null) {
      throw new Error(`mapping \`${mapping.key}\`: invalid column letters "${mapping.rangeValue}"`);
    }
    if (start < 0 || grid.colCount === 0) {
      return { ranges: [], steps: [], truncated: true, mergedHeaderAdjusted };
    }
    if (start >= grid.colCount) {
      truncated = true;
    }
    const effectiveStart = Math.min(start, grid.colCount - 1);
    for (let c = effectiveStart; c >= requestedEndCol; c -= 1) {
      if (skipBlank && isColSpanBlank(grid, c, minRow, maxRow, trim)) {
        continue;
      }
      steps.push(c);
    }
  } else if (mapping.rangeType === "limiter") {
    if (typeof mapping.rangeValue !== "number" || !Number.isInteger(mapping.rangeValue)) {
      throw new Error(`mapping \`${mapping.key}\`: expected positive integer for limiter`);
    }
    if (start >= 0 && grid.colCount > 0) {
      const effectiveStart = Math.min(start, grid.colCount - 1);
      const endCol = Math.max(0, effectiveStart - mapping.rangeValue + 1);
      for (let c = effectiveStart; c >= endCol; c -= 1) {
        if (skipBlank && isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          continue;
        }
        steps.push(c);
      }
    }
  } else if (mapping.rangeType === "untilBlank") {
    if (start >= 0 && start < grid.colCount) {
      for (let c = start; c >= 0; c -= 1) {
        if (isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          break;
        }
        steps.push(c);
      }
    }
  } else if (mapping.rangeType === "untilValue") {
    if (typeof mapping.rangeValue !== "string") {
      throw new Error(`mapping \`${mapping.key}\`: expected string for untilValue`);
    }
    if (start >= 0 && grid.colCount > 0) {
      const targetLower = (trim ? mapping.rangeValue.trim() : mapping.rangeValue).toLowerCase();
      const effectiveStart = Math.min(start, grid.colCount - 1);
      for (let c = effectiveStart; c >= 0; c -= 1) {
        if (colSpanMatchesValue(grid, c, minRow, maxRow, targetLower, trim)) {
          break;
        }
        if (skipBlank && isColSpanBlank(grid, c, minRow, maxRow, trim)) {
          continue;
        }
        steps.push(c);
      }
    }
  }

  const visibleRows = getVisibleRowsInSpan(grid, minRow, maxRow, skipHiddenRows);
  const ranges: CellRange[] = [];
  for (const colRun of buildContiguousColRuns(steps)) {
    ranges.push(...buildContiguousRowRanges(visibleRows, colRun.start, colRun.end));
  }

  return { ranges, steps, truncated, mergedHeaderAdjusted };
}
