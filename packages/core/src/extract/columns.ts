import { indexToColLetters, parseCellAddress } from "../grid/a1.js";
import type { CellAddress, Grid } from "../grid/types.js";
import { suggestKey } from "../spec/suggestKey.js";
import type { ColumnField, Direction, HeaderRange } from "../spec/types.js";

/**
 * Filters out merged-hidden header cells along the header's primary axis:
 * - For `below` (horizontal header row): skips cells where `merge.start.col !== cell.col`.
 * - For `left` / `right` (vertical header column): skips cells where `merge.start.row !== cell.row`.
 */
export function getVisibleContinuousHeaderCells(
  grid: Grid,
  cells: readonly CellAddress[],
  direction: Direction,
): CellAddress[] {
  const visible: CellAddress[] = [];
  for (const cell of cells) {
    const merge = grid.getMergeAt(cell.row, cell.col);
    if (merge !== null) {
      const isHiddenAlongAxis =
        direction === "below" ? merge.start.col !== cell.col : merge.start.row !== cell.row;
      if (isHiddenAlongAxis) {
        continue;
      }
    }
    visible.push(cell);
  }
  return visible;
}

export interface ExtractHeaderColumnsOptions {
  readonly trim?: boolean | undefined;
  readonly hasHeader?: boolean | undefined;
}

/**
 * Extracts default `ColumnField` definitions from a continuous header or start range.
 *
 * - When `hasHeader` is `true` (default): skips merged-hidden cells along the header axis
 *   and generates keys via `suggestKey(label)` with column-letter / `row_<n>` fallbacks.
 * - When `hasHeader` is `false` (headerless): includes all cells in the start range
 *   (including blank cells) and generates positional columns using the `a_row_value`
 *   (`below`) or `row_1_value` (`right` / `left`) convention with `position` set and `labels: []`.
 */
export function extractHeaderColumns(
  grid: Grid,
  header: HeaderRange,
  direction: Exclude<Direction, "above">,
  options?: ExtractHeaderColumnsOptions,
): ColumnField[] {
  const start = parseCellAddress(header.start);
  const end = parseCellAddress(header.end);
  if (start === null || end === null) {
    return [];
  }

  const rawCells: CellAddress[] = [];
  if (direction === "below") {
    const minCol = Math.min(start.col, end.col);
    const maxCol = Math.max(start.col, end.col);
    for (let col = minCol; col <= maxCol; col += 1) {
      rawCells.push({ row: start.row, col });
    }
  } else {
    const minRow = Math.min(start.row, end.row);
    const maxRow = Math.max(start.row, end.row);
    for (let row = minRow; row <= maxRow; row += 1) {
      rawCells.push({ row, col: start.col });
    }
  }

  const hasHeader = options?.hasHeader ?? true;

  if (!hasHeader) {
    return rawCells.map((cell) => {
      if (direction === "below") {
        const colLetter = indexToColLetters(cell.col);
        return {
          key: `${colLetter.toLowerCase()}_row_value`,
          position: colLetter,
          labels: [],
        };
      }
      const rowNum = String(cell.row + 1);
      return {
        key: `row_${rowNum}_value`,
        position: rowNum,
        labels: [],
      };
    });
  }

  const visibleCells = getVisibleContinuousHeaderCells(grid, rawCells, direction);
  const trim = options?.trim ?? true;
  const usedKeys = new Set<string>();
  const columns: ColumnField[] = [];

  for (const cell of visibleCells) {
    const label = grid.getText(cell.row, cell.col, { trim });
    const baseKey =
      suggestKey(label) ||
      (direction === "below"
        ? indexToColLetters(cell.col).toLowerCase()
        : `row_${String(cell.row + 1)}`);

    let key = baseKey;
    if (usedKeys.has(key)) {
      let suffix = 2;
      while (usedKeys.has(`${baseKey}_${String(suffix)}`)) {
        suffix += 1;
      }
      key = `${baseKey}_${String(suffix)}`;
    }
    usedKeys.add(key);

    columns.push({
      key,
      labels: label.length > 0 ? [label] : [],
    });
  }

  return columns;
}
