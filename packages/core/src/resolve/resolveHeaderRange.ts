import { parseCellAddress } from "../grid/a1.js";
import type { CellAddress, CellRange, Grid } from "../grid/types.js";
import type { MappingRule } from "../spec/types.js";
import type { ResolvedHeader } from "./types.js";

/**
 * Resolves the header range and ordered header cell addresses for a mapping rule.
 */
export function resolveHeaderRange(_grid: Grid, mapping: MappingRule): ResolvedHeader {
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
