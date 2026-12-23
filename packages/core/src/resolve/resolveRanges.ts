import type { Grid } from "../grid/types.js";
import type { MappingRule } from "../spec/types.js";
import { resolveDataRange } from "./resolveDataRange.js";
import { resolveHeaderRange } from "./resolveHeaderRange.js";
import type { ResolveOptions, ResolvedRanges } from "./types.js";

/**
 * Pure function returning plain CellRange arrays describing which cells
 * are header cells and which are data cells for a given mapping rule on a Grid.
 */
export function resolveRanges(
  grid: Grid,
  mapping: MappingRule,
  options?: ResolveOptions,
): ResolvedRanges {
  const isHeaderless = mapping.occurrence === "continuous" && mapping.hasHeader === false;
  const header = resolveHeaderRange(grid, mapping, options);
  const data = resolveDataRange(grid, mapping, options);
  return {
    header: isHeaderless ? [] : header.ranges,
    data: data.ranges,
  };
}
