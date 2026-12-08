import type { CellAddress, CellRange } from "../grid/types.js";

export interface ResolveOptions {
  readonly trim?: boolean | undefined;
  readonly skipHiddenRows?: boolean | undefined;
}

export interface ResolvedHeader {
  readonly range: CellRange | null;
  readonly ranges: readonly CellRange[];
  readonly cells: readonly CellAddress[];
}

export interface ResolvedDataRange {
  /** Normalized 0-based CellRange(s) for UI highlighting. Empty when no data cells exist. */
  readonly ranges: readonly CellRange[];
  /**
   * Ordered 0-based row indices (for direction "below") or column indices
   * (for direction "right" / "left") in extraction reading order.
   */
  readonly steps: readonly number[];
  /** True when an explicit range or single target extended beyond the grid bounds. */
  readonly truncated: boolean;
  /** True when a merged header region shifted the data start coordinate in direction. */
  readonly mergedHeaderAdjusted: boolean;
}

export interface ResolvedRanges {
  readonly header: readonly CellRange[];
  readonly data: readonly CellRange[];
}
