import type { SupportedSpecVersion } from "./version.js";

export type Direction = "above" | "below" | "right" | "left";

export type Occurrence = "single" | "continuous";

export type SingleRangeType = "exact" | "top" | "bottom";

export type ContinuousRangeType = "cellRange" | "limiter" | "untilValue" | "untilBlank";

export type RangeType = SingleRangeType | ContinuousRangeType;

export interface HeaderRange {
  readonly start: string;
  readonly end: string;
}

export interface ColumnField {
  readonly key: string;
  readonly labels: readonly string[];
  /**
   * Optional positional reference for headerless continuous mappings:
   * - `below`: uppercase column letters (e.g. `"A"`, `"B"`, `"AA"`).
   * - `right` / `left`: 1-based row number string (e.g. `"1"`, `"2"`).
   */
  readonly position?: string | null | undefined;
}

export interface MappingRule {
  readonly key: string;
  readonly direction: Direction;
  readonly occurrence: Occurrence;
  readonly header: HeaderRange | null;
  readonly rangeType: RangeType | null;
  readonly rangeValue: string | number | null;
  readonly columns?: readonly ColumnField[] | null | undefined;
  readonly expectedHeaderText?: readonly string[] | null | undefined;
  /** Continuous only (except `untilBlank`): skip blank rows/columns inside the active range. Defaults to `false`. */
  readonly skipBlank?: boolean | undefined;
  /** Continuous only: whether the mapping has a header row/column (`true`) or is headerless (`false`). Defaults to `true`. */
  readonly hasHeader?: boolean | undefined;
  /** Connected headerless continuous mapping: key of the parent headered continuous mapping to merge into. */
  readonly parentKey?: string | null | undefined;
  /** Headered top-level continuous mapping only: marks this mapping as the primary key validator for uploaded files. */
  readonly primary?: boolean | undefined;
}

export interface MappingConfig {
  readonly specVersion: SupportedSpecVersion;
  readonly sheet?: string | number | null | undefined;
  readonly mappings: readonly MappingRule[];
}

export interface ValidationIssue {
  readonly path: readonly (string | number)[];
  readonly code: string;
  readonly message: string;
  readonly mappingKey?: string;
}

export type ValidationResult =
  | { readonly ok: true; readonly value: MappingConfig }
  | { readonly ok: false; readonly errors: readonly ValidationIssue[] };
