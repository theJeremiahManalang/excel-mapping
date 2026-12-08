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
