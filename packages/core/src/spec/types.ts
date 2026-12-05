import type { SupportedSpecVersion } from "./version.js";

export type Direction = "below" | "right" | "left";

export type Occurrence = "single" | "continuous";

export type RangeType = "cellRange" | "limiter" | "untilValue" | "untilBlank";

export interface HeaderRange {
  readonly start: string;
  readonly end: string;
}

export interface MappingRule {
  readonly key: string;
  readonly direction: Direction;
  readonly occurrence: Occurrence;
  readonly header: HeaderRange;
  readonly rangeType: RangeType | null;
  readonly rangeValue: string | number | null;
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
