import type { ValidationIssue } from "./spec/types.js";
import type { Warning } from "./extract/types.js";

export type LimitKind = "maxFileBytes" | "maxRows" | "maxCells";

export class ExcelMappingError extends Error {
  readonly code: string;

  constructor(code: string, message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = "ExcelMappingError";
    this.code = code;
  }
}

export class InvalidConfigError extends ExcelMappingError {
  readonly issues: readonly ValidationIssue[];

  constructor(issues: readonly ValidationIssue[], message?: string) {
    const summary =
      message ??
      (issues.length > 0
        ? `Invalid mapping configuration: ${issues.map((i) => i.message).join("; ")}`
        : "Invalid mapping configuration");
    super("INVALID_CONFIG", summary);
    this.name = "InvalidConfigError";
    this.issues = issues;
  }
}

export class UnsupportedFileError extends ExcelMappingError {
  constructor(message: string, options?: ErrorOptions) {
    super("UNSUPPORTED_FILE", message, options);
    this.name = "UnsupportedFileError";
  }
}

export class LimitExceededError extends ExcelMappingError {
  readonly limit: LimitKind;
  readonly actual: number;
  readonly max: number;

  constructor(limit: LimitKind, actual: number, max: number) {
    super(
      "LIMIT_EXCEEDED",
      `Safety limit exceeded for ${limit}: ${String(actual)} exceeds maximum ${String(max)}`,
    );
    this.name = "LimitExceededError";
    this.limit = limit;
    this.actual = actual;
    this.max = max;
  }
}

export class StrictModeError extends ExcelMappingError {
  readonly warnings: readonly Warning[];

  constructor(warnings: readonly Warning[]) {
    const summary = warnings.map((w) => `[${w.code}] ${w.mappingKey}: ${w.message}`).join("; ");
    super("STRICT_MODE_VIOLATION", `Extraction failed in strict mode: ${summary}`);
    this.name = "StrictModeError";
    this.warnings = warnings;
  }
}

export interface MissingPrimaryColumn {
  readonly key: string;
  readonly labels: readonly string[];
}

export class PrimaryKeyValidationError extends ExcelMappingError {
  readonly mappingKey: string;
  readonly missingColumns: readonly MissingPrimaryColumn[];

  constructor(mappingKey: string, missingColumns: readonly MissingPrimaryColumn[]) {
    const summary = missingColumns
      .map((c) => `${c.key} (expected: ${c.labels.join(" | ")})`)
      .join(", ");
    super(
      "PRIMARY_KEY_VALIDATION_FAILED",
      `Wrong Excel file uploaded! Primary mapping \`${mappingKey}\` is missing required header(s): ${summary}`,
    );
    this.name = "PrimaryKeyValidationError";
    this.mappingKey = mappingKey;
    this.missingColumns = missingColumns;
  }
}
