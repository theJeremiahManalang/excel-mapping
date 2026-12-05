import { LimitExceededError } from "../errors.js";
import { sheetJsAdapter } from "./sheetjs.js";
import {
  DEFAULT_PARSE_LIMITS,
  type ParseLimits,
  type ParseWorkbookOptions,
  type ParsedWorkbook,
  type ResolvedParseLimits,
} from "./types.js";

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
  if (input instanceof Uint8Array) {
    return input;
  }
  return new Uint8Array(input);
}

export function resolveParseLimits(limits?: ParseLimits): ResolvedParseLimits {
  return {
    maxFileBytes: limits?.maxFileBytes ?? DEFAULT_PARSE_LIMITS.maxFileBytes,
    maxRows: limits?.maxRows ?? DEFAULT_PARSE_LIMITS.maxRows,
    maxCells: limits?.maxCells ?? DEFAULT_PARSE_LIMITS.maxCells,
  };
}

/**
 * Parses a spreadsheet binary (ArrayBuffer or Uint8Array) into a parser-agnostic
 * ParsedWorkbook handle with lazy sheet-to-Grid conversion and upfront safety limits.
 */
export function parseWorkbook(
  input: ArrayBuffer | Uint8Array,
  options?: ParseWorkbookOptions,
): ParsedWorkbook {
  const bytes = toUint8Array(input);
  const limits = resolveParseLimits(options?.limits);

  if (bytes.byteLength > limits.maxFileBytes) {
    throw new LimitExceededError("maxFileBytes", bytes.byteLength, limits.maxFileBytes);
  }

  const adapter = options?.adapter ?? sheetJsAdapter;
  return adapter.parse(bytes, limits);
}
