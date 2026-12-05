import { readFile, stat } from "node:fs/promises";
import {
  LimitExceededError,
  extract,
  parseWorkbook,
  resolveParseLimits,
  type ExtractOptions,
  type ExtractResult,
  type MappingConfig,
  type ParseWorkbookOptions,
  type ParsedWorkbook,
} from "../index.js";

export * from "../index.js";

async function readFileWithinLimit(filePath: string, maxFileBytes: number): Promise<Uint8Array> {
  const info = await stat(filePath);
  if (info.size > maxFileBytes) {
    throw new LimitExceededError("maxFileBytes", info.size, maxFileBytes);
  }
  const buffer = await readFile(filePath);
  return new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
}

/**
 * Node-only helper: parses a spreadsheet file from disk with upfront file-size
 * limit enforcement (via `fs.stat` before reading bytes into memory).
 */
export async function parseWorkbookFromPath(
  filePath: string,
  options?: ParseWorkbookOptions,
): Promise<ParsedWorkbook> {
  const limits = resolveParseLimits(options?.limits);
  const bytes = await readFileWithinLimit(filePath, limits.maxFileBytes);
  return parseWorkbook(bytes, options);
}

/**
 * Node-only helper: reads a spreadsheet file from disk and extracts data using
 * the provided MappingConfig. Enforces `maxFileBytes` before reading the file.
 */
export async function extractFromPath(
  filePath: string,
  config: MappingConfig,
  options?: ExtractOptions,
): Promise<ExtractResult> {
  const limits = resolveParseLimits(options?.limits);
  const bytes = await readFileWithinLimit(filePath, limits.maxFileBytes);
  return extract(bytes, config, options);
}
