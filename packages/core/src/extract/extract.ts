import { parseWorkbook } from "../adapters/parseWorkbook.js";
import {
  ExcelMappingError,
  InvalidConfigError,
  PrimaryKeyValidationError,
  StrictModeError,
  UnsupportedFileError,
  type MissingPrimaryColumn,
} from "../errors.js";
import { colLettersToIndex, indexToColLetters } from "../grid/a1.js";
import type { CellAddress, Grid, GridReadOptions } from "../grid/types.js";
import { resolveDataRange } from "../resolve/resolveDataRange.js";
import { resolveHeaderRange } from "../resolve/resolveHeaderRange.js";
import type { ColumnField, MappingConfig, MappingRule } from "../spec/types.js";
import { validateConfig } from "../spec/validate.js";
import { extractHeaderColumns, getVisibleContinuousHeaderCells } from "./columns.js";
import type { ExtractFromGridOptions, ExtractOptions, ExtractResult, Warning } from "./types.js";

function resolveSheetName(
  sheets: readonly string[],
  selector: string | number | null | undefined,
): string {
  if (selector === null || selector === undefined) {
    const first = sheets[0];
    if (first === undefined) {
      throw new UnsupportedFileError("Workbook contains no sheets");
    }
    return first;
  }

  if (typeof selector === "number") {
    const found = sheets[selector];
    if (found === undefined) {
      throw new UnsupportedFileError(
        `Sheet index ${String(selector)} is out of bounds. Workbook has ${String(sheets.length)} sheet(s): ${sheets.join(", ")}`,
      );
    }
    return found;
  }

  if (!sheets.includes(selector)) {
    throw new UnsupportedFileError(
      `Sheet "${selector}" not found. Available sheets: ${sheets.join(", ")}`,
    );
  }
  return selector;
}

function setSafeProperty(target: Record<string, unknown>, key: string, value: unknown): void {
  Object.defineProperty(target, key, {
    value,
    enumerable: true,
    writable: true,
    configurable: true,
  });
}

function checkHeaderDrift(
  mapping: MappingRule,
  headerTexts: readonly string[],
  trim: boolean,
  warnings: Warning[],
): void {
  const expected = mapping.expectedHeaderText;
  if (!expected) {
    return;
  }

  const normalizedExpected = trim ? expected.map((text) => text.trim()) : [...expected];
  const mismatchedIndices: number[] = [];
  for (let i = 0; i < normalizedExpected.length; i += 1) {
    if (normalizedExpected[i] !== headerTexts[i]) {
      mismatchedIndices.push(i);
    }
  }

  if (mismatchedIndices.length > 0) {
    warnings.push({
      code: "HEADER_MISMATCH",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: header text drifted from expected [${normalizedExpected.join(", ")}] to [${headerTexts.join(", ")}]`,
      details: {
        expected: normalizedExpected,
        found: [...headerTexts],
        mismatchedIndices,
      },
    });
  }
}

function buildHeaderKeys(headerTexts: readonly string[]): readonly (string | null)[] {
  const used = new Set<string>();
  return headerTexts.map((rawText) => {
    const label = rawText.trim();
    if (label.length === 0) {
      return null;
    }
    if (!used.has(label)) {
      used.add(label);
      return label;
    }
    let suffix = 2;
    let candidate = `${label}_${String(suffix)}`;
    while (used.has(candidate)) {
      suffix += 1;
      candidate = `${label}_${String(suffix)}`;
    }
    used.add(candidate);
    return candidate;
  });
}

function extractSingle(
  grid: Grid,
  mapping: MappingRule,
  readOptions: GridReadOptions,
  skipHiddenRows: boolean,
  warnings: Warning[],
): unknown {
  const trim = readOptions.trim ?? true;
  const header = resolveHeaderRange(grid, mapping, { trim, skipHiddenRows });
  if (header.range === null) {
    warnings.push({
      code: "HEADER_NOT_FOUND",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: search value "${String(mapping.rangeValue ?? "")}" was not found when scanning from ${String(mapping.rangeType)}`,
      details: {
        rangeType: mapping.rangeType,
        searchValue: mapping.rangeValue,
      },
    });
    return null;
  }

  const headerTexts = header.cells.map((cell) => grid.getText(cell.row, cell.col, { trim }));
  checkHeaderDrift(mapping, headerTexts, trim, warnings);

  const resolved = resolveDataRange(grid, mapping, { trim, skipHiddenRows });
  if (resolved.mergedHeaderAdjusted) {
    warnings.push({
      code: "MERGED_CELL_ADJUSTED",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: data start shifted past merged header cell`,
    });
  }
  if (resolved.truncated) {
    warnings.push({
      code: "RANGE_TRUNCATED",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: target cell lies outside sheet bounds`,
    });
  }

  const targetRange = resolved.ranges[0];
  if (!targetRange) {
    warnings.push({
      code: "EMPTY_RESULT",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: no data cell found`,
    });
    return null;
  }

  const value = grid.getValue(targetRange.start.row, targetRange.start.col, readOptions);
  if (grid.isBlank(targetRange.start.row, targetRange.start.col, readOptions)) {
    warnings.push({
      code: "EMPTY_RESULT",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: target cell is blank`,
    });
  }
  return value;
}

interface ColumnBinding {
  readonly key: string;
  readonly index: number | null;
  readonly cell: CellAddress | null;
}

function escapeRegexChars(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * Matches a normalized (trimmed, lowercased) header cell text against a normalized label pattern.
 * Supports exact matches and SQL-style `%` wildcards.
 * Returns specificity: `Infinity` for exact match, non-`%` literal length for wildcard match, or `-1` if no match.
 */
function matchLabelSpecificity(cellTextLower: string, patternLower: string): number {
  if (!patternLower.includes("%")) {
    return cellTextLower === patternLower ? Number.POSITIVE_INFINITY : -1;
  }
  const regexStr = `^${patternLower.split("%").map(escapeRegexChars).join(".*")}$`;
  const regex = new RegExp(regexStr);
  if (!regex.test(cellTextLower)) {
    return -1;
  }
  return patternLower.replace(/%/g, "").length;
}

function matchBestLabelSpecificity(cellTextLower: string, normalizedLabels: readonly string[]): number {
  let best = -1;
  for (const pattern of normalizedLabels) {
    const score = matchLabelSpecificity(cellTextLower, pattern);
    if (score > best) {
      best = score;
    }
  }
  return best;
}

function parsePositionIndex(position: string, direction: MappingRule["direction"]): number | null {
  const trimmed = position.trim();
  if (direction === "below") {
    return colLettersToIndex(trimmed);
  }
  if (!/^[1-9]\d*$/.test(trimmed)) {
    return null;
  }
  return Number.parseInt(trimmed, 10) - 1;
}

function resolvePositionalBindings(
  grid: Grid,
  mapping: MappingRule,
  headerCells: readonly CellAddress[],
): readonly ColumnBinding[] {
  const direction = mapping.direction;
  if (direction === "above") {
    return [];
  }

  const columns: readonly ColumnField[] =
    mapping.columns !== undefined && mapping.columns !== null
      ? mapping.columns
      : mapping.header !== null
        ? extractHeaderColumns(grid, mapping.header, direction, { hasHeader: false })
        : [];

  const anchorRow = headerCells[0]?.row ?? 0;
  const anchorCol = headerCells[0]?.col ?? 0;
  const bindings: ColumnBinding[] = [];

  for (let i = 0; i < columns.length; i += 1) {
    const colDef = columns[i];
    if (!colDef) continue;

    let index: number | null = null;
    if (colDef.position !== undefined && colDef.position !== null) {
      index = parsePositionIndex(colDef.position, direction);
    } else {
      const fallbackCell = headerCells[i];
      if (fallbackCell !== undefined) {
        index = direction === "below" ? fallbackCell.col : fallbackCell.row;
      }
    }

    const cell: CellAddress | null =
      index !== null
        ? direction === "below"
          ? { row: anchorRow, col: index }
          : { row: index, col: anchorCol }
        : null;

    bindings.push({ key: colDef.key, index, cell });
  }

  return bindings;
}

function resolveColumnBindings(
  mapping: MappingRule,
  visibleCells: readonly CellAddress[],
  visibleTexts: readonly string[],
  columns: readonly ColumnField[],
  warnings: Warning[],
): readonly ColumnBinding[] {
  const usedCellIndices = new Set<number>();
  const normalizedCellTexts = visibleTexts.map((t) => t.trim().toLowerCase());
  const bindings: ColumnBinding[] = [];
  const isBelow = mapping.direction === "below";

  for (let colIdx = 0; colIdx < columns.length; colIdx += 1) {
    const colDef = columns[colIdx];
    if (!colDef) continue;

    const normalizedLabels = colDef.labels
      .map((l) => l.trim().toLowerCase())
      .filter((l) => l.length > 0);

    if (normalizedLabels.length === 0) {
      const positionalCell =
        !usedCellIndices.has(colIdx) && colIdx < visibleCells.length
          ? (visibleCells[colIdx] ?? null)
          : null;
      if (positionalCell !== null) {
        usedCellIndices.add(colIdx);
      }
      bindings.push({
        key: colDef.key,
        index: positionalCell !== null ? (isBelow ? positionalCell.col : positionalCell.row) : null,
        cell: positionalCell,
      });
      continue;
    }

    // Exact match first, then most-specific % wildcard match
    let matchedIndex = -1;
    let bestScore = -1;
    for (let i = 0; i < normalizedCellTexts.length; i += 1) {
      if (usedCellIndices.has(i)) continue;
      const cellText = normalizedCellTexts[i];
      if (cellText === undefined) continue;
      const score = matchBestLabelSpecificity(cellText, normalizedLabels);
      if (score > bestScore) {
        bestScore = score;
        matchedIndex = i;
        if (score === Number.POSITIVE_INFINITY) {
          break;
        }
      }
    }

    if (matchedIndex >= 0) {
      usedCellIndices.add(matchedIndex);
      const cell = visibleCells[matchedIndex] ?? null;
      bindings.push({
        key: colDef.key,
        index: cell !== null ? (isBelow ? cell.col : cell.row) : null,
        cell,
      });
    } else {
      warnings.push({
        code: "HEADER_MISMATCH",
        mappingKey: mapping.key,
        message: `mapping \`${mapping.key}\`: column \`${colDef.key}\` expected header matching [${colDef.labels.join(", ")}] but found [${visibleTexts.join(", ")}]`,
        details: {
          columnKey: colDef.key,
          expectedLabels: [...colDef.labels],
          found: [...visibleTexts],
        },
      });
      bindings.push({ key: colDef.key, index: null, cell: null });
    }
  }

  return bindings;
}

function validatePrimaryKey(
  grid: Grid,
  primaryRule: MappingRule,
  trim: boolean,
  skipHiddenRows: boolean,
): void {
  const header = resolveHeaderRange(grid, primaryRule, { trim, skipHiddenRows });
  const visibleCells = getVisibleContinuousHeaderCells(grid, header.cells, primaryRule.direction);
  const visibleTexts = visibleCells.map((cell) =>
    grid.getText(cell.row, cell.col, { trim }).toLowerCase(),
  );

  const missing: MissingPrimaryColumn[] = [];

  if (primaryRule.columns !== undefined && primaryRule.columns !== null && primaryRule.columns.length > 0) {
    for (const colDef of primaryRule.columns) {
      const normalizedLabels = colDef.labels
        .map((l) => l.trim().toLowerCase())
        .filter((l) => l.length > 0);
      if (normalizedLabels.length === 0) continue;

      const found = visibleTexts.some((text) => matchBestLabelSpecificity(text, normalizedLabels) >= 0);
      if (!found) {
        missing.push({ key: colDef.key, labels: [...colDef.labels] });
      }
    }
  } else if (
    primaryRule.expectedHeaderText !== undefined &&
    primaryRule.expectedHeaderText !== null &&
    primaryRule.expectedHeaderText.length > 0
  ) {
    for (let i = 0; i < primaryRule.expectedHeaderText.length; i += 1) {
      const expected = (primaryRule.expectedHeaderText[i] ?? "").trim();
      if (expected.length === 0) continue;
      const found = visibleTexts.some(
        (text) => matchLabelSpecificity(text, expected.toLowerCase()) >= 0,
      );
      if (!found) {
        missing.push({ key: `header_${String(i + 1)}`, labels: [expected] });
      }
    }
  }

  if (missing.length > 0) {
    throw new PrimaryKeyValidationError(primaryRule.key, missing);
  }
}

function mergeConnectedHeaders(
  parentRule: MappingRule,
  parentBindings: readonly ColumnBinding[],
  grid: Grid,
  connectedChildren: readonly MappingRule[],
  trim: boolean,
  skipHiddenRows: boolean,
): readonly ColumnBinding[] {
  if (connectedChildren.length === 0) {
    return parentBindings;
  }

  const merged: ColumnBinding[] = [...parentBindings];
  const usedKeys = new Set<string>(parentBindings.map((b) => b.key));
  const usedIndices = new Set<number>(
    parentBindings.map((b) => b.index).filter((idx): idx is number => idx !== null),
  );

  for (const child of connectedChildren) {
    const childHeader = resolveHeaderRange(grid, child, { trim, skipHiddenRows });
    const childBindings = resolvePositionalBindings(grid, child, childHeader.cells);
    for (const binding of childBindings) {
      if (usedKeys.has(binding.key)) {
        throw new ExcelMappingError(
          "DUPLICATE_CONNECTED_HEADER",
          `Connected mapping \`${child.key}\` defines duplicate key \`${binding.key}\` already present in parent \`${parentRule.key}\``,
        );
      }
      if (binding.index !== null && usedIndices.has(binding.index)) {
        const posLabel =
          parentRule.direction === "below"
            ? indexToColLetters(binding.index)
            : String(binding.index + 1);
        throw new ExcelMappingError(
          "DUPLICATE_CONNECTED_HEADER",
          `Connected mapping \`${child.key}\` overlaps position \`${posLabel}\` already mapped in parent \`${parentRule.key}\``,
        );
      }
      usedKeys.add(binding.key);
      if (binding.index !== null) {
        usedIndices.add(binding.index);
      }
      merged.push(binding);
    }
  }

  // Sort merged headers by Excel column/row index (ksort)
  return merged.sort((a, b) => {
    if (a.index === null && b.index === null) return 0;
    if (a.index === null) return 1;
    if (b.index === null) return -1;
    return a.index - b.index;
  });
}

function extractContinuous(
  grid: Grid,
  mapping: MappingRule,
  connectedChildren: readonly MappingRule[],
  readOptions: GridReadOptions,
  skipHiddenRows: boolean,
  allowedColumns: ReadonlySet<string> | null,
  warnings: Warning[],
): Record<string, unknown>[] {
  const trim = readOptions.trim ?? true;
  const hasHeader = mapping.hasHeader ?? true;
  const header = resolveHeaderRange(grid, mapping, { trim, skipHiddenRows });
  if (hasHeader) {
    const headerTexts = header.cells.map((cell) => grid.getText(cell.row, cell.col, { trim }));
    checkHeaderDrift(mapping, headerTexts, trim, warnings);
  }

  const resolved = resolveDataRange(grid, mapping, { trim, skipHiddenRows });
  if (resolved.mergedHeaderAdjusted) {
    warnings.push({
      code: "MERGED_CELL_ADJUSTED",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: data start shifted past merged header region`,
    });
  }
  if (resolved.truncated) {
    warnings.push({
      code: "RANGE_TRUNCATED",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: configured range extended past sheet bounds and was truncated`,
    });
  }

  let bindings: readonly ColumnBinding[];
  if (!hasHeader) {
    bindings = [...resolvePositionalBindings(grid, mapping, header.cells)].sort((a, b) => {
      if (a.index === null && b.index === null) return 0;
      if (a.index === null) return 1;
      if (b.index === null) return -1;
      return a.index - b.index;
    });
  } else {
    const visibleCells = getVisibleContinuousHeaderCells(grid, header.cells, mapping.direction);
    const visibleTexts = visibleCells.map((cell) => grid.getText(cell.row, cell.col, { trim }));
    const isBelow = mapping.direction === "below";

    const parentBindings: readonly ColumnBinding[] =
      mapping.columns !== undefined && mapping.columns !== null
        ? resolveColumnBindings(mapping, visibleCells, visibleTexts, mapping.columns, warnings)
        : buildHeaderKeys(visibleTexts).flatMap((key, i) => {
            const cell = visibleCells[i];
            if (key === null || cell === undefined) {
              return [];
            }
            return [{ key, index: isBelow ? cell.col : cell.row, cell }];
          });

    bindings = mergeConnectedHeaders(
      mapping,
      parentBindings,
      grid,
      connectedChildren,
      trim,
      skipHiddenRows,
    );
  }

  const activeBindings =
    allowedColumns !== null ? bindings.filter((b) => allowedColumns.has(b.key)) : bindings;

  const records: Record<string, unknown>[] = [];

  if (mapping.direction === "below") {
    for (const rowIndex of resolved.steps) {
      if (skipHiddenRows && grid.hiddenRows.has(rowIndex)) {
        continue;
      }
      const record: Record<string, unknown> = {};
      for (const { key, cell } of activeBindings) {
        setSafeProperty(
          record,
          key,
          cell !== null ? grid.getValue(rowIndex, cell.col, readOptions) : null,
        );
      }
      records.push(record);
    }
  } else {
    // right or left: each step is a column index in reading order
    for (const colIndex of resolved.steps) {
      const record: Record<string, unknown> = {};
      for (const { key, cell } of activeBindings) {
        if (cell !== null && skipHiddenRows && grid.hiddenRows.has(cell.row)) {
          continue;
        }
        setSafeProperty(
          record,
          key,
          cell !== null ? grid.getValue(cell.row, colIndex, readOptions) : null,
        );
      }
      records.push(record);
    }
  }

  if (mapping.rangeType === "limiter") {
    while (records.length > 0) {
      const last = records[records.length - 1]!;
      const allBlank = Object.values(last).every(
        (v) => v === null || v === undefined || (typeof v === "string" && v.trim().length === 0),
      );
      if (allBlank) {
        records.pop();
      } else {
        break;
      }
    }
  }

  if (records.length === 0) {
    warnings.push({
      code: "EMPTY_RESULT",
      mappingKey: mapping.key,
      message: `mapping \`${mapping.key}\`: extracted 0 records`,
    });
  }

  return records;
}

function extractFromValidatedGrid(
  grid: Grid,
  validConfig: MappingConfig,
  options?: ExtractFromGridOptions,
): ExtractResult {
  const readOptions: GridReadOptions = {
    valueMode: options?.valueMode ?? "formatted",
    trim: options?.trim ?? true,
  };
  const skipHiddenRows = options?.skipHiddenRows ?? false;
  const trim = readOptions.trim ?? true;

  // Group connected children by parentKey
  const childrenByParent = new Map<string, MappingRule[]>();
  const ruleByKey = new Map<string, MappingRule>();
  for (const mapping of validConfig.mappings) {
    ruleByKey.set(mapping.key, mapping);
    if (mapping.parentKey !== undefined && mapping.parentKey !== null) {
      const list = childrenByParent.get(mapping.parentKey) ?? [];
      list.push(mapping);
      childrenByParent.set(mapping.parentKey, list);
    }
  }

  // Primary key validation before extracting any mappings
  const primaryRule = validConfig.mappings.find((m) => m.primary === true);
  if (primaryRule) {
    validatePrimaryKey(grid, primaryRule, trim, skipHiddenRows);
  }

  // Resolve mappingKey filter
  let targetMappings: readonly MappingRule[];
  const requestedKeys = options?.mappingKey;
  if (
    requestedKeys === undefined ||
    requestedKeys === "*" ||
    requestedKeys === "" ||
    (Array.isArray(requestedKeys) && (requestedKeys.length === 0 || requestedKeys.includes("*")))
  ) {
    targetMappings = validConfig.mappings.filter(
      (m) => m.parentKey === undefined || m.parentKey === null,
    );
  } else {
    const keyList = Array.isArray(requestedKeys) ? requestedKeys : [requestedKeys];
    const resolved: MappingRule[] = [];
    for (const key of keyList) {
      const found = ruleByKey.get(key);
      if (!found) {
        throw new ExcelMappingError("MAPPING_NOT_FOUND", `Mapping \`${key}\` not found in config`);
      }
      if (found.parentKey !== undefined && found.parentKey !== null) {
        throw new ExcelMappingError(
          "CONNECTED_MAPPING_DIRECT_CALL",
          `Mapping \`${key}\` is connected to parent \`${found.parentKey}\` and cannot be extracted directly; extract \`${found.parentKey}\` instead`,
        );
      }
      resolved.push(found);
    }
    targetMappings = resolved;
  }

  // Resolve columns filter
  const rawColumns = options?.columns;
  const allowedColumns: ReadonlySet<string> | null =
    rawColumns !== undefined && rawColumns.length > 0 && !rawColumns.includes("*")
      ? new Set(rawColumns)
      : null;

  if (allowedColumns !== null && targetMappings.some((m) => m.occurrence === "single")) {
    throw new ExcelMappingError(
      "INVALID_COLUMN_FILTER",
      "Column filtering is not supported for single occurrence mappings",
    );
  }

  const warnings: Warning[] = [];
  const fields: Record<string, unknown> = {};

  for (const mapping of targetMappings) {
    if (mapping.occurrence === "single") {
      setSafeProperty(
        fields,
        mapping.key,
        extractSingle(grid, mapping, readOptions, skipHiddenRows, warnings),
      );
    } else {
      const connectedChildren = childrenByParent.get(mapping.key) ?? [];
      setSafeProperty(
        fields,
        mapping.key,
        extractContinuous(
          grid,
          mapping,
          connectedChildren,
          readOptions,
          skipHiddenRows,
          allowedColumns,
          warnings,
        ),
      );
    }
  }

  if (options?.strict === true && warnings.length > 0) {
    throw new StrictModeError(warnings);
  }

  return {
    fields,
    warnings,
    meta: {
      sheet: options?.sheetName ?? "",
      rowsRead: grid.rowCount,
      specVersion: validConfig.specVersion,
    },
  };
}

/**
 * Extracts structured JSON data directly from an already-parsed Grid.
 * Useful for browser designers previewing ranges without re-parsing files.
 */
export function extractFromGrid(
  grid: Grid,
  config: MappingConfig,
  options?: ExtractFromGridOptions,
): ExtractResult {
  const validation = validateConfig(config);
  if (!validation.ok) {
    throw new InvalidConfigError(validation.errors);
  }
  return extractFromValidatedGrid(grid, validation.value, options);
}

/**
 * Extracts structured JSON data from an Excel/CSV file buffer according to a
 * declarative MappingConfig.
 */
export function extract(
  input: ArrayBuffer | Uint8Array,
  config: MappingConfig,
  options?: ExtractOptions,
): Promise<ExtractResult> {
  try {
    const validation = validateConfig(config);
    if (!validation.ok) {
      return Promise.reject(new InvalidConfigError(validation.errors));
    }
    const validConfig = validation.value;

    const workbook = parseWorkbook(input, {
      limits: options?.limits,
      adapter: options?.adapter,
    });

    const sheetSelector = options?.sheet !== undefined ? options.sheet : validConfig.sheet;
    const sheetName = resolveSheetName(workbook.sheets, sheetSelector);
    const grid = workbook.grid(sheetName);

    const result = extractFromValidatedGrid(grid, validConfig, {
      sheetName,
      valueMode: options?.valueMode,
      trim: options?.trim,
      skipHiddenRows: options?.skipHiddenRows,
      strict: options?.strict,
      mappingKey: options?.mappingKey,
      columns: options?.columns,
    });

    return Promise.resolve(result);
  } catch (err) {
    return Promise.reject(err instanceof Error ? err : new Error(String(err)));
  }
}
