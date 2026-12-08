import { parseWorkbook } from "../adapters/parseWorkbook.js";
import { InvalidConfigError, StrictModeError, UnsupportedFileError } from "../errors.js";
import type { CellAddress, Grid, GridReadOptions } from "../grid/types.js";
import { resolveDataRange } from "../resolve/resolveDataRange.js";
import { resolveHeaderRange } from "../resolve/resolveHeaderRange.js";
import type { ColumnField, MappingConfig, MappingRule } from "../spec/types.js";
import { validateConfig } from "../spec/validate.js";
import { getVisibleContinuousHeaderCells } from "./columns.js";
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

function resolveColumnBindings(
  mapping: MappingRule,
  visibleCells: readonly CellAddress[],
  visibleTexts: readonly string[],
  columns: readonly ColumnField[],
  warnings: Warning[],
): readonly { readonly key: string; readonly cell: CellAddress | null }[] {
  const usedCellIndices = new Set<number>();
  const normalizedCellTexts = visibleTexts.map((t) => t.trim().toLowerCase());
  const bindings: { readonly key: string; readonly cell: CellAddress | null }[] = [];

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
      bindings.push({ key: colDef.key, cell: positionalCell });
      continue;
    }

    let matchedIndex = -1;
    for (let i = 0; i < normalizedCellTexts.length; i += 1) {
      if (usedCellIndices.has(i)) continue;
      const cellText = normalizedCellTexts[i];
      if (cellText !== undefined && normalizedLabels.includes(cellText)) {
        matchedIndex = i;
        break;
      }
    }

    if (matchedIndex >= 0) {
      usedCellIndices.add(matchedIndex);
      bindings.push({ key: colDef.key, cell: visibleCells[matchedIndex] ?? null });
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
      bindings.push({ key: colDef.key, cell: null });
    }
  }

  return bindings;
}

function extractContinuous(
  grid: Grid,
  mapping: MappingRule,
  readOptions: GridReadOptions,
  skipHiddenRows: boolean,
  warnings: Warning[],
): Record<string, unknown>[] {
  const trim = readOptions.trim ?? true;
  const header = resolveHeaderRange(grid, mapping, { trim, skipHiddenRows });
  const headerTexts = header.cells.map((cell) => grid.getText(cell.row, cell.col, { trim }));
  checkHeaderDrift(mapping, headerTexts, trim, warnings);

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

  const visibleCells = getVisibleContinuousHeaderCells(grid, header.cells, mapping.direction);
  const visibleTexts = visibleCells.map((cell) => grid.getText(cell.row, cell.col, { trim }));

  const bindings: readonly { readonly key: string; readonly cell: CellAddress | null }[] =
    mapping.columns !== undefined && mapping.columns !== null
      ? resolveColumnBindings(mapping, visibleCells, visibleTexts, mapping.columns, warnings)
      : buildHeaderKeys(visibleTexts).flatMap((key, i) => {
          const cell = visibleCells[i];
          if (key === null || cell === undefined) {
            return [];
          }
          return [{ key, cell }];
        });

  const records: Record<string, unknown>[] = [];

  if (mapping.direction === "below") {
    for (const rowIndex of resolved.steps) {
      if (skipHiddenRows && grid.hiddenRows.has(rowIndex)) {
        continue;
      }
      const record: Record<string, unknown> = {};
      for (const { key, cell } of bindings) {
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
      for (const { key, cell } of bindings) {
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
  const warnings: Warning[] = [];
  const fields: Record<string, unknown> = {};

  for (const mapping of validConfig.mappings) {
    if (mapping.occurrence === "single") {
      setSafeProperty(
        fields,
        mapping.key,
        extractSingle(grid, mapping, readOptions, skipHiddenRows, warnings),
      );
    } else {
      setSafeProperty(
        fields,
        mapping.key,
        extractContinuous(grid, mapping, readOptions, skipHiddenRows, warnings),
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
    });

    return Promise.resolve(result);
  } catch (err) {
    return Promise.reject(err instanceof Error ? err : new Error(String(err)));
  }
}
