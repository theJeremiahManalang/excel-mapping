export {
  ExcelMappingError,
  InvalidConfigError,
  UnsupportedFileError,
  LimitExceededError,
  StrictModeError,
  PrimaryKeyValidationError,
  type LimitKind,
  type MissingPrimaryColumn,
} from "./errors.js";

export {
  SPEC_VERSION,
  SUPPORTED_SPEC_VERSIONS,
  isSupportedSpecVersion,
  KEY_PATTERN,
  suggestKey,
  isValidKey,
  DirectionSchema,
  OccurrenceSchema,
  SingleRangeTypeSchema,
  ContinuousRangeTypeSchema,
  RangeTypeSchema,
  HeaderRangeSchema,
  ColumnFieldSchema,
  MappingRuleSchema,
  SheetSelectorSchema,
  MappingConfigSchema,
  getMappingConfigJsonSchema,
  mappingConfigJsonSchema,
  validateConfig,
} from "./spec/index.js";

export type {
  SupportedSpecVersion,
  Direction,
  Occurrence,
  SingleRangeType,
  ContinuousRangeType,
  RangeType,
  HeaderRange,
  ColumnField,
  MappingRule,
  MappingConfig,
  ValidationIssue,
  ValidationResult,
} from "./spec/index.js";

export {
  A1_REF_REGEX,
  COL_LETTERS_REGEX,
  MAX_EXCEL_COLUMN,
  MAX_EXCEL_ROW,
  colLettersToIndex,
  indexToColLetters,
  parseCellAddress,
  formatA1Ref,
  normalizeRange,
  parseRangeRef,
  formatRangeRef,
  createGrid,
  createGridFromArray,
} from "./grid/index.js";

export type {
  CellAddress,
  CellRange,
  CellValue,
  CellData,
  ValueMode,
  GridReadOptions,
  Grid,
  CreateGridOptions,
  CreateGridFromArrayOptions,
} from "./grid/index.js";

export { resolveHeaderRange, resolveDataRange, resolveRanges } from "./resolve/index.js";

export type {
  ResolveOptions,
  ResolvedHeader,
  ResolvedDataRange,
  ResolvedRanges,
} from "./resolve/index.js";

export {
  sheetJsAdapter,
  parseWorkbook,
  resolveParseLimits,
  DEFAULT_PARSE_LIMITS,
} from "./adapters/index.js";

export type {
  ParseLimits,
  ResolvedParseLimits,
  ParsedWorkbook,
  WorkbookAdapter,
  ParseWorkbookOptions,
} from "./adapters/index.js";

export { extract, extractFromGrid, extractHeaderColumns } from "./extract/index.js";

export type {
  WarningCode,
  Warning,
  ExtractFromGridOptions,
  ExtractOptions,
  ExtractMeta,
  ExtractResult,
} from "./extract/index.js";
