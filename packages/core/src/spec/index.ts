export {
  SPEC_VERSION,
  SUPPORTED_SPEC_VERSIONS,
  isSupportedSpecVersion,
  type SupportedSpecVersion,
} from "./version.js";

export { KEY_PATTERN, suggestKey, isValidKey } from "./suggestKey.js";

export {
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
} from "./schema.js";

export { getMappingConfigJsonSchema, mappingConfigJsonSchema } from "./jsonSchema.js";

export { validateConfig } from "./validate.js";

export type {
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
} from "./types.js";
