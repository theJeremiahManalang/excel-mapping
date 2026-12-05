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
  RangeTypeSchema,
  HeaderRangeSchema,
  MappingRuleSchema,
  SheetSelectorSchema,
  MappingConfigSchema,
} from "./schema.js";

export { getMappingConfigJsonSchema, mappingConfigJsonSchema } from "./jsonSchema.js";

export { validateConfig } from "./validate.js";

export type {
  Direction,
  Occurrence,
  RangeType,
  HeaderRange,
  MappingRule,
  MappingConfig,
  ValidationIssue,
  ValidationResult,
} from "./types.js";
