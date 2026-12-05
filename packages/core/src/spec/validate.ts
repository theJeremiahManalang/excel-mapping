import { MappingConfigSchema } from "./schema.js";
import type { ValidationIssue, ValidationResult } from "./types.js";

function extractMappingKey(config: unknown, path: readonly PropertyKey[]): string | undefined {
  if (path[0] !== "mappings" || typeof path[1] !== "number") {
    return undefined;
  }
  if (typeof config !== "object" || config === null || !("mappings" in config)) {
    return undefined;
  }
  const mappings = (config as { mappings?: unknown }).mappings;
  if (!Array.isArray(mappings)) {
    return undefined;
  }
  const entry: unknown = mappings[path[1]];
  if (typeof entry === "object" && entry !== null && "key" in entry) {
    const key = (entry as { key?: unknown }).key;
    if (typeof key === "string" && key.length > 0) {
      return key;
    }
  }
  return undefined;
}

/**
 * Validates an unknown value against the MappingConfig v1 specification.
 */
export function validateConfig(config: unknown): ValidationResult {
  const parsed = MappingConfigSchema.safeParse(config);
  if (parsed.success) {
    return {
      ok: true,
      value: parsed.data,
    };
  }

  const errors: ValidationIssue[] = parsed.error.issues.map((issue) => {
    const path = issue.path.filter(
      (segment): segment is string | number =>
        typeof segment === "string" || typeof segment === "number",
    );
    const mappingKey = extractMappingKey(config, issue.path);
    const base: ValidationIssue = {
      path,
      code: issue.code,
      message: issue.message,
    };
    if (mappingKey !== undefined) {
      return { ...base, mappingKey };
    }
    return base;
  });

  return {
    ok: false,
    errors,
  };
}
