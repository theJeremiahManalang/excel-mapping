import { z } from "zod";
import { MappingConfigSchema } from "./schema.js";

/**
 * Generates a JSON Schema (Draft 2020-12) describing MappingConfig v1.
 */
export function getMappingConfigJsonSchema(): Record<string, unknown> {
  return z.toJSONSchema(MappingConfigSchema, {
    target: "draft-2020-12",
  });
}

/**
 * Pre-generated JSON Schema (Draft 2020-12) for MappingConfig v1.
 */
export const mappingConfigJsonSchema: Readonly<Record<string, unknown>> =
  getMappingConfigJsonSchema();
