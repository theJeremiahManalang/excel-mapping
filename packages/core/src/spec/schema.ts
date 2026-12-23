import { z } from "zod";
import { MAX_EXCEL_ROW, colLettersToIndex, parseA1Ref } from "./a1.js";
import { KEY_PATTERN } from "./suggestKey.js";
import { SPEC_VERSION, SUPPORTED_SPEC_VERSIONS } from "./version.js";

const A1RefSchema = z.string().refine((value) => parseA1Ref(value) !== null, {
  error: "Must be a valid uppercase A1 cell reference (e.g. A5, AA10)",
});

export const DirectionSchema = z.enum(["above", "below", "right", "left"]);

export const OccurrenceSchema = z.enum(["single", "continuous"]);

export const SingleRangeTypeSchema = z.enum(["exact", "top", "bottom"]);

export const ContinuousRangeTypeSchema = z.enum([
  "cellRange",
  "limiter",
  "untilValue",
  "untilBlank",
]);

export const RangeTypeSchema = z.enum([
  "exact",
  "top",
  "bottom",
  "cellRange",
  "limiter",
  "untilValue",
  "untilBlank",
]);

export const HeaderRangeSchema = z
  .object({
    start: A1RefSchema,
    end: A1RefSchema,
  })
  .strict();

export const ColumnFieldSchema = z
  .object({
    key: z
      .string()
      .regex(
        KEY_PATTERN,
        "Column key must be non-empty lowercase snake_case (letters, digits, and single underscores)",
      ),
    labels: z.array(z.string()),
    position: z.string().nullable().optional(),
  })
  .strict();

export const MappingRuleSchema = z
  .object({
    key: z
      .string()
      .regex(
        KEY_PATTERN,
        "Key must be non-empty lowercase snake_case (letters, digits, and single underscores)",
      ),
    direction: DirectionSchema,
    occurrence: OccurrenceSchema,
    header: HeaderRangeSchema.nullable(),
    rangeType: RangeTypeSchema.nullable(),
    rangeValue: z.union([z.string(), z.number()]).nullable(),
    columns: z.array(ColumnFieldSchema).nullable().optional(),
    expectedHeaderText: z.array(z.string()).nullable().optional(),
    skipBlank: z.boolean().optional(),
    hasHeader: z.boolean().optional(),
    parentKey: z.string().nullable().optional(),
    primary: z.boolean().optional(),
  })
  .strict()
  .superRefine((rule, ctx) => {
    const label = `mapping \`${rule.key}\``;
    const start = rule.header !== null ? parseA1Ref(rule.header.start) : null;
    const end = rule.header !== null ? parseA1Ref(rule.header.end) : null;

    if (rule.header !== null && (start === null || end === null)) {
      return;
    }

    if (rule.occurrence === "single") {
      const isSearchMode = rule.rangeType === "top" || rule.rangeType === "bottom";
      const isCellMode = rule.rangeType === null || rule.rangeType === "exact";

      if (isCellMode) {
        if (rule.header === null) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header is required for occurrence \`single\` when rangeType is ${rule.rangeType === null ? "null" : "`exact`"}`,
          });
        } else if (rule.header.start !== rule.header.end) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header start and end must be equal for occurrence \`single\``,
          });
        }
        if (rule.rangeValue !== null) {
          ctx.addIssue({
            code: "custom",
            path: ["rangeValue"],
            message: `${label}: rangeValue must be null for occurrence \`single\` when rangeType is ${rule.rangeType === null ? "null" : "`exact`"}`,
          });
        }
      } else if (isSearchMode) {
        if (rule.header !== null) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header must be null for occurrence \`single\` with rangeType \`${String(rule.rangeType)}\``,
          });
        }
        if (typeof rule.rangeValue !== "string" || rule.rangeValue.trim().length === 0) {
          ctx.addIssue({
            code: "custom",
            path: ["rangeValue"],
            message: `${label}: rangeValue must be a non-empty search string for occurrence \`single\` with rangeType \`${String(rule.rangeType)}\``,
          });
        }
      } else {
        ctx.addIssue({
          code: "custom",
          path: ["rangeType"],
          message: `${label}: rangeType must be null, \`exact\`, \`top\`, or \`bottom\` for occurrence \`single\``,
        });
        if (rule.rangeValue !== null) {
          ctx.addIssue({
            code: "custom",
            path: ["rangeValue"],
            message: `${label}: rangeValue is not valid with rangeType \`${String(rule.rangeType)}\` for occurrence \`single\``,
          });
        }
      }

      if (rule.columns !== undefined && rule.columns !== null) {
        ctx.addIssue({
          code: "custom",
          path: ["columns"],
          message: `${label}: columns must be null or omitted for occurrence \`single\``,
        });
      }
      if (rule.skipBlank === true) {
        ctx.addIssue({
          code: "custom",
          path: ["skipBlank"],
          message: `${label}: skipBlank is only supported for occurrence \`continuous\``,
        });
      }
      if (rule.hasHeader === false) {
        ctx.addIssue({
          code: "custom",
          path: ["hasHeader"],
          message: `${label}: hasHeader is only supported for occurrence \`continuous\``,
        });
      }
      if (rule.parentKey !== undefined && rule.parentKey !== null) {
        ctx.addIssue({
          code: "custom",
          path: ["parentKey"],
          message: `${label}: parentKey is only supported for occurrence \`continuous\``,
        });
      }
      if (rule.primary === true) {
        ctx.addIssue({
          code: "custom",
          path: ["primary"],
          message: `${label}: primary is only supported for headered top-level \`continuous\` mappings`,
        });
      }
    } else {
      // continuous
      const hasHeader = rule.hasHeader ?? true;
      const isConnected = rule.parentKey !== undefined && rule.parentKey !== null;

      if (rule.skipBlank === true && rule.rangeType === "untilBlank") {
        ctx.addIssue({
          code: "custom",
          path: ["skipBlank"],
          message: `${label}: skipBlank is not valid with rangeType \`untilBlank\``,
        });
      }

      if (isConnected) {
        if (!KEY_PATTERN.test(rule.parentKey ?? "")) {
          ctx.addIssue({
            code: "custom",
            path: ["parentKey"],
            message: `${label}: parentKey must be a valid snake_case mapping key`,
          });
        } else if (rule.parentKey === rule.key) {
          ctx.addIssue({
            code: "custom",
            path: ["parentKey"],
            message: `${label}: cannot connect a mapping to itself`,
          });
        }
        if (hasHeader) {
          ctx.addIssue({
            code: "custom",
            path: ["hasHeader"],
            message: `${label}: connected mapping (with parentKey) must have hasHeader set to false`,
          });
        }
        if (rule.primary === true) {
          ctx.addIssue({
            code: "custom",
            path: ["primary"],
            message: `${label}: connected mapping cannot be marked as primary`,
          });
        }
      } else if (!hasHeader && rule.primary === true) {
        ctx.addIssue({
          code: "custom",
          path: ["primary"],
          message: `${label}: headerless mapping cannot be marked as primary`,
        });
      }

      if (rule.direction === "above") {
        ctx.addIssue({
          code: "custom",
          path: ["direction"],
          message: `${label}: direction \`above\` is only supported for occurrence \`single\``,
        });
      }

      if (rule.header === null || start === null || end === null) {
        ctx.addIssue({
          code: "custom",
          path: ["header"],
          message: `${label}: header is required for occurrence \`continuous\``,
        });
      } else if (rule.direction === "below") {
        if (start.row !== end.row) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header start and end must be in the same row for direction \`below\``,
          });
        } else if (start.col > end.col) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header start column must be before or equal to end column for direction \`below\``,
          });
        }
      } else if (rule.direction === "left" || rule.direction === "right") {
        if (start.col !== end.col) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header start and end must be in the same column for direction \`${rule.direction}\``,
          });
        } else if (start.row > end.row) {
          ctx.addIssue({
            code: "custom",
            path: ["header"],
            message: `${label}: header start row must be before or equal to end row for direction \`${rule.direction}\``,
          });
        }
      }

      if (
        rule.rangeType === null ||
        rule.rangeType === "exact" ||
        rule.rangeType === "top" ||
        rule.rangeType === "bottom"
      ) {
        ctx.addIssue({
          code: "custom",
          path: ["rangeType"],
          message: `${label}: rangeType must be one of \`cellRange\`, \`limiter\`, \`untilValue\`, or \`untilBlank\` for occurrence \`continuous\``,
        });
      } else if (rule.rangeType === "cellRange") {
        if (start !== null && rule.direction === "below") {
          if (
            typeof rule.rangeValue !== "number" ||
            !Number.isInteger(rule.rangeValue) ||
            rule.rangeValue < 1 ||
            rule.rangeValue > MAX_EXCEL_ROW
          ) {
            ctx.addIssue({
              code: "custom",
              path: ["rangeValue"],
              message: `${label}: rangeValue must be a valid end row number for direction \`below\` with rangeType \`cellRange\``,
            });
          } else if (hasHeader ? rule.rangeValue <= start.row : rule.rangeValue < start.row) {
            ctx.addIssue({
              code: "custom",
              path: ["rangeValue"],
              message: hasHeader
                ? `${label}: rangeValue row (${String(rule.rangeValue)}) must be greater than header row (${String(start.row)}) for direction \`below\``
                : `${label}: rangeValue row (${String(rule.rangeValue)}) must be greater than or equal to start row (${String(start.row)}) for headerless direction \`below\``,
            });
          }
        } else if (start !== null && (rule.direction === "right" || rule.direction === "left")) {
          if (typeof rule.rangeValue !== "string") {
            ctx.addIssue({
              code: "custom",
              path: ["rangeValue"],
              message: `${label}: rangeValue must be an uppercase column letter (e.g. "Z", "AA") for direction \`${rule.direction}\` with rangeType \`cellRange\``,
            });
          } else {
            const targetCol = colLettersToIndex(rule.rangeValue);
            if (targetCol === null) {
              ctx.addIssue({
                code: "custom",
                path: ["rangeValue"],
                message: `${label}: rangeValue \`${rule.rangeValue}\` is not a valid uppercase column letter`,
              });
            } else if (
              rule.direction === "right" &&
              (hasHeader ? targetCol <= start.col : targetCol < start.col)
            ) {
              ctx.addIssue({
                code: "custom",
                path: ["rangeValue"],
                message: hasHeader
                  ? `${label}: rangeValue column \`${rule.rangeValue}\` must be to the right of header column for direction \`right\``
                  : `${label}: rangeValue column \`${rule.rangeValue}\` must be at or to the right of start column for headerless direction \`right\``,
              });
            } else if (
              rule.direction === "left" &&
              (hasHeader ? targetCol >= start.col : targetCol > start.col)
            ) {
              ctx.addIssue({
                code: "custom",
                path: ["rangeValue"],
                message: hasHeader
                  ? `${label}: rangeValue column \`${rule.rangeValue}\` must be to the left of header column for direction \`left\``
                  : `${label}: rangeValue column \`${rule.rangeValue}\` must be at or to the left of start column for headerless direction \`left\``,
              });
            }
          }
        }
      } else if (rule.rangeType === "limiter") {
        if (
          typeof rule.rangeValue !== "number" ||
          !Number.isInteger(rule.rangeValue) ||
          rule.rangeValue < 1
        ) {
          ctx.addIssue({
            code: "custom",
            path: ["rangeValue"],
            message: `${label}: rangeValue must be a positive integer for rangeType \`limiter\``,
          });
        }
      } else if (rule.rangeType === "untilValue") {
        if (typeof rule.rangeValue !== "string" || rule.rangeValue.trim().length === 0) {
          ctx.addIssue({
            code: "custom",
            path: ["rangeValue"],
            message: `${label}: rangeValue must be a non-empty string for rangeType \`untilValue\``,
          });
        }
      } else {
        // untilBlank
        if (rule.rangeValue !== null) {
          ctx.addIssue({
            code: "custom",
            path: ["rangeValue"],
            message: `${label}: rangeValue must be null for rangeType \`untilBlank\``,
          });
        }
      }

      if (rule.columns !== undefined && rule.columns !== null) {
        const seenColKeys = new Map<string, number>();
        const seenPositions = new Map<string, number>();
        for (let i = 0; i < rule.columns.length; i += 1) {
          const col = rule.columns[i];
          if (!col) continue;
          const firstIndex = seenColKeys.get(col.key);
          if (firstIndex !== undefined) {
            ctx.addIssue({
              code: "custom",
              path: ["columns", i, "key"],
              message: `${label}: duplicate column key \`${col.key}\` (already used at columns[${String(firstIndex)}])`,
            });
          } else {
            seenColKeys.set(col.key, i);
          }

          if (col.position !== undefined && col.position !== null) {
            const pos = col.position.trim();
            if (rule.direction === "below") {
              if (colLettersToIndex(pos) === null) {
                ctx.addIssue({
                  code: "custom",
                  path: ["columns", i, "position"],
                  message: `${label}: column \`${col.key}\` position \`${col.position}\` must be an uppercase column letter (e.g. "A", "B") for direction \`below\``,
                });
              }
            } else if (rule.direction === "right" || rule.direction === "left") {
              const rowNum = /^[1-9]\d*$/.test(pos) ? Number.parseInt(pos, 10) : NaN;
              if (!Number.isInteger(rowNum) || rowNum < 1 || rowNum > MAX_EXCEL_ROW) {
                ctx.addIssue({
                  code: "custom",
                  path: ["columns", i, "position"],
                  message: `${label}: column \`${col.key}\` position \`${col.position}\` must be a 1-based row number (e.g. "1", "2") for direction \`${rule.direction}\``,
                });
              }
            }

            const firstPosIdx = seenPositions.get(pos);
            if (firstPosIdx !== undefined) {
              ctx.addIssue({
                code: "custom",
                path: ["columns", i, "position"],
                message: `${label}: duplicate column position \`${pos}\` (already used at columns[${String(firstPosIdx)}])`,
              });
            } else {
              seenPositions.set(pos, i);
            }
          }
        }
      }
    }

    // Validate expectedHeaderText length matches header span when header alignment is valid
    if (rule.expectedHeaderText !== undefined && rule.expectedHeaderText !== null) {
      let expectedLength: number | null = null;
      if (rule.occurrence === "single") {
        if (
          rule.rangeType === "top" ||
          rule.rangeType === "bottom" ||
          (start !== null && end !== null && start.col === end.col && start.row === end.row)
        ) {
          expectedLength = 1;
        }
      } else if (start !== null && end !== null) {
        if (rule.direction === "below" && start.row === end.row && start.col <= end.col) {
          expectedLength = end.col - start.col + 1;
        } else if (
          (rule.direction === "left" || rule.direction === "right") &&
          start.col === end.col &&
          start.row <= end.row
        ) {
          expectedLength = end.row - start.row + 1;
        }
      }

      if (expectedLength !== null && rule.expectedHeaderText.length !== expectedLength) {
        ctx.addIssue({
          code: "custom",
          path: ["expectedHeaderText"],
          message: `${label}: expectedHeaderText length (${String(rule.expectedHeaderText.length)}) must match header cell count (${String(expectedLength)})`,
        });
      }
    }
  });

export const SheetSelectorSchema = z
  .union([
    z.string().min(1, "Sheet name must be a non-empty string"),
    z.number().int("Sheet index must be an integer").min(0, "Sheet index must be >= 0 (0-based)"),
  ])
  .nullable()
  .optional();

export const MappingConfigSchema = z
  .object({
    specVersion: z.literal(SPEC_VERSION, {
      error: (issue) => {
        if (typeof issue.input === "number" && Number.isInteger(issue.input)) {
          return `Unsupported specVersion ${String(issue.input)}. Supported versions: ${SUPPORTED_SPEC_VERSIONS.join(", ")}.`;
        }
        return `specVersion must be a supported integer version (${SUPPORTED_SPEC_VERSIONS.join(", ")}).`;
      },
    }),
    sheet: SheetSelectorSchema,
    mappings: z.array(MappingRuleSchema),
  })
  .strict()
  .superRefine((config, ctx) => {
    const seenKeys = new Map<string, number>();
    const ruleByKey = new Map<string, (typeof config.mappings)[number]>();
    let firstPrimaryIndex: number | null = null;

    for (let i = 0; i < config.mappings.length; i += 1) {
      const mapping = config.mappings[i];
      if (!mapping) continue;
      const firstIndex = seenKeys.get(mapping.key);
      if (firstIndex !== undefined) {
        ctx.addIssue({
          code: "custom",
          path: ["mappings", i, "key"],
          message: `mapping \`${mapping.key}\`: duplicate key (already used at mappings[${String(firstIndex)}])`,
        });
      } else {
        seenKeys.set(mapping.key, i);
        ruleByKey.set(mapping.key, mapping);
      }

      if (mapping.primary === true) {
        if (firstPrimaryIndex !== null) {
          ctx.addIssue({
            code: "custom",
            path: ["mappings", i, "primary"],
            message: `mapping \`${mapping.key}\`: only one mapping can be marked as primary (already set at mappings[${String(firstPrimaryIndex)}])`,
          });
        } else {
          firstPrimaryIndex = i;
        }
      }
    }

    for (let i = 0; i < config.mappings.length; i += 1) {
      const mapping = config.mappings[i];
      if (!mapping || mapping.parentKey === undefined || mapping.parentKey === null) continue;
      const parent = ruleByKey.get(mapping.parentKey);
      if (!parent) {
        ctx.addIssue({
          code: "custom",
          path: ["mappings", i, "parentKey"],
          message: `mapping \`${mapping.key}\`: parentKey \`${mapping.parentKey}\` does not match any mapping in config`,
        });
      } else if (
        parent.occurrence !== "continuous" ||
        (parent.hasHeader ?? true) === false ||
        (parent.parentKey !== undefined && parent.parentKey !== null)
      ) {
        ctx.addIssue({
          code: "custom",
          path: ["mappings", i, "parentKey"],
          message: `mapping \`${mapping.key}\`: parentKey \`${mapping.parentKey}\` must reference a headered top-level continuous mapping`,
        });
      }
    }
  });
