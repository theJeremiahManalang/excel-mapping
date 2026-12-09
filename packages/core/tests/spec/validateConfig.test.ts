import { describe, expect, it } from "vitest";
import {
  SPEC_VERSION,
  getMappingConfigJsonSchema,
  mappingConfigJsonSchema,
  validateConfig,
} from "../../src/index.js";

interface MutableMapping {
  key: string;
  direction: string;
  occurrence: string;
  header: { start: string; end: string } | null;
  rangeType: string | null;
  rangeValue: string | number | null;
  expectedHeaderText?: string[] | null;
}

function validBaseConfig(): {
  specVersion: number;
  sheet: string | number | null;
  mappings: [MutableMapping, MutableMapping];
} {
  return {
    specVersion: SPEC_VERSION,
    sheet: null,
    mappings: [
      {
        key: "invoice_no",
        direction: "right",
        occurrence: "single",
        header: { start: "A2", end: "A2" },
        rangeType: null,
        rangeValue: null,
        expectedHeaderText: ["Invoice No"],
      },
      {
        key: "items",
        direction: "below",
        occurrence: "continuous",
        header: { start: "A5", end: "D5" },
        rangeType: "untilBlank",
        rangeValue: null,
        expectedHeaderText: ["SKU", "Description", "Qty", "Price"],
      },
    ],
  };
}

describe("validateConfig", () => {
  it("accepts a valid config with single and continuous mappings", () => {
    const result = validateConfig(validBaseConfig());
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.value.specVersion).toBe(1);
      expect(result.value.mappings).toHaveLength(2);
    }
  });

  it("accepts optional sheet omitted, null, string name, or 0-based index", () => {
    const base = validBaseConfig();
    expect(validateConfig({ specVersion: 1, mappings: base.mappings }).ok).toBe(true);
    expect(validateConfig({ ...base, sheet: null }).ok).toBe(true);
    expect(validateConfig({ ...base, sheet: "Summary" }).ok).toBe(true);
    expect(validateConfig({ ...base, sheet: 0 }).ok).toBe(true);
    expect(validateConfig({ ...base, sheet: 2 }).ok).toBe(true);
  });

  it("rejects invalid sheet values (empty string, negative or non-integer index)", () => {
    const base = validBaseConfig();
    expect(validateConfig({ ...base, sheet: "" }).ok).toBe(false);
    expect(validateConfig({ ...base, sheet: -1 }).ok).toBe(false);
    expect(validateConfig({ ...base, sheet: 1.5 }).ok).toBe(false);
  });

  it("rejects unknown or newer specVersion with a clear message", () => {
    const result = validateConfig({ ...validBaseConfig(), specVersion: 2 });
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.errors[0]?.message).toContain("Unsupported specVersion 2");
    }
  });

  it("rejects invalid keys and duplicate keys", () => {
    const badKey = validBaseConfig();
    badKey.mappings[0].key = "Invoice No";
    const r1 = validateConfig(badKey);
    expect(r1.ok).toBe(false);

    const dup = validBaseConfig();
    dup.mappings[1].key = "invoice_no";
    const r2 = validateConfig(dup);
    expect(r2.ok).toBe(false);
    if (!r2.ok) {
      expect(r2.errors.some((e) => e.message.includes("duplicate key"))).toBe(true);
      expect(r2.errors.some((e) => e.mappingKey === "invoice_no")).toBe(true);
    }
  });

  it("rejects lowercase or malformed A1 header references", () => {
    const cfg = validBaseConfig();
    cfg.mappings[0].header = { start: "a2", end: "a2" };
    expect(validateConfig(cfg).ok).toBe(false);

    const cfg2 = validBaseConfig();
    cfg2.mappings[0].header = { start: "A0", end: "A0" };
    expect(validateConfig(cfg2).ok).toBe(false);

    const cfg3 = validBaseConfig();
    cfg3.mappings[0].header = { start: "XFE1", end: "XFE1" };
    expect(validateConfig(cfg3).ok).toBe(false);
  });

  describe("single occurrence rules", () => {
    it("rejects header.start !== header.end", () => {
      const cfg = validBaseConfig();
      cfg.mappings[0].header = { start: "A2", end: "B2" };
      const res = validateConfig(cfg);
      expect(res.ok).toBe(false);
      if (!res.ok) {
        expect(res.errors[0]?.message).toContain("header start and end must be equal");
        expect(res.errors[0]?.mappingKey).toBe("invoice_no");
      }
    });

    it("rejects non-null rangeType or rangeValue", () => {
      const cfg = validBaseConfig();
      cfg.mappings[0].rangeType = "limiter";
      cfg.mappings[0].rangeValue = 5;
      const res = validateConfig(cfg);
      expect(res.ok).toBe(false);
      if (!res.ok) {
        expect(res.errors.some((e) => e.path.includes("rangeType"))).toBe(true);
        expect(res.errors.some((e) => e.path.includes("rangeValue"))).toBe(true);
      }
    });

    it("accepts direction `above` for single and rejects it for continuous", () => {
      const singleAbove = validBaseConfig();
      singleAbove.mappings[0].direction = "above";
      expect(validateConfig(singleAbove).ok).toBe(true);

      const continuousAbove = validBaseConfig();
      continuousAbove.mappings[1].direction = "above";
      const res = validateConfig(continuousAbove);
      expect(res.ok).toBe(false);
      if (!res.ok) {
        expect(
          res.errors.some((e) => e.message.includes("direction `above` is only supported")),
        ).toBe(true);
      }
    });

    it("accepts single search mode (top / bottom) with header: null and non-empty search string", () => {
      for (const rangeType of ["top", "bottom"] as const) {
        for (const direction of ["above", "below", "right", "left"] as const) {
          const res = validateConfig({
            specVersion: 1,
            mappings: [
              {
                key: "grand_total",
                direction,
                occurrence: "single",
                header: null,
                rangeType,
                rangeValue: "Grand Total:",
              },
            ],
          });
          expect(res.ok).toBe(true);
        }
      }
    });

    it("rejects invalid single search mode combinations", () => {
      // header must be null for top/bottom
      const withHeader = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "total",
            direction: "right",
            occurrence: "single",
            header: { start: "A1", end: "A1" },
            rangeType: "bottom",
            rangeValue: "Total",
          },
        ],
      });
      expect(withHeader.ok).toBe(false);

      // rangeValue must be a non-empty string for top/bottom
      for (const badVal of ["", "   ", 123, null]) {
        const res = validateConfig({
          specVersion: 1,
          mappings: [
            {
              key: "total",
              direction: "right",
              occurrence: "single",
              header: null,
              rangeType: "top",
              rangeValue: badVal,
            },
          ],
        });
        expect(res.ok).toBe(false);
      }

      // header cannot be null when rangeType is null (Fixed Cell)
      const missingHeader = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "total",
            direction: "right",
            occurrence: "single",
            header: null,
            rangeType: null,
            rangeValue: null,
          },
        ],
      });
      expect(missingHeader.ok).toBe(false);
    });

    it("rejects top/bottom rangeType and null header on continuous mappings", () => {
      const topOnContinuous = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "items",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "C1" },
            rangeType: "top",
            rangeValue: "Item",
          },
        ],
      });
      expect(topOnContinuous.ok).toBe(false);

      const nullHeaderContinuous = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "items",
            direction: "below",
            occurrence: "continuous",
            header: null,
            rangeType: "untilBlank",
            rangeValue: null,
          },
        ],
      });
      expect(nullHeaderContinuous.ok).toBe(false);
    });
  });

  describe("continuous occurrence alignment rules", () => {
    it("requires same row and start.col <= end.col for direction below", () => {
      const cfg = validBaseConfig();
      cfg.mappings[1].header = { start: "A5", end: "D6" };
      const res = validateConfig(cfg);
      expect(res.ok).toBe(false);
      if (!res.ok) {
        expect(res.errors[0]?.message).toBe(
          "mapping `items`: header start and end must be in the same row for direction `below`",
        );
      }

      const reversed = validBaseConfig();
      reversed.mappings[1].header = { start: "D5", end: "A5" };
      expect(validateConfig(reversed).ok).toBe(false);
    });

    it("requires same column and start.row <= end.row for direction right and left", () => {
      for (const direction of ["right", "left"] as const) {
        const makeCfg = (header: { start: string; end: string }) => ({
          specVersion: 1,
          mappings: [
            {
              key: "metrics",
              direction,
              occurrence: "continuous",
              header,
              rangeType: "untilBlank",
              rangeValue: null,
            },
          ],
        });
        expect(validateConfig(makeCfg({ start: "D2", end: "D6" })).ok).toBe(true);

        const res = validateConfig(makeCfg({ start: "D2", end: "E6" }));
        expect(res.ok).toBe(false);
        if (!res.ok) {
          expect(res.errors[0]?.message).toContain(
            `header start and end must be in the same column for direction \`${direction}\``,
          );
        }

        expect(validateConfig(makeCfg({ start: "D6", end: "D2" })).ok).toBe(false);
      }
    });

    it("allows single-cell header for continuous (1-column list)", () => {
      const res = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "codes",
            direction: "below",
            occurrence: "continuous",
            header: { start: "B3", end: "B3" },
            rangeType: "untilBlank",
            rangeValue: null,
          },
        ],
      });
      expect(res.ok).toBe(true);
    });

    it("rejects rangeType null for continuous", () => {
      const cfg = validBaseConfig();
      cfg.mappings[1].rangeType = null;
      expect(validateConfig(cfg).ok).toBe(false);
    });
  });

  describe("rangeType rules (continuous)", () => {
    it("validates cellRange for below (end row > header row)", () => {
      const ok = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "rows",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A5", end: "T5" },
            rangeType: "cellRange",
            rangeValue: 25,
          },
        ],
      });
      expect(ok.ok).toBe(true);

      // End row <= header row fails
      const tooSmall = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "rows",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A5", end: "T5" },
            rangeType: "cellRange",
            rangeValue: 5,
          },
        ],
      });
      expect(tooSmall.ok).toBe(false);

      // String rangeValue for below fails
      const wrongType = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "rows",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A5", end: "T5" },
            rangeType: "cellRange",
            rangeValue: "Z",
          },
        ],
      });
      expect(wrongType.ok).toBe(false);
    });

    it("validates cellRange for right and left including multi-letter columns (A..ZZ+)", () => {
      const rightOk = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "monthly",
            direction: "right",
            occurrence: "continuous",
            header: { start: "B2", end: "B10" },
            rangeType: "cellRange",
            rangeValue: "AA",
          },
        ],
      });
      expect(rightOk.ok).toBe(true);

      const leftOk = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "history",
            direction: "left",
            occurrence: "continuous",
            header: { start: "ZZ2", end: "ZZ10" },
            rangeType: "cellRange",
            rangeValue: "AA",
          },
        ],
      });
      expect(leftOk.ok).toBe(true);

      // Right with column <= header fails
      const rightBad = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "monthly",
            direction: "right",
            occurrence: "continuous",
            header: { start: "D2", end: "D10" },
            rangeType: "cellRange",
            rangeValue: "C",
          },
        ],
      });
      expect(rightBad.ok).toBe(false);

      // Left with column >= header fails
      const leftBad = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "history",
            direction: "left",
            occurrence: "continuous",
            header: { start: "D2", end: "D10" },
            rangeType: "cellRange",
            rangeValue: "D",
          },
        ],
      });
      expect(leftBad.ok).toBe(false);

      // Lowercase column letter fails
      const lowerBad = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "monthly",
            direction: "right",
            occurrence: "continuous",
            header: { start: "B2", end: "B10" },
            rangeType: "cellRange",
            rangeValue: "aa",
          },
        ],
      });
      expect(lowerBad.ok).toBe(false);
    });

    it("validates limiter (positive integer)", () => {
      const ok = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "top_ten",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "C1" },
            rangeType: "limiter",
            rangeValue: 10,
          },
        ],
      });
      expect(ok.ok).toBe(true);

      for (const bad of [0, -3, 2.5, "10", null]) {
        const res = validateConfig({
          specVersion: 1,
          mappings: [
            {
              key: "top_ten",
              direction: "below",
              occurrence: "continuous",
              header: { start: "A1", end: "C1" },
              rangeType: "limiter",
              rangeValue: bad,
            },
          ],
        });
        expect(res.ok).toBe(false);
      }
    });

    it("validates untilValue (non-empty string)", () => {
      const ok = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "rows",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "C1" },
            rangeType: "untilValue",
            rangeValue: "TOTAL",
          },
        ],
      });
      expect(ok.ok).toBe(true);

      for (const bad of ["", "   ", 42, null]) {
        const res = validateConfig({
          specVersion: 1,
          mappings: [
            {
              key: "rows",
              direction: "below",
              occurrence: "continuous",
              header: { start: "A1", end: "C1" },
              rangeType: "untilValue",
              rangeValue: bad,
            },
          ],
        });
        expect(res.ok).toBe(false);
      }
    });

    it("validates untilBlank (rangeValue must be null)", () => {
      const bad = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "rows",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "C1" },
            rangeType: "untilBlank",
            rangeValue: "something",
          },
        ],
      });
      expect(bad.ok).toBe(false);
    });
  });

  describe("expectedHeaderText", () => {
    it("rejects mismatched length vs header span", () => {
      const cfg = validBaseConfig();
      cfg.mappings[1].expectedHeaderText = ["SKU", "Description"];
      const res = validateConfig(cfg);
      expect(res.ok).toBe(false);
      if (!res.ok) {
        expect(res.errors[0]?.message).toContain(
          "expectedHeaderText length (2) must match header cell count (4)",
        );
      }
    });
  });

  describe("columns (continuous column definitions)", () => {
    it("accepts valid columns on continuous mappings", () => {
      const res = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "items",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "C1" },
            rangeType: "untilBlank",
            rangeValue: null,
            columns: [
              { key: "item_code", labels: ["BARCODE", "ITEM CODE"] },
              { key: "qty", labels: ["QTY"] },
              { key: "c", labels: [] },
            ],
          },
        ],
      });
      expect(res.ok).toBe(true);
    });

    it("rejects columns on single mappings, invalid column keys, and duplicate column keys", () => {
      const onSingle = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "invoice_no",
            direction: "right",
            occurrence: "single",
            header: { start: "A1", end: "A1" },
            rangeType: null,
            rangeValue: null,
            columns: [{ key: "col_a", labels: ["Invoice"] }],
          },
        ],
      });
      expect(onSingle.ok).toBe(false);

      const badKey = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "items",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "B1" },
            rangeType: "untilBlank",
            rangeValue: null,
            columns: [{ key: "Bad Key", labels: ["A"] }],
          },
        ],
      });
      expect(badKey.ok).toBe(false);

      const dupKey = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "items",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "B1" },
            rangeType: "untilBlank",
            rangeValue: null,
            columns: [
              { key: "item_code", labels: ["BARCODE"] },
              { key: "item_code", labels: ["SKU"] },
            ],
          },
        ],
      });
      expect(dupKey.ok).toBe(false);
      if (!dupKey.ok) {
        expect(dupKey.errors.some((e) => e.message.includes("duplicate column key"))).toBe(true);
      }
    });
  });

  describe("single exact cell mode", () => {
    it("accepts single with rangeType exact, single-cell header, and null rangeValue", () => {
      const ok = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "company_name",
            direction: "right",
            occurrence: "single",
            header: { start: "A1", end: "A1" },
            rangeType: "exact",
            rangeValue: null,
          },
        ],
      });
      expect(ok.ok).toBe(true);
    });

    it("rejects single exact mode with missing header, multi-cell header, or non-null rangeValue", () => {
      const missingHeader = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "company_name",
            direction: "right",
            occurrence: "single",
            header: null,
            rangeType: "exact",
            rangeValue: null,
          },
        ],
      });
      expect(missingHeader.ok).toBe(false);

      const multiCell = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "company_name",
            direction: "right",
            occurrence: "single",
            header: { start: "A1", end: "B1" },
            rangeType: "exact",
            rangeValue: null,
          },
        ],
      });
      expect(multiCell.ok).toBe(false);

      const withValue = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "company_name",
            direction: "right",
            occurrence: "single",
            header: { start: "A1", end: "A1" },
            rangeType: "exact",
            rangeValue: "ACME",
          },
        ],
      });
      expect(withValue.ok).toBe(false);
    });

    it("rejects rangeType exact for continuous occurrence", () => {
      const bad = validateConfig({
        specVersion: 1,
        mappings: [
          {
            key: "items",
            direction: "below",
            occurrence: "continuous",
            header: { start: "A1", end: "C1" },
            rangeType: "exact",
            rangeValue: null,
          },
        ],
      });
      expect(bad.ok).toBe(false);
    });
  });

  describe("strict unknown properties", () => {
    it("rejects unknown top-level or mapping properties", () => {
      const res = validateConfig({ ...validBaseConfig(), name: "legacy" });
      expect(res.ok).toBe(false);
    });
  });
});

describe("JSON Schema export", () => {
  it("exports a Draft 2020-12 JSON Schema for MappingConfig", () => {
    const schema = getMappingConfigJsonSchema();
    expect(schema).toEqual(mappingConfigJsonSchema);
    expect(schema["$schema"]).toBe("https://json-schema.org/draft/2020-12/schema");
    expect(schema["type"]).toBe("object");
    const properties = schema["properties"] as Record<string, unknown>;
    expect(properties).toHaveProperty("specVersion");
    expect(properties).toHaveProperty("sheet");
    expect(properties).toHaveProperty("mappings");
  });
});
