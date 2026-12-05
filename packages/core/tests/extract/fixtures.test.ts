import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import {
  LimitExceededError,
  StrictModeError,
  extract,
  type MappingConfig,
} from "../../src/index.js";
import { extractFromPath, parseWorkbookFromPath } from "../../src/node/index.js";

const FIXTURES_DIR = fileURLToPath(new URL("../../../../fixtures/", import.meta.url));

function readFixtureBytes(filename: string): Uint8Array {
  const buf = readFileSync(`${FIXTURES_DIR}${filename}`);
  return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
}

function readConfig(filename: string): MappingConfig {
  return JSON.parse(readFileSync(`${FIXTURES_DIR}${filename}`, "utf8")) as MappingConfig;
}

function readExpected(filename: string): Record<string, unknown> {
  return JSON.parse(readFileSync(`${FIXTURES_DIR}${filename}`, "utf8")) as Record<string, unknown>;
}

describe("golden fixture suite", () => {
  const goldenCases: readonly {
    readonly name: string;
    readonly file: string;
    readonly config: string;
    readonly expected: string;
    readonly expectedWarningCodes: readonly string[];
  }[] = [
    {
      name: "clean table",
      file: "clean-table.xlsx",
      config: "clean-table.config.json",
      expected: "clean-table.expected.json",
      expectedWarningCodes: [],
    },
    {
      name: "merged-header report",
      file: "merged-header-report.xlsx",
      config: "merged-header-report.config.json",
      expected: "merged-header-report.expected.json",
      expectedWarningCodes: ["MERGED_CELL_ADJUSTED"],
    },
    {
      name: "key/value block + table (invoice)",
      file: "invoice-kv.xlsx",
      config: "invoice-kv.config.json",
      expected: "invoice-kv.expected.json",
      expectedWarningCodes: [],
    },
    {
      name: "multiple tables on one sheet",
      file: "multiple-tables.xlsx",
      config: "multiple-tables.config.json",
      expected: "multiple-tables.expected.json",
      expectedWarningCodes: [],
    },
    {
      name: "dates and percentages (formatted)",
      file: "dates-percentages.xlsx",
      config: "dates-percentages.config.json",
      expected: "dates-percentages.expected.json",
      expectedWarningCodes: [],
    },
    {
      name: "hidden rows (included by default)",
      file: "hidden-rows.xlsx",
      config: "hidden-rows.config.json",
      expected: "hidden-rows.expected.json",
      expectedWarningCodes: [],
    },
    {
      name: "CSV file",
      file: "sample.csv",
      config: "sample.config.json",
      expected: "sample.expected.json",
      expectedWarningCodes: [],
    },
    {
      name: "drifted table (emits HEADER_MISMATCH)",
      file: "drifted-table.xlsx",
      config: "drifted-table.config.json",
      expected: "drifted-table.expected.json",
      expectedWarningCodes: ["HEADER_MISMATCH"],
    },
  ];

  for (const tc of goldenCases) {
    it(`extracts ${tc.name} matching golden JSON`, async () => {
      const bytes = readFixtureBytes(tc.file);
      const config = readConfig(tc.config);
      const expected = readExpected(tc.expected);

      const result = await extract(bytes, config);
      expect(result.fields).toEqual(expected);
      expect(result.warnings.map((w) => w.code)).toEqual(tc.expectedWarningCodes);
      expect(result.meta.specVersion).toBe(1);
      expect(result.meta.rowsRead).toBeGreaterThan(0);
    });
  }

  it("reports expected vs found details on HEADER_MISMATCH and throws in strict mode", async () => {
    const bytes = readFixtureBytes("drifted-table.xlsx");
    const config = readConfig("drifted-table.config.json");

    const nonStrict = await extract(bytes, config);
    expect(nonStrict.warnings).toHaveLength(1);
    const warning = nonStrict.warnings[0];
    expect(warning?.code).toBe("HEADER_MISMATCH");
    expect(warning?.mappingKey).toBe("items");
    expect(warning?.details).toEqual({
      expected: ["SKU", "Description", "Qty", "Price"],
      found: ["SKU", "Description", "Qty", "Unit Cost"],
      mismatchedIndices: [3],
    });

    await expect(extract(bytes, config, { strict: true })).rejects.toThrow(StrictModeError);
  });

  it("skips hidden rows when skipHiddenRows is true", async () => {
    const bytes = readFixtureBytes("hidden-rows.xlsx");
    const config = readConfig("hidden-rows.config.json");

    const result = await extract(bytes, config, { skipHiddenRows: true });
    expect(result.fields).toEqual({
      records: [
        { ID: "1", Name: "Visible Row 1" },
        { ID: "3", Name: "Visible Row 3" },
      ],
    });
  });

  it("extracts typed raw values when valueMode is raw", async () => {
    const bytes = readFixtureBytes("dates-percentages.xlsx");
    const config = readConfig("dates-percentages.config.json");

    const result = await extract(bytes, config, { valueMode: "raw" });
    const rows = result.fields["metrics"] as Record<string, unknown>[];
    expect(rows).toHaveLength(2);
    expect(rows[0]?.["Date"]).toBeInstanceOf(Date);
    expect(rows[0]?.["Rate"]).toBeCloseTo(0.15, 6);
    expect(rows[0]?.["Amount"]).toBe(1234.5);
  });

  it("extractFromPath and parseWorkbookFromPath work in Node and enforce maxFileBytes", async () => {
    const filePath = `${FIXTURES_DIR}clean-table.xlsx`;
    const config = readConfig("clean-table.config.json");
    const expected = readExpected("clean-table.expected.json");

    const result = await extractFromPath(filePath, config);
    expect(result.fields).toEqual(expected);

    const wb = await parseWorkbookFromPath(filePath);
    expect(wb.sheets).toEqual(["Items"]);

    await expect(
      extractFromPath(filePath, config, { limits: { maxFileBytes: 100 } }),
    ).rejects.toThrow(LimitExceededError);
  });
});
