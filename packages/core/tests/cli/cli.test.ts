import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";
import { runCli } from "../../src/cli/index.js";

const FIXTURES_DIR = fileURLToPath(new URL("../../../../fixtures/", import.meta.url));

function createBufferIo() {
  let stdout = "";
  let stderr = "";
  return {
    io: {
      stdout: (text: string) => {
        stdout += text;
      },
      stderr: (text: string) => {
        stderr += text;
      },
    },
    get stdout() {
      return stdout;
    },
    get stderr() {
      return stderr;
    },
  };
}

describe("excel-mapping CLI", () => {
  it("prints help and version", async () => {
    const helpIo = createBufferIo();
    expect(await runCli(["--help"], helpIo.io)).toBe(0);
    expect(helpIo.stdout).toContain("Usage:");

    const verIo = createBufferIo();
    expect(await runCli(["--version"], verIo.io)).toBe(0);
    expect(verIo.stdout.trim()).toBe("0.1.0-alpha.0");
  });

  it("validates a valid config file", async () => {
    const buf = createBufferIo();
    const code = await runCli(["validate", `${FIXTURES_DIR}clean-table.config.json`], buf.io);
    expect(code).toBe(0);
    expect(JSON.parse(buf.stdout)).toEqual({ ok: true, mappings: 1 });
  });

  it("extracts clean-table.xlsx matching golden JSON", async () => {
    const buf = createBufferIo();
    const code = await runCli(
      [
        "extract",
        `${FIXTURES_DIR}clean-table.xlsx`,
        `${FIXTURES_DIR}clean-table.config.json`,
        "--pretty",
      ],
      buf.io,
    );
    expect(code).toBe(0);
    const parsed = JSON.parse(buf.stdout) as { fields: Record<string, unknown> };
    const expected = JSON.parse(
      readFileSync(`${FIXTURES_DIR}clean-table.expected.json`, "utf8"),
    ) as Record<string, unknown>;
    expect(parsed.fields).toEqual(expected);
  });

  it("supports --skip-hidden and --raw flags", async () => {
    const hiddenBuf = createBufferIo();
    const code1 = await runCli(
      [
        "extract",
        `${FIXTURES_DIR}hidden-rows.xlsx`,
        `${FIXTURES_DIR}hidden-rows.config.json`,
        "--skip-hidden",
      ],
      hiddenBuf.io,
    );
    expect(code1).toBe(0);
    const parsed1 = JSON.parse(hiddenBuf.stdout) as {
      fields: { records: Record<string, unknown>[] };
    };
    expect(parsed1.fields.records).toHaveLength(2);

    const rawBuf = createBufferIo();
    const code2 = await runCli(
      [
        "extract",
        `${FIXTURES_DIR}dates-percentages.xlsx`,
        `${FIXTURES_DIR}dates-percentages.config.json`,
        "--raw",
      ],
      rawBuf.io,
    );
    expect(code2).toBe(0);
    const parsed2 = JSON.parse(rawBuf.stdout) as {
      fields: { metrics: Record<string, unknown>[] };
    };
    expect(parsed2.fields.metrics[0]?.["Amount"]).toBe(1234.5);
  });

  it("exits with code 1 on --strict drift violation and unknown commands", async () => {
    const strictBuf = createBufferIo();
    const code = await runCli(
      [
        "extract",
        `${FIXTURES_DIR}drifted-table.xlsx`,
        `${FIXTURES_DIR}drifted-table.config.json`,
        "--strict",
      ],
      strictBuf.io,
    );
    expect(code).toBe(1);
    expect(strictBuf.stderr).toContain("STRICT_MODE_VIOLATION");

    const unknownBuf = createBufferIo();
    expect(await runCli(["bogus"], unknownBuf.io)).toBe(1);
    expect(unknownBuf.stderr).toContain('unknown command "bogus"');
  });
});
