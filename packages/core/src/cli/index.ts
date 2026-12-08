import { readFile } from "node:fs/promises";
import {
  ExcelMappingError,
  InvalidConfigError,
  StrictModeError,
  validateConfig,
} from "../index.js";
import { extractFromPath } from "../node/index.js";

declare const __EXCEL_MAPPING_VERSION__: string | undefined;

const CLI_VERSION =
  typeof __EXCEL_MAPPING_VERSION__ === "string" ? __EXCEL_MAPPING_VERSION__ : "0.1.0-alpha.0";

const USAGE = `excel-mapping v${CLI_VERSION}

Usage:
  excel-mapping extract <file> <config.json> [options]
  excel-mapping validate <config.json>
  excel-mapping --help | --version

Extract options:
  --sheet <name|index>   Override target sheet by name or 0-based index
  --raw                  Use raw typed values instead of formatted display strings
  --no-trim              Disable string trimming
  --skip-hidden          Skip hidden rows
  --strict               Fail with exit code 1 if any warning is emitted
  --pretty               Pretty-print JSON output (default: compact)

Design & test mapping configs visually: https://excel-map-studio.vercel.app
`;

export interface CliIo {
  readonly stdout: (text: string) => void;
  readonly stderr: (text: string) => void;
}

function parseSheetArg(value: string): string | number {
  if (/^\d+$/.test(value)) {
    return Number(value);
  }
  return value;
}

/**
 * Programmatic entry point for the excel-mapping CLI. Returns an exit code (0 or 1).
 */
export async function runCli(
  argv: readonly string[],
  io: CliIo = {
    stdout: (text) => process.stdout.write(text),
    stderr: (text) => process.stderr.write(text),
  },
): Promise<number> {
  if (argv.length === 0 || argv.includes("--help") || argv.includes("-h")) {
    io.stdout(USAGE);
    return 0;
  }

  if (argv.includes("--version") || argv.includes("-v")) {
    io.stdout(`${CLI_VERSION}\n`);
    return 0;
  }

  const command = argv[0];

  if (command === "validate") {
    const configPath = argv[1];
    if (!configPath) {
      io.stderr("Error: missing <config.json> path.\n\n" + USAGE);
      return 1;
    }

    let rawJson: unknown;
    try {
      rawJson = JSON.parse(await readFile(configPath, "utf8")) as unknown;
    } catch (err) {
      io.stderr(
        `Error reading config "${configPath}": ${err instanceof Error ? err.message : String(err)}\n`,
      );
      return 1;
    }

    const res = validateConfig(rawJson);
    if (res.ok) {
      io.stdout(`${JSON.stringify({ ok: true, mappings: res.value.mappings.length })}\n`);
      return 0;
    }

    io.stderr(`${JSON.stringify({ ok: false, errors: res.errors }, null, 2)}\n`);
    return 1;
  }

  if (command === "extract") {
    const filePath = argv[1];
    const configPath = argv[2];
    if (!filePath || !configPath) {
      io.stderr("Error: extract requires <file> and <config.json>.\n\n" + USAGE);
      return 1;
    }

    let sheet: string | number | undefined;
    let valueMode: "formatted" | "raw" = "formatted";
    let trim = true;
    let skipHiddenRows = false;
    let strict = false;
    let pretty = false;

    for (let i = 3; i < argv.length; i += 1) {
      const flag = argv[i];
      if (flag === "--sheet") {
        const next = argv[i + 1];
        if (next === undefined) {
          io.stderr("Error: --sheet requires a sheet name or 0-based index.\n");
          return 1;
        }
        sheet = parseSheetArg(next);
        i += 1;
      } else if (flag === "--raw") {
        valueMode = "raw";
      } else if (flag === "--no-trim") {
        trim = false;
      } else if (flag === "--skip-hidden") {
        skipHiddenRows = true;
      } else if (flag === "--strict") {
        strict = true;
      } else if (flag === "--pretty") {
        pretty = true;
      } else {
        io.stderr(`Error: unknown option "${String(flag)}".\n\n` + USAGE);
        return 1;
      }
    }

    let rawConfig: unknown;
    try {
      rawConfig = JSON.parse(await readFile(configPath, "utf8")) as unknown;
    } catch (err) {
      io.stderr(
        `Error reading config "${configPath}": ${err instanceof Error ? err.message : String(err)}\n`,
      );
      return 1;
    }

    const validation = validateConfig(rawConfig);
    if (!validation.ok) {
      io.stderr(
        `${JSON.stringify({ error: "INVALID_CONFIG", issues: validation.errors }, null, 2)}\n`,
      );
      return 1;
    }

    try {
      const result = await extractFromPath(filePath, validation.value, {
        sheet,
        valueMode,
        trim,
        skipHiddenRows,
        strict,
      });
      const json = pretty ? JSON.stringify(result, null, 2) : JSON.stringify(result);
      io.stdout(`${json}\n`);
      return 0;
    } catch (err) {
      if (err instanceof InvalidConfigError) {
        io.stderr(`${JSON.stringify({ error: err.code, issues: err.issues }, null, 2)}\n`);
      } else if (err instanceof StrictModeError) {
        io.stderr(`${JSON.stringify({ error: err.code, warnings: err.warnings }, null, 2)}\n`);
      } else if (err instanceof ExcelMappingError) {
        io.stderr(`${JSON.stringify({ error: err.code, message: err.message }, null, 2)}\n`);
      } else {
        io.stderr(`Error: ${err instanceof Error ? err.message : String(err)}\n`);
      }
      return 1;
    }
  }

  io.stderr(`Error: unknown command "${String(command)}".\n\n` + USAGE);
  return 1;
}
