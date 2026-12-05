import { existsSync, readdirSync, readFileSync } from "node:fs";
import { join, relative } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import { describe, expect, it } from "vitest";
import * as mainEntry from "../src/index.js";

const CORE_SRC_DIR = fileURLToPath(new URL("../src", import.meta.url));
const CORE_DIST_DIR = fileURLToPath(new URL("../dist", import.meta.url));

function collectSourceFiles(dir: string): string[] {
  const files: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const fullPath = join(dir, entry.name);
    if (entry.isDirectory()) {
      // Skip Node-only entry point directories
      if (entry.name === "node" || entry.name === "cli") {
        continue;
      }
      files.push(...collectSourceFiles(fullPath));
    } else if (entry.isFile() && entry.name.endsWith(".ts")) {
      files.push(fullPath);
    }
  }
  return files;
}

describe("portability", () => {
  it("imports and executes the main entry in plain Node without DOM globals", () => {
    expect(typeof (globalThis as Record<string, unknown>)["window"]).toBe("undefined");
    expect(typeof (globalThis as Record<string, unknown>)["document"]).toBe("undefined");
    expect(typeof (globalThis as Record<string, unknown>)["localStorage"]).toBe("undefined");

    expect(mainEntry.SPEC_VERSION).toBe(1);
    expect(mainEntry.suggestKey("Invoice No")).toBe("invoice_no");
    const check = mainEntry.validateConfig({
      specVersion: 1,
      mappings: [],
    });
    expect(check.ok).toBe(true);
    expect(mainEntry.mappingConfigJsonSchema).toBeTypeOf("object");
  });

  it("does not import Node built-ins or reference DOM/Buffer globals in browser-safe source files", () => {
    const files = collectSourceFiles(CORE_SRC_DIR);
    expect(files.length).toBeGreaterThan(0);

    const forbiddenImportPattern =
      /from\s+["'](?:node:|fs(?:\/|$)|path(?:\/|$)|os(?:\/|$)|crypto(?:\/|$)|stream(?:\/|$)|buffer(?:\/|$)|url(?:\/|$)|util(?:\/|$)|child_process(?:\/|$))/;
    const forbiddenGlobalPattern = /\b(?:Buffer|window|document|localStorage)\b/;

    for (const file of files) {
      const content = readFileSync(file, "utf8");
      const rel = relative(CORE_SRC_DIR, file);
      expect(forbiddenImportPattern.test(content), `${rel} must not import Node built-ins`).toBe(
        false,
      );
      expect(
        forbiddenGlobalPattern.test(content),
        `${rel} must not reference Buffer or DOM globals`,
      ).toBe(false);
    }
  });

  it("bundles cleanly for the browser with esbuild without Node built-ins", async () => {
    const result = await build({
      entryPoints: [join(CORE_SRC_DIR, "index.ts")],
      bundle: true,
      write: false,
      format: "esm",
      platform: "browser",
      target: "es2022",
      logLevel: "silent",
    });

    expect(result.errors).toEqual([]);
    expect(result.outputFiles).toHaveLength(1);
    const bundleCode = result.outputFiles[0]?.text ?? "";
    expect(bundleCode.length).toBeGreaterThan(0);

    // If dist/index.js has been built, also confirm the published ESM main entry imports no Node built-ins
    const distMain = join(CORE_DIST_DIR, "index.js");
    if (existsSync(distMain)) {
      const distCode = readFileSync(distMain, "utf8");
      const nodeBuiltinImport =
        /from\s+["'](?:node:|fs|path|os|crypto|stream|buffer|url|util|child_process)["']/;
      expect(nodeBuiltinImport.test(distCode)).toBe(false);
    }
  });
});
