# `@jeremiahmanalang/excel-mapping`

Turn your messy Excel & CSV spreadsheets into structured JSON using reusable JSON mapping configs.

> **Visual Mapper:** Use **[Excel Map Studio](https://excel-map-studio.vercel.app)** to click & drag cells, preview extracted JSON live, and export your `.mapping.json` config. *(Runs 100% locally in your browser — files are never uploaded.)*

## Installation

```bash
npm install @jeremiahmanalang/excel-mapping
# or
pnpm add @jeremiahmanalang/excel-mapping
```

## How It Works

1. **Map visually** — Drop a sample spreadsheet into [Excel Map Studio](https://excel-map-studio.vercel.app), select your headers, and preview the JSON output.
2. **Export config** — Download your `*.mapping.json` (or write it by hand).
3. **Extract anywhere** — Pass the file + config to the library or CLI to get structured JSON.

```ts
import { extractFromPath } from "@jeremiahmanalang/excel-mapping/node";
import config from "./invoice.mapping.json" with { type: "json" };

const { fields, warnings } = await extractFromPath("./invoice.xlsx", config);
```

## Features

- **Handles messy layouts** — Mix single key-value fields (`above`, `below`, `right`, `left`, fixed A1 or dynamic `top`/`bottom` text search) and multi-direction tables (`below`, `right`, `left`) on the same sheet.
- **Smart stopping rules** — `untilBlank`, `untilValue`, `limiter`, and `cellRange`.
- **Real-world safeguards** — Merged-header adjustment, hidden-row skipping, header-drift (`HEADER_MISMATCH`) and missing-anchor (`HEADER_NOT_FOUND`) warnings, and upload size/row limits.
- **Zero-lock-in JSON config** — Portable `specVersion: 1` format with built-in validation.

## Supported Languages & Runtimes

- **JavaScript & TypeScript** — Direct import in Node.js (20+), browsers (React, Next.js, Vue, etc.), Bun, and Deno.
- **Python, Go, Java, C#, PHP, Ruby, Rust, Shell** — Use the built-in CLI (`npx excel-mapping extract <file> <config.json>`) and read JSON from `stdout` *(requires Node.js 20+)*.

## License

MIT (bundles SheetJS Community Edition, Apache-2.0 — see `NOTICE`).