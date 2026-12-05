import { readFileSync } from "node:fs";
import { createServer } from "node:http";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import {
  InvalidConfigError,
  LimitExceededError,
  StrictModeError,
  UnsupportedFileError,
  extract,
} from "../../packages/core/dist/index.js";

const EXAMPLE_DIR = dirname(fileURLToPath(import.meta.url));
const DEFAULT_CONFIG = JSON.parse(
  readFileSync(join(EXAMPLE_DIR, "../../fixtures/clean-table.config.json"), "utf8"),
);

const MAX_UPLOAD_BYTES = 10 * 1024 * 1024; // 10 MiB

function sendJson(res, statusCode, payload) {
  const body = JSON.stringify(payload, null, 2);
  res.writeHead(statusCode, {
    "content-type": "application/json; charset=utf-8",
    "content-length": Buffer.byteLength(body),
  });
  res.end(body);
}

async function readBodyWithinLimit(req, maxBytes) {
  const chunks = [];
  let total = 0;
  for await (const chunk of req) {
    total += chunk.length;
    if (total > maxBytes) {
      throw new LimitExceededError("maxFileBytes", total, maxBytes);
    }
    chunks.push(chunk);
  }
  const buffer = Buffer.concat(chunks);
  return new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
}

export function createExtractionServer() {
  return createServer(async (req, res) => {
    const url = new URL(req.url ?? "/", "http://localhost");

    if (req.method === "GET" && url.pathname === "/health") {
      sendJson(res, 200, { ok: true });
      return;
    }

    if (req.method === "POST" && url.pathname === "/extract") {
      try {
        const bytes = await readBodyWithinLimit(req, MAX_UPLOAD_BYTES);

        // Pass a custom JSON config via the `x-mapping-config` header, or use the sample config
        const configHeader = req.headers["x-mapping-config"];
        const config = typeof configHeader === "string" ? JSON.parse(configHeader) : DEFAULT_CONFIG;

        const strict = url.searchParams.get("strict") === "true";
        const valueMode = url.searchParams.get("valueMode") === "raw" ? "raw" : "formatted";

        const result = await extract(bytes, config, {
          valueMode,
          strict,
          limits: {
            maxFileBytes: MAX_UPLOAD_BYTES,
            maxRows: 50_000,
            maxCells: 500_000,
          },
        });

        sendJson(res, 200, {
          data: result.fields,
          warnings: result.warnings,
          meta: result.meta,
        });
      } catch (err) {
        if (err instanceof InvalidConfigError) {
          sendJson(res, 400, { error: err.code, issues: err.issues });
        } else if (err instanceof UnsupportedFileError) {
          sendJson(res, 400, { error: err.code, message: err.message });
        } else if (err instanceof LimitExceededError) {
          sendJson(res, 413, {
            error: err.code,
            limit: err.limit,
            actual: err.actual,
            max: err.max,
          });
        } else if (err instanceof StrictModeError) {
          sendJson(res, 422, { error: err.code, warnings: err.warnings });
        } else if (err instanceof SyntaxError) {
          sendJson(res, 400, { error: "INVALID_JSON", message: err.message });
        } else {
          sendJson(res, 500, { error: "INTERNAL_ERROR", message: String(err) });
        }
      }
      return;
    }

    sendJson(res, 404, { error: "NOT_FOUND" });
  });
}

// Start directly when executed from CLI (`node examples/node-http-upload/server.mjs`)
if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const port = Number(process.env["PORT"] ?? 3000);
  const server = createExtractionServer();
  server.listen(port, () => {
    console.log(`excel-mapping example server listening on http://localhost:${port}`);
    console.log(`POST an .xlsx/.csv file to http://localhost:${port}/extract`);
  });
}
