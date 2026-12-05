# Minimal Node HTTP Upload Backend Example

A zero-dependency Node.js HTTP server showing how to accept uploaded `.xlsx`/`.csv` files, run `excel-mapping`, and map typed errors to HTTP status codes (`400`, `413`, `422`).

## Run Locally

1. Build the library first from the repo root:
   ```powershell
   pnpm.cmd build
   ```
2. Start the server:
   ```powershell
   node examples/node-http-upload/server.mjs
   ```
3. Upload a sample spreadsheet:
   ```powershell
   curl.exe -X POST --data-binary "@fixtures/clean-table.xlsx" http://localhost:3000/extract
   ```

### Optional Query Parameters & Headers

- `?valueMode=raw` — return raw typed values (numbers, `Date`s) instead of formatted display strings.
- `?strict=true` — return HTTP `422` if any warning (such as `HEADER_MISMATCH`) is emitted.
- `x-mapping-config: <json>` — pass a custom `MappingConfig` JSON string per request (defaults to `fixtures/clean-table.config.json`).
