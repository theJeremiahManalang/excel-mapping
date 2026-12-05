# `0.1.0-alpha.0` Release Checklist

Use this checklist before tagging and publishing `excel-mapping@0.1.0-alpha.0`.

## 1. Code, Build & Quality Gates

- [ ] Clean working tree (`git status` has no unintended changes).
- [ ] `pnpm format:check` passes.
- [ ] `pnpm lint` passes with 0 errors and 0 warnings (including browser-portability lint rules).
- [ ] `pnpm typecheck` passes with strict TypeScript.
- [ ] `pnpm build` succeeds and emits:
  - `packages/core/dist/index.js`, `index.cjs`, `index.d.ts`, `index.d.cts`
  - `packages/core/dist/node/index.js`, `index.cjs`, `index.d.ts`, `index.d.cts`
- [ ] `pnpm test` passes (spec, grid, resolver, SheetJS adapter, golden fixtures, limits, and browser-bundle portability tests).
- [ ] GitHub Actions CI passes on all Node LTS versions (`20`, `22`, `24`).

## 2. Package Metadata & Tarball Verification

- [ ] `packages/core/package.json` version is `0.1.0-alpha.0`.
- [ ] `LICENSE` and `packages/core/LICENSE` match the chosen license (`MIT`).
- [ ] `CHANGELOG.md` has the `0.1.0-alpha.0` release date and summary.
- [ ] Run `pnpm --filter excel-mapping pack` and inspect tarball contents:
  - Includes `dist/`, `README.md`, `LICENSE`, `package.json`.
  - Excludes `src/`, `tests/`, `scripts/`, `fixtures/`.
- [ ] Smoke-test the packed tarball in an isolated scratch project:
  - Node ESM (`import ... from "excel-mapping"` and `"excel-mapping/node"`).
  - Node CJS (`require("excel-mapping")` and `"excel-mapping/node"`).
  - Bare browser bundle (`esbuild --bundle --platform=browser`) with no Node globals.

## 3. SheetJS Attribution & Publishing

- [x] SheetJS Community Edition `0.20.3` (Apache-2.0) is installed from the official CDN tarball (`devDependencies`) and bundled into `dist/`, with attribution in `packages/core/NOTICE`.
- [x] `packages/core/package.json` runtime `dependencies` contains only `zod`, so `excel-mapping` publishes cleanly to public `npmjs.org` and installs in pnpm 10+/12+ with default security settings.

## 4. Tag & Publish

- [ ] Commit release version & changelog updates.
- [ ] Tag release: `git tag v0.1.0-alpha.0 && git push origin v0.1.0-alpha.0`.
- [ ] Publish prerelease under `alpha` dist-tag:
  ```bash
  pnpm --filter excel-mapping publish --tag alpha --access public
  ```
- [ ] Verify installation from registry in a fresh directory (`npm i excel-mapping@alpha`).
