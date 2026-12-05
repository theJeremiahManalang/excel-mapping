# Versioning & Compatibility Policy

`excel-mapping` separates **package versioning** (SemVer) from **configuration schema versioning** (`specVersion`).

## 1. Package Versioning (SemVer)

- **Pre-1.0 (`0.x.y`)**:
  - Patch releases (`0.1.x`) contain bug fixes, documentation updates, and non-breaking improvements.
  - Minor releases (`0.x.0`) may introduce new features or breaking API changes while the API stabilizes during alpha/beta.
  - Prereleases use `-alpha.N`, `-beta.N`, `-rc.N` suffixes (e.g. `0.1.0-alpha.0`).
- **1.0.0 and above**:
  - **MAJOR**: breaking changes to the public TypeScript API, warning/error contracts, or dropping support for an older Node LTS version.
  - **MINOR**: backwards-compatible additions (new options, new optional `specVersion`, new warning codes or helpers).
  - **PATCH**: backwards-compatible bug fixes and security updates.

## 2. Config Schema Versioning (`specVersion`)

Every portable JSON configuration declares an integer `"specVersion"` (currently `1`).

- **Backwards compatibility**: a newer release of `excel-mapping` MUST continue reading all previously supported `specVersion`s (for example, when `specVersion: 2` is introduced, the library will still accept `specVersion: 1` configs).
- **Forward safety**: if a config declares an unknown or newer `specVersion` that the installed library does not understand, `validateConfig()` returns `{ ok: false, errors }` and `extract()` rejects with `InvalidConfigError` stating the unsupported version and the supported versions.
- **Additive changes within a `specVersion`**: only strictly optional fields with backwards-compatible defaults may be added without bumping `specVersion`.

## 3. Public API & Warning Code Stability

- **Public surface**: only symbols exported from `excel-mapping` and `excel-mapping/node` are covered by SemVer. Internal file paths under `dist/` are not public API.
- **Warning codes**: `RANGE_TRUNCATED`, `HEADER_MISMATCH`, `EMPTY_RESULT`, and `MERGED_CELL_ADJUSTED` are stable string identifiers; existing codes will not be renamed or repurposed without a major version bump.
- **Error classes**: `ExcelMappingError`, `InvalidConfigError`, `UnsupportedFileError`, `LimitExceededError`, and `StrictModeError` expose stable `.code` properties for programmatic handling.
