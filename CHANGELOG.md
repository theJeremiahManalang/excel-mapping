# Changelog

All notable changes to `excel-mapping` will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.2.1] - 2026-12-23

### Added

- Targeted extraction filters on `extract()` / `extractFromGrid()` / `extractFromPath()`: `mappingKey` (single key, array of keys, or `"*"`) and `columns` filter for continuous mappings.
- Headerless continuous mappings (`hasHeader: false`) with positional `columns[].position` mapping (column letters for `below` or 1-based row numbers for `right`/`left`).
- Connected multi-section tables via `parentKey`, merging headerless continuous mappings into a parent headered continuous mapping.
- `skipBlank` option on continuous mappings (`limiter`, `untilValue`, `cellRange`) to skip blank rows/columns inside an active range.
- Primary key template validation (`primary: true` on headered continuous mappings) and typed `PrimaryKeyValidationError` (`missingColumns`) to reject mismatched uploads early.

### Changed

- Rewrote `packages/core/README.md` with a 3-line Excel Map Studio quickstart, language-friendly usage examples (TypeScript/JavaScript, Python, and CLI), `0.2.1` recipes, and self-contained API/error reference tables.

## [0.2.0] - 2026-12-09

### Added

- Support for `exact` range type in `single` occurrence mappings to read the value directly from the header anchor cell itself.
- Support for `above` direction in `single` occurrence mappings.

## [0.1.0] - 2026-12-06

### Added

- Declarative mapping configuration specification (`specVersion: 1`) with Zod v4 validation (`validateConfig`), Draft 2020-12 JSON Schema export (`mappingConfigJsonSchema`, `getMappingConfigJsonSchema`), and key normalization (`suggestKey`, `isValidKey`).
- Parser-agnostic `Grid` model (`createGrid`, `createGridFromArray`) with merged cell resolution, formatted/raw value modes, trimming, hidden row metadata, and A1 reference helpers (`A`..`XFD`).
- Pure range resolver (`resolveHeaderRange`, `resolveDataRange`, `resolveRanges`) supporting `single` (`above` / `below` / `right` / `left`, fixed A1 or dynamic `top` / `bottom` case-insensitive search) and `continuous` (`below` / `right` / `left`) occurrences with `cellRange` / `limiter` / `untilValue` / `untilBlank` range types.
- Swappable `WorkbookAdapter` interface and SheetJS `0.20.3` adapter (official SheetJS CDN tarball) with cached-value-only reading, trailing empty row/column trimming & empty merge clamping (keeping `A1` and interior blanks intact), and upfront safety limits (`maxFileBytes`, `maxRows`, `maxCells`).
- Extraction API (`extract`, `extractFromGrid`, `extractHeaderColumns`) with custom continuous `columns` alias mapping (`{ key, labels[] }`), merged-hidden header cell skipping, layout drift detection (`HEADER_MISMATCH`), structured warnings (`HEADER_NOT_FOUND`, `RANGE_TRUNCATED`, `EMPTY_RESULT`, `MERGED_CELL_ADJUSTED`), `strict` mode (`StrictModeError`), and typed errors (`InvalidConfigError`, `UnsupportedFileError`, `LimitExceededError`).
- Node-only entry point (`excel-mapping/node`) providing `extractFromPath` and `parseWorkbookFromPath` with upfront `fs.stat()` file-size enforcement.
- Dual ESM + CJS builds with `.d.ts`/`.d.cts` type declarations and automated browser-portability tests.
