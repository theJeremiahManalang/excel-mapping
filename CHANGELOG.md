# Changelog

All notable changes to `excel-mapping` will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.0-alpha.0] - Unreleased

### Added

- Declarative mapping configuration specification (`specVersion: 1`) with Zod v4 validation (`validateConfig`), Draft 2020-12 JSON Schema export (`mappingConfigJsonSchema`, `getMappingConfigJsonSchema`), and key normalization (`suggestKey`, `isValidKey`).
- Parser-agnostic `Grid` model (`createGrid`, `createGridFromArray`) with merged cell resolution, formatted/raw value modes, trimming, hidden row metadata, and A1 reference helpers (`A`..`XFD`).
- Pure range resolver (`resolveHeaderRange`, `resolveDataRange`, `resolveRanges`) supporting `single` and `continuous` occurrences, `below` / `right` / `left` directions, and `cellRange` / `limiter` / `untilValue` / `untilBlank` range types.
- Swappable `WorkbookAdapter` interface and SheetJS `0.20.3` adapter (official SheetJS CDN tarball) with cached-value-only reading and upfront safety limits (`maxFileBytes`, `maxRows`, `maxCells`).
- Extraction API (`extract`, `extractFromGrid`) with layout drift detection (`HEADER_MISMATCH`), structured warnings (`RANGE_TRUNCATED`, `EMPTY_RESULT`, `MERGED_CELL_ADJUSTED`), `strict` mode (`StrictModeError`), and typed errors (`InvalidConfigError`, `UnsupportedFileError`, `LimitExceededError`).
- Node-only entry point (`excel-mapping/node`) providing `extractFromPath` and `parseWorkbookFromPath` with upfront `fs.stat()` file-size enforcement.
- Dual ESM + CJS builds with `.d.ts`/`.d.cts` type declarations and automated browser-portability tests.
