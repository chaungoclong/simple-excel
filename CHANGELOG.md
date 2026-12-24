# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [2.1.0] - 2026-12-24

### Added

- Zero-dependency lazy stream `RowStream` (`final readonly class` implementing `Countable` and `IteratorAggregate`) with `chunk()`, `each()`, `map()`, `filter()`, `skip()`, `take()`, `first()`, `all()`, and `count()`.
- `Reader::getBatches(?int $batchSize = null)` to stream decoded Rust batches directly without unpacking/re-chunking rows in PHP.
- Modern PHP 8.4 value types and DTOs under `src/Support/`:
  - `FileType` backed enum (`xls`, `xlsx`, `xlsm`, `xlsb`, `csv`, `ods`, `tsv`) with magic-byte/MIME detection.
  - `HeaderTransformer` (`final readonly class`) with pure PHP UTF-8 `snakeCase()`.
  - `DateHydrator` (`final readonly class`) for UTC `DateTimeImmutable` hydration.
  - `ReaderOptions` and `WriterOptions` (`final readonly class` DTOs) replacing multi-argument FFI wrapper signatures.
- Unit tests `tests/RowStreamTest.php` and `tests/HeaderTransformerTest.php`.

### Changed

- Removed `illuminate/support` from runtime dependencies (**0 Composer runtime dependencies**: `php: ^8.4` and `ext-ffi` only).
- Renamed `SimpleExcelReader` → `Reader`, `SimpleExcelWriter` → `Writer`, and moved `Ffi\RustLibrary` → `RustLibrary` (no single-class directories).
- Adopted PHP 8.4 typed class constants, `final readonly class` where applicable, and named arguments throughout `src/`.
- Replaced magic strings/numbers across `Reader`, `Writer`, `RustLibrary`, and `FileType` with enums and typed constants.

### Removed

- `illuminate/support` runtime dependency (and transitive `illuminate/collections`, `nesbot/carbon`, `voku/portable-ascii`, etc.).
- `SimpleExcelReader`, `SimpleExcelWriter`, and `Ffi\RustLibrary` (replaced by `Reader`, `Writer`, and `RustLibrary`).

## [2.0.0] - 2026-12-24

### Added

- Unified Rust `cdylib` (`libsimple_excel`) powered by `calamine` (with `dates`), `rust_xlsxwriter`, and `csv`, called via PHP FFI with pipelined background batch streaming (`sync_channel`).
- Full multi-format reading (`.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`, `.csv`, `.tsv`) and writing (`.xlsx` multi-sheet, `.csv`, `.tsv` with optional UTF-8 BOM) through `Chaungoclong\SimpleExcel\Ffi\RustLibrary`.
- `SimpleExcelReader::selectColumns()`, `SimpleExcelReader::useDelimiter()`, and `SimpleExcelReader::batchSize()` for column projection, CSV/TSV delimiter control, and batch tuning.
- Auto-detecting binary installer CLI (`bin/simple-excel-install`) supporting Linux `glibc >= 2.17` (`x86_64`/`aarch64`), Alpine `musl` (`x86_64`/`aarch64`), macOS (`arm64`/`x86_64`), and Windows (`x86_64`) with SHA256 verification.
- Rust formatting and linting (`rustfmt` and `clippy -D warnings`) via `native/rustfmt.toml`, Composer scripts (`lint:rust`, `format:rust`), and GitHub Actions (`rust-quality` job in `ci.yml`).
- Multi-distro CI matrix (Debian Bullseye, Debian Bookworm, Alpine musl, macOS arm64) and automated 7-target native release builds with `SHA256SUMS.txt` in `release.yml`.
- `LibraryNotFoundException` and FFI headers `resources/simple_excel_ffi.h` and `resources/simple_excel_ffi_preload.h`.

### Changed

- Replaced `spatie/simple-excel` (OpenSpout) and `libxls` with the Rust FFI engine (~71× faster streaming on the 75,000-row `.xlsx` benchmark while keeping `LazyCollection` compatibility).
- Simplified `SimpleExcelWriter::create()` signature to `(string $file, string $type = '', ?string $delimiter = null, ?bool $shouldAddBom = null, ?string $libraryPath = null)`.
- Replaced `spatie/simple-excel` and `ext-libxls` dependencies in `composer.json` with `illuminate/support` (`^11.0 || ^12.0`).
- Updated `resources/preload.php`, `README.md`, and Dockerfiles for the Rust FFI engine.

### Removed

- `spatie/simple-excel`, `openspout/openspout`, and `ext-libxls` dependencies.
- `XlsFfiReader`, `LibxlsNotFoundException`, `ExcelDateConverter`, `resources/xls_ffi.h`, and `resources/xls_ffi_preload.h`.

## [1.0.2] - 2026-12-23

### Added

- Tests verifying runtime FFI loading on CLI with `ffi.enable=preload` and rejection when `ffi.enable=false`.

### Changed

- Allowed runtime FFI loading on CLI when `ffi.enable=preload`.
- Resolved `vendor/autoload.php` in example scripts.

## [1.0.1] - 2026-12-23

### Added

- Automated GitHub Release workflow on `v*` tags.

### Changed

- Required PHP `^8.4` and tightened dependencies for OpenSpout v5.

## [1.0.0] - 2026-12-23

### Added

- Initial release with streaming `.xls` (BIFF5/BIFF8) reading via `libxls` PHP FFI and delegation to `spatie/simple-excel` for `.xlsx`, `.csv`, `.ods`, and writing.
- `ext-libxls` requirement for PIE auto-installation and host/Docker setup documentation.
- Streaming benchmarks for max BIFF8 `.xls` (65,536 rows) and 1M-row CSV/XLSX files.

[Unreleased]: https://github.com/chaungoclong/simple-excel/compare/v2.1.0...HEAD
[2.1.0]: https://github.com/chaungoclong/simple-excel/compare/v2.0.0...v2.1.0
[2.0.0]: https://github.com/chaungoclong/simple-excel/compare/v1.0.2...v2.0.0
[1.0.2]: https://github.com/chaungoclong/simple-excel/compare/v1.0.1...v1.0.2
[1.0.1]: https://github.com/chaungoclong/simple-excel/compare/v1.0.0...v1.0.1
[1.0.0]: https://github.com/chaungoclong/simple-excel/releases/tag/v1.0.0
