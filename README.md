# chaungoclong/simple-excel

High-performance streaming Excel & CSV reader/writer for PHP 8.4+, powered by a unified Rust `cdylib` (`calamine`, `rust_xlsxwriter`, `csv`) called via PHP FFI.

- **Formats supported (Read):** `.xlsx`, `.xlsm`, `.xls` (BIFF5/BIFF8), `.xlsb`, `.ods`, `.csv`, `.tsv`
- **Formats supported (Write):** `.xlsx` (multi-sheet), `.csv`, `.tsv` (with optional UTF-8 BOM)
- **Zero Composer runtime dependencies** — requires only `php: ^8.4` and `ext-ffi` (no `illuminate/support`, `spatie/simple-excel`, or `openspout`).
- **Modern PHP 8.4 OOP API:** `Reader`, `Writer`, `RowStream`, backed `FileType` enum, `final readonly class` DTOs/helpers, typed class constants, and named arguments.
- **Pipelined streaming:** Rust parses and serializes batches on a background thread while PHP decodes & processes the previous batch.
- **Column projection:** optional `selectColumns([...])` skips unused columns directly in Rust for minimal RAM usage.

## Supported Platforms & Distros

Prebuilt binaries attached to each GitHub Release work across PHP 8.4+ (NTS/ZTS) without needing a Rust toolchain:

| Platform | Target | Compatibility |
|---|---|---|
| Linux `x86_64` (glibc) | `linux-x86_64-gnu` | Built against **glibc 2.17** (Debian 9–13, Ubuntu 16.04–24.04, RHEL/Rocky/Alma 7–9, Amazon Linux 2/2023, Fedora, Arch) |
| Linux `aarch64` (glibc) | `linux-aarch64-gnu` | Built against **glibc 2.17** |
| Linux `x86_64` (musl) | `linux-x86_64-musl` | Alpine Linux (dynamically linked musl `cdylib`) |
| Linux `aarch64` (musl) | `linux-aarch64-musl` | Alpine Linux arm64 (dynamically linked musl `cdylib`) |
| macOS Apple Silicon | `darwin-arm64` | macOS 11+ |
| macOS Intel | `darwin-x86_64` | macOS 10.15+ |
| Windows `x86_64` | `windows-x86_64` | Windows x64 MSVC |

## Installation

### 1. Native (Linux / macOS / Windows)

```bash
composer require chaungoclong/simple-excel
vendor/bin/simple-excel-install
```

`simple-excel-install` automatically detects your OS, CPU architecture, and Linux libc (`glibc` vs `musl`), downloads the matching binary from GitHub Releases, verifies its SHA256 checksum, and installs it into `vendor/chaungoclong/simple-excel/native/lib/`.

Useful flags:
- `--version=v2.0.0` — install a specific release tag
- `--global` — install into `/usr/local/lib/` (and run `ldconfig` on Linux)
- `--dir=/custom/path` — install into a custom directory
- `--from-source` — compile `native/` locally with `cargo build --release`
- `--print-target` — display detected target triple & asset filename

### 2. Docker (Prebuilt Binary — Fast Build)

**Debian / Ubuntu (`php:8.4-fpm-bookworm` or `cli`):**
```dockerfile
FROM php:8.4-fpm-bookworm

RUN apt-get update && apt-get install -y --no-install-recommends libffi-dev curl \
    && docker-php-ext-install ffi \
    && curl -fsSL https://github.com/chaungoclong/simple-excel/releases/download/v2.0.0/libsimple_excel-linux-x86_64-gnu.so \
       -o /usr/local/lib/libsimple_excel.so \
    && ldconfig \
    && rm -rf /var/lib/apt/lists/*
```

**Alpine (`php:8.4-fpm-alpine` or `cli`):**
```dockerfile
FROM php:8.4-fpm-alpine

RUN apk add --no-cache libgcc libffi-dev curl \
    && docker-php-ext-install ffi \
    && curl -fsSL https://github.com/chaungoclong/simple-excel/releases/download/v2.0.0/libsimple_excel-linux-x86_64-musl.so \
       -o /usr/local/lib/libsimple_excel.so
```

### 3. Docker (Multi-Stage Build from Source)

See [`../Dockerfile`](../Dockerfile) (Debian Bookworm) and [`../Dockerfile.alpine`](../Dockerfile.alpine) (Alpine musl).
Note: when building the `cdylib` on Alpine (`musl`), `RUSTFLAGS="-C target-feature=-crt-static"` is required so `libsimple_excel.so` can be dynamically loaded via `dlopen`.

## PHP FFI Configuration (`ffi.enable`)

- **CLI:** works out of the box when `ext-ffi` is enabled (`ffi.enable=preload` allows runtime loading on CLI).
- **PHP-FPM / Web (recommended production setup):** use OPcache preloading instead of enabling `ffi.enable=true` globally:
  ```ini
  extension=ffi
  ffi.enable=preload
  opcache.enable=1
  opcache.preload=/path/to/vendor/chaungoclong/simple-excel/resources/preload.php
  opcache.preload_user=www-data
  ```

### Library Lookup Order

`RustLibrary` searches for `libsimple_excel.{so,dylib}` (`simple_excel.dll` on Windows) in this order:
1. Explicit `$libraryPath` argument or `SIMPLE_EXCEL_LIBRARY_PATH` environment variable
2. `<php extension_dir>/libsimple_excel.{so,dylib}`
3. `<package>/native/lib/libsimple_excel.{so,dylib}`
4. `/usr/local/lib/libsimple_excel.{so,dylib}`
5. `<package>/native/target/release/libsimple_excel.{so,dylib}`
6. System dynamic linker search path

## Usage

### Reading (`.xlsx`, `.xls`, `.xlsb`, `.ods`, `.csv`, `.tsv`)

```php
use Chaungoclong\SimpleExcel\Reader;

// Stream rows via foreach (zero-dependency RowStream)
foreach (Reader::create('data.xlsx')->getRows() as $row) {
    // $row is an associative array keyed by header
}

// Project only needed columns in Rust & receive batches directly (minimal RAM)
Reader::create('data.xlsx')
    ->selectColumns(['グロス', '進行フェーズ', '大エリア'])
    ->getBatches(batchSize: 1000)
    ->each(function (array $batch): void {
        foreach ($batch as $row) {
            // ...
        }
    });

// Read .xls with Vietnamese UTF-8, sheet selection, filter/map, and early stop
$rows = Reader::create('report.xls')
    ->fromSheetName('Báo cáo')
    ->trimHeaderRow()
    ->headersToSnakeCase()
    ->skip(1)
    ->getRows()
    ->take(100)
    ->all();
```

### Laravel `LazyCollection` Interop

Because `RowStream` implements `IteratorAggregate`, Laravel users can wrap it directly without any package dependency:

```php
use Chaungoclong\SimpleExcel\Reader;
use Illuminate\Support\LazyCollection;

$collection = LazyCollection::make(Reader::create('data.xlsx')->getRows());
```

### Writing (`.xlsx`, `.csv`, `.tsv`)

```php
use Chaungoclong\SimpleExcel\Writer;

Writer::create('output.xlsx')
    ->nameCurrentSheet('Scores')
    ->addRow(['name' => 'Nguyễn Văn An', 'score' => 95])
    ->addRow(['name' => 'Trần Thị Bình', 'score' => 88])
    ->addNewSheetAndMakeItCurrent('Summary')
    ->addRow(['metric' => 'total', 'value' => 183])
    ->close();
```

## Development & Verification

```bash
composer test      # Pest test suite
composer analyse   # PHPStan level 9
composer lint      # PHP-CS-Fixer (PER-CS2.0)
composer format    # Auto-fix code style
```
