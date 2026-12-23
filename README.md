# chaungoclong/simple-excel

Extend [`spatie/simple-excel`](https://github.com/spatie/simple-excel) v3 with streaming **`.xls` (BIFF5/BIFF8)** reading powered by [`libxls`](https://github.com/libxls/libxls) v1.6.4 and **PHP FFI** — without forking or replacing `spatie/simple-excel`.

- **`.xls` (Read)**: Streamed row-by-row via `XlsFfiReader` (`Generator` -> `Illuminate\Support\LazyCollection`).
- **`.xlsx`, `.csv`, `.ods` (Read)**: Delegated directly to `Spatie\SimpleExcel\SimpleExcelReader`.
- **Write**: Delegated directly to `Spatie\SimpleExcel\SimpleExcelWriter`.

## Requirements

- PHP `^8.3`
- `ext-ffi`
- `chaungoclong/php-ext-libxls` (installed via PIE into `extension_dir`)

## Installation

1. Install the native `libxls` shared library via [PIE](https://github.com/php/pie):

```bash
pie install chaungoclong/php-ext-libxls
```

Or from a local checkout:

```bash
pie repository:add path ../php-ext-libxls
pie install chaungoclong/php-ext-libxls:@dev
```

2. Install this package via Composer:

```bash
composer require chaungoclong/simple-excel
```

## Usage

```php
use Chaungoclong\SimpleExcel\SimpleExcelReader;
use Chaungoclong\SimpleExcel\SimpleExcelWriter;

// Stream .xls with LazyCollection (UTF-8 Vietnamese, numbers, dates, formulas)
$rows = SimpleExcelReader::create('/path/to/file.xls')
    ->fromSheet(1) // 1-based, same as spatie/simple-excel
    ->headersToSnakeCase()
    ->skip(0)
    ->take(100)
    ->getRows();

foreach ($rows as $row) {
    // ...
}

// Select sheet by name
SimpleExcelReader::create('/path/to/multi_sheet.xls')
    ->fromSheetName('Báo cáo')
    ->getRows();

// No header row
SimpleExcelReader::create('/path/to/raw.xls')
    ->noHeaderRow()
    ->getRows();

// .xlsx / .csv / .ods automatically delegate to spatie/simple-excel
SimpleExcelReader::create('/path/to/file.xlsx')->getRows();

// Writing delegates to spatie/simple-excel
SimpleExcelWriter::create('/path/to/out.xlsx')
    ->addRow(['name' => 'An', 'score' => 95])
    ->close();
```

### Library Resolution Order

`XlsFfiReader` resolves `libxls` in the following order:

1. OPcache-preloaded FFI scope `libxls` (when no explicit override is set).
2. Explicit `$libraryPath` argument or `LIBXLS_LIBRARY_PATH` environment variable.
3. `extension_dir/php_libxls.dll` (Windows) and `extension_dir/libxls.{so|dll|dylib}` (PIE default).
4. System library fallback (`php_libxls.dll`, `libxlsreader.*`, `libxls.*`).

## Examples

Runnable examples live in [`examples/`](examples/) and automatically generate sample `.xls` files in `sys_get_temp_dir()` when no path argument is supplied:

```bash
php examples/01-read-xls-basic.php
php examples/02-read-xls-sheets-and-headers.php
php examples/03-streaming-memory-benchmark.php
php examples/04-delegate-xlsx-csv-write.php
```

## Quality & Testing

```bash
composer lint      # PER Coding Style 2.0 check (php-cs-fixer --dry-run)
composer format    # Auto-fix formatting to PER Coding Style 2.0
composer analyse   # PHPStan Level 9 static analysis
composer test      # Pest test suite (incl. C vs FFI ABI layout verification)
```

## Multi-OS & Distro Support

| OS / Distro | Libc / Toolchain | PHP Versions | CI / Local Status |
| --- | --- | --- | --- |
| Debian Bookworm | glibc + gcc | 8.3, 8.4 | Docker + GitHub CI |
| Ubuntu Latest | glibc + gcc | 8.3, 8.4 | GitHub CI (+ PIE install) |
| Alpine Linux | musl + gcc | 8.3, 8.4 | Docker + GitHub CI |
| Fedora 41 | glibc + gcc | system PHP | `php-ext-libxls` GitHub CI |
| macOS | clang + `-liconv` / `xlocale.h` | 8.3, 8.4 | GitHub CI |
| Windows x64 | MSVC (`config.w32`, `php_libxls.dll`) | 8.3, 8.4 | FFI + loader ready |

## PHP-FPM / Web Configuration (`ffi.enable`)

On CLI, `ffi.enable=true` works out of the box. On PHP-FPM/Web, PHP defaults to `ffi.enable=preload`.

### Option A: OPcache Preload (Recommended for Production)

```ini
ffi.enable=preload
opcache.enable=1
opcache.preload=/path/to/vendor/chaungoclong/simple-excel/resources/preload.php
opcache.preload_user=www-data
```

### Option B: Enable FFI Directly

```ini
ffi.enable=true
```

## Docker Workspace Development

Run from the workspace root containing both `php-ext-libxls/` and `simple-excel/`:

```bash
# Build both Debian Bookworm and Alpine musl images (override PHP_VERSION=8.3 if needed)
docker compose build

# Debian Bookworm (PHP 8.4)
docker compose run --rm app composer lint
docker compose run --rm app composer analyse
docker compose run --rm app composer test

# Alpine Linux (musl, PHP 8.4)
docker compose run --rm alpine composer test
```

> **Note (PHP 8.3):** `spatie/simple-excel` v3.11+ supports `openspout/openspout` ^4.30 (PHP 8.3) or ^5.0 (PHP 8.4+). On PHP 8.3, Composer's audit check may flag `openspout` 4.x depending on active advisories; PHP 8.4 uses `openspout` ^5.x cleanly.
