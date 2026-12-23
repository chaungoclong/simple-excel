# chaungoclong/simple-excel

Extend [`spatie/simple-excel`](https://github.com/spatie/simple-excel) v3 with streaming **`.xls` (BIFF5/BIFF8)** reading powered by [`libxls`](https://github.com/libxls/libxls) v1.6.4 and **PHP FFI** — without forking or replacing `spatie/simple-excel`.

- **`.xls` (Read)**: Streamed row-by-row via `XlsFfiReader` (`Generator` -> `Illuminate\Support\LazyCollection`).
- **`.xlsx`, `.csv`, `.ods` (Read)**: Delegated directly to `Spatie\SimpleExcel\SimpleExcelReader`.
- **Write**: Delegated directly to `Spatie\SimpleExcel\SimpleExcelWriter`.

## Requirements

- PHP `^8.3`
- `ext-ffi`
- `ext-libxls` — provided by [`chaungoclong/php-ext-libxls`](https://github.com/chaungoclong/php-ext-libxls) via [PIE](https://github.com/php/pie)

## Installation

### How automatic extension installation works (PIE)

Because Composer itself cannot compile C extensions, `chaungoclong/simple-excel` declares `"ext-libxls": "*"` in `composer.json`.
When using **PIE** (the official PHP Foundation replacement for PECL), running `pie install` in your project root inspects `composer.lock`, detects the missing `ext-libxls` requirement, and automatically installs **`chaungoclong/php-ext-libxls`**:

```bash
# In your project directory (after composer install / composer require)
pie install

# Non-interactive / CI mode
pie install --no-interaction --select=libxls=chaungoclong/php-ext-libxls
```

> **Note:** If you haven't installed `ext-libxls` yet when running `composer require`, either install it with `pie install chaungoclong/php-ext-libxls` first, or add `--ignore-platform-req=ext-libxls` to `composer require` and then run `pie install`.

---

### Option 1: Install directly on Host

#### 1.1 Install build prerequisites

**Ubuntu / Debian**
```bash
sudo apt-get update
sudo apt-get install -y php8.4-dev php8.4-ffi build-essential autoconf libtool pkg-config libffi-dev unzip git curl
```
*(Replace `8.4` with `8.3` if running PHP 8.3.)*

**Fedora / RHEL**
```bash
sudo dnf install -y php-devel php-ffi gcc make autoconf libtool pkgconf-pkg-config libffi-devel unzip git curl
```

**macOS (Homebrew)**
```bash
brew install php autoconf libtool pkg-config
```

#### 1.2 Install PIE (once per machine)

```bash
curl -fsSL https://github.com/php/pie/releases/latest/download/pie.phar -o pie.phar
sudo install -m 0755 pie.phar /usr/local/bin/pie
rm pie.phar
```

#### 1.3 Install extension & package

```bash
# Install the native libxls extension directly
pie install chaungoclong/php-ext-libxls

# Or from a local checkout during development
pie repository:add path /path/to/php-ext-libxls
pie install chaungoclong/php-ext-libxls:@dev

# Then require this package
composer require chaungoclong/simple-excel
```

#### 1.4 Verify on Host

```bash
php -m | grep -i libxls
php --ri libxls
php -m | grep -i ffi
```

---

### Option 2: Install inside Docker (Production & Dev)

PIE publishes an official binary-only image (`ghcr.io/php/pie:bin`). Using BuildKit's `--mount=type=bind` keeps the final image slim without leaving `pie` or build tools behind.

#### 2.1 Debian-based PHP image (`php:8.4-fpm-bookworm` / `php:8.4-cli-bookworm`)

```dockerfile
FROM php:8.4-fpm-bookworm

# Install FFI + chaungoclong/php-ext-libxls via PIE
RUN --mount=type=bind,from=ghcr.io/php/pie:bin,source=/pie,target=/usr/local/bin/pie \
    set -eux; \
    apt-get update; \
    apt-get install -y --no-install-recommends \
        autoconf \
        build-essential \
        libtool \
        pkg-config \
        libffi-dev \
        libzip-dev \
        git \
        unzip; \
    docker-php-ext-install -j"$(nproc)" ffi zip; \
    pie install --no-interaction chaungoclong/php-ext-libxls; \
    apt-get purge -y --auto-remove autoconf build-essential libtool pkg-config; \
    rm -rf /var/lib/apt/lists/*

# Enable FFI in production via OPcache preload (recommended for PHP-FPM)
RUN printf "ffi.enable=preload\nopcache.enable=1\nopcache.preload=/var/www/html/vendor/chaungoclong/simple-excel/resources/preload.php\n" \
    > /usr/local/etc/php/conf.d/zz-libxls-ffi.ini
```

*(For CLI-only containers, replace `ffi.enable=preload` with `ffi.enable=true`.)*

#### 2.2 Alpine-based PHP image (`php:8.4-fpm-alpine` / `php:8.4-cli-alpine`)

```dockerfile
FROM php:8.4-fpm-alpine

# Runtime library for libffi stays; build tools are removed afterwards
RUN --mount=type=bind,from=ghcr.io/php/pie:bin,source=/pie,target=/usr/local/bin/pie \
    set -eux; \
    apk add --no-cache libffi libzip; \
    apk add --no-cache --virtual .build-deps \
        autoconf \
        build-base \
        libtool \
        pkgconfig \
        libffi-dev \
        libzip-dev \
        linux-headers \
        git \
        unzip; \
    docker-php-ext-install -j"$(nproc)" ffi zip; \
    pie install --no-interaction chaungoclong/php-ext-libxls; \
    apk del .build-deps

RUN printf "ffi.enable=preload\nopcache.enable=1\nopcache.preload=/var/www/html/vendor/chaungoclong/simple-excel/resources/preload.php\n" \
    > /usr/local/etc/php/conf.d/zz-libxls-ffi.ini
```

#### 2.3 Verify inside Docker

```bash
docker compose run --rm app php -m | grep -iE 'ffi|libxls'
docker compose run --rm app php --ri libxls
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
php examples/05-benchmark-max-xls-65536.php              # Max BIFF8 .xls (65,536 rows)
php examples/06-benchmark-1m-rows.php                    # 1,000,000 rows (.csv default)
php examples/06-benchmark-1m-rows.php --format=xlsx      # 1,000,000 rows (.xlsx)
```

> **Note:** The binary `.xls` (BIFF8) specification uses a 16-bit row index, so a single `.xls` worksheet cannot exceed **65,536 rows** (1 header + 65,535 data rows). Use `.csv` or `.xlsx` for 1M-row benchmarks.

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
