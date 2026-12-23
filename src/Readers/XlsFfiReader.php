<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Readers;

use Chaungoclong\SimpleExcel\Exceptions\FfiNotEnabledException;
use Chaungoclong\SimpleExcel\Exceptions\LibxlsNotFoundException;
use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use Chaungoclong\SimpleExcel\Support\ExcelDateConverter;
use FFI;
use FFI\CData;
use FFI\Exception as FfiException;
use Generator;

class XlsFfiReader
{
    public const RECORD_BLANK = 0x0201;
    public const RECORD_MULBLANK = 0x00BE;
    public const RECORD_NUMBER = 0x0203;
    public const RECORD_RK = 0x027E;
    public const RECORD_MULRK = 0x00BD;
    public const RECORD_LABELSST = 0x00FD;
    public const RECORD_LABEL = 0x0204;
    public const RECORD_RSTRING = 0x00D6;
    public const RECORD_BOOLERR = 0x0205;
    public const RECORD_FORMULA = 0x0006;
    public const RECORD_FORMULA_ALT = 0x0406;

    /** @var array<string, FFI> */
    private static array $ffiCache = [];

    private static ?FFI $scopedFfi = null;

    private string $headerPath;

    public function __construct(
        private ?string $libraryPath = null,
        ?string $headerPath = null,
    ) {
        $this->headerPath = $headerPath ?? dirname(__DIR__, 2) . '/resources/xls_ffi.h';
    }

    public function getLibraryVersion(): string
    {
        $ffi = $this->loadFfi();
        $version = $ffi->xls_getVersion();

        return is_string($version) ? $version : '';
    }

    /**
     * @return list<string>
     */
    public function getSheetNames(string $filePath): array
    {
        $this->assertFileReadable($filePath);
        $ffi = $this->loadFfi();

        $wb = null;
        try {
            $wb = $this->openWorkbook($ffi, $filePath);
            $count = (int) $wb->sheets->count;
            $names = [];

            for ($i = 0; $i < $count; $i++) {
                $namePtr = $wb->sheets->sheet[$i]->name;
                $names[] = $namePtr !== null ? FFI::string($namePtr) : '';
            }

            return $names;
        } finally {
            if ($wb !== null) {
                $ffi->xls_close_WB($wb);
                $wb = null;
            }
        }
    }

    /**
     * Stream rows from an .xls worksheet as a Generator.
     *
     * @param int|string $sheet 0-based sheet index or exact sheet name.
     * @return Generator<int, list<mixed>>
     */
    public function readRows(
        string $filePath,
        int|string $sheet = 0,
        bool $preserveDateTimeFormatting = false,
    ): Generator {
        $this->assertFileReadable($filePath);
        $ffi = $this->loadFfi();

        $wb = null;
        $ws = null;

        try {
            $wb = $this->openWorkbook($ffi, $filePath);
            $sheetIndex = $this->resolveSheetIndex($wb, $sheet);

            $ws = $ffi->xls_getWorkSheet($wb, $sheetIndex);
            if ($ws === null) {
                throw new XlsReadException(sprintf(
                    'Could not open worksheet at index %d in "%s".',
                    $sheetIndex,
                    $filePath
                ));
            }

            $parseErr = $ffi->xls_parseWorkSheet($ws);
            if ($parseErr !== 0) {
                $errorMsg = $ffi->xls_getError($parseErr);
                throw new XlsReadException(sprintf(
                    'Failed to parse worksheet %d in "%s": %s',
                    $sheetIndex,
                    $filePath,
                    is_string($errorMsg) ? $errorMsg : "error code {$parseErr}"
                ));
            }

            $is1904 = ((int) $wb->is1904) !== 0;
            $xfIsDate = $this->buildXfDateMap($wb);

            $lastRow = (int) $ws->rows->lastrow;
            $lastCol = (int) $ws->rows->lastcol;
            $rowArray = $ws->rows->row;

            if ($rowArray === null) {
                return;
            }

            for ($r = 0; $r <= $lastRow; $r++) {
                $row = $ffi->xls_row($ws, $r);
                if ($row === null || $row->cells->cell === null) {
                    yield array_fill(0, $lastCol + 1, '');
                    continue;
                }

                $cellCount = (int) $row->cells->count;
                $cells = $row->cells->cell;
                $values = [];

                for ($c = 0; $c <= $lastCol; $c++) {
                    if ($c >= $cellCount) {
                        $values[] = '';
                        continue;
                    }

                    $cell = $cells[$c];
                    $values[] = $this->convertCell($cell, $xfIsDate, $is1904, $preserveDateTimeFormatting);
                }

                yield $values;
            }
        } finally {
            if ($ws !== null) {
                $ffi->xls_close_WS($ws);
                $ws = null;
            }
            if ($wb !== null) {
                $ffi->xls_close_WB($wb);
                $wb = null;
            }
        }
    }

    public function loadFfi(): FFI
    {
        if (! extension_loaded('ffi')) {
            throw FfiNotEnabledException::missingExtension();
        }

        $envPath = getenv('LIBXLS_LIBRARY_PATH');
        $explicitPath = $this->libraryPath ?: ($envPath !== false && $envPath !== '' ? $envPath : null);

        // 1. Prefer OPcache-preloaded FFI scope when no explicit library override is requested.
        if ($explicitPath === null) {
            if (self::$scopedFfi !== null) {
                return self::$scopedFfi;
            }

            try {
                self::$scopedFfi = FFI::scope('libxls');

                return self::$scopedFfi;
            } catch (FfiException) {
                // Scope not preloaded; continue to runtime loading.
            }
        }

        $ffiEnable = strtolower((string) ini_get('ffi.enable'));
        $isCli = in_array(PHP_SAPI, ['cli', 'phpdbg'], true);
        if ($ffiEnable === '' || $ffiEnable === '0' || $ffiEnable === 'false' || ($ffiEnable === 'preload' && ! $isCli)) {
            throw FfiNotEnabledException::disabledByIni($ffiEnable === '' ? 'false' : $ffiEnable);
        }

        $header = file_get_contents($this->headerPath);
        if ($header === false) {
            throw new XlsReadException(sprintf('Could not read FFI header file "%s".', $this->headerPath));
        }

        $candidates = $this->candidateLibraryPaths($explicitPath);
        $searched = [];

        foreach ($candidates as $candidate) {
            $cacheKey = $candidate . '|' . $this->headerPath;
            if (isset(self::$ffiCache[$cacheKey])) {
                return self::$ffiCache[$cacheKey];
            }

            $searched[] = $candidate;

            // Skip absolute paths that clearly do not exist before calling FFI::cdef.
            if ($this->isAbsolutePath($candidate) && ! is_file($candidate)) {
                continue;
            }

            try {
                $ffi = FFI::cdef($header, $candidate);
                self::$ffiCache[$cacheKey] = $ffi;

                return $ffi;
            } catch (FfiException) {
                // Try next candidate.
            }
        }

        throw LibxlsNotFoundException::withSearchedPaths($searched);
    }

    /**
     * @return list<string>
     */
    private function candidateLibraryPaths(?string $explicitPath): array
    {
        if ($explicitPath !== null) {
            return [$explicitPath];
        }

        $paths = [];
        $extDir = ini_get('extension_dir');
        if (is_string($extDir) && $extDir !== '') {
            $base = rtrim($extDir, '/\\') . DIRECTORY_SEPARATOR;
            if (PHP_OS_FAMILY === 'Windows') {
                $paths[] = $base . 'php_libxls.' . PHP_SHLIB_SUFFIX;
            }
            $paths[] = $base . 'libxls.' . PHP_SHLIB_SUFFIX;
        }

        if (PHP_OS_FAMILY === 'Windows') {
            $paths[] = 'php_libxls.' . PHP_SHLIB_SUFFIX;
        }

        $paths[] = 'libxlsreader.' . PHP_SHLIB_SUFFIX;
        $paths[] = 'libxls.' . PHP_SHLIB_SUFFIX;

        if (PHP_OS_FAMILY === 'Darwin') {
            $paths[] = 'libxlsreader.dylib';
            $paths[] = 'libxls.dylib';
        }

        return array_values(array_unique($paths));
    }

    private function isAbsolutePath(string $path): bool
    {
        return str_starts_with($path, '/')
            || (strlen($path) >= 3 && ctype_alpha($path[0]) && $path[1] === ':' && ($path[2] === '\\' || $path[2] === '/'));
    }

    private function assertFileReadable(string $filePath): void
    {
        if (! is_file($filePath) || ! is_readable($filePath)) {
            throw new XlsReadException(sprintf('File "%s" does not exist or is not readable.', $filePath));
        }
    }

    private function openWorkbook(FFI $ffi, string $filePath): CData
    {
        $error = $ffi->new('xls_error_t');
        $error->cdata = 0;

        $wb = $ffi->xls_open_file($filePath, 'UTF-8', FFI::addr($error));
        if ($wb === null) {
            $code = (int) $error->cdata;
            $message = $ffi->xls_getError($code);
            throw new XlsReadException(sprintf(
                'Failed to open .xls file "%s": %s',
                $filePath,
                is_string($message) ? $message : "error code {$code}"
            ));
        }

        return $wb;
    }

    private function resolveSheetIndex(CData $wb, int|string $sheet): int
    {
        $count = (int) $wb->sheets->count;

        if (is_int($sheet)) {
            if ($sheet < 0 || $sheet >= $count) {
                throw new XlsReadException(sprintf(
                    'Sheet index %d is out of range (workbook has %d sheet(s)).',
                    $sheet,
                    $count
                ));
            }

            return $sheet;
        }

        for ($i = 0; $i < $count; $i++) {
            $namePtr = $wb->sheets->sheet[$i]->name;
            $name = $namePtr !== null ? FFI::string($namePtr) : '';
            if ($name === $sheet) {
                return $i;
            }
        }

        throw new XlsReadException(sprintf('Sheet named "%s" was not found in workbook.', $sheet));
    }

    /**
     * Build lookup map: xfIndex => bool (true if Excel date/time format).
     *
     * @return array<int, bool>
     */
    private function buildXfDateMap(CData $wb): array
    {
        $customFormats = [];
        $formatCount = (int) $wb->formats->count;
        if ($formatCount > 0 && $wb->formats->format !== null) {
            for ($i = 0; $i < $formatCount; $i++) {
                $fmt = $wb->formats->format[$i];
                $valuePtr = $fmt->value;
                if ($valuePtr !== null) {
                    $customFormats[(int) $fmt->index] = FFI::string($valuePtr);
                }
            }
        }

        $xfIsDate = [];
        $xfCount = (int) $wb->xfs->count;
        if ($xfCount > 0 && $wb->xfs->xf !== null) {
            for ($i = 0; $i < $xfCount; $i++) {
                $formatId = (int) $wb->xfs->xf[$i]->format;
                $xfIsDate[$i] = ExcelDateConverter::isDateFormatId($formatId, $customFormats);
            }
        }

        return $xfIsDate;
    }

    /**
     * @param array<int, bool> $xfIsDate
     */
    private function convertCell(
        CData $cell,
        array $xfIsDate,
        bool $is1904,
        bool $preserveDateTimeFormatting,
    ): mixed {
        if (((int) $cell->isHidden) !== 0) {
            return '';
        }

        $id = (int) $cell->id;

        if ($id === 0 || $id === self::RECORD_BLANK || $id === self::RECORD_MULBLANK) {
            return '';
        }

        if ($id === self::RECORD_NUMBER || $id === self::RECORD_RK || $id === self::RECORD_MULRK) {
            return $this->convertNumericCell($cell, $xfIsDate, $is1904, $preserveDateTimeFormatting);
        }

        if ($id === self::RECORD_LABELSST || $id === self::RECORD_LABEL || $id === self::RECORD_RSTRING) {
            return $cell->str !== null ? FFI::string($cell->str) : '';
        }

        if ($id === self::RECORD_BOOLERR) {
            $tag = $cell->str !== null ? FFI::string($cell->str) : '';
            if ($tag === 'bool') {
                return ((float) $cell->d) !== 0.0;
            }

            return null;
        }

        if ($id === self::RECORD_FORMULA || $id === self::RECORD_FORMULA_ALT) {
            if (((int) $cell->l) === 0) {
                return $this->convertNumericCell($cell, $xfIsDate, $is1904, $preserveDateTimeFormatting);
            }

            if ($cell->str === null) {
                return '';
            }

            $str = FFI::string($cell->str);
            if ($str === 'bool') {
                return ((float) $cell->d) !== 0.0;
            }

            if ($str === 'error') {
                return null;
            }

            return $str;
        }

        return $cell->str !== null ? FFI::string($cell->str) : '';
    }

    /**
     * @param array<int, bool> $xfIsDate
     */
    private function convertNumericCell(
        CData $cell,
        array $xfIsDate,
        bool $is1904,
        bool $preserveDateTimeFormatting,
    ): mixed {
        $value = (float) $cell->d;
        $xf = (int) $cell->xf;

        if ($xfIsDate[$xf] ?? false) {
            if ($preserveDateTimeFormatting && $cell->str !== null) {
                return FFI::string($cell->str);
            }

            return ExcelDateConverter::toDateTimeImmutable($value, $is1904);
        }

        if (is_finite($value) && floor($value) === $value && $value >= PHP_INT_MIN && $value <= PHP_INT_MAX) {
            return (int) $value;
        }

        return $value;
    }
}
