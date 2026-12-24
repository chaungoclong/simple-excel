<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Ffi;

use Chaungoclong\SimpleExcel\Exceptions\FfiNotEnabledException;
use Chaungoclong\SimpleExcel\Exceptions\LibraryNotFoundException;
use Chaungoclong\SimpleExcel\Exceptions\SimpleExcelException;
use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use FFI;
use FFI\CData;
use FFI\Exception as FfiException;

final class RustLibrary
{
    /** @var array<string, FFI> */
    private static array $ffiCache = [];

    private static ?FFI $scopedFfi = null;

    private string $headerPath;

    public function __construct(
        private ?string $libraryPath = null,
        ?string $headerPath = null,
    ) {
        $this->headerPath = $headerPath ?? dirname(__DIR__, 2) . '/resources/simple_excel_ffi.h';
    }

    public function version(): string
    {
        $ffi = $this->loadFfi();
        $version = $ffi->se_version();

        return is_string($version) ? $version : '';
    }

    /**
     * @return list<string>
     */
    public function getSheetNames(string $path, string $typeHint = ''): array
    {
        $ffi = $this->loadFfi();
        $errPtr = $ffi->new('uint8_t*');
        $resultPtr = $ffi->se_get_sheet_names($path, $typeHint, FFI::addr($errPtr));

        if ($resultPtr === null) {
            $message = $this->consumeOwnedString($ffi, $errPtr) ?? 'Failed to retrieve sheet names.';
            throw new XlsReadException($message);
        }

        $json = $this->consumeOwnedString($ffi, $resultPtr) ?? '[]';
        /** @var list<string> $names */
        $names = json_decode($json, true, 512, JSON_THROW_ON_ERROR);

        return $names;
    }

    /**
     * @return list<string>
     */
    public function getFirstRow(
        string $path,
        string $typeHint = '',
        ?string $sheetName = null,
        int $sheetIndex = 0,
        int $delimiter = 0,
        bool $preserveDates = false,
    ): array {
        $ffi = $this->loadFfi();
        $errPtr = $ffi->new('uint8_t*');
        $resultPtr = $ffi->se_get_first_row(
            $path,
            $typeHint,
            $sheetName,
            $sheetIndex,
            $delimiter,
            $preserveDates ? 1 : 0,
            FFI::addr($errPtr),
        );

        if ($resultPtr === null) {
            $message = $this->consumeOwnedString($ffi, $errPtr) ?? 'Failed to read header row.';
            throw new XlsReadException($message);
        }

        $json = $this->consumeOwnedString($ffi, $resultPtr) ?? '[]';
        /** @var list<string> $row */
        $row = json_decode($json, true, 512, JSON_THROW_ON_ERROR);

        return $row;
    }

    /**
     * @param list<string>|null $headers
     * @param list<string> $selectColumns
     */
    public function openReader(
        string $path,
        string $typeHint,
        ?string $sheetName,
        int $sheetIndex,
        int $batchSize,
        int $delimiter,
        bool $hasHeaderRow,
        ?array $headers,
        array $selectColumns,
        bool $preserveDates,
    ): CData {
        $ffi = $this->loadFfi();
        $headersJson = $headers !== null ? json_encode($headers, JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR) : null;
        $selectJson = $selectColumns !== [] ? json_encode($selectColumns, JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR) : null;

        $handle = $ffi->se_reader_open(
            $path,
            $typeHint,
            $sheetName,
            $sheetIndex,
            max(1, $batchSize),
            $delimiter,
            $hasHeaderRow ? 1 : 0,
            $headersJson,
            $selectJson,
            $preserveDates ? 1 : 0,
        );

        if ($handle === null) {
            throw new XlsReadException(sprintf('Failed to initialize reader for "%s".', $path));
        }

        return $handle;
    }

    /**
     * Fetch the next JSON batch from an open reader handle.
     *
     * @return array{json: string, hasDates: bool}|null Returns null on EOF.
     */
    public function nextBatch(CData $handle): ?array
    {
        $ffi = $this->loadFfi();
        $outPtr = $ffi->new('char*');
        $outLen = $ffi->new('size_t');

        $status = (int) $ffi->se_reader_next_batch($handle, FFI::addr($outPtr), FFI::addr($outLen));
        if ($status === 1 || $status === 2) {
            $length = (int) $outLen->cdata;
            $json = $length > 0 ? FFI::string($outPtr, $length) : '[]';

            return [
                'json' => $json,
                'hasDates' => $status === 2,
            ];
        }

        if ($status === 0) {
            return null;
        }

        $errPtr = $ffi->se_reader_last_error($handle);
        $message = is_string($errPtr) && $errPtr !== ''
            ? $errPtr
            : ($errPtr instanceof CData ? FFI::string($errPtr) : 'Unknown reader error.');

        throw new XlsReadException($message);
    }

    public function closeReader(CData $handle): void
    {
        $ffi = $this->loadFfi();
        $ffi->se_reader_close($handle);
    }

    public function openWriter(
        string $path,
        string $typeHint = '',
        int $delimiter = 0,
        bool $addBom = true,
    ): CData {
        $ffi = $this->loadFfi();
        $errPtr = $ffi->new('uint8_t*');
        $handle = $ffi->se_writer_open($path, $typeHint, $delimiter, $addBom ? 1 : 0, FFI::addr($errPtr));

        if ($handle === null) {
            $message = $this->consumeOwnedString($ffi, $errPtr) ?? sprintf('Failed to open writer for "%s".', $path);
            throw new SimpleExcelException($message);
        }

        return $handle;
    }

    public function writerAddSheet(CData $handle, ?string $name = null): void
    {
        $ffi = $this->loadFfi();
        if ((int) $ffi->se_writer_add_sheet($handle, $name) !== 0) {
            throw new SimpleExcelException($this->writerLastError($ffi, $handle));
        }
    }

    public function writerNameCurrentSheet(CData $handle, string $name): void
    {
        $ffi = $this->loadFfi();
        if ((int) $ffi->se_writer_name_current_sheet($handle, $name) !== 0) {
            throw new SimpleExcelException($this->writerLastError($ffi, $handle));
        }
    }

    /**
     * @param list<list<mixed>> $rows
     */
    public function writerAddRows(CData $handle, array $rows): void
    {
        if ($rows === []) {
            return;
        }

        $ffi = $this->loadFfi();
        $json = json_encode($rows, JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR);
        $len = strlen($json);
        $buf = $ffi->new("uint8_t[{$len}]");
        FFI::memcpy($buf, $json, $len);

        if ((int) $ffi->se_writer_add_rows($handle, $buf, $len) !== 0) {
            throw new SimpleExcelException($this->writerLastError($ffi, $handle));
        }
    }

    public function writerClose(CData $handle): void
    {
        $ffi = $this->loadFfi();
        try {
            if ((int) $ffi->se_writer_close($handle) !== 0) {
                throw new SimpleExcelException($this->writerLastError($ffi, $handle));
            }
        } finally {
            $ffi->se_writer_free($handle);
        }
    }

    public function loadFfi(): FFI
    {
        if (! extension_loaded('ffi')) {
            throw FfiNotEnabledException::missingExtension();
        }

        $envPath = getenv('SIMPLE_EXCEL_LIBRARY_PATH');
        $explicitPath = $this->libraryPath ?: ($envPath !== false && $envPath !== '' ? $envPath : null);

        if ($explicitPath === null) {
            if (self::$scopedFfi !== null) {
                return self::$scopedFfi;
            }

            try {
                self::$scopedFfi = FFI::scope('simple_excel');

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
            throw new SimpleExcelException(sprintf('Could not read FFI header file "%s".', $this->headerPath));
        }

        $candidates = $this->candidateLibraryPaths($explicitPath);
        $searched = [];

        foreach ($candidates as $candidate) {
            $cacheKey = $candidate . '|' . $this->headerPath;
            if (isset(self::$ffiCache[$cacheKey])) {
                return self::$ffiCache[$cacheKey];
            }

            $searched[] = $candidate;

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

        throw LibraryNotFoundException::withSearchedPaths($searched);
    }

    private function consumeOwnedString(FFI $ffi, mixed $ptr): ?string
    {
        if (! $ptr instanceof CData || FFI::isNull($ptr)) {
            return null;
        }

        try {
            return $this->cString($ptr);
        } finally {
            $ffi->se_string_free($ptr);
        }
    }

    private function cString(CData $ptr): string
    {
        $bytes = '';
        $i = 0;
        while (true) {
            /** @var int $byte */
            $byte = $ptr[$i];
            if ($byte === 0) {
                break;
            }
            $bytes .= chr($byte);
            $i++;
        }

        return $bytes;
    }

    private function writerLastError(FFI $ffi, CData $handle): string
    {
        $errPtr = $ffi->se_writer_last_error($handle);
        if (is_string($errPtr) && $errPtr !== '') {
            return $errPtr;
        }
        if ($errPtr instanceof CData && ! FFI::isNull($errPtr)) {
            return FFI::string($errPtr);
        }

        return 'Unknown writer error.';
    }

    /**
     * @return list<string>
     */
    private function candidateLibraryPaths(?string $explicitPath): array
    {
        if ($explicitPath !== null) {
            return [$explicitPath];
        }

        $filename = PHP_OS_FAMILY === 'Windows'
            ? 'simple_excel.' . PHP_SHLIB_SUFFIX
            : 'libsimple_excel.' . PHP_SHLIB_SUFFIX;

        $paths = [];
        $extDir = ini_get('extension_dir');
        if (is_string($extDir) && $extDir !== '') {
            $paths[] = rtrim($extDir, '/\\') . DIRECTORY_SEPARATOR . $filename;
        }

        $paths[] = dirname(__DIR__, 2) . '/native/lib/' . $filename;
        if (PHP_OS_FAMILY !== 'Windows') {
            $paths[] = '/usr/local/lib/' . $filename;
        }
        $paths[] = dirname(__DIR__, 2) . '/native/target/release/' . $filename;
        $paths[] = $filename;

        if (PHP_OS_FAMILY === 'Darwin') {
            $paths[] = dirname(__DIR__, 2) . '/native/lib/libsimple_excel.dylib';
            $paths[] = '/usr/local/lib/libsimple_excel.dylib';
            $paths[] = 'libsimple_excel.dylib';
        }

        return array_values(array_unique($paths));
    }

    private function isAbsolutePath(string $path): bool
    {
        return str_starts_with($path, '/')
            || (strlen($path) >= 3 && ctype_alpha($path[0]) && $path[1] === ':' && ($path[2] === '\\' || $path[2] === '/'));
    }
}
