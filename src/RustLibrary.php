<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Chaungoclong\SimpleExcel\Exceptions\FfiNotEnabledException;
use Chaungoclong\SimpleExcel\Exceptions\LibraryNotFoundException;
use Chaungoclong\SimpleExcel\Exceptions\SimpleExcelException;
use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use Chaungoclong\SimpleExcel\Support\ReaderOptions;
use Chaungoclong\SimpleExcel\Support\WriterOptions;
use FFI;
use FFI\CData;
use FFI\Exception as FfiException;

final class RustLibrary
{
    private const string FFI_EXTENSION = 'ffi';
    private const string FFI_SCOPE = 'simple_excel';
    private const string ENV_LIBRARY_PATH = 'SIMPLE_EXCEL_LIBRARY_PATH';
    private const string DEFAULT_HEADER_RELATIVE_PATH = '/resources/simple_excel_ffi.h';
    private const string NATIVE_LIB_RELATIVE_PATH = '/native/lib/';
    private const string NATIVE_RELEASE_RELATIVE_PATH = '/native/target/release/';
    private const string SYSTEM_LIB_DIR = '/usr/local/lib/';
    private const string LIB_WINDOWS = 'simple_excel.dll';
    private const string LIB_DARWIN = 'libsimple_excel.dylib';
    private const string LIB_LINUX = 'libsimple_excel.so';

    private const int JSON_MAX_DEPTH = 512;
    private const int STATUS_OK = 0;
    private const int STATUS_EOF = 0;
    private const int STATUS_BATCH = 1;
    private const int STATUS_BATCH_WITH_DATES = 2;

    /** @var list<string> */
    private const array CLI_SAPIS = ['cli', 'phpdbg'];
    /** @var list<string> */
    private const array DISABLED_FFI_MODES = ['', '0', 'false'];
    private const string PRELOAD_FFI_MODE = 'preload';

    /** @var array<string, FFI> */
    private static array $ffiCache = [];

    /** @var array<string, FFI> */
    private static array $resolvedCache = [];

    /** @var array<string, string> */
    private static array $headerCache = [];

    private static ?FFI $scopedFfi = null;
    private static bool $scopeAttempted = false;

    private ?FFI $resolvedFfi = null;
    private ?CData $batchOutPtr = null;
    private ?CData $batchOutLen = null;

    private readonly string $headerPath;

    public function __construct(
        private readonly ?string $libraryPath = null,
        ?string $headerPath = null,
    ) {
        $this->headerPath = $headerPath ?? dirname(__DIR__) . self::DEFAULT_HEADER_RELATIVE_PATH;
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
        $names = json_decode(
            json: $json,
            associative: true,
            depth: self::JSON_MAX_DEPTH,
            flags: JSON_THROW_ON_ERROR,
        );

        return $names;
    }

    /**
     * @return list<string>
     */
    public function getFirstRow(ReaderOptions $options): array
    {
        $ffi = $this->loadFfi();
        $errPtr = $ffi->new('uint8_t*');
        $resultPtr = $ffi->se_get_first_row(
            $options->path,
            $options->typeHint,
            $options->sheetName,
            $options->sheetIndex,
            $options->delimiter,
            $options->preserveDates ? 1 : 0,
            FFI::addr($errPtr),
        );

        if ($resultPtr === null) {
            $message = $this->consumeOwnedString($ffi, $errPtr) ?? 'Failed to read header row.';
            throw new XlsReadException($message);
        }

        $json = $this->consumeOwnedString($ffi, $resultPtr) ?? '[]';
        /** @var list<string> $row */
        $row = json_decode(
            json: $json,
            associative: true,
            depth: self::JSON_MAX_DEPTH,
            flags: JSON_THROW_ON_ERROR,
        );

        return $row;
    }

    public function openReader(ReaderOptions $options): CData
    {
        $ffi = $this->loadFfi();
        $headersJson = $options->headers !== null
            ? json_encode($options->headers, JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR)
            : null;
        $selectJson = $options->selectColumns !== []
            ? json_encode($options->selectColumns, JSON_UNESCAPED_UNICODE | JSON_THROW_ON_ERROR)
            : null;

        $handle = $ffi->se_reader_open(
            $options->path,
            $options->typeHint,
            $options->sheetName,
            $options->sheetIndex,
            max(1, $options->batchSize),
            $options->delimiter,
            $options->hasHeaderRow ? 1 : 0,
            $headersJson,
            $selectJson,
            $options->preserveDates ? 1 : 0,
        );

        if ($handle === null) {
            throw new XlsReadException(sprintf('Failed to initialize reader for "%s".', $options->path));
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
        $outPtr = $this->batchOutPtr ??= $ffi->new('char*');
        $outLen = $this->batchOutLen ??= $ffi->new('size_t');

        $status = (int) $ffi->se_reader_next_batch($handle, FFI::addr($outPtr), FFI::addr($outLen));
        if ($status === self::STATUS_BATCH || $status === self::STATUS_BATCH_WITH_DATES) {
            $length = (int) $outLen->cdata;
            $json = $length > 0 ? FFI::string($outPtr, $length) : '[]';

            return [
                'json' => $json,
                'hasDates' => $status === self::STATUS_BATCH_WITH_DATES,
            ];
        }

        if ($status === self::STATUS_EOF) {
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
        $this->loadFfi()->se_reader_close($handle);
    }

    public function openWriter(WriterOptions $options): CData
    {
        $ffi = $this->loadFfi();
        $errPtr = $ffi->new('uint8_t*');
        $handle = $ffi->se_writer_open(
            $options->path,
            $options->typeHint,
            $options->delimiter,
            $options->addBom ? 1 : 0,
            FFI::addr($errPtr),
        );

        if ($handle === null) {
            $message = $this->consumeOwnedString($ffi, $errPtr)
                ?? sprintf('Failed to open writer for "%s".', $options->path);
            throw new SimpleExcelException($message);
        }

        return $handle;
    }

    public function writerAddSheet(CData $handle, ?string $name = null): void
    {
        $ffi = $this->loadFfi();
        if ((int) $ffi->se_writer_add_sheet($handle, $name) !== self::STATUS_OK) {
            throw new SimpleExcelException($this->writerLastError($ffi, $handle));
        }
    }

    public function writerNameCurrentSheet(CData $handle, string $name): void
    {
        $ffi = $this->loadFfi();
        if ((int) $ffi->se_writer_name_current_sheet($handle, $name) !== self::STATUS_OK) {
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

        if ((int) $ffi->se_writer_add_rows($handle, $buf, $len) !== self::STATUS_OK) {
            throw new SimpleExcelException($this->writerLastError($ffi, $handle));
        }
    }

    public function writerClose(CData $handle): void
    {
        $ffi = $this->loadFfi();
        try {
            if ((int) $ffi->se_writer_close($handle) !== self::STATUS_OK) {
                throw new SimpleExcelException($this->writerLastError($ffi, $handle));
            }
        } finally {
            $ffi->se_writer_free($handle);
        }
    }

    public function loadFfi(): FFI
    {
        if ($this->resolvedFfi !== null) {
            return $this->resolvedFfi;
        }

        if (! extension_loaded(self::FFI_EXTENSION)) {
            throw FfiNotEnabledException::missingExtension();
        }

        $envPath = getenv(self::ENV_LIBRARY_PATH);
        $explicitPath = $this->libraryPath ?: ($envPath !== false && $envPath !== '' ? $envPath : null);
        $resolutionKey = ($explicitPath ?? 'auto') . '|' . $this->headerPath;

        if (isset(self::$resolvedCache[$resolutionKey])) {
            return $this->resolvedFfi = self::$resolvedCache[$resolutionKey];
        }

        if ($explicitPath === null) {
            if (self::$scopedFfi !== null) {
                self::$resolvedCache[$resolutionKey] = self::$scopedFfi;

                return $this->resolvedFfi = self::$scopedFfi;
            }

            if (! self::$scopeAttempted) {
                self::$scopeAttempted = true;
                try {
                    self::$scopedFfi = FFI::scope(self::FFI_SCOPE);
                    self::$resolvedCache[$resolutionKey] = self::$scopedFfi;

                    return $this->resolvedFfi = self::$scopedFfi;
                } catch (FfiException) {
                    // Scope not preloaded; continue to runtime loading.
                }
            }
        }

        $ffiEnable = strtolower((string) ini_get('ffi.enable'));
        $isCli = in_array(PHP_SAPI, self::CLI_SAPIS, true);
        if (in_array($ffiEnable, self::DISABLED_FFI_MODES, true) || ($ffiEnable === self::PRELOAD_FFI_MODE && ! $isCli)) {
            throw FfiNotEnabledException::disabledByIni($ffiEnable === '' ? 'false' : $ffiEnable);
        }

        if (! isset(self::$headerCache[$this->headerPath])) {
            $headerContent = file_get_contents($this->headerPath);
            if ($headerContent === false) {
                throw new SimpleExcelException(sprintf('Could not read FFI header file "%s".', $this->headerPath));
            }
            self::$headerCache[$this->headerPath] = $headerContent;
        }
        $header = self::$headerCache[$this->headerPath];

        $candidates = $this->candidateLibraryPaths($explicitPath);
        $searched = [];

        foreach ($candidates as $candidate) {
            $cacheKey = $candidate . '|' . $this->headerPath;
            if (isset(self::$ffiCache[$cacheKey])) {
                $ffi = self::$ffiCache[$cacheKey];
                self::$resolvedCache[$resolutionKey] = $ffi;

                return $this->resolvedFfi = $ffi;
            }

            $searched[] = $candidate;

            if ($this->isAbsolutePath($candidate) && ! is_file($candidate)) {
                continue;
            }

            try {
                $ffi = FFI::cdef($header, $candidate);
                self::$ffiCache[$cacheKey] = $ffi;
                self::$resolvedCache[$resolutionKey] = $ffi;

                return $this->resolvedFfi = $ffi;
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

        $filename = match (PHP_OS_FAMILY) {
            'Windows' => self::LIB_WINDOWS,
            'Darwin' => self::LIB_DARWIN,
            default => self::LIB_LINUX,
        };

        $paths = [];
        $extDir = ini_get('extension_dir');
        if (is_string($extDir) && $extDir !== '') {
            $paths[] = rtrim($extDir, '/\\') . DIRECTORY_SEPARATOR . $filename;
        }

        $rootDir = dirname(__DIR__);
        $paths[] = $rootDir . self::NATIVE_LIB_RELATIVE_PATH . $filename;
        if (PHP_OS_FAMILY !== 'Windows') {
            $paths[] = self::SYSTEM_LIB_DIR . $filename;
        }
        $paths[] = $rootDir . self::NATIVE_RELEASE_RELATIVE_PATH . $filename;
        $paths[] = $filename;

        return array_values(array_unique($paths));
    }

    private function isAbsolutePath(string $path): bool
    {
        return str_starts_with($path, '/')
            || (strlen($path) >= 3 && ctype_alpha($path[0]) && $path[1] === ':' && ($path[2] === '\\' || $path[2] === '/'));
    }
}
