<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use Chaungoclong\SimpleExcel\Ffi\RustLibrary;
use DateTimeImmutable;
use DateTimeZone;
use Illuminate\Support\LazyCollection;
use Illuminate\Support\Str;
use Stringable;

class SimpleExcelReader
{
    private const OLE2_MAGIC = "\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1";
    private const DATE_TAG_KEY = '__se_dt';

    private RustLibrary $rust;

    private bool $isXls;

    private bool $processHeader = true;

    private bool $headersToSnakeCase = false;

    private bool $preserveDateTimeFormatting = false;

    private bool $trimHeaderValues = false;

    private string $trimHeaderCharacters = " \n\r\t\v\x00";

    /** @var callable|null */
    private mixed $formatHeadersUsing = null;

    /** @var list<string>|null */
    private ?array $customHeaders = null;

    /** @var list<string>|null */
    private ?array $originalHeaders = null;

    /** @var list<string>|null */
    private ?array $processedHeaders = null;

    /** @var list<string> */
    private array $selectedColumns = [];

    private int $sheetIndex = 0;

    private ?string $sheetName = null;

    private int $delimiter = 0;

    private int $batchSize = 1000;

    private int $skip = 0;

    private int $limit = 0;

    private bool $closed = false;

    public static function create(string $file, string $type = '', ?string $libraryPath = null): static
    {
        return new static($file, $type, $libraryPath);
    }

    final public function __construct(
        private string $path,
        private string $type = '',
        ?string $libraryPath = null,
    ) {
        $this->isXls = self::detectXls($path, $type);
        $this->rust = new RustLibrary($libraryPath);
    }

    public function isXls(): bool
    {
        return $this->isXls;
    }

    public function getPath(): string
    {
        return $this->path;
    }

    public function fromSheet(int $sheetNumber): static
    {
        if ($sheetNumber < 1) {
            throw new XlsReadException('Sheet number must be greater than or equal to 1.');
        }

        $this->sheetIndex = $sheetNumber - 1;
        $this->sheetName = null;
        $this->resetHeaderCache();

        return $this;
    }

    public function fromSheetName(string $sheetName): static
    {
        $this->sheetName = $sheetName;
        $this->resetHeaderCache();

        return $this;
    }

    public function useDelimiter(string $delimiter): static
    {
        if ($delimiter === '') {
            throw new XlsReadException('Delimiter must not be empty.');
        }

        $this->delimiter = ord($delimiter[0]);

        return $this;
    }

    /**
     * Restrict columns returned by the Rust engine to minimize memory and JSON decoding overhead.
     *
     * @param array<int, string> $columns
     */
    public function selectColumns(array $columns): static
    {
        $this->selectedColumns = array_values($columns);

        return $this;
    }

    public function batchSize(int $batchSize): static
    {
        $this->batchSize = max(1, $batchSize);

        return $this;
    }

    /**
     * @return list<string>
     */
    public function getSheetNames(): array
    {
        $this->assertFileReadable();

        return $this->rust->getSheetNames($this->path, $this->type);
    }

    public function hasSheet(string $sheetName): bool
    {
        return $sheetName !== '' && in_array($sheetName, $this->getSheetNames(), true);
    }

    public function noHeaderRow(): static
    {
        $this->processHeader = false;

        return $this;
    }

    /**
     * @param array<int, string> $headers
     */
    public function useHeaders(array $headers): static
    {
        $this->customHeaders = array_values($headers);
        $this->processHeader = true;
        $this->processedHeaders = null;

        return $this;
    }

    public function headersToSnakeCase(): static
    {
        $this->headersToSnakeCase = true;
        $this->processedHeaders = null;

        return $this;
    }

    public function trimHeaderRow(string $characters = " \n\r\t\v\x00"): static
    {
        $this->trimHeaderValues = true;
        $this->trimHeaderCharacters = $characters;
        $this->processedHeaders = null;

        return $this;
    }

    public function formatHeadersUsing(callable $callback): static
    {
        $this->formatHeadersUsing = $callback;
        $this->processedHeaders = null;

        return $this;
    }

    public function preserveDateTimeFormatting(): static
    {
        $this->preserveDateTimeFormatting = true;

        return $this;
    }

    public function skip(int $count): static
    {
        $this->skip = max(0, $count);

        return $this;
    }

    public function take(int $count): static
    {
        $this->limit = max(0, $count);

        return $this;
    }

    /**
     * @return list<string>|null
     */
    public function getOriginalHeaders(): ?array
    {
        if (! $this->processHeader) {
            return null;
        }

        if ($this->originalHeaders === null) {
            $this->loadHeadersFromFirstRow();
        }

        return $this->originalHeaders;
    }

    /**
     * @return list<string>|null
     */
    public function getHeaders(): ?array
    {
        if (! $this->processHeader) {
            return null;
        }

        if ($this->customHeaders !== null) {
            return $this->processHeaderValues($this->customHeaders);
        }

        if ($this->processedHeaders === null) {
            $this->loadHeadersFromFirstRow();
        }

        return $this->processedHeaders;
    }

    /**
     * @return LazyCollection<int, array<array-key, mixed>>
     */
    public function getRows(): LazyCollection
    {
        /** @var LazyCollection<int, array<array-key, mixed>> */
        return LazyCollection::make(function () {
            if ($this->closed) {
                return;
            }

            $this->assertFileReadable();

            $headersOverride = null;
            if ($this->processHeader) {
                $this->loadHeadersFromFirstRow();
                $headersOverride = $this->customHeaders !== null
                    ? $this->processHeaderValues($this->customHeaders)
                    : $this->processedHeaders;
            }

            $handle = $this->rust->openReader(
                $this->path,
                $this->type,
                $this->sheetName,
                $this->sheetIndex,
                $this->batchSize,
                $this->delimiter,
                $this->processHeader,
                $headersOverride,
                $this->selectedColumns,
                $this->preserveDateTimeFormatting,
            );

            $skipped = 0;
            $yielded = 0;
            $utc = new DateTimeZone('UTC');

            try {
                while (true) {
                    $batchResult = $this->rust->nextBatch($handle);
                    if ($batchResult === null) {
                        return;
                    }

                    /** @var list<array<array-key, mixed>> $batch */
                    $batch = json_decode($batchResult['json'], true, 512, JSON_THROW_ON_ERROR);
                    $hasDates = $batchResult['hasDates'];

                    foreach ($batch as $row) {
                        if ($this->skip > 0 && $skipped < $this->skip) {
                            $skipped++;
                            continue;
                        }

                        if ($hasDates) {
                            $row = $this->hydrateDates($row, $utc);
                        }

                        yield $row;

                        if ($this->isClosed()) {
                            return;
                        }

                        $yielded++;
                        if ($this->limit > 0 && $yielded >= $this->limit) {
                            return;
                        }
                    }
                }
            } finally {
                $this->rust->closeReader($handle);
            }
        });
    }

    public function close(): void
    {
        $this->closed = true;
    }

    public static function detectXls(string $path, string $type = ''): bool
    {
        if ($type !== '') {
            return strtolower(ltrim($type, '.')) === 'xls';
        }

        $extension = strtolower(pathinfo($path, PATHINFO_EXTENSION));
        if ($extension === 'xls') {
            return true;
        }

        if (in_array($extension, ['xlsx', 'xlsm', 'xlsb', 'csv', 'ods', 'tsv'], true)) {
            return false;
        }

        if (is_file($path) && is_readable($path)) {
            $handle = @fopen($path, 'rb');
            if ($handle !== false) {
                $magic = fread($handle, 8);
                fclose($handle);

                if ($magic === self::OLE2_MAGIC) {
                    return true;
                }
            }

            if (function_exists('mime_content_type')) {
                $mime = @mime_content_type($path);
                if ($mime === 'application/vnd.ms-excel') {
                    return true;
                }
            }
        }

        return false;
    }

    private function isClosed(): bool
    {
        return $this->closed;
    }

    private function assertFileReadable(): void
    {
        if (! is_file($this->path) || ! is_readable($this->path)) {
            throw new XlsReadException(sprintf('File "%s" does not exist or is not readable.', $this->path));
        }
    }

    private function loadHeadersFromFirstRow(): void
    {
        if ($this->originalHeaders !== null && $this->processedHeaders !== null) {
            return;
        }

        $this->assertFileReadable();
        $firstRow = $this->rust->getFirstRow(
            $this->path,
            $this->type,
            $this->sheetName,
            $this->sheetIndex,
            $this->delimiter,
            $this->preserveDateTimeFormatting,
        );

        $this->originalHeaders = $firstRow;
        $source = $this->customHeaders ?? $firstRow;
        $this->processedHeaders = $this->processHeaderValues($source);
    }

    /**
     * @param list<string> $headers
     * @return list<string>
     */
    private function processHeaderValues(array $headers): array
    {
        return array_map(function (string $header): string {
            if ($this->trimHeaderValues) {
                $header = trim($header, $this->trimHeaderCharacters);
            }

            if ($this->headersToSnakeCase) {
                $header = Str::snake($header);
            }

            if ($this->formatHeadersUsing !== null) {
                $formatted = ($this->formatHeadersUsing)($header);
                $header = is_scalar($formatted) || $formatted instanceof Stringable ? (string) $formatted : '';
            }

            return $header;
        }, $headers);
    }

    /**
     * @param array<array-key, mixed> $row
     * @return array<array-key, mixed>
     */
    private function hydrateDates(array $row, DateTimeZone $utc): array
    {
        foreach ($row as $key => $value) {
            if (is_array($value) && isset($value[self::DATE_TAG_KEY]) && is_string($value[self::DATE_TAG_KEY])) {
                $dateStr = $value[self::DATE_TAG_KEY];
                $dt = DateTimeImmutable::createFromFormat('Y-m-d H:i:s', $dateStr, $utc);
                $row[$key] = $dt !== false ? $dt : $dateStr;
            }
        }

        return $row;
    }

    private function resetHeaderCache(): void
    {
        $this->originalHeaders = null;
        $this->processedHeaders = null;
    }
}
