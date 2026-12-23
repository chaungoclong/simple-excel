<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use Chaungoclong\SimpleExcel\Readers\XlsFfiReader;
use DateTimeInterface;
use Illuminate\Support\LazyCollection;
use Illuminate\Support\Str;
use Spatie\SimpleExcel\SimpleExcelReader as SpatieSimpleExcelReader;
use Stringable;

class SimpleExcelReader
{
    private const OLE2_MAGIC = "\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1";

    private ?SpatieSimpleExcelReader $spatieReader = null;

    private ?XlsFfiReader $xlsReader = null;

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

    private int|string $sheet = 0;

    private int $skip = 0;

    private int $limit = 0;

    private bool $closed = false;

    public static function create(string $file, string $type = '', ?string $libraryPath = null): static
    {
        return new static($file, $type, $libraryPath);
    }

    final public function __construct(
        private string $path,
        string $type = '',
        ?string $libraryPath = null,
    ) {
        $this->isXls = self::detectXls($path, $type);

        if ($this->isXls) {
            $this->xlsReader = new XlsFfiReader($libraryPath);
        } else {
            $this->spatieReader = SpatieSimpleExcelReader::create($path, $type);
        }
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
        if ($this->isXls) {
            if ($sheetNumber < 1) {
                throw new XlsReadException('Sheet number must be greater than or equal to 1.');
            }

            $this->sheet = $sheetNumber - 1;
            $this->resetHeaderCache();
        } else {
            $this->requireSpatieReader()->fromSheet($sheetNumber);
        }

        return $this;
    }

    public function fromSheetName(string $sheetName): static
    {
        if ($this->isXls) {
            $this->sheet = $sheetName;
            $this->resetHeaderCache();
        } else {
            $this->requireSpatieReader()->fromSheetName($sheetName);
        }

        return $this;
    }

    /**
     * @return list<string>
     */
    public function getSheetNames(): array
    {
        if ($this->isXls) {
            return $this->requireXlsReader()->getSheetNames($this->path);
        }

        $names = [];
        foreach ($this->requireSpatieReader()->getSheetNames() as $name) {
            $names[] = is_scalar($name) || $name instanceof Stringable ? (string) $name : '';
        }

        return $names;
    }

    public function hasSheet(string $sheetName): bool
    {
        if ($this->isXls) {
            return $sheetName !== '' && in_array($sheetName, $this->requireXlsReader()->getSheetNames($this->path), true);
        }

        return $this->requireSpatieReader()->hasSheet($sheetName);
    }

    public function noHeaderRow(): static
    {
        if ($this->isXls) {
            $this->processHeader = false;
        } else {
            $this->requireSpatieReader()->noHeaderRow();
        }

        return $this;
    }

    /**
     * @param array<int, string> $headers
     */
    public function useHeaders(array $headers): static
    {
        if ($this->isXls) {
            $this->customHeaders = array_values($headers);
            $this->processHeader = true;
            $this->processedHeaders = null;
        } else {
            $this->requireSpatieReader()->useHeaders($headers);
        }

        return $this;
    }

    public function headersToSnakeCase(): static
    {
        if ($this->isXls) {
            $this->headersToSnakeCase = true;
            $this->processedHeaders = null;
        } else {
            $this->requireSpatieReader()->headersToSnakeCase();
        }

        return $this;
    }

    public function trimHeaderRow(string $characters = " \n\r\t\v\x00"): static
    {
        if ($this->isXls) {
            $this->trimHeaderValues = true;
            $this->trimHeaderCharacters = $characters;
            $this->processedHeaders = null;
        } else {
            $this->requireSpatieReader()->trimHeaderRow($characters);
        }

        return $this;
    }

    public function formatHeadersUsing(callable $callback): static
    {
        if ($this->isXls) {
            $this->formatHeadersUsing = $callback;
            $this->processedHeaders = null;
        } else {
            $this->requireSpatieReader()->formatHeadersUsing($callback);
        }

        return $this;
    }

    public function preserveDateTimeFormatting(): static
    {
        if ($this->isXls) {
            $this->preserveDateTimeFormatting = true;
        } else {
            $this->requireSpatieReader()->preserveDateTimeFormatting();
        }

        return $this;
    }

    public function skip(int $count): static
    {
        if ($this->isXls) {
            $this->skip = max(0, $count);
        } else {
            $this->requireSpatieReader()->skip($count);
        }

        return $this;
    }

    public function take(int $count): static
    {
        if ($this->isXls) {
            $this->limit = max(0, $count);
        } else {
            $this->requireSpatieReader()->take($count);
        }

        return $this;
    }

    /**
     * @return list<string>|null
     */
    public function getOriginalHeaders(): ?array
    {
        if (! $this->isXls) {
            return $this->normalizeSpatieHeaders($this->requireSpatieReader()->getOriginalHeaders());
        }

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
        if (! $this->isXls) {
            return $this->normalizeSpatieHeaders($this->requireSpatieReader()->getHeaders());
        }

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
        if (! $this->isXls) {
            /** @var LazyCollection<int, array<array-key, mixed>> */
            return $this->requireSpatieReader()->getRows();
        }

        /** @var LazyCollection<int, array<array-key, mixed>> */
        return LazyCollection::make(function () {
            if ($this->closed) {
                return;
            }

            $generator = $this->requireXlsReader()->readRows(
                $this->path,
                $this->sheet,
                $this->preserveDateTimeFormatting,
            );

            $headers = null;
            $skipped = 0;
            $yielded = 0;
            $isFirstRow = true;

            foreach ($generator as $rawRow) {
                if ($this->isClosed()) {
                    return;
                }

                if ($isFirstRow && $this->processHeader) {
                    $isFirstRow = false;
                    $this->originalHeaders = $this->normalizeHeaderStrings($rawRow);

                    $sourceHeaders = $this->customHeaders ?? $this->originalHeaders;
                    $headers = $this->processHeaderValues($sourceHeaders);
                    $this->processedHeaders = $headers;
                    continue;
                }

                $isFirstRow = false;

                if ($this->skip > 0 && $skipped < $this->skip) {
                    $skipped++;
                    continue;
                }

                if ($this->processHeader && $headers !== null) {
                    yield $this->combineRowWithHeaders($headers, $rawRow);
                } else {
                    yield $rawRow;
                }

                $yielded++;
                if ($this->limit > 0 && $yielded >= $this->limit) {
                    return;
                }
            }
        });
    }

    public function close(): void
    {
        if ($this->isXls) {
            $this->closed = true;
        } else {
            $this->requireSpatieReader()->close();
        }
    }

    /**
     * @param array<int, mixed> $arguments
     */
    public function __call(string $name, array $arguments): mixed
    {
        if ($this->spatieReader !== null) {
            $result = $this->spatieReader->{$name}(...$arguments);

            return $result === $this->spatieReader ? $this : $result;
        }

        throw new XlsReadException(sprintf(
            'Method %s::%s() is not supported for .xls files.',
            static::class,
            $name,
        ));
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

        if (in_array($extension, ['xlsx', 'csv', 'ods', 'tsv'], true)) {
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

    private function requireXlsReader(): XlsFfiReader
    {
        if ($this->xlsReader === null) {
            throw new XlsReadException('Internal error: XLS reader is not initialized.');
        }

        return $this->xlsReader;
    }

    private function requireSpatieReader(): SpatieSimpleExcelReader
    {
        if ($this->spatieReader === null) {
            throw new XlsReadException('Internal error: underlying Spatie reader is not initialized.');
        }

        return $this->spatieReader;
    }

    private function loadHeadersFromFirstRow(): void
    {
        $generator = $this->requireXlsReader()->readRows(
            $this->path,
            $this->sheet,
            $this->preserveDateTimeFormatting,
        );

        foreach ($generator as $rawRow) {
            $this->originalHeaders = $this->normalizeHeaderStrings($rawRow);
            $this->processedHeaders = $this->processHeaderValues($this->originalHeaders);

            return;
        }

        $this->originalHeaders = [];
        $this->processedHeaders = [];
    }

    /**
     * @param array<array-key, mixed>|null $headers
     * @return list<string>|null
     */
    private function normalizeSpatieHeaders(?array $headers): ?array
    {
        if ($headers === null) {
            return null;
        }

        return $this->normalizeHeaderStrings(array_values($headers));
    }

    /**
     * @param list<mixed> $row
     * @return list<string>
     */
    private function normalizeHeaderStrings(array $row): array
    {
        return array_map(static function (mixed $value): string {
            if ($value instanceof DateTimeInterface) {
                return $value->format('Y-m-d H:i:s');
            }

            if (is_scalar($value) || $value instanceof Stringable) {
                return (string) $value;
            }

            return '';
        }, $row);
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
     * @param list<string> $headers
     * @param list<mixed> $row
     * @return array<string, mixed>
     */
    private function combineRowWithHeaders(array $headers, array $row): array
    {
        $headerCount = count($headers);
        $rowCount = count($row);

        if ($rowCount < $headerCount) {
            $row = array_pad($row, $headerCount, '');
        } elseif ($rowCount > $headerCount) {
            $row = array_slice($row, 0, $headerCount);
        }

        return array_combine($headers, $row);
    }

    private function resetHeaderCache(): void
    {
        $this->originalHeaders = null;
        $this->processedHeaders = null;
    }
}
