<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use Chaungoclong\SimpleExcel\Support\DateHydrator;
use Chaungoclong\SimpleExcel\Support\FileType;
use Chaungoclong\SimpleExcel\Support\HeaderTransformer;
use Chaungoclong\SimpleExcel\Support\ReaderOptions;
use Generator;

final class Reader
{
    private const int DEFAULT_BATCH_SIZE = ReaderOptions::DEFAULT_BATCH_SIZE;
    private const int JSON_MAX_DEPTH = 512;
    private const int MIN_SHEET_NUMBER = 1;

    private readonly RustLibrary $rust;
    private readonly DateHydrator $dateHydrator;
    private readonly ?FileType $fileType;

    private HeaderTransformer $headerTransformer;

    private bool $processHeader = true;
    private bool $preserveDateTimeFormatting = false;

    /** @var list<string>|null */
    private ?array $originalHeaders = null;

    /** @var list<string>|null */
    private ?array $processedHeaders = null;

    /** @var list<string> */
    private array $selectedColumns = [];

    private int $sheetIndex = 0;
    private ?string $sheetName = null;
    private int $delimiter = 0;
    private int $batchSize = self::DEFAULT_BATCH_SIZE;
    private int $skip = 0;
    private int $limit = 0;
    private bool $closed = false;

    public static function create(string $file, string $type = '', ?string $libraryPath = null): self
    {
        return new self(path: $file, type: $type, libraryPath: $libraryPath);
    }

    public function __construct(
        private readonly string $path,
        private readonly string $type = '',
        ?string $libraryPath = null,
    ) {
        $this->fileType = FileType::detect(path: $path, type: $type);
        $this->rust = new RustLibrary(libraryPath: $libraryPath);
        $this->dateHydrator = new DateHydrator();
        $this->headerTransformer = new HeaderTransformer();
    }

    public function isXls(): bool
    {
        return $this->fileType?->isXls() ?? false;
    }

    public function getFileType(): ?FileType
    {
        return $this->fileType;
    }

    public function getPath(): string
    {
        return $this->path;
    }

    public function fromSheet(int $sheetNumber): self
    {
        if ($sheetNumber < self::MIN_SHEET_NUMBER) {
            throw new XlsReadException('Sheet number must be greater than or equal to 1.');
        }

        $this->sheetIndex = $sheetNumber - 1;
        $this->sheetName = null;
        $this->resetHeaderCache();

        return $this;
    }

    public function fromSheetName(string $sheetName): self
    {
        $this->sheetName = $sheetName;
        $this->resetHeaderCache();

        return $this;
    }

    public function useDelimiter(string $delimiter): self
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
    public function selectColumns(array $columns): self
    {
        $this->selectedColumns = array_values($columns);

        return $this;
    }

    public function batchSize(int $batchSize): self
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

    public function noHeaderRow(): self
    {
        $this->processHeader = false;

        return $this;
    }

    /**
     * @param array<int, string> $headers
     */
    public function useHeaders(array $headers): self
    {
        $this->headerTransformer = $this->headerTransformer->withCustomHeaders($headers);
        $this->processHeader = true;
        $this->processedHeaders = null;

        return $this;
    }

    public function headersToSnakeCase(): self
    {
        $this->headerTransformer = $this->headerTransformer->withSnakeCase();
        $this->processedHeaders = null;

        return $this;
    }

    public function trimHeaderRow(string $characters = HeaderTransformer::DEFAULT_TRIM_CHARACTERS): self
    {
        $this->headerTransformer = $this->headerTransformer->withTrim($characters);
        $this->processedHeaders = null;

        return $this;
    }

    public function formatHeadersUsing(callable $callback): self
    {
        $this->headerTransformer = $this->headerTransformer->withFormatter($callback);
        $this->processedHeaders = null;

        return $this;
    }

    public function preserveDateTimeFormatting(): self
    {
        $this->preserveDateTimeFormatting = true;

        return $this;
    }

    public function skip(int $count): self
    {
        $this->skip = max(0, $count);

        return $this;
    }

    public function take(int $count): self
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

        $custom = $this->headerTransformer->customHeaders();
        if ($custom !== null) {
            return $this->headerTransformer->transform($custom);
        }

        if ($this->processedHeaders === null) {
            $this->loadHeadersFromFirstRow();
        }

        return $this->processedHeaders;
    }

    /**
     * Stream decoded batches directly from Rust without unpacking/re-chunking rows in PHP.
     *
     * @return RowStream<int, list<array<array-key, mixed>>>
     */
    public function getBatches(?int $batchSize = null): RowStream
    {
        $effectiveBatchSize = $batchSize !== null ? max(1, $batchSize) : $this->batchSize;

        return RowStream::make(function () use ($effectiveBatchSize): Generator {
            if ($this->closed) {
                return;
            }

            $this->assertFileReadable();
            $handle = $this->rust->openReader($this->buildOptions(
                batchSize: $effectiveBatchSize,
                headers: $this->resolveHeadersOverride(),
            ));

            try {
                while (true) {
                    $batchResult = $this->rust->nextBatch($handle);
                    if ($batchResult === null) {
                        return;
                    }

                    /** @var list<array<array-key, mixed>> $batch */
                    $batch = json_decode(
                        json: $batchResult['json'],
                        associative: true,
                        depth: self::JSON_MAX_DEPTH,
                        flags: JSON_THROW_ON_ERROR,
                    );

                    if ($batchResult['hasDates']) {
                        $batch = array_map($this->dateHydrator->hydrateRow(...), $batch);
                    }

                    yield $batch;

                    if ($this->isClosed()) {
                        return;
                    }
                }
            } finally {
                $this->rust->closeReader($handle);
            }
        });
    }

    /**
     * @return RowStream<int, array<array-key, mixed>>
     */
    public function getRows(): RowStream
    {
        return RowStream::make(function (): Generator {
            if ($this->closed) {
                return;
            }

            $this->assertFileReadable();
            $handle = $this->rust->openReader($this->buildOptions(
                batchSize: $this->batchSize,
                headers: $this->resolveHeadersOverride(),
            ));

            $skipped = 0;
            $yielded = 0;

            try {
                while (true) {
                    $batchResult = $this->rust->nextBatch($handle);
                    if ($batchResult === null) {
                        return;
                    }

                    /** @var list<array<array-key, mixed>> $batch */
                    $batch = json_decode(
                        json: $batchResult['json'],
                        associative: true,
                        depth: self::JSON_MAX_DEPTH,
                        flags: JSON_THROW_ON_ERROR,
                    );
                    $hasDates = $batchResult['hasDates'];

                    if ($this->skip === 0 && $this->limit === 0 && ! $hasDates) {
                        foreach ($batch as $row) {
                            yield $row;

                            if ($this->isClosed()) {
                                return;
                            }
                        }
                        continue;
                    }

                    foreach ($batch as $row) {
                        if ($this->skip > 0 && $skipped < $this->skip) {
                            $skipped++;
                            continue;
                        }

                        if ($hasDates) {
                            $row = $this->dateHydrator->hydrateRow($row);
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
        return FileType::detect(path: $path, type: $type)?->isXls() ?? false;
    }

    /**
     * @param list<string>|null $headers
     */
    private function buildOptions(int $batchSize, ?array $headers = null): ReaderOptions
    {
        return new ReaderOptions(
            path: $this->path,
            typeHint: $this->type,
            sheetName: $this->sheetName,
            sheetIndex: $this->sheetIndex,
            batchSize: $batchSize,
            delimiter: $this->delimiter,
            hasHeaderRow: $this->processHeader,
            headers: $headers,
            selectColumns: $this->selectedColumns,
            preserveDates: $this->preserveDateTimeFormatting,
        );
    }

    /**
     * @return list<string>|null
     */
    private function resolveHeadersOverride(): ?array
    {
        if (! $this->processHeader || $this->headerTransformer->isIdentity()) {
            return null;
        }

        $custom = $this->headerTransformer->customHeaders();
        if ($custom !== null) {
            return $this->headerTransformer->transform($custom);
        }

        $this->loadHeadersFromFirstRow();

        return $this->processedHeaders;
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
        $firstRow = $this->rust->getFirstRow($this->buildOptions(batchSize: $this->batchSize));

        $this->originalHeaders = $firstRow;
        $source = $this->headerTransformer->customHeaders() ?? $firstRow;
        $this->processedHeaders = $this->headerTransformer->transform($source);
    }

    private function resetHeaderCache(): void
    {
        $this->originalHeaders = null;
        $this->processedHeaders = null;
    }
}
