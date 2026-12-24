<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Chaungoclong\SimpleExcel\Exceptions\SimpleExcelException;
use Chaungoclong\SimpleExcel\Support\DateHydrator;
use Chaungoclong\SimpleExcel\Support\WriterOptions;
use DateTimeInterface;
use FFI\CData;
use Stringable;
use Throwable;

final class Writer
{
    private const int DEFAULT_BUFFER_SIZE = 500;
    private const string DATE_FORMAT = DateHydrator::FORMAT;

    private readonly RustLibrary $rust;
    private ?CData $handle;

    private bool $addHeaderRow = true;
    private bool $headerWritten = false;
    private bool $closed = false;
    private int $numberOfRows = 0;

    /** @var list<list<mixed>> */
    private array $buffer = [];

    private int $bufferSize = self::DEFAULT_BUFFER_SIZE;

    public static function create(
        string $file,
        string $type = '',
        ?string $delimiter = null,
        ?bool $shouldAddBom = null,
        ?string $libraryPath = null,
    ): self {
        return new self(
            path: $file,
            type: $type,
            delimiter: $delimiter,
            addBom: $shouldAddBom ?? true,
            libraryPath: $libraryPath,
        );
    }

    public static function createWithoutBom(string $file, string $type = '', ?string $libraryPath = null): self
    {
        return new self(
            path: $file,
            type: $type,
            delimiter: null,
            addBom: false,
            libraryPath: $libraryPath,
        );
    }

    public function __construct(
        private readonly string $path,
        string $type = '',
        ?string $delimiter = null,
        bool $addBom = true,
        ?string $libraryPath = null,
    ) {
        $this->rust = new RustLibrary(libraryPath: $libraryPath);
        $delimByte = $delimiter !== null && $delimiter !== '' ? ord($delimiter[0]) : 0;
        $this->handle = $this->rust->openWriter(new WriterOptions(
            path: $path,
            typeHint: $type,
            delimiter: $delimByte,
            addBom: $addBom,
        ));
    }

    public function __destruct()
    {
        if (! $this->closed && $this->handle !== null) {
            try {
                $this->close();
            } catch (Throwable) {
                // Avoid throwing from destructor.
            }
        }
    }

    public function getPath(): string
    {
        return $this->path;
    }

    public function getNumberOfRows(): int
    {
        return $this->numberOfRows;
    }

    public function noHeaderRow(): self
    {
        $this->addHeaderRow = false;

        return $this;
    }

    /**
     * @param array<array-key, mixed> $header
     */
    public function addHeader(array $header): self
    {
        $this->headerWritten = true;
        $this->buffer[] = self::normalizeRow($header);
        $this->numberOfRows++;

        if (count($this->buffer) >= $this->bufferSize) {
            $this->flush();
        }

        return $this;
    }

    /**
     * @param array<array-key, mixed> $row
     */
    public function addRow(array $row): self
    {
        if ($this->addHeaderRow && ! $this->headerWritten && ! array_is_list($row)) {
            $this->addHeader(array_keys($row));
        }

        $this->buffer[] = self::normalizeRow($row);
        $this->numberOfRows++;

        if (count($this->buffer) >= $this->bufferSize) {
            $this->flush();
        }

        return $this;
    }

    /**
     * @param iterable<array<array-key, mixed>> $rows
     */
    public function addRows(iterable $rows): self
    {
        foreach ($rows as $row) {
            $this->addRow($row);
        }

        return $this;
    }

    public function addNewSheetAndMakeItCurrent(?string $name = null): self
    {
        $this->flush();
        $this->rust->writerAddSheet($this->requireHandle(), $name);
        $this->headerWritten = false;

        return $this;
    }

    public function nameCurrentSheet(string $name): self
    {
        $this->rust->writerNameCurrentSheet($this->requireHandle(), $name);

        return $this;
    }

    public function bufferSize(int $bufferSize): self
    {
        $this->bufferSize = max(1, $bufferSize);

        return $this;
    }

    public function close(): void
    {
        if ($this->closed) {
            return;
        }

        $handle = $this->handle;
        $this->handle = null;
        $this->closed = true;

        if ($handle === null) {
            return;
        }

        if ($this->buffer !== []) {
            $pending = $this->buffer;
            $this->buffer = [];
            try {
                $this->rust->writerAddRows($handle, $pending);
            } catch (Throwable $e) {
                $this->rust->writerClose($handle);
                throw $e;
            }
        }

        $this->rust->writerClose($handle);
    }

    private function flush(): void
    {
        if ($this->buffer === []) {
            return;
        }

        $pending = $this->buffer;
        $this->buffer = [];
        $this->rust->writerAddRows($this->requireHandle(), $pending);
    }

    private function requireHandle(): CData
    {
        if ($this->closed || $this->handle === null) {
            throw new SimpleExcelException('Writer is already closed.');
        }

        return $this->handle;
    }

    /**
     * @param array<array-key, mixed> $row
     * @return list<mixed>
     */
    private static function normalizeRow(array $row): array
    {
        $normalized = [];
        foreach ($row as $value) {
            $normalized[] = is_scalar($value) || $value === null
                ? $value
                : self::normalizeComplexCell($value);
        }

        return $normalized;
    }

    private static function normalizeComplexCell(mixed $value): string
    {
        return match (true) {
            $value instanceof DateTimeInterface => $value->format(self::DATE_FORMAT),
            $value instanceof Stringable => (string) $value,
            default => json_encode($value, JSON_UNESCAPED_UNICODE) ?: '',
        };
    }
}
