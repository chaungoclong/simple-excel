<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Chaungoclong\SimpleExcel\Ffi\RustLibrary;
use DateTimeInterface;
use FFI\CData;
use Stringable;

class SimpleExcelWriter
{
    private const DEFAULT_BUFFER_SIZE = 500;

    private RustLibrary $rust;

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
    ): static {
        return new static($file, $type, $delimiter, $shouldAddBom ?? true, $libraryPath);
    }

    public static function createWithoutBom(string $file, string $type = '', ?string $libraryPath = null): static
    {
        return new static($file, $type, null, false, $libraryPath);
    }

    final public function __construct(
        private string $path,
        string $type = '',
        ?string $delimiter = null,
        bool $addBom = true,
        ?string $libraryPath = null,
    ) {
        $this->rust = new RustLibrary($libraryPath);
        $delimByte = $delimiter !== null && $delimiter !== '' ? ord($delimiter[0]) : 0;
        $this->handle = $this->rust->openWriter($path, $type, $delimByte, $addBom);
    }

    public function __destruct()
    {
        if (! $this->closed && $this->handle !== null) {
            try {
                $this->close();
            } catch (\Throwable) {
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

    public function noHeaderRow(): static
    {
        $this->addHeaderRow = false;

        return $this;
    }

    /**
     * @param array<array-key, mixed> $header
     */
    public function addHeader(array $header): static
    {
        $this->headerWritten = true;
        $this->buffer[] = array_map(self::normalizeCell(...), array_values($header));
        $this->numberOfRows++;

        if (count($this->buffer) >= $this->bufferSize) {
            $this->flush();
        }

        return $this;
    }

    /**
     * @param array<array-key, mixed> $row
     */
    public function addRow(array $row): static
    {
        if ($this->addHeaderRow && ! $this->headerWritten && ! array_is_list($row)) {
            $this->addHeader(array_keys($row));
        }

        $this->buffer[] = array_map(self::normalizeCell(...), array_values($row));
        $this->numberOfRows++;

        if (count($this->buffer) >= $this->bufferSize) {
            $this->flush();
        }

        return $this;
    }

    /**
     * @param iterable<array<array-key, mixed>> $rows
     */
    public function addRows(iterable $rows): static
    {
        foreach ($rows as $row) {
            $this->addRow($row);
        }

        return $this;
    }

    public function addNewSheetAndMakeItCurrent(?string $name = null): static
    {
        $this->flush();
        $this->rust->writerAddSheet($this->requireHandle(), $name);
        $this->headerWritten = false;

        return $this;
    }

    public function nameCurrentSheet(string $name): static
    {
        $this->rust->writerNameCurrentSheet($this->requireHandle(), $name);

        return $this;
    }

    public function bufferSize(int $bufferSize): static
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
            } catch (\Throwable $e) {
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
            throw new \Chaungoclong\SimpleExcel\Exceptions\SimpleExcelException('Writer is already closed.');
        }

        return $this->handle;
    }

    private static function normalizeCell(mixed $value): mixed
    {
        return match (true) {
            $value instanceof DateTimeInterface => $value->format('Y-m-d H:i:s'),
            is_bool($value), is_int($value), is_float($value), is_string($value), $value === null => $value,
            $value instanceof Stringable => (string) $value,
            default => json_encode($value, JSON_UNESCAPED_UNICODE) ?: '',
        };
    }
}
