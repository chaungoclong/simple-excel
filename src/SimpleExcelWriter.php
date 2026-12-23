<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use OpenSpout\Common\Entity\Row;
use OpenSpout\Common\Entity\Style\Style;
use OpenSpout\Writer\WriterInterface;
use Spatie\SimpleExcel\SimpleExcelWriter as SpatieSimpleExcelWriter;

/**
 * Thin delegating wrapper around Spatie\SimpleExcel\SimpleExcelWriter
 * so callers can use a single Chaungoclong\SimpleExcel namespace.
 *
 * @method string getPath()
 * @method WriterInterface getWriter()
 * @method int getNumberOfRows()
 * @method $this noHeaderRow()
 * @method $this setHeaderStyle(Style $style)
 * @method $this addRow(Row|array<array-key, mixed> $row, ?Style $style = null)
 * @method $this addRows(iterable<Row|array<array-key, mixed>> $rows, ?Style $style = null)
 * @method $this addHeader(array<array-key, mixed> $header)
 * @method $this addNewSheetAndMakeItCurrent(?string $name = null)
 * @method $this nameCurrentSheet(string $name)
 * @method never toBrowser()
 * @method void close()
 */
class SimpleExcelWriter
{
    final public function __construct(
        private SpatieSimpleExcelWriter $writer,
    ) {}

    public static function create(
        string $file,
        string $type = '',
        ?callable $configureWriter = null,
        ?string $delimiter = null,
        ?bool $shouldAddBom = null,
    ): static {
        return new static(SpatieSimpleExcelWriter::create($file, $type, $configureWriter, $delimiter, $shouldAddBom));
    }

    public static function createWithoutBom(string $file, string $type = ''): static
    {
        return new static(SpatieSimpleExcelWriter::createWithoutBom($file, $type));
    }

    public static function streamDownload(
        string $downloadName,
        string $type = '',
        ?callable $writerCallback = null,
        ?string $delimiter = null,
        ?bool $shouldAddBom = null,
    ): static {
        return new static(SpatieSimpleExcelWriter::streamDownload($downloadName, $type, $writerCallback, $delimiter, $shouldAddBom));
    }

    public function getUnderlyingWriter(): SpatieSimpleExcelWriter
    {
        return $this->writer;
    }

    /**
     * @param array<int, mixed> $arguments
     */
    public function __call(string $name, array $arguments): mixed
    {
        $result = $this->writer->{$name}(...$arguments);

        return $result === $this->writer ? $this : $result;
    }
}
