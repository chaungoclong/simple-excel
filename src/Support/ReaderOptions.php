<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Support;

final readonly class ReaderOptions
{
    public const int DEFAULT_BATCH_SIZE = 1000;

    /**
     * @param list<string>|null $headers
     * @param list<string> $selectColumns
     */
    public function __construct(
        public string $path,
        public string $typeHint = '',
        public ?string $sheetName = null,
        public int $sheetIndex = 0,
        public int $batchSize = self::DEFAULT_BATCH_SIZE,
        public int $delimiter = 0,
        public bool $hasHeaderRow = true,
        public ?array $headers = null,
        public array $selectColumns = [],
        public bool $preserveDates = false,
    ) {}
}
