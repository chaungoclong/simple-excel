<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Support;

final readonly class WriterOptions
{
    public function __construct(
        public string $path,
        public string $typeHint = '',
        public int $delimiter = 0,
        public bool $addBom = true,
    ) {}
}
