<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Exceptions;

class LibraryNotFoundException extends SimpleExcelException
{
    /**
     * @param list<string> $searchedPaths
     */
    public static function withSearchedPaths(array $searchedPaths): self
    {
        return new self(sprintf(
            'Unable to load the simple_excel Rust shared library. Run `vendor/bin/simple-excel-install`, '
            . 'build native/ from source, or set SIMPLE_EXCEL_LIBRARY_PATH. Searched: %s',
            implode(', ', $searchedPaths),
        ));
    }
}
