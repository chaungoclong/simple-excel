<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Exceptions;

class LibxlsNotFoundException extends SimpleExcelException
{
    /**
     * @param list<string> $searchedPaths
     */
    public static function withSearchedPaths(array $searchedPaths): self
    {
        return new self(sprintf(
            'Unable to load the libxls shared library. Install chaungoclong/php-ext-libxls via PIE '
            . 'or set LIBXLS_LIBRARY_PATH. Searched: %s',
            implode(', ', $searchedPaths)
        ));
    }
}
