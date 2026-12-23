<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Exceptions;

class FfiNotEnabledException extends SimpleExcelException
{
    public static function missingExtension(): self
    {
        return new self(
            'The PHP FFI extension (ext-ffi) is not loaded. Enable it to read .xls files.'
        );
    }

    public static function disabledByIni(string $mode): self
    {
        return new self(sprintf(
            'PHP FFI is disabled for runtime loading (ffi.enable=%s). '
            . 'Set ffi.enable=true or preload resources/preload.php via opcache.preload.',
            $mode
        ));
    }
}
