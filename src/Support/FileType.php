<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Support;

enum FileType: string
{
    case Xls = 'xls';
    case Xlsx = 'xlsx';
    case Xlsm = 'xlsm';
    case Xlsb = 'xlsb';
    case Csv = 'csv';
    case Ods = 'ods';
    case Tsv = 'tsv';

    private const string OLE2_MAGIC = "\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1";
    private const int MAGIC_READ_BYTES = 8;
    private const string XLS_MIME_TYPE = 'application/vnd.ms-excel';

    public static function tryFromInput(string $value): ?self
    {
        return self::tryFrom(strtolower(ltrim(trim($value), '.')));
    }

    public static function detect(string $path, string $type = ''): ?self
    {
        if ($type !== '') {
            return self::tryFromInput($type);
        }

        $extension = pathinfo($path, PATHINFO_EXTENSION);
        if ($extension !== '') {
            $fromExt = self::tryFromInput($extension);
            if ($fromExt !== null) {
                return $fromExt;
            }
        }

        if (is_file($path) && is_readable($path)) {
            $handle = @fopen($path, 'rb');
            if ($handle !== false) {
                $magic = fread($handle, self::MAGIC_READ_BYTES);
                fclose($handle);

                if ($magic === self::OLE2_MAGIC) {
                    return self::Xls;
                }
            }

            if (function_exists('mime_content_type')) {
                $mime = @mime_content_type($path);
                if ($mime === self::XLS_MIME_TYPE) {
                    return self::Xls;
                }
            }
        }

        return null;
    }

    public function isXls(): bool
    {
        return $this === self::Xls;
    }
}
