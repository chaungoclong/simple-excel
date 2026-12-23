<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Support;

use DateTimeImmutable;
use DateTimeZone;

final class ExcelDateConverter
{
    /**
     * Check whether an Excel number format ID (built-in or custom) represents a date or time.
     *
     * @param array<int, string> $customFormats Map of format index => format code string from workbook.
     */
    public static function isDateFormatId(int $formatId, array $customFormats = []): bool
    {
        if (self::isBuiltInDateFormatId($formatId)) {
            return true;
        }

        if (! isset($customFormats[$formatId])) {
            return false;
        }

        return self::isDateFormatCode($customFormats[$formatId]);
    }

    public static function isBuiltInDateFormatId(int $formatId): bool
    {
        return ($formatId >= 14 && $formatId <= 22)
            || ($formatId >= 27 && $formatId <= 36)
            || ($formatId >= 45 && $formatId <= 47)
            || ($formatId >= 50 && $formatId <= 58)
            || ($formatId >= 71 && $formatId <= 81);
    }

    public static function isDateFormatCode(string $formatCode): bool
    {
        if ($formatCode === '' || strcasecmp($formatCode, 'General') === 0) {
            return false;
        }

        // Remove quoted literals ("..."), escaped single characters (\x), and bracketed tokens ([Red], [$-409], etc.)
        $cleaned = preg_replace([
            '/"[^"]*"/',
            '/\\\\./',
            '/\[(?![hms])[^\]]*\]/i',
        ], '', $formatCode);

        if ($cleaned === null || $cleaned === '') {
            return false;
        }

        // Check for date/time tokens (also matches elapsed time like [h]:mm:ss)
        return (bool) preg_match('/(?:^|[^a-z])(?:[ymdhs]|am\/pm|a\/p)/i', $cleaned);
    }

    /**
     * Convert an Excel serial date/time float to DateTimeImmutable in UTC.
     *
     * Accounts for the 1900 leap-year bug (serial 60 = fictitious 1900-02-29)
     * and the Mac 1904 date system.
     */
    public static function toDateTimeImmutable(float $serial, bool $is1904 = false): DateTimeImmutable
    {
        $utc = new DateTimeZone('UTC');

        if ($is1904) {
            $baseTimestamp = gmmktime(0, 0, 0, 1, 1, 1904);
        } elseif ($serial >= 61.0) {
            $baseTimestamp = gmmktime(0, 0, 0, 12, 30, 1899);
        } else {
            $baseTimestamp = gmmktime(0, 0, 0, 12, 31, 1899);
        }

        $days = (int) floor($serial);
        $fraction = $serial - $days;
        $secondsInDay = (int) round($fraction * 86400.0);

        if ($secondsInDay >= 86400) {
            $days++;
            $secondsInDay -= 86400;
        }

        $timestamp = $baseTimestamp + ($days * 86400) + $secondsInDay;

        return (new DateTimeImmutable('@' . $timestamp))->setTimezone($utc);
    }
}
