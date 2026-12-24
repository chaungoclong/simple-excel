<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Support;

use DateTimeImmutable;
use DateTimeZone;

final readonly class DateHydrator
{
    public const string TAG_KEY = '__se_dt';
    public const string FORMAT = 'Y-m-d H:i:s';
    public const string TIMEZONE = 'UTC';

    private DateTimeZone $timezone;

    public function __construct(?DateTimeZone $timezone = null)
    {
        $this->timezone = $timezone ?? new DateTimeZone(self::TIMEZONE);
    }

    /**
     * @param array<array-key, mixed> $row
     * @return array<array-key, mixed>
     */
    public function hydrateRow(array $row): array
    {
        foreach ($row as $key => $value) {
            if (is_array($value) && isset($value[self::TAG_KEY]) && is_string($value[self::TAG_KEY])) {
                $dateStr = $value[self::TAG_KEY];
                $dt = DateTimeImmutable::createFromFormat(self::FORMAT, $dateStr, $this->timezone);
                $row[$key] = $dt !== false ? $dt : $dateStr;
            }
        }

        return $row;
    }
}
