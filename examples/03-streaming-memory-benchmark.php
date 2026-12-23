<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\SimpleExcelReader;

$file = $argv[1] ?? exampleLargeXlsPath(5000);

echo "=== Streaming 5,000-row .xls: {$file} ===\n";

$subset = SimpleExcelReader::create($file)
    ->skip(10)
    ->take(3)
    ->getRows()
    ->all();

echo "skip(10)->take(3):\n";
echo json_encode($subset, JSON_UNESCAPED_UNICODE) . "\n\n";

// Measure streaming peak memory delta
$memBefore = memory_get_usage(true);
$count = 0;
$lastId = null;

SimpleExcelReader::create($file)
    ->getRows()
    ->each(function (array $row) use (&$count, &$lastId): void {
        $count++;
        $lastId = $row['ID'] ?? null;
    });

$memPeak = memory_get_peak_usage(true);
$deltaMb = max(0.0, ($memPeak - $memBefore) / 1024 / 1024);

echo sprintf("Streamed rows: %d (last ID: %s)\n", $count, formatExampleValue($lastId));
echo sprintf("Peak memory overhead: %.2f MB (current peak: %.2f MB)\n", $deltaMb, $memPeak / 1024 / 1024);
