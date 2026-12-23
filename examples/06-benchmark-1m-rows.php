<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\SimpleExcelReader;
use Chaungoclong\SimpleExcel\SimpleExcelWriter;

$format = 'csv';
$totalRows = 1_000_000;

foreach (array_slice($argv, 1) as $arg) {
    if (str_starts_with($arg, '--format=')) {
        $candidate = strtolower(substr($arg, strlen('--format=')));
        if (! in_array($candidate, ['csv', 'xlsx'], true)) {
            fwrite(STDERR, "Unsupported format '{$candidate}'. Use --format=csv or --format=xlsx.\n");
            exit(1);
        }
        $format = $candidate;
    } elseif (str_starts_with($arg, '--rows=')) {
        $parsed = (int) substr($arg, strlen('--rows='));
        if ($parsed < 1) {
            fwrite(STDERR, "--rows must be a positive integer.\n");
            exit(1);
        }
        $totalRows = $parsed;
    }
}

$file = exampleTempDir() . "/benchmark_{$totalRows}.{$format}";
echo sprintf(
    "=== Streaming Benchmark: %s rows (%s) ===\n",
    number_format($totalRows),
    strtoupper($format),
);

if (! is_file($file)) {
    echo "Generating {$file}...\n";
    $writeStart = hrtime(true);

    $writer = SimpleExcelWriter::create($file);
    $writer->addHeader(['ID', 'Code', 'Label', 'Amount']);

    for ($i = 1; $i <= $totalRows; $i++) {
        $writer->addRow([$i, "CODE-{$i}", "Dòng dữ liệu số {$i}", $i * 1.25]);
    }

    $writer->close();

    $writeSeconds = (hrtime(true) - $writeStart) / 1e9;
    $writeSpeed = $writeSeconds > 0.0 ? $totalRows / $writeSeconds : 0.0;
    $sizeMb = (filesize($file) ?: 0) / 1024 / 1024;
    echo sprintf(
        "Wrote %.2f MB in %.2fs (%.0f rows/s, peak PHP memory: %.2f MB)\n",
        $sizeMb,
        $writeSeconds,
        $writeSpeed,
        memory_get_peak_usage(true) / 1024 / 1024,
    );
} else {
    $sizeMb = (filesize($file) ?: 0) / 1024 / 1024;
    echo sprintf("Using cached file %s (%.2f MB)\n", $file, $sizeMb);
}

$readStart = hrtime(true);
$count = 0;
$lastId = null;

SimpleExcelReader::create($file)
    ->getRows()
    ->each(function (array $row) use (&$count, &$lastId): void {
        $count++;
        $lastId = $row['ID'] ?? null;
    });

$readSeconds = (hrtime(true) - $readStart) / 1e9;
$readSpeed = $readSeconds > 0.0 ? $count / $readSeconds : 0.0;

echo sprintf(
    "Read %s rows in %.2fs (%.0f rows/s, last ID: %s, peak PHP memory: %.2f MB)\n",
    number_format($count),
    $readSeconds,
    $readSpeed,
    formatExampleValue($lastId),
    memory_get_peak_usage(true) / 1024 / 1024,
);
