<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\SimpleExcelReader;

$file = $argv[1] ?? exampleBasicXlsPath();

echo "=== Reading basic .xls: {$file} ===\n";

$reader = SimpleExcelReader::create($file);
$rows = $reader->getRows();

foreach ($rows as $index => $row) {
    /** @var array<string, mixed> $row */
    $formatted = array_map(formatExampleValue(...), $row);
    echo sprintf("Row #%d: %s\n", $index + 1, json_encode($formatted, JSON_UNESCAPED_UNICODE));
}

echo 'Headers: ' . implode(', ', $reader->getOriginalHeaders() ?? []) . "\n";
