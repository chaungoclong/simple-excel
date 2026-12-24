<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\Reader;

$file = $argv[1] ?? exampleMultiSheetXlsPath();

$reader = Reader::create($file);
echo 'Sheets: ' . implode(', ', $reader->getSheetNames()) . "\n\n";

echo "=== Sheet #2 (1-based) with headersToSnakeCase() ===\n";
$orders = Reader::create($file)
    ->fromSheet(2)
    ->headersToSnakeCase()
    ->getRows()
    ->all();
echo json_encode($orders, JSON_UNESCAPED_UNICODE) . "\n\n";

echo "=== Sheet named 'Báo cáo' with useHeaders() ===\n";
$report = Reader::create($file)
    ->fromSheetName('Báo cáo')
    ->useHeaders(['chi_tieu', 'gia_tri'])
    ->getRows()
    ->all();
echo json_encode($report, JSON_UNESCAPED_UNICODE) . "\n\n";

echo "=== Sheet #1 with noHeaderRow() ===\n";
$raw = Reader::create($file)
    ->fromSheet(1)
    ->noHeaderRow()
    ->getRows()
    ->all();
echo json_encode($raw, JSON_UNESCAPED_UNICODE) . "\n";
