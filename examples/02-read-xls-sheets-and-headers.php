<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\SimpleExcelReader;

$file = $argv[1] ?? exampleMultiSheetXlsPath();

$reader = SimpleExcelReader::create($file);
echo 'Sheets: ' . implode(', ', $reader->getSheetNames()) . "\n\n";

echo "=== Sheet #2 (1-based) with headersToSnakeCase() ===\n";
$orders = SimpleExcelReader::create($file)
    ->fromSheet(2)
    ->headersToSnakeCase()
    ->getRows()
    ->all();
echo json_encode($orders, JSON_UNESCAPED_UNICODE) . "\n\n";

echo "=== Sheet named 'Báo cáo' with useHeaders() ===\n";
$report = SimpleExcelReader::create($file)
    ->fromSheetName('Báo cáo')
    ->useHeaders(['chi_tieu', 'gia_tri'])
    ->getRows()
    ->all();
echo json_encode($report, JSON_UNESCAPED_UNICODE) . "\n\n";

echo "=== Sheet #1 with noHeaderRow() ===\n";
$raw = SimpleExcelReader::create($file)
    ->fromSheet(1)
    ->noHeaderRow()
    ->getRows()
    ->all();
echo json_encode($raw, JSON_UNESCAPED_UNICODE) . "\n";
