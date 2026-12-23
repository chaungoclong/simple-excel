<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\SimpleExcelReader;
use Chaungoclong\SimpleExcel\SimpleExcelWriter;

$dir = exampleTempDir();
$xlsxPath = $dir . '/example_out.xlsx';
$csvPath = $dir . '/example_out.csv';

SimpleExcelWriter::create($xlsxPath)
    ->addRow(['name' => 'Nguyễn Văn An', 'score' => 95])
    ->addRow(['name' => 'Trần Thị Bình', 'score' => 88])
    ->close();

SimpleExcelWriter::create($csvPath)
    ->addRow(['name' => 'Nguyễn Văn An', 'city' => 'Hà Nội'])
    ->addRow(['name' => 'Trần Thị Bình', 'city' => 'TP. Hồ Chí Minh'])
    ->close();

echo "=== Read back .xlsx (delegated to spatie/simple-excel) ===\n";
$xlsxRows = SimpleExcelReader::create($xlsxPath)->getRows()->all();
echo json_encode($xlsxRows, JSON_UNESCAPED_UNICODE) . "\n\n";

echo "=== Read back .csv (delegated to spatie/simple-excel) ===\n";
$csvRows = SimpleExcelReader::create($csvPath)->getRows()->all();
echo json_encode($csvRows, JSON_UNESCAPED_UNICODE) . "\n";
