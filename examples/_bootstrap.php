<?php

declare(strict_types=1);

$autoloadCandidates = [
    dirname(__DIR__) . '/vendor/autoload.php',
    dirname(__DIR__, 3) . '/autoload.php',
];

$autoloadLoaded = false;
foreach ($autoloadCandidates as $autoloadFile) {
    if (is_file($autoloadFile)) {
        require $autoloadFile;
        $autoloadLoaded = true;
        break;
    }
}

if (! $autoloadLoaded) {
    fwrite(STDERR, "Could not locate Composer autoload.php. Run `composer install` first.\n");
    exit(1);
}

use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;
use PhpOffice\PhpSpreadsheet\Writer\Xls as XlsWriter;

function exampleTempDir(): string
{
    $dir = sys_get_temp_dir() . '/simple-excel-examples';
    if (! is_dir($dir)) {
        mkdir($dir, 0775, true);
    }

    return $dir;
}

function requirePhpSpreadsheet(): void
{
    if (! class_exists(Spreadsheet::class)) {
        fwrite(
            STDERR,
            "Sample .xls generation requires phpoffice/phpspreadsheet (dev dependency).\n"
            . "Pass an existing .xls file path as the first argument, or install it with:\n"
            . "  composer require --dev phpoffice/phpspreadsheet\n",
        );
        exit(1);
    }
}

function exampleBasicXlsPath(): string
{
    $path = exampleTempDir() . '/basic.xls';
    if (is_file($path)) {
        return $path;
    }

    requirePhpSpreadsheet();

    $spreadsheet = new Spreadsheet();
    $sheet = $spreadsheet->getActiveSheet();
    $sheet->setTitle('Employees');
    $sheet->fromArray(['Full Name', 'Age', 'Score', 'Active', 'Joined At', 'Note', 'Double Age'], null, 'A1');

    $joined = new DateTimeImmutable('2025-05-15 00:00:00', new DateTimeZone('UTC'));

    $sheet->setCellValue('A2', 'Nguyễn Văn An');
    $sheet->setCellValue('B2', 30);
    $sheet->setCellValue('C2', 9.75);
    $sheet->setCellValue('D2', true);
    $sheet->setCellValue('E2', ExcelDate::PHPToExcel($joined));
    $sheet->getStyle('E2')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_YYYYMMDD);
    $sheet->setCellValue('F2', 'Ghi chú tiếng Việt');
    $sheet->setCellValue('G2', '=B2*2');

    $sheet->setCellValue('A3', 'Trần Thị Bình');
    $sheet->setCellValue('B3', 25);
    $sheet->setCellValue('C3', 8.5);
    $sheet->setCellValue('D3', false);
    $sheet->setCellValue('E3', ExcelDate::PHPToExcel($joined->modify('+10 days 14 hours 30 minutes')));
    $sheet->getStyle('E3')->getNumberFormat()->setFormatCode('yyyy-mm-dd hh:mm:ss');
    $sheet->setCellValue('G3', '=UPPER("ok")');

    $writer = new XlsWriter($spreadsheet);
    $writer->setPreCalculateFormulas(true);
    $writer->save($path);
    $spreadsheet->disconnectWorksheets();

    return $path;
}

function exampleMultiSheetXlsPath(): string
{
    $path = exampleTempDir() . '/multi_sheet.xls';
    if (is_file($path)) {
        return $path;
    }

    requirePhpSpreadsheet();

    $spreadsheet = new Spreadsheet();

    $users = $spreadsheet->getActiveSheet();
    $users->setTitle('Users');
    $users->fromArray([
        ['ID', 'Full Name'],
        [1, 'Nguyễn Văn An'],
        [2, 'Trần Thị Bình'],
    ], null, 'A1');

    $orders = $spreadsheet->createSheet();
    $orders->setTitle('Orders');
    $orders->fromArray([
        ['Order Code', 'Total Amount'],
        ['ORD-001', 150000],
        ['ORD-002', 250000],
    ], null, 'A1');

    $report = $spreadsheet->createSheet();
    $report->setTitle('Báo cáo');
    $report->fromArray([
        ['Metric Name', 'Value'],
        ['Doanh thu', 400000],
    ], null, 'A1');

    (new XlsWriter($spreadsheet))->save($path);
    $spreadsheet->disconnectWorksheets();

    return $path;
}

function exampleLargeXlsPath(int $rowCount = 5000): string
{
    $path = exampleTempDir() . "/large_{$rowCount}.xls";
    if (is_file($path)) {
        return $path;
    }

    requirePhpSpreadsheet();

    $spreadsheet = new Spreadsheet();
    $sheet = $spreadsheet->getActiveSheet();
    $sheet->setTitle('Large');

    $rows = [['ID', 'Code', 'Label', 'Amount']];
    for ($i = 1; $i <= $rowCount; $i++) {
        $rows[] = [$i, "CODE-{$i}", "Dòng dữ liệu số {$i}", $i * 1.25];
    }

    $sheet->fromArray($rows, null, 'A1');
    (new XlsWriter($spreadsheet))->save($path);
    $spreadsheet->disconnectWorksheets();

    return $path;
}

function formatExampleValue(mixed $value): string
{
    return match (true) {
        $value instanceof DateTimeInterface => $value->format('Y-m-d H:i:s'),
        is_bool($value) => $value ? 'true' : 'false',
        is_scalar($value) => (string) $value,
        $value === null => 'null',
        default => json_encode($value, JSON_UNESCAPED_UNICODE) ?: '',
    };
}
