<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Tests\Support;

use DateTimeImmutable;
use DateTimeZone;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;
use PhpOffice\PhpSpreadsheet\Writer\Csv as CsvWriter;
use PhpOffice\PhpSpreadsheet\Writer\Xls as XlsWriter;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx as XlsxWriter;

final class XlsFixtureGenerator
{
    public const FIXTURE_DIR = __DIR__ . '/../Fixtures/generated';

    public static function path(string $filename): string
    {
        return self::FIXTURE_DIR . '/' . $filename;
    }

    public static function ensureGenerated(): void
    {
        if (! is_dir(self::FIXTURE_DIR)) {
            mkdir(self::FIXTURE_DIR, 0775, true);
        }

        if (! is_file(self::path('basic.xls'))) {
            self::generateBasicXls();
        }

        if (! is_file(self::path('basic_no_ext'))) {
            copy(self::path('basic.xls'), self::path('basic_no_ext'));
        }

        if (! is_file(self::path('no_headers.xls'))) {
            self::generateNoHeadersXls();
        }

        if (! is_file(self::path('multi_sheet.xls'))) {
            self::generateMultiSheetXls();
        }

        if (! is_file(self::path('large.xls'))) {
            self::generateLargeXls();
        }

        if (! is_file(self::path('sample.xlsx'))) {
            self::generateSampleXlsx();
        }

        if (! is_file(self::path('sample.csv'))) {
            self::generateSampleCsv();
        }
    }

    private static function generateBasicXls(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setTitle('Basic');

        $sheet->fromArray(
            ['Full Name', 'Age', 'Score', 'Active', 'Created At', 'Note', 'Double Age'],
            null,
            'A1',
        );

        $date1 = new DateTimeImmutable('2025-05-15 00:00:00', new DateTimeZone('UTC'));
        $date2 = new DateTimeImmutable('2026-12-23 14:30:00', new DateTimeZone('UTC'));

        // Row 2: Vietnamese UTF-8, int, float, bool true, date, non-empty note, numeric formula
        $sheet->setCellValue('A2', 'Nguyễn Văn An');
        $sheet->setCellValue('B2', 30);
        $sheet->setCellValue('C2', 9.75);
        $sheet->setCellValue('D2', true);
        $sheet->setCellValue('E2', ExcelDate::PHPToExcel($date1));
        $sheet->getStyle('E2')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_YYYYMMDD);
        $sheet->setCellValue('F2', 'Ghi chú tiếng Việt');
        $sheet->setCellValue('G2', '=B2*2');

        // Row 3: Vietnamese UTF-8, int, float, bool false, datetime, blank note, string formula
        $sheet->setCellValue('A3', 'Trần Thị Bình');
        $sheet->setCellValue('B3', 25);
        $sheet->setCellValue('C3', 8.5);
        $sheet->setCellValue('D3', false);
        $sheet->setCellValue('E3', ExcelDate::PHPToExcel($date2));
        $sheet->getStyle('E3')->getNumberFormat()->setFormatCode('yyyy-mm-dd hh:mm:ss');
        // F3 intentionally blank
        $sheet->setCellValue('G3', '=UPPER("ok")');

        // Row 4: Boolean formula
        $sheet->setCellValue('A4', 'Lê Hoàng Cường');
        $sheet->setCellValue('B4', 40);
        $sheet->setCellValue('C4', 10);
        $sheet->setCellValue('D4', true);
        $sheet->setCellValue('E4', ExcelDate::PHPToExcel($date1));
        $sheet->getStyle('E4')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_YYYYMMDD);
        $sheet->setCellValue('F4', 'Hoàn thành');
        $sheet->setCellValue('G4', '=B4>30');

        $writer = new XlsWriter($spreadsheet);
        $writer->setPreCalculateFormulas(true);
        $writer->save(self::path('basic.xls'));
        $spreadsheet->disconnectWorksheets();
    }

    private static function generateNoHeadersXls(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->fromArray([
            ['A1', 100, 1.5],
            ['B2', 200, 2.5],
            ['C3', 300, 3.5],
        ], null, 'A1');

        $writer = new XlsWriter($spreadsheet);
        $writer->save(self::path('no_headers.xls'));
        $spreadsheet->disconnectWorksheets();
    }

    private static function generateMultiSheetXls(): void
    {
        $spreadsheet = new Spreadsheet();

        $users = $spreadsheet->getActiveSheet();
        $users->setTitle('Users');
        $users->fromArray([
            ['ID', 'Name'],
            [1, 'An'],
            [2, 'Bình'],
        ], null, 'A1');

        $orders = $spreadsheet->createSheet();
        $orders->setTitle('Orders');
        $orders->fromArray([
            ['Order ID', 'Total'],
            ['ORD-01', 150000],
            ['ORD-02', 250000],
        ], null, 'A1');

        $report = $spreadsheet->createSheet();
        $report->setTitle('Báo cáo');
        $report->fromArray([
            ['Metric', 'Value'],
            ['Doanh thu', 400000],
        ], null, 'A1');

        $writer = new XlsWriter($spreadsheet);
        $writer->save(self::path('multi_sheet.xls'));
        $spreadsheet->disconnectWorksheets();
    }

    private static function generateLargeXls(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setTitle('Large');

        $rows = [['ID', 'Code', 'Label', 'Amount']];
        for ($i = 1; $i <= 5000; $i++) {
            $rows[] = [$i, "CODE-{$i}", "Dòng dữ liệu số {$i}", $i * 1.25];
        }

        $sheet->fromArray($rows, null, 'A1');

        $writer = new XlsWriter($spreadsheet);
        $writer->save(self::path('large.xls'));
        $spreadsheet->disconnectWorksheets();
    }

    private static function generateSampleXlsx(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->fromArray([
            ['Full Name', 'Email'],
            ['Nguyễn Văn An', 'an@example.com'],
            ['Trần Thị Bình', 'binh@example.com'],
        ], null, 'A1');

        $writer = new XlsxWriter($spreadsheet);
        $writer->save(self::path('sample.xlsx'));
        $spreadsheet->disconnectWorksheets();
    }

    private static function generateSampleCsv(): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->fromArray([
            ['Full Name', 'City'],
            ['Nguyễn Văn An', 'Hà Nội'],
            ['Trần Thị Bình', 'TP. Hồ Chí Minh'],
        ], null, 'A1');

        $writer = new CsvWriter($spreadsheet);
        $writer->save(self::path('sample.csv'));
        $spreadsheet->disconnectWorksheets();
    }
}
