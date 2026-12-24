<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\SimpleExcelReader;
use Chaungoclong\SimpleExcel\SimpleExcelWriter;
use Chaungoclong\SimpleExcel\Tests\Support\XlsFixtureGenerator;

it('reads .xlsx files via Rust FFI with headersToSnakeCase and selectColumns', function () {
    $reader = SimpleExcelReader::create(XlsFixtureGenerator::path('sample.xlsx'));

    expect($reader->isXls())->toBeFalse()
        ->and($reader->headersToSnakeCase()->getRows()->all())->toBe([
            ['full_name' => 'Nguyễn Văn An', 'email' => 'an@example.com'],
            ['full_name' => 'Trần Thị Bình', 'email' => 'binh@example.com'],
        ]);

    $projected = SimpleExcelReader::create(XlsFixtureGenerator::path('sample.xlsx'))
        ->selectColumns(['Full Name'])
        ->getRows()
        ->all();

    expect($projected)->toBe([
        ['Full Name' => 'Nguyễn Văn An'],
        ['Full Name' => 'Trần Thị Bình'],
    ]);
});

it('reads .csv files via Rust FFI', function () {
    $reader = SimpleExcelReader::create(XlsFixtureGenerator::path('sample.csv'));

    expect($reader->isXls())->toBeFalse()
        ->and($reader->getRows()->all())->toBe([
            ['Full Name' => 'Nguyễn Văn An', 'City' => 'Hà Nội'],
            ['Full Name' => 'Trần Thị Bình', 'City' => 'TP. Hồ Chí Minh'],
        ]);
});

it('writes and reads back .xlsx (including multi-sheet) and .csv via Rust FFI', function () {
    $xlsxPath = XlsFixtureGenerator::path('written.xlsx');
    $csvPath = XlsFixtureGenerator::path('written.csv');

    $writer = SimpleExcelWriter::create($xlsxPath)
        ->nameCurrentSheet('Scores')
        ->addRow(['name' => 'An', 'score' => 95])
        ->addRow(['name' => 'Bình', 'score' => 88])
        ->addNewSheetAndMakeItCurrent('Summary')
        ->addRow(['metric' => 'total', 'value' => 183]);
    $writer->close();

    expect($writer->getNumberOfRows())->toBe(5);

    SimpleExcelWriter::create($csvPath)
        ->addRow(['name' => 'An', 'city' => 'Hà Nội'])
        ->close();

    $reader = SimpleExcelReader::create($xlsxPath);
    expect($reader->getSheetNames())->toBe(['Scores', 'Summary'])
        ->and($reader->getRows()->all())->toBe([
            ['name' => 'An', 'score' => 95],
            ['name' => 'Bình', 'score' => 88],
        ])
        ->and(SimpleExcelReader::create($xlsxPath)->fromSheetName('Summary')->getRows()->all())->toBe([
            ['metric' => 'total', 'value' => 183],
        ]);

    expect(SimpleExcelReader::create($csvPath)->getRows()->all())->toBe([
        ['name' => 'An', 'city' => 'Hà Nội'],
    ]);
});
