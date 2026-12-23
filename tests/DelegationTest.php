<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\SimpleExcelReader;
use Chaungoclong\SimpleExcel\SimpleExcelWriter;
use Chaungoclong\SimpleExcel\Tests\Support\XlsFixtureGenerator;

it('delegates .xlsx reading to spatie/simple-excel', function () {
    $reader = SimpleExcelReader::create(XlsFixtureGenerator::path('sample.xlsx'));

    expect($reader->isXls())->toBeFalse()
        ->and($reader->headersToSnakeCase()->getRows()->all())->toBe([
            ['full_name' => 'Nguyễn Văn An', 'email' => 'an@example.com'],
            ['full_name' => 'Trần Thị Bình', 'email' => 'binh@example.com'],
        ]);
});

it('delegates .csv reading to spatie/simple-excel', function () {
    $reader = SimpleExcelReader::create(XlsFixtureGenerator::path('sample.csv'));

    expect($reader->isXls())->toBeFalse()
        ->and($reader->getRows()->all())->toBe([
            ['Full Name' => 'Nguyễn Văn An', 'City' => 'Hà Nội'],
            ['Full Name' => 'Trần Thị Bình', 'City' => 'TP. Hồ Chí Minh'],
        ]);
});

it('delegates writing (.xlsx and .csv) to spatie/simple-excel', function () {
    $xlsxPath = XlsFixtureGenerator::path('written.xlsx');
    $csvPath = XlsFixtureGenerator::path('written.csv');

    SimpleExcelWriter::create($xlsxPath)
        ->addRow(['name' => 'An', 'score' => 95])
        ->addRow(['name' => 'Bình', 'score' => 88])
        ->close();

    SimpleExcelWriter::create($csvPath)
        ->addRow(['name' => 'An', 'city' => 'Hà Nội'])
        ->close();

    expect(SimpleExcelReader::create($xlsxPath)->getRows()->all())->toBe([
        ['name' => 'An', 'score' => 95],
        ['name' => 'Bình', 'score' => 88],
    ]);

    expect(SimpleExcelReader::create($csvPath)->getRows()->all())->toBe([
        ['name' => 'An', 'city' => 'Hà Nội'],
    ]);
});
