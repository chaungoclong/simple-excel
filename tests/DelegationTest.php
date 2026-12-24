<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\Reader;
use Chaungoclong\SimpleExcel\Support\FileType;
use Chaungoclong\SimpleExcel\Tests\Support\XlsFixtureGenerator;
use Chaungoclong\SimpleExcel\Writer;

it('reads .xlsx files via Rust FFI with headersToSnakeCase and selectColumns', function () {
    $reader = Reader::create(XlsFixtureGenerator::path('sample.xlsx'));

    expect($reader->isXls())->toBeFalse()
        ->and($reader->getFileType())->toBe(FileType::Xlsx)
        ->and($reader->headersToSnakeCase()->getRows()->all())->toBe([
            ['full_name' => 'Nguyễn Văn An', 'email' => 'an@example.com'],
            ['full_name' => 'Trần Thị Bình', 'email' => 'binh@example.com'],
        ]);

    $projected = Reader::create(XlsFixtureGenerator::path('sample.xlsx'))
        ->selectColumns(['Full Name'])
        ->getRows()
        ->all();

    expect($projected)->toBe([
        ['Full Name' => 'Nguyễn Văn An'],
        ['Full Name' => 'Trần Thị Bình'],
    ]);
});

it('reads .csv files via Rust FFI', function () {
    $reader = Reader::create(XlsFixtureGenerator::path('sample.csv'));

    expect($reader->isXls())->toBeFalse()
        ->and($reader->getFileType())->toBe(FileType::Csv)
        ->and($reader->getRows()->all())->toBe([
            ['Full Name' => 'Nguyễn Văn An', 'City' => 'Hà Nội'],
            ['Full Name' => 'Trần Thị Bình', 'City' => 'TP. Hồ Chí Minh'],
        ]);
});

it('writes and reads back .xlsx (including multi-sheet) and .csv via Rust FFI', function () {
    $xlsxPath = XlsFixtureGenerator::path('written.xlsx');
    $csvPath = XlsFixtureGenerator::path('written.csv');

    $writer = Writer::create($xlsxPath)
        ->nameCurrentSheet('Scores')
        ->addRow(['name' => 'An', 'score' => 95])
        ->addRow(['name' => 'Bình', 'score' => 88])
        ->addNewSheetAndMakeItCurrent('Summary')
        ->addRow(['metric' => 'total', 'value' => 183]);
    $writer->close();

    expect($writer->getNumberOfRows())->toBe(5);

    Writer::create($csvPath)
        ->addRow(['name' => 'An', 'city' => 'Hà Nội'])
        ->close();

    $reader = Reader::create($xlsxPath);
    expect($reader->getSheetNames())->toBe(['Scores', 'Summary'])
        ->and($reader->getRows()->all())->toBe([
            ['name' => 'An', 'score' => 95],
            ['name' => 'Bình', 'score' => 88],
        ])
        ->and(Reader::create($xlsxPath)->fromSheetName('Summary')->getRows()->all())->toBe([
            ['metric' => 'total', 'value' => 183],
        ]);

    expect(Reader::create($csvPath)->getRows()->all())->toBe([
        ['name' => 'An', 'city' => 'Hà Nội'],
    ]);
});
