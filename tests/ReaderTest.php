<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\Reader;
use Chaungoclong\SimpleExcel\RowStream;
use Chaungoclong\SimpleExcel\Support\FileType;
use Chaungoclong\SimpleExcel\Tests\Support\XlsFixtureGenerator;

it('streams .xls rows as RowStream with header mapping', function () {
    $reader = Reader::create(XlsFixtureGenerator::path('basic.xls'));
    $rows = $reader->getRows();

    expect($reader->isXls())->toBeTrue()
        ->and($reader->getFileType())->toBe(FileType::Xls)
        ->and($rows)->toBeInstanceOf(RowStream::class);

    $data = $rows->all();
    expect($data)->toHaveCount(3)
        ->and($data[0]['Full Name'])->toBe('Nguyễn Văn An')
        ->and($data[0]['Age'])->toBe(30)
        ->and($data[0]['Double Age'])->toBe(60)
        ->and($data[1]['Active'])->toBeFalse()
        ->and($data[1]['Note'])->toBe('')
        ->and($data[1]['Double Age'])->toBe('OK');

    expect($reader->getOriginalHeaders())->toBe([
        'Full Name', 'Age', 'Score', 'Active', 'Created At', 'Note', 'Double Age',
    ]);
});

it('supports headersToSnakeCase, formatHeadersUsing, and useHeaders', function () {
    $snake = Reader::create(XlsFixtureGenerator::path('basic.xls'))
        ->headersToSnakeCase();

    $first = $snake->getRows()->first();
    expect($first)->toHaveKeys(['full_name', 'age', 'score', 'active', 'created_at', 'note', 'double_age'])
        ->and($first['full_name'])->toBe('Nguyễn Văn An')
        ->and($snake->getHeaders())->toBe(['full_name', 'age', 'score', 'active', 'created_at', 'note', 'double_age']);

    $custom = Reader::create(XlsFixtureGenerator::path('basic.xls'))
        ->useHeaders(['name', 'age', 'score', 'active', 'date', 'note', 'calc'])
        ->formatHeadersUsing(fn(string $h) => strtoupper($h))
        ->getRows()
        ->first();

    expect($custom)->toHaveKeys(['NAME', 'AGE', 'SCORE', 'ACTIVE', 'DATE', 'NOTE', 'CALC']);
});

it('supports noHeaderRow', function () {
    $reader = Reader::create(XlsFixtureGenerator::path('no_headers.xls'))
        ->noHeaderRow();

    expect($reader->getHeaders())->toBeNull()
        ->and($reader->getOriginalHeaders())->toBeNull()
        ->and($reader->getRows()->all())->toBe([
            ['A1', 100, 1.5],
            ['B2', 200, 2.5],
            ['C3', 300, 3.5],
        ]);
});

it('supports 1-based fromSheet and fromSheetName', function () {
    $path = XlsFixtureGenerator::path('multi_sheet.xls');

    $reader = Reader::create($path);
    expect($reader->getSheetNames())->toBe(['Users', 'Orders', 'Báo cáo']);

    $sheet2 = $reader->fromSheet(2)->getRows()->all();
    expect($sheet2)->toBe([
        ['Order ID' => 'ORD-01', 'Total' => 150000],
        ['Order ID' => 'ORD-02', 'Total' => 250000],
    ]);

    $sheet3 = Reader::create($path)->fromSheetName('Báo cáo')->getRows()->all();
    expect($sheet3)->toBe([
        ['Metric' => 'Doanh thu', 'Value' => 400000],
    ]);
});

it('supports skip, take, getBatches, and early stream termination without leaking memory', function () {
    $path = XlsFixtureGenerator::path('large.xls');

    $subset = Reader::create($path)
        ->skip(10)
        ->take(3)
        ->getRows()
        ->all();

    expect($subset)->toHaveCount(3)
        ->and($subset[0]['ID'])->toBe(11)
        ->and($subset[2]['ID'])->toBe(13);

    $batches = Reader::create($path)
        ->getBatches(batchSize: 1000)
        ->all();

    expect($batches)->toHaveCount(5)
        ->and($batches[0])->toHaveCount(1000)
        ->and($batches[4][999]['ID'])->toBe(5000);

    // Measure memory stability across repeated early stops on a 5,000-row .xls
    $memBefore = memory_get_usage(true);
    for ($i = 0; $i < 10; $i++) {
        $two = Reader::create($path)->getRows()->take(2)->all();
        expect($two)->toHaveCount(2);
    }
    gc_collect_cycles();
    $memAfter = memory_get_usage(true);
    $growthMb = ($memAfter - $memBefore) / 1024 / 1024;

    expect($growthMb)->toBeLessThan(8.0);

    // Verify full 5,000-row streaming read
    $count = 0;
    $lastId = null;
    Reader::create($path)->getRows()->each(function (array $row) use (&$count, &$lastId): void {
        $count++;
        $lastId = $row['ID'];
    });

    expect($count)->toBe(5000)
        ->and($lastId)->toBe(5000);
});

it('detects extensionless .xls files via OLE2 magic bytes', function () {
    $reader = Reader::create(XlsFixtureGenerator::path('basic_no_ext'));

    expect($reader->isXls())->toBeTrue()
        ->and($reader->getRows()->first()['Full Name'])->toBe('Nguyễn Văn An');
});
