<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\Exceptions\XlsReadException;
use Chaungoclong\SimpleExcel\Readers\XlsFfiReader;
use Chaungoclong\SimpleExcel\Tests\Support\XlsFixtureGenerator;

it('loads libxls 1.6.4 from extension_dir without override', function () {
    $reader = new XlsFfiReader();

    expect($reader->getLibraryVersion())->toBe('1.6.4');
});

it('reads Vietnamese UTF-8, ints, floats, booleans, dates, blanks, and formulas', function () {
    $reader = new XlsFfiReader();
    $rows = iterator_to_array($reader->readRows(XlsFixtureGenerator::path('basic.xls')));

    expect($rows)->toHaveCount(4);
    expect($rows[0])->toBe(['Full Name', 'Age', 'Score', 'Active', 'Created At', 'Note', 'Double Age']);

    expect($rows[1][0])->toBe('Nguyễn Văn An')
        ->and($rows[1][1])->toBe(30)
        ->and($rows[1][2])->toBe(9.75)
        ->and($rows[1][3])->toBeTrue()
        ->and($rows[1][4])->toBeInstanceOf(DateTimeImmutable::class)
        ->and($rows[1][4]->format('Y-m-d'))->toBe('2025-05-15')
        ->and($rows[1][5])->toBe('Ghi chú tiếng Việt')
        ->and($rows[1][6])->toBe(60);

    expect($rows[2][0])->toBe('Trần Thị Bình')
        ->and($rows[2][1])->toBe(25)
        ->and($rows[2][2])->toBe(8.5)
        ->and($rows[2][3])->toBeFalse()
        ->and($rows[2][4])->toBeInstanceOf(DateTimeImmutable::class)
        ->and($rows[2][4]->format('Y-m-d H:i:s'))->toBe('2026-12-23 14:30:00')
        ->and($rows[2][5])->toBe('')
        ->and($rows[2][6])->toBe('OK');

    expect($rows[3][0])->toBe('Lê Hoàng Cường')
        ->and($rows[3][6])->toBeTrue();
});

it('reads sheet names and selects sheets by 0-based index or name', function () {
    $reader = new XlsFfiReader();
    $path = XlsFixtureGenerator::path('multi_sheet.xls');

    expect($reader->getSheetNames($path))->toBe(['Users', 'Orders', 'Báo cáo']);

    $orders = iterator_to_array($reader->readRows($path, 1));
    expect($orders)->toBe([
        ['Order ID', 'Total'],
        ['ORD-01', 150000],
        ['ORD-02', 250000],
    ]);

    $report = iterator_to_array($reader->readRows($path, 'Báo cáo'));
    expect($report)->toBe([
        ['Metric', 'Value'],
        ['Doanh thu', 400000],
    ]);
});

it('throws clear exceptions for missing files, invalid files, and missing sheets', function () {
    $reader = new XlsFfiReader();

    expect(fn() => iterator_to_array($reader->readRows('/nonexistent/file.xls')))
        ->toThrow(XlsReadException::class);

    expect(fn() => iterator_to_array($reader->readRows(XlsFixtureGenerator::path('sample.csv'))))
        ->toThrow(XlsReadException::class);

    expect(fn() => iterator_to_array($reader->readRows(XlsFixtureGenerator::path('multi_sheet.xls'), 99)))
        ->toThrow(XlsReadException::class);

    expect(fn() => iterator_to_array($reader->readRows(XlsFixtureGenerator::path('multi_sheet.xls'), 'Missing')))
        ->toThrow(XlsReadException::class);
});

it('allows runtime loading on CLI when ffi.enable=preload', function () {
    $autoload = dirname(__DIR__) . '/vendor/autoload.php';
    $fixture = XlsFixtureGenerator::path('basic.xls');
    $script = sprintf(
        'require %s; $rows = iterator_to_array((new \Chaungoclong\SimpleExcel\Readers\XlsFfiReader())->readRows(%s)); echo $rows[1][0];',
        var_export($autoload, true),
        var_export($fixture, true),
    );

    $cmd = sprintf('%s -d ffi.enable=preload -r %s 2>&1', escapeshellarg(PHP_BINARY), escapeshellarg($script));
    exec($cmd, $output, $exitCode);

    expect($exitCode)->toBe(0, implode("\n", $output))
        ->and(implode("\n", $output))->toBe('Nguyễn Văn An');
});

it('throws FfiNotEnabledException when ffi.enable=false', function () {
    $autoload = dirname(__DIR__) . '/vendor/autoload.php';
    $script = sprintf(
        'require %s; try { (new \Chaungoclong\SimpleExcel\Readers\XlsFfiReader())->getLibraryVersion(); exit(1); } catch (\Chaungoclong\SimpleExcel\Exceptions\FfiNotEnabledException $e) { echo $e->getMessage(); exit(0); }',
        var_export($autoload, true),
    );

    $cmd = sprintf('%s -d ffi.enable=false -r %s 2>&1', escapeshellarg(PHP_BINARY), escapeshellarg($script));
    exec($cmd, $output, $exitCode);

    expect($exitCode)->toBe(0, implode("\n", $output))
        ->and(implode("\n", $output))->toContain('ffi.enable=');
});
