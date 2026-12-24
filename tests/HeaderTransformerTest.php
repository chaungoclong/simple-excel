<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\Support\FileType;
use Chaungoclong\SimpleExcel\Support\HeaderTransformer;
use Chaungoclong\SimpleExcel\Tests\Support\XlsFixtureGenerator;

it('converts headers to snake_case without Illuminate Str', function () {
    expect(HeaderTransformer::snakeCase('Full Name'))->toBe('full_name')
        ->and(HeaderTransformer::snakeCase('Double Age'))->toBe('double_age')
        ->and(HeaderTransformer::snakeCase('OrderID'))->toBe('order_id')
        ->and(HeaderTransformer::snakeCase('CreatedAt'))->toBe('created_at')
        ->and(HeaderTransformer::snakeCase('user-name'))->toBe('user_name')
        ->and(HeaderTransformer::snakeCase('HTTPStatusCode'))->toBe('http_status_code')
        ->and(HeaderTransformer::snakeCase('email'))->toBe('email')
        ->and(HeaderTransformer::snakeCase('  '))->toBe('');
});

it('applies trim, snakeCase, and custom formatter immutably', function () {
    $base = new HeaderTransformer();
    $transformer = $base
        ->withTrim()
        ->withSnakeCase()
        ->withFormatter(fn(string $h): string => 'col_' . $h);

    expect($base->transform([' Full Name ']))->toBe([' Full Name '])
        ->and($transformer->transform([' Full Name ', 'OrderID']))->toBe(['col_full_name', 'col_order_id']);
});

it('detects FileType from explicit hint, extension, and OLE2 magic bytes', function () {
    expect(FileType::detect('data.XLS'))->toBe(FileType::Xls)
        ->and(FileType::detect('data.xlsx'))->toBe(FileType::Xlsx)
        ->and(FileType::detect('data.csv'))->toBe(FileType::Csv)
        ->and(FileType::detect('data.tsv'))->toBe(FileType::Tsv)
        ->and(FileType::detect('data.unknown', '.xls'))->toBe(FileType::Xls)
        ->and(FileType::detect(XlsFixtureGenerator::path('basic_no_ext')))->toBe(FileType::Xls)
        ->and(FileType::detect('data.bin'))->toBeNull();
});
