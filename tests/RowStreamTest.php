<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\RowStream;

it('supports chunk, map, filter, skip, take, first, all, and count lazily', function () {
    $stream = RowStream::make(static function (): Generator {
        for ($i = 1; $i <= 10; $i++) {
            yield $i;
        }
    });

    expect($stream->chunk(4)->all())->toBe([
        [1, 2, 3, 4],
        [5, 6, 7, 8],
        [9, 10],
    ]);

    expect($stream->filter(fn(int $n): bool => $n % 2 === 0)->map(fn(int $n): int => $n * 10)->all())
        ->toBe([20, 40, 60, 80, 100]);

    expect($stream->skip(3)->take(2)->all())->toBe([4, 5]);
    expect($stream->first(fn(int $n): bool => $n > 6))->toBe(7);
    expect($stream->first(fn(int $n): bool => $n > 99, -1))->toBe(-1);
    expect($stream->count())->toBe(10);
    expect(count($stream))->toBe(10);
});

it('stops early when each callback returns false', function () {
    $visited = [];
    $stream = RowStream::make(static function (): Generator {
        for ($i = 1; $i <= 100; $i++) {
            yield $i;
        }
    });

    $stream->each(function (int $n) use (&$visited): bool|null {
        $visited[] = $n;

        return $n === 3 ? false : null;
    });

    expect($visited)->toBe([1, 2, 3]);
});

it('rejects non-positive chunk sizes', function () {
    $stream = RowStream::make(static fn(): Generator => yield 1);

    expect(fn() => $stream->chunk(0)->all())->toThrow(InvalidArgumentException::class);
});
