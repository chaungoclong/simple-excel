<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel;

use Closure;
use Countable;
use Generator;
use InvalidArgumentException;
use IteratorAggregate;

/**
 * Lightweight, zero-dependency lazy stream compatible with foreach and common collection pipelines.
 *
 * @template TKey of array-key
 * @template TValue
 * @implements IteratorAggregate<TKey, TValue>
 */
final readonly class RowStream implements Countable, IteratorAggregate
{
    /**
     * @param Closure(): Generator<TKey, TValue> $factory
     */
    public function __construct(
        private Closure $factory,
    ) {}

    /**
     * @template TMakeKey of array-key
     * @template TMakeValue
     * @param Closure(): Generator<TMakeKey, TMakeValue> $factory
     * @return self<TMakeKey, TMakeValue>
     */
    public static function make(Closure $factory): self
    {
        return new self($factory);
    }

    /**
     * @return Generator<TKey, TValue>
     */
    public function getIterator(): Generator
    {
        return ($this->factory)();
    }

    /**
     * Stream items as native PHP arrays of up to $size elements.
     *
     * @return self<int, list<TValue>>
     */
    public function chunk(int $size): self
    {
        if ($size < 1) {
            throw new InvalidArgumentException('Chunk size must be greater than or equal to 1.');
        }

        return new self(function () use ($size): Generator {
            $chunk = [];
            foreach ($this->getIterator() as $item) {
                $chunk[] = $item;
                if (count($chunk) >= $size) {
                    yield $chunk;
                    $chunk = [];
                }
            }

            if ($chunk !== []) {
                yield $chunk;
            }
        });
    }

    /**
     * Iterate through every item; return false from $callback to stop early.
     *
     * @param callable(TValue, TKey): mixed $callback
     */
    public function each(callable $callback): void
    {
        foreach ($this->getIterator() as $key => $item) {
            if ($callback($item, $key) === false) {
                break;
            }
        }
    }

    /**
     * @template TMapValue
     * @param callable(TValue, TKey): TMapValue $callback
     * @return self<TKey, TMapValue>
     */
    public function map(callable $callback): self
    {
        return new self(function () use ($callback): Generator {
            foreach ($this->getIterator() as $key => $item) {
                yield $key => $callback($item, $key);
            }
        });
    }

    /**
     * @param (callable(TValue, TKey): bool)|null $callback
     * @return self<TKey, TValue>
     */
    public function filter(?callable $callback = null): self
    {
        return new self(function () use ($callback): Generator {
            foreach ($this->getIterator() as $key => $item) {
                if ($callback === null ? (bool) $item : $callback($item, $key)) {
                    yield $key => $item;
                }
            }
        });
    }

    /**
     * @return self<TKey, TValue>
     */
    public function skip(int $count): self
    {
        $limit = max(0, $count);

        return new self(function () use ($limit): Generator {
            $skipped = 0;
            foreach ($this->getIterator() as $key => $item) {
                if ($skipped < $limit) {
                    $skipped++;
                    continue;
                }

                yield $key => $item;
            }
        });
    }

    /**
     * @return self<TKey, TValue>
     */
    public function take(int $count): self
    {
        $limit = max(0, $count);

        return new self(function () use ($limit): Generator {
            if ($limit === 0) {
                return;
            }

            $yielded = 0;
            foreach ($this->getIterator() as $key => $item) {
                yield $key => $item;
                $yielded++;
                if ($yielded >= $limit) {
                    return;
                }
            }
        });
    }

    /**
     * @param (callable(TValue, TKey): bool)|null $callback
     */
    public function first(?callable $callback = null, mixed $default = null): mixed
    {
        foreach ($this->getIterator() as $key => $item) {
            if ($callback === null || $callback($item, $key)) {
                return $item;
            }
        }

        return $default;
    }

    /**
     * @return list<TValue>
     */
    public function all(): array
    {
        $items = [];
        foreach ($this->getIterator() as $item) {
            $items[] = $item;
        }

        return $items;
    }

    public function count(): int
    {
        $count = 0;
        foreach ($this->getIterator() as $_) {
            $count++;
        }

        return $count;
    }
}
