<?php

declare(strict_types=1);

namespace Chaungoclong\SimpleExcel\Support;

use Closure;
use Stringable;

final readonly class HeaderTransformer
{
    public const string DEFAULT_TRIM_CHARACTERS = " \n\r\t\v\x00";

    /**
     * @param list<string>|null $customHeaders
     */
    public function __construct(
        private bool $trimValues = false,
        private string $trimCharacters = self::DEFAULT_TRIM_CHARACTERS,
        private bool $toSnakeCase = false,
        private ?Closure $formatter = null,
        private ?array $customHeaders = null,
    ) {}

    public function withTrim(string $characters = self::DEFAULT_TRIM_CHARACTERS): self
    {
        return new self(
            trimValues: true,
            trimCharacters: $characters,
            toSnakeCase: $this->toSnakeCase,
            formatter: $this->formatter,
            customHeaders: $this->customHeaders,
        );
    }

    public function withSnakeCase(): self
    {
        return new self(
            trimValues: $this->trimValues,
            trimCharacters: $this->trimCharacters,
            toSnakeCase: true,
            formatter: $this->formatter,
            customHeaders: $this->customHeaders,
        );
    }

    public function withFormatter(callable $callback): self
    {
        return new self(
            trimValues: $this->trimValues,
            trimCharacters: $this->trimCharacters,
            toSnakeCase: $this->toSnakeCase,
            formatter: $callback instanceof Closure ? $callback : Closure::fromCallable($callback),
            customHeaders: $this->customHeaders,
        );
    }

    /**
     * @param array<int, string> $headers
     */
    public function withCustomHeaders(array $headers): self
    {
        return new self(
            trimValues: $this->trimValues,
            trimCharacters: $this->trimCharacters,
            toSnakeCase: $this->toSnakeCase,
            formatter: $this->formatter,
            customHeaders: array_values($headers),
        );
    }

    public function hasCustomHeaders(): bool
    {
        return $this->customHeaders !== null;
    }

    public function isIdentity(): bool
    {
        return ! $this->trimValues
            && ! $this->toSnakeCase
            && $this->formatter === null
            && $this->customHeaders === null;
    }

    /**
     * @return list<string>|null
     */
    public function customHeaders(): ?array
    {
        return $this->customHeaders;
    }

    /**
     * @param list<string> $headers
     * @return list<string>
     */
    public function transform(array $headers): array
    {
        return array_map(function (string $header): string {
            if ($this->trimValues) {
                $header = trim($header, $this->trimCharacters);
            }

            if ($this->toSnakeCase) {
                $header = self::snakeCase($header);
            }

            if ($this->formatter !== null) {
                $formatted = ($this->formatter)($header);
                $header = is_scalar($formatted) || $formatted instanceof Stringable ? (string) $formatted : '';
            }

            return $header;
        }, $headers);
    }

    public static function snakeCase(string $value): string
    {
        $value = trim($value);
        if ($value === '') {
            return '';
        }

        // Replace whitespace and hyphens with underscores, split camelCase / acronym boundaries.
        $normalized = preg_replace(['/[\s\-]+/u', '/([^\p{Lu}])(\p{Lu})/u', '/(\p{Lu}+)(\p{Lu}\p{Ll})/u'], ['_', '$1_$2', '$1_$2'], $value) ?? $value;
        $collapsed = preg_replace('/_+/u', '_', $normalized) ?? $normalized;

        return mb_strtolower(trim($collapsed, '_'), 'UTF-8');
    }
}
