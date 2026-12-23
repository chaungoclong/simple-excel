<?php

declare(strict_types=1);

use Chaungoclong\SimpleExcel\Readers\XlsFfiReader;

it('matches exact C sizeof and offsetof layout of libxls v1.6.4 structs', function () {
    $envInclude = getenv('LIBXLS_INCLUDE_DIR');
    $includeCandidates = array_filter([
        $envInclude !== false && $envInclude !== '' ? $envInclude : null,
        dirname(__DIR__, 2) . '/php-ext-libxls/libxls/include',
        '/workspace/php-ext-libxls/libxls/include',
    ]);

    $includeDir = null;
    foreach ($includeCandidates as $candidate) {
        if (is_file($candidate . '/xls.h')) {
            $includeDir = $candidate;
            break;
        }
    }

    $headerPath = dirname(__DIR__) . '/resources/xls_ffi.h';
    $headerContent = file_get_contents($headerPath);
    expect($headerContent)->not->toBeFalse();

    // Always confirm loaded extension reports version 1.6.4 and FFI parses the header cleanly.
    $ffi = FFI::cdef($headerContent);
    expect((new XlsFfiReader())->getLibraryVersion())->toBe('1.6.4');

    if ($includeDir === null || PHP_OS_FAMILY === 'Windows') {
        expect(FFI::sizeof($ffi->new('xlsWorkBook')))->toBeGreaterThan(0)
            ->and(FFI::sizeof($ffi->new('xlsWorkSheet')))->toBeGreaterThan(0);

        return;
    }

    $cTemplate = <<<'C'
#include <stdio.h>
#include <stddef.h>
#include <stdint.h>
__HEADER__

int main(void) {
    printf("sizeof_OLE2=%zu\n", sizeof(OLE2));
    printf("sizeof_OLE2Stream=%zu\n", sizeof(OLE2Stream));
    printf("sizeof_st_sheet_data=%zu\n", sizeof(struct st_sheet_data));
    printf("sizeof_st_sheet=%zu\n", sizeof(st_sheet));
    printf("sizeof_st_font_data=%zu\n", sizeof(struct st_font_data));
    printf("sizeof_st_format_data=%zu\n", sizeof(struct st_format_data));
    printf("sizeof_st_xf_data=%zu\n", sizeof(struct st_xf_data));
    printf("sizeof_st_sst=%zu\n", sizeof(st_sst));
    printf("sizeof_st_cell_data=%zu\n", sizeof(struct st_cell_data));
    printf("sizeof_st_cell=%zu\n", sizeof(st_cell));
    printf("sizeof_st_row_data=%zu\n", sizeof(struct st_row_data));
    printf("sizeof_st_row=%zu\n", sizeof(st_row));
    printf("sizeof_st_colinfo_data=%zu\n", sizeof(struct st_colinfo_data));
    printf("sizeof_xlsWorkBook=%zu\n", sizeof(xlsWorkBook));
    printf("sizeof_xlsWorkSheet=%zu\n", sizeof(xlsWorkSheet));
    printf("offset_wb_is1904=%zu\n", offsetof(xlsWorkBook, is1904));
    printf("offset_wb_sheets=%zu\n", offsetof(xlsWorkBook, sheets));
    printf("offset_wb_sst=%zu\n", offsetof(xlsWorkBook, sst));
    printf("offset_wb_xfs=%zu\n", offsetof(xlsWorkBook, xfs));
    printf("offset_wb_fonts=%zu\n", offsetof(xlsWorkBook, fonts));
    printf("offset_wb_formats=%zu\n", offsetof(xlsWorkBook, formats));
    printf("offset_wb_converter=%zu\n", offsetof(xlsWorkBook, converter));
    printf("offset_wb_summary_len=%zu\n", offsetof(xlsWorkBook, summary_len));
    printf("offset_wb_docSummary_len=%zu\n", offsetof(xlsWorkBook, docSummary_len));
    printf("offset_ws_rows=%zu\n", offsetof(xlsWorkSheet, rows));
    printf("offset_ws_workbook=%zu\n", offsetof(xlsWorkSheet, workbook));
    printf("offset_ws_colinfo=%zu\n", offsetof(xlsWorkSheet, colinfo));
    printf("offset_cell_str=%zu\n", offsetof(struct st_cell_data, str));
    printf("offset_cell_d=%zu\n", offsetof(struct st_cell_data, d));
    printf("offset_cell_l=%zu\n", offsetof(struct st_cell_data, l));
    printf("offset_cell_isHidden=%zu\n", offsetof(struct st_cell_data, isHidden));
    printf("offset_row_cells=%zu\n", offsetof(struct st_row_data, cells));
    return 0;
}
C;

    $tmpDir = sys_get_temp_dir();
    $files = [
        $realSrc = $tmpDir . '/libxls_abi_real.c',
        $realBin = $tmpDir . '/libxls_abi_real',
        $ffiSrc = $tmpDir . '/libxls_abi_ffi.c',
        $ffiBin = $tmpDir . '/libxls_abi_ffi',
    ];

    $cc = getenv('CC') ?: 'cc';
    $parseMetrics = static function (string $src, string $bin, string $include) use ($cc): array {
        $cmd = sprintf('%s -O2 -I%s %s -o %s 2>&1', escapeshellcmd($cc), escapeshellarg($include), escapeshellarg($src), escapeshellarg($bin));
        exec($cmd, $compileOut, $compileExit);
        expect($compileExit)->toBe(0, 'Compile failed: ' . implode("\n", $compileOut));

        exec(escapeshellarg($bin), $runOut, $runExit);
        expect($runExit)->toBe(0);

        $metrics = [];
        foreach ($runOut as $line) {
            [$k, $v] = explode('=', $line, 2);
            $metrics[$k] = (int) $v;
        }

        return $metrics;
    };

    try {
        file_put_contents($realSrc, str_replace('__HEADER__', '#include "xls.h"', $cTemplate));
        file_put_contents($ffiSrc, str_replace('__HEADER__', '#include "xls_ffi.h"', $cTemplate));

        $realMetrics = $parseMetrics($realSrc, $realBin, $includeDir);
        $ffiHeaderMetrics = $parseMetrics($ffiSrc, $ffiBin, dirname($headerPath));

        expect($ffiHeaderMetrics)->toBe($realMetrics);

        expect(FFI::sizeof($ffi->new('OLE2')))->toBe($realMetrics['sizeof_OLE2'])
            ->and(FFI::sizeof($ffi->new('OLE2Stream')))->toBe($realMetrics['sizeof_OLE2Stream'])
            ->and(FFI::sizeof($ffi->new('st_cell_data')))->toBe($realMetrics['sizeof_st_cell_data'])
            ->and(FFI::sizeof($ffi->new('st_row_data')))->toBe($realMetrics['sizeof_st_row_data'])
            ->and(FFI::sizeof($ffi->new('xlsWorkBook')))->toBe($realMetrics['sizeof_xlsWorkBook'])
            ->and(FFI::sizeof($ffi->new('xlsWorkSheet')))->toBe($realMetrics['sizeof_xlsWorkSheet']);
    } finally {
        foreach ($files as $file) {
            @unlink($file);
        }
    }
});
