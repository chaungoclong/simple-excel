<?php

declare(strict_types=1);

require __DIR__ . '/_bootstrap.php';

use Chaungoclong\SimpleExcel\SimpleExcelReader;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xls as XlsWriter;

$dataRows = 65535; // BIFF8 hard limit: 65,536 total rows (1 header + 65,535 data rows)
$defaultPath = exampleTempDir() . '/max_65536.xls';

if (($argv[1] ?? null) === '--generate-only') {
    requirePhpSpreadsheet();
    ini_set('memory_limit', '1G');
    $genStart = hrtime(true);

    echo "Generating BIFF8 max .xls ({$dataRows} data rows + 1 header = 65,536 rows)...\n";

    $spreadsheet = new Spreadsheet();
    $sheet = $spreadsheet->getActiveSheet();
    $sheet->setTitle('MaxBIFF8');
    $sheet->fromArray(['ID', 'Code', 'Label', 'Amount'], null, 'A1');

    // Write in chunks to keep generator overhead predictable.
    $chunkSize = 5000;
    for ($start = 1; $start <= $dataRows; $start += $chunkSize) {
        $end = min($start + $chunkSize - 1, $dataRows);
        $chunk = [];
        for ($i = $start; $i <= $end; $i++) {
            $chunk[] = [$i, "CODE-{$i}", "Dòng dữ liệu số {$i}", $i * 1.25];
        }
        $sheet->fromArray($chunk, null, 'A' . ($start + 1));
    }

    (new XlsWriter($spreadsheet))->save($defaultPath);
    $spreadsheet->disconnectWorksheets();

    $genSeconds = (hrtime(true) - $genStart) / 1e9;
    $sizeMb = (filesize($defaultPath) ?: 0) / 1024 / 1024;
    echo sprintf("Generated %s (%.2f MB) in %.2fs\n", $defaultPath, $sizeMb, $genSeconds);
    exit(0);
}

$file = $argv[1] ?? $defaultPath;

if (! is_file($file) && $file === $defaultPath) {
    $cmd = sprintf(
        '%s -d memory_limit=1G %s --generate-only',
        escapeshellarg(PHP_BINARY),
        escapeshellarg(__FILE__),
    );
    passthru($cmd, $exitCode);
    if ($exitCode !== 0 || ! is_file($file)) {
        fwrite(STDERR, "Failed to generate {$file}\n");
        exit(1);
    }
}

$fileSizeMb = (filesize($file) ?: 0) / 1024 / 1024;
echo sprintf("=== BIFF8 Max .xls Benchmark: %s (%.2f MB) ===\n", $file, $fileSizeMb);

// 1. Early termination benchmark
$earlyStart = hrtime(true);
$earlyRows = SimpleExcelReader::create($file)->getRows()->take(5)->all();
$earlySeconds = (hrtime(true) - $earlyStart) / 1e9;
echo sprintf(
    "Early stop take(5): %d rows in %.3fs (peak PHP memory: %.2f MB)\n",
    count($earlyRows),
    $earlySeconds,
    memory_get_peak_usage(true) / 1024 / 1024,
);

// 2. Full streaming read benchmark
$readStart = hrtime(true);
$count = 0;
$lastId = null;

SimpleExcelReader::create($file)
    ->getRows()
    ->each(function (array $row) use (&$count, &$lastId): void {
        $count++;
        $lastId = $row['ID'] ?? null;
    });

$readSeconds = (hrtime(true) - $readStart) / 1e9;
$rowsPerSec = $readSeconds > 0.0 ? $count / $readSeconds : 0.0;

echo sprintf(
    "Full stream: %s rows in %.2fs (%.0f rows/s, last ID: %s, peak PHP memory: %.2f MB)\n",
    number_format($count),
    $readSeconds,
    $rowsPerSec,
    formatExampleValue($lastId),
    memory_get_peak_usage(true) / 1024 / 1024,
);
