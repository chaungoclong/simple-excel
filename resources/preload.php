<?php

declare(strict_types=1);

/**
 * OPcache preload script for PHP-FPM / Web environments where ffi.enable="preload".
 *
 * Configure in php.ini:
 *   ffi.enable=preload
 *   opcache.enable=1
 *   opcache.preload=/path/to/vendor/chaungoclong/simple-excel/resources/preload.php
 *   opcache.preload_user=www-data
 */
FFI::load(__DIR__ . '/simple_excel_ffi_preload.h');
