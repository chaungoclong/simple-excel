mod json;
mod reader;
mod writer;

use reader::{get_first_row, get_sheet_names, ReaderConfig, SeReader};
use std::collections::HashSet;
use std::ffi::{CStr, CString};
use std::os::raw::c_char;
use std::panic::{catch_unwind, AssertUnwindSafe};
use std::path::{Path, PathBuf};
use std::ptr;
use std::slice;
use writer::SeWriter;

unsafe fn c_str_opt(ptr: *const c_char) -> Result<Option<String>, String> {
    if ptr.is_null() {
        return Ok(None);
    }
    let s = CStr::from_ptr(ptr)
        .to_str()
        .map_err(|e| format!("Invalid UTF-8 argument: {e}"))?;
    if s.is_empty() {
        Ok(None)
    } else {
        Ok(Some(s.to_string()))
    }
}

fn write_error_out(out_error: *mut *mut c_char, msg: String) {
    if out_error.is_null() {
        return;
    }
    let clean = msg.replace('\0', " ");
    let cstr = CString::new(clean).unwrap_or_else(|_| CString::new("Unknown error").unwrap());
    unsafe {
        *out_error = cstr.into_raw();
    }
}

#[no_mangle]
pub extern "C" fn se_version() -> *const c_char {
    static VERSION: &[u8] = b"2.0.0\0";
    VERSION.as_ptr() as *const c_char
}

/// # Safety
/// `ptr` must be null or returned by this library via `CString::into_raw`.
#[no_mangle]
pub unsafe extern "C" fn se_string_free(ptr: *mut c_char) {
    if !ptr.is_null() {
        let _ = CString::from_raw(ptr);
    }
}

/// Returns JSON array of sheet names, or NULL on error.
/// Caller must free both the returned pointer and `*out_error` with `se_string_free`.
///
/// # Safety
/// `path` and `type_hint` must be null or valid NUL-terminated UTF-8 strings.
#[no_mangle]
pub unsafe extern "C" fn se_get_sheet_names(
    path: *const c_char,
    type_hint: *const c_char,
    out_error: *mut *mut c_char,
) -> *mut c_char {
    let res = catch_unwind(AssertUnwindSafe(|| {
        let path_str = c_str_opt(path)?.ok_or_else(|| "Path argument is empty.".to_string())?;
        let hint = c_str_opt(type_hint)?;
        let names = get_sheet_names(Path::new(&path_str), hint.as_deref())?;
        serde_json::to_string(&names).map_err(|e| format!("Failed to encode sheet names: {e}"))
    }));

    match res {
        Ok(Ok(json)) => CString::new(json)
            .map(|c| c.into_raw())
            .unwrap_or(ptr::null_mut()),
        Ok(Err(msg)) => {
            write_error_out(out_error, msg);
            ptr::null_mut()
        }
        Err(_) => {
            write_error_out(out_error, "Panic in se_get_sheet_names".to_string());
            ptr::null_mut()
        }
    }
}

/// Returns JSON array of strings representing the first row of a sheet, or NULL on error.
/// Caller must free both the returned pointer and `*out_error` with `se_string_free`.
///
/// # Safety
/// String pointers must be null or valid NUL-terminated UTF-8 strings.
#[no_mangle]
pub unsafe extern "C" fn se_get_first_row(
    path: *const c_char,
    type_hint: *const c_char,
    sheet_name: *const c_char,
    sheet_index: i32,
    delimiter: u8,
    preserve_dates: i32,
    out_error: *mut *mut c_char,
) -> *mut c_char {
    let res = catch_unwind(AssertUnwindSafe(|| {
        let path_str = c_str_opt(path)?.ok_or_else(|| "Path argument is empty.".to_string())?;
        let hint = c_str_opt(type_hint)?;
        let sheet = c_str_opt(sheet_name)?;
        let row = get_first_row(
            Path::new(&path_str),
            hint.as_deref(),
            sheet.as_deref(),
            sheet_index,
            delimiter,
            preserve_dates != 0,
        )?;
        serde_json::to_string(&row).map_err(|e| format!("Failed to encode first row: {e}"))
    }));

    match res {
        Ok(Ok(json)) => CString::new(json)
            .map(|c| c.into_raw())
            .unwrap_or(ptr::null_mut()),
        Ok(Err(msg)) => {
            write_error_out(out_error, msg);
            ptr::null_mut()
        }
        Err(_) => {
            write_error_out(out_error, "Panic in se_get_first_row".to_string());
            ptr::null_mut()
        }
    }
}

/// Opens a streaming reader for `.xlsx`, `.xls`, `.xlsb`, `.ods`, `.csv`, or `.tsv`.
///
/// # Safety
/// All string pointers must be null or valid NUL-terminated UTF-8 strings.
#[no_mangle]
pub unsafe extern "C" fn se_reader_open(
    path: *const c_char,
    type_hint: *const c_char,
    sheet_name: *const c_char,
    sheet_index: i32,
    batch_size: usize,
    delimiter: u8,
    has_header_row: i32,
    headers_json: *const c_char,
    select_columns_json: *const c_char,
    preserve_dates: i32,
) -> *mut SeReader {
    let res = catch_unwind(AssertUnwindSafe(|| {
        let path_str = c_str_opt(path)?.ok_or_else(|| "Path argument is empty.".to_string())?;
        let type_hint = c_str_opt(type_hint)?;
        let sheet_name = c_str_opt(sheet_name)?;

        let headers_override: Option<Vec<String>> = match c_str_opt(headers_json)? {
            Some(s) => Some(
                serde_json::from_str(&s)
                    .map_err(|e| format!("Invalid headers_json argument: {e}"))?,
            ),
            None => None,
        };

        let select_columns: HashSet<String> = match c_str_opt(select_columns_json)? {
            Some(s) => {
                let cols: Vec<String> = serde_json::from_str(&s)
                    .map_err(|e| format!("Invalid select_columns_json argument: {e}"))?;
                cols.into_iter().collect()
            }
            None => HashSet::new(),
        };

        Ok::<SeReader, String>(SeReader::open(ReaderConfig {
            path: PathBuf::from(path_str),
            type_hint,
            sheet_name,
            sheet_index,
            batch_size: batch_size.max(1),
            delimiter,
            has_header_row: has_header_row != 0,
            headers_override,
            select_columns,
            preserve_dates: preserve_dates != 0,
        }))
    }));

    match res {
        Ok(Ok(reader)) => Box::into_raw(Box::new(reader)),
        Ok(Err(msg)) => Box::into_raw(Box::new(SeReader::from_error(msg))),
        Err(_) => Box::into_raw(Box::new(SeReader::from_error(
            "Panic in se_reader_open".to_string(),
        ))),
    }
}

/// Fetches the next batch JSON buffer.
/// Returns: 1 = batch (no dates), 2 = batch (contains __se_dt date objects), 0 = EOF, -1 = error.
///
/// # Safety
/// `reader`, `out_ptr`, and `out_len` must be valid pointers.
#[no_mangle]
pub unsafe extern "C" fn se_reader_next_batch(
    reader: *mut SeReader,
    out_ptr: *mut *const c_char,
    out_len: *mut usize,
) -> i32 {
    if reader.is_null() || out_ptr.is_null() || out_len.is_null() {
        return -1;
    }

    let res = catch_unwind(AssertUnwindSafe(|| {
        let r = &mut *reader;
        match r.next_batch() {
            Ok(Some((buf, has_dates))) => {
                *out_ptr = buf.as_ptr() as *const c_char;
                *out_len = buf.len();
                if has_dates {
                    2
                } else {
                    1
                }
            }
            Ok(None) => {
                *out_ptr = ptr::null();
                *out_len = 0;
                0
            }
            Err(_) => {
                *out_ptr = ptr::null();
                *out_len = 0;
                -1
            }
        }
    }));

    res.unwrap_or(-1)
}

/// # Safety
/// `reader` must be null or a valid pointer returned by `se_reader_open`.
#[no_mangle]
pub unsafe extern "C" fn se_reader_last_error(reader: *const SeReader) -> *const c_char {
    if reader.is_null() {
        return ptr::null();
    }
    (*reader).last_error_ptr()
}

/// # Safety
/// `reader` must be null or a valid pointer returned by `se_reader_open` (only call once).
#[no_mangle]
pub unsafe extern "C" fn se_reader_close(reader: *mut SeReader) {
    if reader.is_null() {
        return;
    }
    let _ = catch_unwind(AssertUnwindSafe(|| {
        drop(Box::from_raw(reader));
    }));
}

/// Opens a writer for `.xlsx`, `.csv`, or `.tsv`.
/// Caller must free `*out_error` with `se_string_free` if NULL is returned.
///
/// # Safety
/// `path` and `type_hint` must be null or valid NUL-terminated UTF-8 strings.
#[no_mangle]
pub unsafe extern "C" fn se_writer_open(
    path: *const c_char,
    type_hint: *const c_char,
    delimiter: u8,
    add_bom: i32,
    out_error: *mut *mut c_char,
) -> *mut SeWriter {
    let res = catch_unwind(AssertUnwindSafe(|| {
        let path_str = c_str_opt(path)?.ok_or_else(|| "Path argument is empty.".to_string())?;
        let hint = c_str_opt(type_hint)?;
        SeWriter::open(
            Path::new(&path_str),
            hint.as_deref(),
            delimiter,
            add_bom != 0,
        )
    }));

    match res {
        Ok(Ok(writer)) => Box::into_raw(Box::new(writer)),
        Ok(Err(msg)) => {
            write_error_out(out_error, msg);
            ptr::null_mut()
        }
        Err(_) => {
            write_error_out(out_error, "Panic in se_writer_open".to_string());
            ptr::null_mut()
        }
    }
}

/// # Safety
/// `writer` must be a valid pointer returned by `se_writer_open`.
#[no_mangle]
pub unsafe extern "C" fn se_writer_add_sheet(writer: *mut SeWriter, name: *const c_char) -> i32 {
    if writer.is_null() {
        return -1;
    }
    let res = catch_unwind(AssertUnwindSafe(|| {
        let name_opt = c_str_opt(name).ok().flatten();
        (*writer).add_sheet(name_opt.as_deref())
    }));
    res.unwrap_or(-1)
}

/// # Safety
/// `writer` must be a valid pointer returned by `se_writer_open`.
#[no_mangle]
pub unsafe extern "C" fn se_writer_name_current_sheet(
    writer: *mut SeWriter,
    name: *const c_char,
) -> i32 {
    if writer.is_null() || name.is_null() {
        return -1;
    }
    let res = catch_unwind(AssertUnwindSafe(|| match c_str_opt(name) {
        Ok(Some(n)) => (*writer).name_current_sheet(&n),
        _ => -1,
    }));
    res.unwrap_or(-1)
}

/// # Safety
/// `writer` must be valid, and `rows_json` must point to `rows_json_len` readable bytes.
#[no_mangle]
pub unsafe extern "C" fn se_writer_add_rows(
    writer: *mut SeWriter,
    rows_json: *const u8,
    rows_json_len: usize,
) -> i32 {
    if writer.is_null() || rows_json.is_null() {
        return -1;
    }
    let res = catch_unwind(AssertUnwindSafe(|| {
        let bytes = slice::from_raw_parts(rows_json, rows_json_len);
        (*writer).add_rows_json(bytes)
    }));
    res.unwrap_or(-1)
}

/// # Safety
/// `writer` must be null or a valid pointer returned by `se_writer_open`.
#[no_mangle]
pub unsafe extern "C" fn se_writer_last_error(writer: *const SeWriter) -> *const c_char {
    if writer.is_null() {
        return ptr::null();
    }
    (*writer).last_error_ptr()
}

/// Flushes and saves the output file. Returns 0 on success, -1 on error.
/// Does NOT free `writer`, so `se_writer_last_error` can still be inspected.
///
/// # Safety
/// `writer` must be a valid pointer returned by `se_writer_open`.
#[no_mangle]
pub unsafe extern "C" fn se_writer_close(writer: *mut SeWriter) -> i32 {
    if writer.is_null() {
        return -1;
    }
    catch_unwind(AssertUnwindSafe(|| (*writer).close())).unwrap_or(-1)
}

/// Frees a writer handle.
///
/// # Safety
/// `writer` must be null or a valid pointer returned by `se_writer_open` (only call once).
#[no_mangle]
pub unsafe extern "C" fn se_writer_free(writer: *mut SeWriter) {
    if writer.is_null() {
        return;
    }
    let _ = catch_unwind(AssertUnwindSafe(|| {
        drop(Box::from_raw(writer));
    }));
}
