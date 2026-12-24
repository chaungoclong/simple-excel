use crate::json::{
    build_empty_slot, build_key_prefix, data_ref_to_string, data_to_string, push_json_str,
    write_data, write_data_ref,
};
use calamine::{open_workbook, open_workbook_auto, Reader, Xls, Xlsx};
use std::collections::HashSet;
use std::ffi::CString;
use std::fs::File;
use std::io::Read;
use std::path::{Path, PathBuf};
use std::sync::mpsc::{sync_channel, Receiver, SyncSender};
use std::thread::{self, JoinHandle};

const OLE2_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const ZIP_MAGIC: [u8; 4] = [0x50, 0x4B, 0x03, 0x04];

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FileFormat {
    Xlsx,
    Xls,
    Xlsb,
    Ods,
    Csv,
}

pub fn detect_format(path: &Path, type_hint: Option<&str>) -> FileFormat {
    if let Some(hint) = type_hint {
        let lower = hint.trim().trim_start_matches('.').to_ascii_lowercase();
        match lower.as_str() {
            "xlsx" => return FileFormat::Xlsx,
            "xls" => return FileFormat::Xls,
            "xlsb" => return FileFormat::Xlsb,
            "ods" => return FileFormat::Ods,
            "csv" | "tsv" => return FileFormat::Csv,
            _ => {}
        }
    }

    if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
        match ext.to_ascii_lowercase().as_str() {
            "xlsx" | "xlsm" => return FileFormat::Xlsx,
            "xls" => return FileFormat::Xls,
            "xlsb" => return FileFormat::Xlsb,
            "ods" => return FileFormat::Ods,
            "csv" | "tsv" => return FileFormat::Csv,
            _ => {}
        }
    }

    if let Ok(mut f) = File::open(path) {
        let mut magic = [0u8; 8];
        if let Ok(n) = f.read(&mut magic) {
            if n >= 8 && magic == OLE2_MAGIC {
                return FileFormat::Xls;
            }
            if n >= 4 && magic[..4] == ZIP_MAGIC {
                return FileFormat::Xlsx;
            }
        }
    }

    FileFormat::Csv
}

fn effective_delimiter(path: &Path, type_hint: Option<&str>, delimiter: u8) -> u8 {
    if delimiter != 0 {
        return delimiter;
    }
    if let Some(hint) = type_hint {
        if hint
            .trim()
            .trim_start_matches('.')
            .eq_ignore_ascii_case("tsv")
        {
            return b'\t';
        }
    }
    if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
        if ext.eq_ignore_ascii_case("tsv") {
            return b'\t';
        }
    }
    b','
}

fn resolve_sheet_name(
    names: &[String],
    sheet_name: Option<&str>,
    sheet_index: i32,
) -> Result<String, String> {
    if let Some(name) = sheet_name {
        if !name.is_empty() {
            if names.iter().any(|n| n == name) {
                return Ok(name.to_string());
            }
            return Err(format!("Sheet named \"{name}\" was not found in workbook."));
        }
    }

    if names.is_empty() {
        return Err("Workbook contains no sheets.".to_string());
    }

    let idx = if sheet_index < 0 {
        0usize
    } else {
        sheet_index as usize
    };
    names.get(idx).cloned().ok_or_else(|| {
        format!(
            "Sheet index {idx} is out of range (workbook has {} sheet(s)).",
            names.len()
        )
    })
}

pub fn get_sheet_names(path: &Path, type_hint: Option<&str>) -> Result<Vec<String>, String> {
    let format = detect_format(path, type_hint);
    match format {
        FileFormat::Csv => Ok(vec!["Sheet1".to_string()]),
        FileFormat::Xlsx => {
            let wb: Xlsx<_> = open_workbook(path)
                .map_err(|e| format!("Failed to open xlsx file \"{}\": {e}", path.display()))?;
            Ok(wb.sheet_names().to_vec())
        }
        FileFormat::Xls => {
            let wb: Xls<_> = open_workbook(path)
                .map_err(|e| format!("Failed to open .xls file \"{}\": {e}", path.display()))?;
            Ok(wb.sheet_names().to_vec())
        }
        FileFormat::Xlsb | FileFormat::Ods => {
            let wb = open_workbook_auto(path)
                .map_err(|e| format!("Failed to open workbook \"{}\": {e}", path.display()))?;
            Ok(wb.sheet_names().to_vec())
        }
    }
}

pub fn get_first_row(
    path: &Path,
    type_hint: Option<&str>,
    sheet_name: Option<&str>,
    sheet_index: i32,
    delimiter: u8,
    preserve_dates: bool,
) -> Result<Vec<String>, String> {
    let format = detect_format(path, type_hint);
    match format {
        FileFormat::Csv => {
            let delim = effective_delimiter(path, type_hint, delimiter);
            let mut rdr = csv::ReaderBuilder::new()
                .has_headers(false)
                .flexible(true)
                .delimiter(delim)
                .from_path(path)
                .map_err(|e| format!("Failed to open CSV file \"{}\": {e}", path.display()))?;
            let mut record = csv::StringRecord::new();
            if rdr
                .read_record(&mut record)
                .map_err(|e| format!("Failed to read CSV header: {e}"))?
            {
                let mut out: Vec<String> = record.iter().map(|s| s.to_string()).collect();
                if let Some(first) = out.first_mut() {
                    if let Some(stripped) = first.strip_prefix('\u{FEFF}') {
                        *first = stripped.to_string();
                    }
                }
                Ok(out)
            } else {
                Ok(Vec::new())
            }
        }
        FileFormat::Xlsx => {
            let mut wb: Xlsx<_> = open_workbook(path)
                .map_err(|e| format!("Failed to open xlsx file \"{}\": {e}", path.display()))?;
            let resolved = resolve_sheet_name(&wb.sheet_names(), sheet_name, sheet_index)?;
            let mut cells = wb
                .worksheet_cells_reader(&resolved)
                .map_err(|e| format!("Failed to read sheet \"{resolved}\": {e}"))?;
            let mut row: Vec<String> = Vec::new();
            while let Some(cell) = cells
                .next_cell()
                .map_err(|e| format!("Failed to read cell: {e}"))?
            {
                let (r, c) = cell.get_position();
                if r > 0 {
                    break;
                }
                let col = c as usize;
                if row.len() <= col {
                    row.resize(col + 1, String::new());
                }
                row[col] = data_ref_to_string(cell.get_value(), preserve_dates);
            }
            Ok(row)
        }
        FileFormat::Xls => {
            let mut wb: Xls<_> = open_workbook(path)
                .map_err(|e| format!("Failed to open .xls file \"{}\": {e}", path.display()))?;
            let resolved = resolve_sheet_name(&wb.sheet_names(), sheet_name, sheet_index)?;
            let range = wb
                .worksheet_range(&resolved)
                .map_err(|e| format!("Failed to read sheet \"{resolved}\": {e}"))?;
            if let Some(first_row) = range.rows().next() {
                Ok(first_row
                    .iter()
                    .map(|v| data_to_string(v, preserve_dates))
                    .collect())
            } else {
                Ok(Vec::new())
            }
        }
        FileFormat::Xlsb | FileFormat::Ods => {
            let mut wb = open_workbook_auto(path)
                .map_err(|e| format!("Failed to open workbook \"{}\": {e}", path.display()))?;
            let resolved = resolve_sheet_name(&wb.sheet_names(), sheet_name, sheet_index)?;
            let range = wb
                .worksheet_range(&resolved)
                .map_err(|e| format!("Failed to read sheet \"{resolved}\": {e}"))?;
            if let Some(first_row) = range.rows().next() {
                Ok(first_row
                    .iter()
                    .map(|v| data_to_string(v, preserve_dates))
                    .collect())
            } else {
                Ok(Vec::new())
            }
        }
    }
}

type BatchMessage = Result<(Vec<u8>, bool), String>;

pub struct SeReader {
    rx: Option<Receiver<BatchMessage>>,
    recycle_tx: SyncSender<Vec<u8>>,
    worker: Option<JoinHandle<()>>,
    current_buf: Vec<u8>,
    last_error: Option<CString>,
}

pub struct ReaderConfig {
    pub path: PathBuf,
    pub type_hint: Option<String>,
    pub sheet_name: Option<String>,
    pub sheet_index: i32,
    pub batch_size: usize,
    pub delimiter: u8,
    pub has_header_row: bool,
    pub headers_override: Option<Vec<String>>,
    pub select_columns: HashSet<String>,
    pub preserve_dates: bool,
}

impl SeReader {
    pub fn open(cfg: ReaderConfig) -> Self {
        let (tx, rx) = sync_channel::<BatchMessage>(2);
        let (recycle_tx, recycle_rx) = sync_channel::<Vec<u8>>(3);
        let worker = thread::spawn(move || {
            let format = detect_format(&cfg.path, cfg.type_hint.as_deref());
            let res = match format {
                FileFormat::Xlsx => produce_xlsx(&cfg, &tx, &recycle_rx),
                FileFormat::Xls => produce_xls(&cfg, &tx, &recycle_rx),
                FileFormat::Xlsb | FileFormat::Ods => produce_auto(&cfg, &tx, &recycle_rx),
                FileFormat::Csv => produce_csv(&cfg, &tx, &recycle_rx),
            };
            if let Err(err) = res {
                let _ = tx.send(Err(err));
            }
        });

        Self {
            rx: Some(rx),
            recycle_tx,
            worker: Some(worker),
            current_buf: Vec::new(),
            last_error: None,
        }
    }

    pub fn from_error(msg: String) -> Self {
        let (tx, rx) = sync_channel(1);
        let (recycle_tx, _recycle_rx) = sync_channel(1);
        let _ = tx.send(Err(msg));
        drop(tx);
        Self {
            rx: Some(rx),
            recycle_tx,
            worker: None,
            current_buf: Vec::new(),
            last_error: None,
        }
    }

    /// Returns 1 (batch, no dates), 2 (batch with dates), 0 (EOF), -1 (error).
    pub fn next_batch(&mut self) -> Result<Option<(&[u8], bool)>, String> {
        let rx = match self.rx.as_ref() {
            Some(rx) => rx,
            None => return Ok(None),
        };

        match rx.recv() {
            Ok(Ok((buf, has_dates))) => {
                let old = std::mem::replace(&mut self.current_buf, buf);
                if old.capacity() > 0 {
                    let _ = self.recycle_tx.try_send(old);
                }
                self.last_error = None;
                Ok(Some((&self.current_buf, has_dates)))
            }
            Ok(Err(err)) => {
                self.last_error = Some(
                    CString::new(err.replace('\0', " "))
                        .unwrap_or_else(|_| CString::new("Unknown reader error").unwrap()),
                );
                Err(err)
            }
            Err(_) => {
                self.current_buf.clear();
                Ok(None)
            }
        }
    }

    pub fn last_error_ptr(&self) -> *const std::os::raw::c_char {
        match self.last_error.as_ref() {
            Some(c) => c.as_ptr(),
            None => std::ptr::null(),
        }
    }
}

impl Drop for SeReader {
    fn drop(&mut self) {
        self.rx.take();
        if let Some(worker) = self.worker.take() {
            let _ = worker.join();
        }
    }
}

struct HeaderPlan {
    key_prefixes: Vec<Vec<u8>>,
    empty_slots: Vec<Vec<u8>>,
    col_to_slot: Vec<Option<usize>>,
    active_cols: Vec<usize>,
    num_slots: usize,
}

impl HeaderPlan {
    fn from_headers(headers: &[String], select_set: &HashSet<String>) -> Self {
        let mut key_prefixes = Vec::new();
        let mut empty_slots = Vec::new();
        let mut col_to_slot = Vec::with_capacity(headers.len());
        let mut active_cols = Vec::new();
        for (col, hdr) in headers.iter().enumerate() {
            if select_set.is_empty() || select_set.contains(hdr) {
                let slot = key_prefixes.len();
                let leading_comma = slot > 0;
                key_prefixes.push(build_key_prefix(hdr, leading_comma));
                empty_slots.push(build_empty_slot(hdr, leading_comma));
                col_to_slot.push(Some(slot));
                active_cols.push(col);
            } else {
                col_to_slot.push(None);
            }
        }
        let num_slots = key_prefixes.len();
        Self {
            key_prefixes,
            empty_slots,
            col_to_slot,
            active_cols,
            num_slots,
        }
    }

    #[inline]
    fn slot_for_col(&self, col: usize) -> Option<usize> {
        self.col_to_slot.get(col).copied().flatten()
    }
}

fn take_batch_buf(recycle_rx: &Receiver<Vec<u8>>, min_cap: usize) -> Vec<u8> {
    match recycle_rx.try_recv() {
        Ok(mut buf) => {
            buf.clear();
            buf
        }
        Err(_) => Vec::with_capacity(min_cap),
    }
}

fn flush_batch(
    batch_buf: &mut Vec<u8>,
    rows_in_batch: &mut usize,
    has_dates: &mut bool,
    batch_size: usize,
    tx: &SyncSender<BatchMessage>,
    recycle_rx: &Receiver<Vec<u8>>,
) -> bool {
    batch_buf.push(b']');
    let prev_cap = batch_buf.capacity();
    let next_buf = take_batch_buf(recycle_rx, prev_cap.max(batch_size * 64));
    let finished = std::mem::replace(batch_buf, next_buf);
    let dates_flag = *has_dates;
    *has_dates = false;
    *rows_in_batch = 0;
    if tx.send(Ok((finished, dates_flag))).is_err() {
        return false;
    }
    batch_buf.push(b'[');
    true
}

fn finish_object_row(batch_buf: &mut Vec<u8>, plan: &HeaderPlan, next_slot: usize) {
    for empty_slot in &plan.empty_slots[next_slot..plan.num_slots] {
        batch_buf.extend_from_slice(empty_slot);
    }
    batch_buf.push(b'}');
}

fn produce_xlsx(
    cfg: &ReaderConfig,
    tx: &SyncSender<BatchMessage>,
    recycle_rx: &Receiver<Vec<u8>>,
) -> Result<(), String> {
    let mut wb: Xlsx<_> = open_workbook(&cfg.path)
        .map_err(|e| format!("Failed to open xlsx file \"{}\": {e}", cfg.path.display()))?;
    let resolved = resolve_sheet_name(
        &wb.sheet_names(),
        cfg.sheet_name.as_deref(),
        cfg.sheet_index,
    )?;
    let mut cells = wb
        .worksheet_cells_reader(&resolved)
        .map_err(|e| format!("Failed to read sheet \"{resolved}\": {e}"))?;

    let mut raw_headers: Vec<String> = Vec::new();
    let mut plan: Option<HeaderPlan> = if cfg.has_header_row {
        cfg.headers_override
            .as_ref()
            .map(|h| HeaderPlan::from_headers(h, &cfg.select_columns))
    } else {
        None
    };

    let mut initialized_plan = false;
    let mut current_row_idx: Option<u32> = None;
    let mut next_slot: usize = 0;
    let mut next_col: usize = 0;
    let mut batch_buf: Vec<u8> = take_batch_buf(recycle_rx, cfg.batch_size * 64);
    batch_buf.push(b'[');
    let mut rows_in_batch: usize = 0;
    let mut has_dates = false;

    while let Some(cell) = cells
        .next_cell()
        .map_err(|e| format!("Failed to read cell: {e}"))?
    {
        let (r, c) = cell.get_position();
        let col = c as usize;

        if cfg.has_header_row && r == 0 {
            if cfg.headers_override.is_none() {
                if raw_headers.len() <= col {
                    raw_headers.resize(col + 1, String::new());
                }
                raw_headers[col] = data_ref_to_string(cell.get_value(), cfg.preserve_dates);
            }
            continue;
        }

        if cfg.has_header_row && !initialized_plan {
            initialized_plan = true;
            if plan.is_none() {
                plan = Some(HeaderPlan::from_headers(&raw_headers, &cfg.select_columns));
            }
        }

        if current_row_idx != Some(r) {
            if current_row_idx.is_some() {
                if cfg.has_header_row {
                    if let Some(ref active_plan) = plan {
                        finish_object_row(&mut batch_buf, active_plan, next_slot);
                    }
                } else {
                    batch_buf.push(b']');
                }
                rows_in_batch += 1;
                if rows_in_batch >= cfg.batch_size
                    && !flush_batch(
                        &mut batch_buf,
                        &mut rows_in_batch,
                        &mut has_dates,
                        cfg.batch_size,
                        tx,
                        recycle_rx,
                    )
                {
                    return Ok(());
                }
            }
            if rows_in_batch > 0 {
                batch_buf.push(b',');
            }
            batch_buf.push(if cfg.has_header_row { b'{' } else { b'[' });
            next_slot = 0;
            next_col = 0;
            current_row_idx = Some(r);
        }

        if cfg.has_header_row {
            if let Some(ref active_plan) = plan {
                if let Some(slot) = active_plan.slot_for_col(col) {
                    if slot >= next_slot {
                        for empty_slot in &active_plan.empty_slots[next_slot..slot] {
                            batch_buf.extend_from_slice(empty_slot);
                        }
                        batch_buf.extend_from_slice(&active_plan.key_prefixes[slot]);
                        write_data_ref(
                            &mut batch_buf,
                            cell.get_value(),
                            cfg.preserve_dates,
                            &mut has_dates,
                        );
                        next_slot = slot + 1;
                    }
                }
            }
        } else {
            while next_col < col {
                if next_col > 0 {
                    batch_buf.push(b',');
                }
                batch_buf.extend_from_slice(b"\"\"");
                next_col += 1;
            }
            if col == next_col {
                if col > 0 {
                    batch_buf.push(b',');
                }
                write_data_ref(
                    &mut batch_buf,
                    cell.get_value(),
                    cfg.preserve_dates,
                    &mut has_dates,
                );
                next_col = col + 1;
            }
        }
    }

    if current_row_idx.is_some() {
        if cfg.has_header_row {
            if let Some(ref active_plan) = plan {
                finish_object_row(&mut batch_buf, active_plan, next_slot);
                rows_in_batch += 1;
            }
        } else {
            batch_buf.push(b']');
            rows_in_batch += 1;
        }
    }

    if rows_in_batch > 0 {
        batch_buf.push(b']');
        let _ = tx.send(Ok((batch_buf, has_dates)));
    }

    Ok(())
}

fn produce_range(
    range: &calamine::Range<calamine::Data>,
    cfg: &ReaderConfig,
    tx: &SyncSender<BatchMessage>,
    recycle_rx: &Receiver<Vec<u8>>,
) -> Result<(), String> {
    let mut rows_iter = range.rows();
    let mut batch_buf: Vec<u8> = take_batch_buf(recycle_rx, cfg.batch_size * 64);
    batch_buf.push(b'[');
    let mut rows_in_batch: usize = 0;
    let mut has_dates = false;

    if cfg.has_header_row {
        let first_row = match rows_iter.next() {
            Some(r) => r,
            None => return Ok(()),
        };
        let plan = match &cfg.headers_override {
            Some(h) => HeaderPlan::from_headers(h, &cfg.select_columns),
            None => {
                let raw_headers: Vec<String> = first_row
                    .iter()
                    .map(|v| data_to_string(v, cfg.preserve_dates))
                    .collect();
                HeaderPlan::from_headers(&raw_headers, &cfg.select_columns)
            }
        };

        for row in rows_iter {
            if rows_in_batch > 0 {
                batch_buf.push(b',');
            }
            batch_buf.push(b'{');
            for (slot, &col) in plan.active_cols.iter().enumerate() {
                if let Some(cell) = row.get(col) {
                    batch_buf.extend_from_slice(&plan.key_prefixes[slot]);
                    write_data(&mut batch_buf, cell, cfg.preserve_dates, &mut has_dates);
                } else {
                    batch_buf.extend_from_slice(&plan.empty_slots[slot]);
                }
            }
            batch_buf.push(b'}');
            rows_in_batch += 1;
            if rows_in_batch >= cfg.batch_size
                && !flush_batch(
                    &mut batch_buf,
                    &mut rows_in_batch,
                    &mut has_dates,
                    cfg.batch_size,
                    tx,
                    recycle_rx,
                )
            {
                return Ok(());
            }
        }
    } else {
        for row in rows_iter {
            if rows_in_batch > 0 {
                batch_buf.push(b',');
            }
            batch_buf.push(b'[');
            for (col, cell) in row.iter().enumerate() {
                if col > 0 {
                    batch_buf.push(b',');
                }
                write_data(&mut batch_buf, cell, cfg.preserve_dates, &mut has_dates);
            }
            batch_buf.push(b']');
            rows_in_batch += 1;
            if rows_in_batch >= cfg.batch_size
                && !flush_batch(
                    &mut batch_buf,
                    &mut rows_in_batch,
                    &mut has_dates,
                    cfg.batch_size,
                    tx,
                    recycle_rx,
                )
            {
                return Ok(());
            }
        }
    }

    if rows_in_batch > 0 {
        batch_buf.push(b']');
        let _ = tx.send(Ok((batch_buf, has_dates)));
    }

    Ok(())
}

fn produce_xls(
    cfg: &ReaderConfig,
    tx: &SyncSender<BatchMessage>,
    recycle_rx: &Receiver<Vec<u8>>,
) -> Result<(), String> {
    let mut wb: Xls<_> = open_workbook(&cfg.path)
        .map_err(|e| format!("Failed to open .xls file \"{}\": {e}", cfg.path.display()))?;
    let resolved = resolve_sheet_name(
        &wb.sheet_names(),
        cfg.sheet_name.as_deref(),
        cfg.sheet_index,
    )?;
    let range = wb
        .worksheet_range(&resolved)
        .map_err(|e| format!("Failed to read sheet \"{resolved}\": {e}"))?;
    produce_range(&range, cfg, tx, recycle_rx)
}

fn produce_auto(
    cfg: &ReaderConfig,
    tx: &SyncSender<BatchMessage>,
    recycle_rx: &Receiver<Vec<u8>>,
) -> Result<(), String> {
    let mut wb = open_workbook_auto(&cfg.path)
        .map_err(|e| format!("Failed to open workbook \"{}\": {e}", cfg.path.display()))?;
    let resolved = resolve_sheet_name(
        &wb.sheet_names(),
        cfg.sheet_name.as_deref(),
        cfg.sheet_index,
    )?;
    let range = wb
        .worksheet_range(&resolved)
        .map_err(|e| format!("Failed to read sheet \"{resolved}\": {e}"))?;
    produce_range(&range, cfg, tx, recycle_rx)
}

fn produce_csv(
    cfg: &ReaderConfig,
    tx: &SyncSender<BatchMessage>,
    recycle_rx: &Receiver<Vec<u8>>,
) -> Result<(), String> {
    let delim = effective_delimiter(&cfg.path, cfg.type_hint.as_deref(), cfg.delimiter);
    let mut rdr = csv::ReaderBuilder::new()
        .has_headers(false)
        .flexible(true)
        .delimiter(delim)
        .from_path(&cfg.path)
        .map_err(|e| format!("Failed to open CSV file \"{}\": {e}", cfg.path.display()))?;

    let mut record = csv::StringRecord::new();
    let mut batch_buf: Vec<u8> = take_batch_buf(recycle_rx, cfg.batch_size * 64);
    batch_buf.push(b'[');
    let mut rows_in_batch: usize = 0;
    let mut has_dates = false;

    if cfg.has_header_row {
        if !rdr
            .read_record(&mut record)
            .map_err(|e| format!("Failed to read CSV header: {e}"))?
        {
            return Ok(());
        }
        let plan = match &cfg.headers_override {
            Some(h) => HeaderPlan::from_headers(h, &cfg.select_columns),
            None => {
                let mut raw_headers: Vec<String> = record.iter().map(|s| s.to_string()).collect();
                if let Some(first) = raw_headers.first_mut() {
                    if let Some(stripped) = first.strip_prefix('\u{FEFF}') {
                        *first = stripped.to_string();
                    }
                }
                HeaderPlan::from_headers(&raw_headers, &cfg.select_columns)
            }
        };

        while rdr
            .read_record(&mut record)
            .map_err(|e| format!("Failed to read CSV row: {e}"))?
        {
            if rows_in_batch > 0 {
                batch_buf.push(b',');
            }
            batch_buf.push(b'{');
            for (slot, &col) in plan.active_cols.iter().enumerate() {
                match record.get(col) {
                    Some(field) if !field.is_empty() => {
                        batch_buf.extend_from_slice(&plan.key_prefixes[slot]);
                        push_json_str(&mut batch_buf, field);
                    }
                    _ => {
                        batch_buf.extend_from_slice(&plan.empty_slots[slot]);
                    }
                }
            }
            batch_buf.push(b'}');
            rows_in_batch += 1;
            if rows_in_batch >= cfg.batch_size
                && !flush_batch(
                    &mut batch_buf,
                    &mut rows_in_batch,
                    &mut has_dates,
                    cfg.batch_size,
                    tx,
                    recycle_rx,
                )
            {
                return Ok(());
            }
        }
    } else {
        let mut is_first = true;
        while rdr
            .read_record(&mut record)
            .map_err(|e| format!("Failed to read CSV row: {e}"))?
        {
            if rows_in_batch > 0 {
                batch_buf.push(b',');
            }
            batch_buf.push(b'[');
            for (col, field) in record.iter().enumerate() {
                if col > 0 {
                    batch_buf.push(b',');
                }
                let text = if is_first && col == 0 {
                    field.strip_prefix('\u{FEFF}').unwrap_or(field)
                } else {
                    field
                };
                if text.is_empty() {
                    batch_buf.extend_from_slice(b"\"\"");
                } else {
                    push_json_str(&mut batch_buf, text);
                }
            }
            is_first = false;
            batch_buf.push(b']');
            rows_in_batch += 1;
            if rows_in_batch >= cfg.batch_size
                && !flush_batch(
                    &mut batch_buf,
                    &mut rows_in_batch,
                    &mut has_dates,
                    cfg.batch_size,
                    tx,
                    recycle_rx,
                )
            {
                return Ok(());
            }
        }
    }

    if rows_in_batch > 0 {
        batch_buf.push(b']');
        let _ = tx.send(Ok((batch_buf, has_dates)));
    }

    Ok(())
}
