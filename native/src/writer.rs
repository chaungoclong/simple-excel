use rust_xlsxwriter::Workbook;
use serde_json::Value;
use std::ffi::CString;
use std::fs::File;
use std::io::{BufWriter, Write};
use std::path::{Path, PathBuf};

enum WriterBackend {
    Xlsx {
        workbook: Box<Workbook>,
        path: PathBuf,
        sheet_index: usize,
        row: u32,
    },
    Csv {
        writer: Box<csv::Writer<BufWriter<File>>>,
    },
}

pub struct SeWriter {
    backend: Option<WriterBackend>,
    last_error: Option<CString>,
}

fn is_csv_target(path: &Path, type_hint: Option<&str>) -> bool {
    if let Some(hint) = type_hint {
        let lower = hint.trim().trim_start_matches('.').to_ascii_lowercase();
        if lower == "csv" || lower == "tsv" {
            return true;
        }
        if lower == "xlsx" {
            return false;
        }
    }
    if let Some(ext) = path.extension().and_then(|e| e.to_str()) {
        if ext.eq_ignore_ascii_case("csv") || ext.eq_ignore_ascii_case("tsv") {
            return true;
        }
    }
    false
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

impl SeWriter {
    pub fn open(
        path: &Path,
        type_hint: Option<&str>,
        delimiter: u8,
        add_bom: bool,
    ) -> Result<Self, String> {
        if is_csv_target(path, type_hint) {
            let file = File::create(path)
                .map_err(|e| format!("Failed to create CSV file \"{}\": {e}", path.display()))?;
            let mut buf = BufWriter::new(file);
            if add_bom {
                buf.write_all(&[0xEF, 0xBB, 0xBF])
                    .map_err(|e| format!("Failed to write UTF-8 BOM: {e}"))?;
            }
            let delim = effective_delimiter(path, type_hint, delimiter);
            let writer = csv::WriterBuilder::new().delimiter(delim).from_writer(buf);
            Ok(Self {
                backend: Some(WriterBackend::Csv {
                    writer: Box::new(writer),
                }),
                last_error: None,
            })
        } else {
            let mut workbook = Workbook::new();
            workbook.add_worksheet();
            Ok(Self {
                backend: Some(WriterBackend::Xlsx {
                    workbook: Box::new(workbook),
                    path: path.to_path_buf(),
                    sheet_index: 0,
                    row: 0,
                }),
                last_error: None,
            })
        }
    }

    fn set_error(&mut self, msg: String) -> i32 {
        self.last_error = Some(
            CString::new(msg.replace('\0', " "))
                .unwrap_or_else(|_| CString::new("Unknown writer error").unwrap()),
        );
        -1
    }

    pub fn last_error_ptr(&self) -> *const std::os::raw::c_char {
        match self.last_error.as_ref() {
            Some(c) => c.as_ptr(),
            None => std::ptr::null(),
        }
    }

    pub fn add_sheet(&mut self, name: Option<&str>) -> i32 {
        match self.backend.as_mut() {
            Some(WriterBackend::Xlsx {
                workbook,
                sheet_index,
                row,
                ..
            }) => {
                let ws = workbook.add_worksheet();
                if let Some(n) = name {
                    if !n.is_empty() {
                        if let Err(e) = ws.set_name(n) {
                            return self.set_error(format!("Failed to name sheet \"{n}\": {e}"));
                        }
                    }
                }
                *sheet_index = workbook.worksheets().len().saturating_sub(1);
                *row = 0;
                self.last_error = None;
                0
            }
            Some(WriterBackend::Csv { .. }) => {
                self.set_error("Multiple sheets are not supported for CSV files.".to_string())
            }
            None => self.set_error("Writer is already closed.".to_string()),
        }
    }

    pub fn name_current_sheet(&mut self, name: &str) -> i32 {
        match self.backend.as_mut() {
            Some(WriterBackend::Xlsx {
                workbook,
                sheet_index,
                ..
            }) => {
                let res = workbook
                    .worksheets_mut()
                    .get_mut(*sheet_index)
                    .ok_or_else(|| "Current worksheet does not exist.".to_string())
                    .and_then(|ws| {
                        ws.set_name(name)
                            .map_err(|e| format!("Failed to name sheet \"{name}\": {e}"))
                    });
                match res {
                    Ok(_) => {
                        self.last_error = None;
                        0
                    }
                    Err(e) => self.set_error(e),
                }
            }
            Some(WriterBackend::Csv { .. }) => {
                self.set_error("Sheet naming is not supported for CSV files.".to_string())
            }
            None => self.set_error("Writer is already closed.".to_string()),
        }
    }

    pub fn add_rows_json(&mut self, json_bytes: &[u8]) -> i32 {
        let rows: Vec<Vec<Value>> = match serde_json::from_slice(json_bytes) {
            Ok(v) => v,
            Err(e) => return self.set_error(format!("Invalid rows JSON payload: {e}")),
        };

        let result: Result<(), String> = match self.backend.as_mut() {
            Some(WriterBackend::Xlsx {
                workbook,
                sheet_index,
                row,
                ..
            }) => {
                let ws = match workbook.worksheets_mut().get_mut(*sheet_index) {
                    Some(ws) => ws,
                    None => return self.set_error("Current worksheet does not exist.".to_string()),
                };
                (|| {
                    for r in &rows {
                        for (c_idx, val) in r.iter().enumerate() {
                            let col = c_idx as u16;
                            match val {
                                Value::Null => {}
                                Value::Bool(b) => {
                                    ws.write_boolean(*row, col, *b)
                                        .map_err(|e| format!("Write bool error: {e}"))?;
                                }
                                Value::Number(n) => {
                                    if let Some(f) = n.as_f64() {
                                        ws.write_number(*row, col, f)
                                            .map_err(|e| format!("Write number error: {e}"))?;
                                    }
                                }
                                Value::String(s) => {
                                    ws.write_string(*row, col, s)
                                        .map_err(|e| format!("Write string error: {e}"))?;
                                }
                                Value::Array(_) | Value::Object(_) => {
                                    let encoded = val.to_string();
                                    ws.write_string(*row, col, &encoded)
                                        .map_err(|e| format!("Write JSON value error: {e}"))?;
                                }
                            }
                        }
                        *row += 1;
                    }
                    Ok(())
                })()
            }
            Some(WriterBackend::Csv { writer }) => (|| {
                let mut record: Vec<String> = Vec::new();
                for r in &rows {
                    record.clear();
                    for val in r {
                        match val {
                            Value::Null => record.push(String::new()),
                            Value::Bool(b) => {
                                record.push(if *b { "true" } else { "false" }.to_string())
                            }
                            Value::Number(n) => record.push(n.to_string()),
                            Value::String(s) => record.push(s.clone()),
                            Value::Array(_) | Value::Object(_) => record.push(val.to_string()),
                        }
                    }
                    writer
                        .write_record(&record)
                        .map_err(|e| format!("Failed to write CSV row: {e}"))?;
                }
                Ok(())
            })(),
            None => Err("Writer is already closed.".to_string()),
        };

        match result {
            Ok(()) => {
                self.last_error = None;
                0
            }
            Err(e) => self.set_error(e),
        }
    }

    pub fn close(&mut self) -> i32 {
        let backend = match self.backend.take() {
            Some(b) => b,
            None => return 0,
        };

        let result = match backend {
            WriterBackend::Xlsx {
                mut workbook, path, ..
            } => workbook
                .save(&path)
                .map_err(|e| format!("Failed to save xlsx file \"{}\": {e}", path.display())),
            WriterBackend::Csv { mut writer } => writer
                .flush()
                .map_err(|e| format!("Failed to flush CSV file: {e}")),
        };

        match result {
            Ok(()) => {
                self.last_error = None;
                0
            }
            Err(e) => self.set_error(e),
        }
    }
}
