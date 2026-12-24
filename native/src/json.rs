use calamine::{Data, DataRef, ExcelDateTime};
use std::io::Write;

pub const DATE_TAG_KEY: &str = "__se_dt";

pub enum CellVal {
    Empty,
    Int(i64),
    Float(f64),
    Bool(bool),
    Str(String),
    Date(String),
    Null,
}

pub fn push_json_str(out: &mut Vec<u8>, s: &str) {
    out.push(b'"');
    let bytes = s.as_bytes();
    let mut start = 0;
    for (i, &b) in bytes.iter().enumerate() {
        let esc: Option<&[u8]> = match b {
            b'"' => Some(b"\\\""),
            b'\\' => Some(b"\\\\"),
            0x08 => Some(b"\\b"),
            0x0c => Some(b"\\f"),
            b'\n' => Some(b"\\n"),
            b'\r' => Some(b"\\r"),
            b'\t' => Some(b"\\t"),
            0x00..=0x1f => None,
            _ => continue,
        };
        if start < i {
            out.extend_from_slice(&bytes[start..i]);
        }
        if let Some(seq) = esc {
            out.extend_from_slice(seq);
        } else {
            let _ = write!(out, "\\u{:04x}", b);
        }
        start = i + 1;
    }
    if start < bytes.len() {
        out.extend_from_slice(&bytes[start..]);
    }
    out.push(b'"');
}

pub fn build_key_prefix(header: &str) -> Vec<u8> {
    let mut prefix = Vec::with_capacity(header.len() + 3);
    push_json_str(&mut prefix, header);
    prefix.push(b':');
    prefix
}

pub fn write_cell_val(out: &mut Vec<u8>, val: &CellVal, has_dates: &mut bool) {
    match val {
        CellVal::Empty => out.extend_from_slice(b"\"\""),
        CellVal::Null => out.extend_from_slice(b"null"),
        CellVal::Int(v) => {
            let _ = write!(out, "{v}");
        }
        CellVal::Float(v) => {
            if !v.is_finite() {
                out.extend_from_slice(b"null");
            } else if v.fract() == 0.0 && v.abs() <= 9_007_199_254_740_992.0 {
                let _ = write!(out, "{}", *v as i64);
            } else {
                let _ = write!(out, "{v}");
            }
        }
        CellVal::Bool(b) => {
            if *b {
                out.extend_from_slice(b"true");
            } else {
                out.extend_from_slice(b"false");
            }
        }
        CellVal::Str(s) => push_json_str(out, s),
        CellVal::Date(s) => {
            *has_dates = true;
            out.extend_from_slice(b"{\"");
            out.extend_from_slice(DATE_TAG_KEY.as_bytes());
            out.extend_from_slice(b"\":");
            push_json_str(out, s);
            out.push(b'}');
        }
    }
}

fn format_excel_datetime(dt: &ExcelDateTime) -> String {
    match dt.as_datetime() {
        Some(ndt) => {
            let s = ndt.to_string();
            s.get(..19).unwrap_or(&s).to_string()
        }
        None => dt.as_f64().to_string(),
    }
}

pub fn data_ref_to_cell_val(value: &DataRef, preserve_dates: bool) -> CellVal {
    match value {
        DataRef::Empty => CellVal::Empty,
        DataRef::Int(v) => CellVal::Int(*v),
        DataRef::Float(v) => CellVal::Float(*v),
        DataRef::Bool(b) => CellVal::Bool(*b),
        DataRef::SharedString(s) => {
            if s.is_empty() {
                CellVal::Empty
            } else {
                CellVal::Str((*s).to_string())
            }
        }
        DataRef::String(s) => {
            if s.is_empty() {
                CellVal::Empty
            } else {
                CellVal::Str(s.clone())
            }
        }
        DataRef::DateTime(dt) => {
            let formatted = format_excel_datetime(dt);
            if preserve_dates {
                CellVal::Str(formatted)
            } else {
                CellVal::Date(formatted)
            }
        }
        DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => CellVal::Str(s.clone()),
        DataRef::Error(_) => CellVal::Null,
    }
}

pub fn data_ref_to_string(value: &DataRef, preserve_dates: bool) -> String {
    match value {
        DataRef::SharedString(s) => (*s).to_string(),
        DataRef::String(s) => s.clone(),
        DataRef::Int(v) => v.to_string(),
        DataRef::Float(v) => {
            if v.is_finite() && v.fract() == 0.0 && v.abs() <= 9_007_199_254_740_992.0 {
                (*v as i64).to_string()
            } else {
                v.to_string()
            }
        }
        DataRef::Bool(b) => if *b { "true" } else { "false" }.to_string(),
        DataRef::DateTime(dt) => {
            let _ = preserve_dates;
            format_excel_datetime(dt)
        }
        DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => s.clone(),
        DataRef::Empty | DataRef::Error(_) => String::new(),
    }
}

pub fn data_to_cell_val(value: &Data, preserve_dates: bool) -> CellVal {
    match value {
        Data::Empty => CellVal::Empty,
        Data::Int(v) => CellVal::Int(*v),
        Data::Float(v) => CellVal::Float(*v),
        Data::Bool(b) => CellVal::Bool(*b),
        Data::String(s) => {
            if s.is_empty() {
                CellVal::Empty
            } else {
                CellVal::Str(s.clone())
            }
        }
        Data::DateTime(dt) => {
            let formatted = format_excel_datetime(dt);
            if preserve_dates {
                CellVal::Str(formatted)
            } else {
                CellVal::Date(formatted)
            }
        }
        Data::DateTimeIso(s) | Data::DurationIso(s) => CellVal::Str(s.clone()),
        Data::Error(_) => CellVal::Null,
    }
}

pub fn data_to_string(value: &Data, preserve_dates: bool) -> String {
    match value {
        Data::String(s) => s.clone(),
        Data::Int(v) => v.to_string(),
        Data::Float(v) => {
            if v.is_finite() && v.fract() == 0.0 && v.abs() <= 9_007_199_254_740_992.0 {
                (*v as i64).to_string()
            } else {
                v.to_string()
            }
        }
        Data::Bool(b) => if *b { "true" } else { "false" }.to_string(),
        Data::DateTime(dt) => {
            let _ = preserve_dates;
            format_excel_datetime(dt)
        }
        Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
        Data::Empty | Data::Error(_) => String::new(),
    }
}
