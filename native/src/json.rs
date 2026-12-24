use calamine::{Data, DataRef, ExcelDateTime};

pub const DATE_TAG_KEY: &str = "__se_dt";

const MAX_EXACT_INT_FLOAT: f64 = 9_007_199_254_740_992.0;

// 0 = safe byte, 1 = control char escaped as \u00xx, otherwise the byte following '\\'.
const ESCAPE_LUT: [u8; 256] = {
    let mut t = [0u8; 256];
    let mut i = 0;
    while i < 0x20 {
        t[i] = 1;
        i += 1;
    }
    t[0x08] = b'b';
    t[0x09] = b't';
    t[0x0a] = b'n';
    t[0x0c] = b'f';
    t[0x0d] = b'r';
    t[b'"' as usize] = b'"';
    t[b'\\' as usize] = b'\\';
    t
};

const HEX_DIGITS: &[u8; 16] = b"0123456789abcdef";

pub fn push_json_str(out: &mut Vec<u8>, s: &str) {
    out.push(b'"');
    let bytes = s.as_bytes();
    let mut start = 0;
    for (i, &b) in bytes.iter().enumerate() {
        let code = ESCAPE_LUT[b as usize];
        if code == 0 {
            continue;
        }
        if start < i {
            out.extend_from_slice(&bytes[start..i]);
        }
        if code == 1 {
            out.extend_from_slice(&[
                b'\\',
                b'u',
                b'0',
                b'0',
                HEX_DIGITS[(b >> 4) as usize],
                HEX_DIGITS[(b & 0x0f) as usize],
            ]);
        } else {
            out.extend_from_slice(&[b'\\', code]);
        }
        start = i + 1;
    }
    if start < bytes.len() {
        out.extend_from_slice(&bytes[start..]);
    }
    out.push(b'"');
}

pub fn build_key_prefix(header: &str, leading_comma: bool) -> Vec<u8> {
    let mut prefix = Vec::with_capacity(header.len() + 4);
    if leading_comma {
        prefix.push(b',');
    }
    push_json_str(&mut prefix, header);
    prefix.push(b':');
    prefix
}

pub fn build_empty_slot(header: &str, leading_comma: bool) -> Vec<u8> {
    let mut slot = Vec::with_capacity(header.len() + 6);
    if leading_comma {
        slot.push(b',');
    }
    push_json_str(&mut slot, header);
    slot.extend_from_slice(b":\"\"");
    slot
}

#[inline]
fn write_i64(out: &mut Vec<u8>, v: i64) {
    let mut buf = itoa::Buffer::new();
    out.extend_from_slice(buf.format(v).as_bytes());
}

#[inline]
fn write_f64(out: &mut Vec<u8>, v: f64) {
    if !v.is_finite() {
        out.extend_from_slice(b"null");
    } else if v.fract() == 0.0 && v.abs() <= MAX_EXACT_INT_FLOAT {
        let mut buf = itoa::Buffer::new();
        out.extend_from_slice(buf.format(v as i64).as_bytes());
    } else {
        let mut buf = ryu::Buffer::new();
        out.extend_from_slice(buf.format_finite(v).as_bytes());
    }
}

#[inline]
fn write_bool(out: &mut Vec<u8>, b: bool) {
    if b {
        out.extend_from_slice(b"true");
    } else {
        out.extend_from_slice(b"false");
    }
}

fn format_excel_datetime(dt: &ExcelDateTime) -> String {
    match dt.as_datetime() {
        Some(ndt) => {
            let s = ndt.to_string();
            s.get(..19).unwrap_or(&s).to_string()
        }
        None => {
            let mut buf = ryu::Buffer::new();
            let v = dt.as_f64();
            if v.is_finite() {
                buf.format_finite(v).to_string()
            } else {
                v.to_string()
            }
        }
    }
}

#[inline]
fn write_excel_datetime(
    out: &mut Vec<u8>,
    dt: &ExcelDateTime,
    preserve_dates: bool,
    has_dates: &mut bool,
) {
    let formatted = format_excel_datetime(dt);
    if preserve_dates {
        push_json_str(out, &formatted);
    } else {
        *has_dates = true;
        out.extend_from_slice(b"{\"");
        out.extend_from_slice(DATE_TAG_KEY.as_bytes());
        out.extend_from_slice(b"\":");
        push_json_str(out, &formatted);
        out.push(b'}');
    }
}

#[inline]
pub fn write_data_ref(
    out: &mut Vec<u8>,
    value: &DataRef,
    preserve_dates: bool,
    has_dates: &mut bool,
) {
    match value {
        DataRef::Empty => out.extend_from_slice(b"\"\""),
        DataRef::Error(_) => out.extend_from_slice(b"null"),
        DataRef::Int(v) => write_i64(out, *v),
        DataRef::Float(v) => write_f64(out, *v),
        DataRef::Bool(b) => write_bool(out, *b),
        DataRef::SharedString(s) => {
            if s.is_empty() {
                out.extend_from_slice(b"\"\"");
            } else {
                push_json_str(out, s);
            }
        }
        DataRef::String(s) | DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => {
            if s.is_empty() {
                out.extend_from_slice(b"\"\"");
            } else {
                push_json_str(out, s);
            }
        }
        DataRef::DateTime(dt) => write_excel_datetime(out, dt, preserve_dates, has_dates),
    }
}

#[inline]
pub fn write_data(out: &mut Vec<u8>, value: &Data, preserve_dates: bool, has_dates: &mut bool) {
    match value {
        Data::Empty => out.extend_from_slice(b"\"\""),
        Data::Error(_) => out.extend_from_slice(b"null"),
        Data::Int(v) => write_i64(out, *v),
        Data::Float(v) => write_f64(out, *v),
        Data::Bool(b) => write_bool(out, *b),
        Data::String(s) | Data::DateTimeIso(s) | Data::DurationIso(s) => {
            if s.is_empty() {
                out.extend_from_slice(b"\"\"");
            } else {
                push_json_str(out, s);
            }
        }
        Data::DateTime(dt) => write_excel_datetime(out, dt, preserve_dates, has_dates),
    }
}

pub fn data_ref_to_string(value: &DataRef, preserve_dates: bool) -> String {
    match value {
        DataRef::SharedString(s) => (*s).to_string(),
        DataRef::String(s) | DataRef::DateTimeIso(s) | DataRef::DurationIso(s) => s.clone(),
        DataRef::Int(v) => itoa::Buffer::new().format(*v).to_string(),
        DataRef::Float(v) => float_to_string(*v),
        DataRef::Bool(b) => if *b { "true" } else { "false" }.to_string(),
        DataRef::DateTime(dt) => {
            let _ = preserve_dates;
            format_excel_datetime(dt)
        }
        DataRef::Empty | DataRef::Error(_) => String::new(),
    }
}

pub fn data_to_string(value: &Data, preserve_dates: bool) -> String {
    match value {
        Data::String(s) | Data::DateTimeIso(s) | Data::DurationIso(s) => s.clone(),
        Data::Int(v) => itoa::Buffer::new().format(*v).to_string(),
        Data::Float(v) => float_to_string(*v),
        Data::Bool(b) => if *b { "true" } else { "false" }.to_string(),
        Data::DateTime(dt) => {
            let _ = preserve_dates;
            format_excel_datetime(dt)
        }
        Data::Empty | Data::Error(_) => String::new(),
    }
}

fn float_to_string(v: f64) -> String {
    if v.is_finite() && v.fract() == 0.0 && v.abs() <= MAX_EXACT_INT_FLOAT {
        itoa::Buffer::new().format(v as i64).to_string()
    } else if v.is_finite() {
        ryu::Buffer::new().format_finite(v).to_string()
    } else {
        v.to_string()
    }
}
