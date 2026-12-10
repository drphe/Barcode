use chrono::NaiveDate;

/// Định dạng Mã ID bệnh nhân 6 chữ số: {unit_code}{serial:03}
/// Ví dụ: unit_code = "100", serial = 430 -> "100430"
pub fn format_patient_id(unit_code: &str, serial: u32) -> String {
    let code = unit_code.trim();
    if serial < 1000 {
        format!("{}{:03}", code, serial)
    } else {
        format!("{}{}", code, serial)
    }
}

/// Lấy đầu mã ID từ STT (mặc định 3 ký tự đầu, ví dụ "100430" -> "100")
pub fn group_prefix(stt: &str, len: usize) -> String {
    stt.chars().take(len).collect()
}

/// Parse ngày dạng dd/mm/yyyy hoặc yyyy-mm-dd sang ISO yyyy-mm-dd
pub fn parse_date_to_iso(input: &str) -> Option<String> {
    let s = input.trim();
    if s.is_empty() {
        return None;
    }
    if let Ok(d) = NaiveDate::parse_from_str(s, "%Y-%m-%d") {
        return Some(d.format("%Y-%m-%d").to_string());
    }
    if let Ok(d) = NaiveDate::parse_from_str(s, "%d/%m/%Y") {
        return Some(d.format("%Y-%m-%d").to_string());
    }
    if let Ok(d) = NaiveDate::parse_from_str(s, "%d-%m-%Y") {
        return Some(d.format("%Y-%m-%d").to_string());
    }
    None
}

/// Chuyển ngày ISO yyyy-mm-dd sang dd/mm/yyyy để hiển thị
pub fn iso_to_display_date(iso: &str) -> String {
    let s = iso.trim();
    if s.is_empty() {
        return String::new();
    }
    if let Ok(d) = NaiveDate::parse_from_str(s, "%Y-%m-%d") {
        d.format("%d/%m/%Y").to_string()
    } else {
        s.to_string()
    }
}

/// Chuẩn hóa giới tính sang mã lưu DB/Excel: "1" (Nam) / "2" (Nữ)
pub fn normalize_gender_code(input: &str) -> String {
    let s = input.trim().to_lowercase();
    match s.as_str() {
        "1" | "nam" | "m" | "male" => "1".to_string(),
        "2" | "nữ" | "nu" | "f" | "female" => "2".to_string(),
        _ => String::new(),
    }
}

/// Chuyển mã giới tính "1"/"2" sang hiển thị "Nam"/"Nữ"
pub fn gender_code_to_display(code: &str) -> &'static str {
    match code.trim() {
        "1" | "Nam" | "nam" => "Nam",
        "2" | "Nữ" | "nữ" | "Nu" | "nu" => "Nữ",
        _ => "",
    }
}

/// Ngày hôm nay dạng ISO yyyy-mm-dd
pub fn today_iso() -> String {
    chrono::Local::now().format("%Y-%m-%d").to_string()
}

/// Ngày hôm nay dạng dd/mm/yyyy
pub fn today_display() -> String {
    chrono::Local::now().format("%d/%m/%Y").to_string()
}
