use crate::models::cccd::CccdData;
use crate::utils::normalize_gender_code;
use anyhow::{bail, Result};
use chrono::NaiveDate;

/// Parse chuỗi QR CCCD Việt Nam phân tách bằng dấu `|`.
pub fn parse_cccd_qr(raw: &str) -> Result<CccdData> {
    let trimmed = raw.trim();
    if trimmed.len() < 10 || !trimmed.contains('|') {
        bail!("Chuỗi QR không đúng định dạng phân tách '|'");
    }

    let parts: Vec<&str> = trimmed.split('|').map(|s| s.trim()).collect();
    if parts.len() < 5 {
        bail!("Thiếu trường dữ liệu trong QR CCCD (cần ít nhất 5 trường)");
    }

    let id_card = parts[0].to_string();
    if id_card.len() < 9 || !id_card.chars().all(|c| c.is_ascii_digit()) {
        bail!("Số CCCD không hợp lệ");
    }

    let old_id_card = parts.get(1).and_then(|s| {
        if s.is_empty() {
            None
        } else {
            Some(s.to_string())
        }
    });

    let full_name = parts.get(2).map(|s| s.to_string()).unwrap_or_default();
    if full_name.is_empty() {
        bail!("Thiếu họ tên bệnh nhân trong QR");
    }

    let dob = parts.get(3).and_then(|s| parse_cccd_date(s));
    let gender = parts.get(4).and_then(|s| {
        let code = normalize_gender_code(s);
        if code.is_empty() {
            None
        } else {
            Some(code)
        }
    });
    let address = parts.get(5).and_then(|s| {
        if s.is_empty() {
            None
        } else {
            Some(s.to_string())
        }
    });
    let issue_date = parts.get(6).and_then(|s| parse_cccd_date(s));

    Ok(CccdData {
        id_card,
        old_id_card,
        full_name,
        dob,
        gender,
        address,
        issue_date,
    })
}

fn parse_cccd_date(raw: &str) -> Option<String> {
    let s = raw.trim();
    if s.is_empty() {
        return None;
    }
    if s.len() == 8 && s.chars().all(|c| c.is_ascii_digit()) {
        if let Ok(d) = NaiveDate::parse_from_str(s, "%d%m%Y") {
            return Some(d.format("%Y-%m-%d").to_string());
        }
    }
    if let Ok(d) = NaiveDate::parse_from_str(s, "%d/%m/%Y") {
        return Some(d.format("%Y-%m-%d").to_string());
    }
    if let Ok(d) = NaiveDate::parse_from_str(s, "%Y-%m-%d") {
        return Some(d.format("%Y-%m-%d").to_string());
    }
    None
}
