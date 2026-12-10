use crate::models::patient::Patient;
use crate::utils::{
    gender_code_to_display, iso_to_display_date, normalize_gender_code, parse_date_to_iso,
    today_display,
};
use anyhow::{Context, Result};
use calamine::{open_workbook_auto, Data, Reader};
use rust_xlsxwriter::{Format, Workbook};
use std::path::Path;

fn cell_to_string(cell: &Data) -> String {
    match cell {
        Data::String(s) => s.trim().to_string(),
        Data::Int(i) => i.to_string(),
        Data::Float(f) => {
            if (f.fract()).abs() < 1e-9 {
                format!("{}", *f as i64)
            } else {
                f.to_string()
            }
        }
        Data::Bool(b) => if *b { "1" } else { "0" }.to_string(),
        Data::DateTime(dt) => {
            let days = dt.as_f64().floor() as i64;
            if let Some(base) = chrono::NaiveDate::from_ymd_opt(1899, 12, 30) {
                if let Some(d) = base.checked_add_signed(chrono::Duration::days(days)) {
                    return d.format("%d/%m/%Y").to_string();
                }
            }
            dt.to_string()
        }
        Data::DateTimeIso(s) => s.trim().to_string(),
        Data::DurationIso(s) => s.trim().to_string(),
        Data::Error(_) | Data::Empty => String::new(),
    }
}

pub fn import_patients_excel(path: &Path) -> Result<Vec<Patient>> {
    let mut workbook = open_workbook_auto(path).context("Không thể mở file Excel")?;
    let sheet_name = if workbook.sheet_names().iter().any(|n| n == "DATA") {
        "DATA".to_string()
    } else {
        workbook
            .sheet_names()
            .first()
            .cloned()
            .context("File Excel không có sheet nào")?
    };

    let range = workbook
        .worksheet_range(&sheet_name)
        .context("Không đọc được sheet dữ liệu")?;

    let mut patients = Vec::new();
    for (idx, row) in range.rows().enumerate() {
        if idx == 0 {
            continue;
        }
        let stt = row.first().map(cell_to_string).unwrap_or_default();
        let full_name = row.get(1).map(cell_to_string).unwrap_or_default();
        if stt.is_empty() && full_name.is_empty() {
            continue;
        }

        let dob_raw = row.get(2).map(cell_to_string).unwrap_or_default();
        let dob = parse_date_to_iso(&dob_raw).unwrap_or_default();
        let address = row.get(3).map(cell_to_string).unwrap_or_default();
        let gender_raw = row.get(4).map(cell_to_string).unwrap_or_default();
        let gender = normalize_gender_code(&gender_raw);
        let id_card = row.get(5).map(cell_to_string).unwrap_or_default();
        let unit_name = row.get(6).map(cell_to_string).unwrap_or_default();
        let work_date_raw = row.get(7).map(cell_to_string).unwrap_or_default();
        let work_date = parse_date_to_iso(&work_date_raw).unwrap_or_default();
        let sample_raw = row.get(8).map(cell_to_string).unwrap_or_default();
        let sample_taken = matches!(sample_raw.trim(), "1" | "x" | "X" | "true" | "Có");

        patients.push(Patient {
            id: 0,
            stt,
            full_name,
            dob,
            address,
            gender,
            id_card,
            unit_name,
            work_date,
            sample_taken,
            created_at: String::new(),
            updated_at: String::new(),
        });
    }
    Ok(patients)
}

pub fn export_patients_excel(path: &Path, patients: &[Patient], title_unit: &str) -> Result<()> {
    let mut workbook = Workbook::new();
    let header_fmt = Format::new().set_bold();
    let title_fmt = Format::new().set_bold().set_font_size(14);

    {
        let ws = workbook.add_worksheet();
        ws.set_name("DATA")?;
        let headers = [
            "STT",
            "Họ và tên",
            "Năm sinh",
            "Nơi cư trú",
            "Giới tính",
            "Số CCCD/Mã ĐD",
            "Đơn vị",
            "Ngày làm",
            "Lấy mẫu",
        ];
        for (col, h) in headers.iter().enumerate() {
            ws.write_string_with_format(0, col as u16, *h, &header_fmt)?;
        }

        for (i, p) in patients.iter().enumerate() {
            let row = (i + 1) as u32;
            ws.write_string(row, 0, &p.stt)?;
            ws.write_string(row, 1, &p.full_name)?;
            ws.write_string(row, 2, iso_to_display_date(&p.dob))?;
            ws.write_string(row, 3, &p.address)?;
            ws.write_string(row, 4, &p.gender)?;
            ws.write_string(row, 5, &p.id_card)?;
            ws.write_string(row, 6, &p.unit_name)?;
            ws.write_string(row, 7, iso_to_display_date(&p.work_date))?;
            ws.write_number(row, 8, if p.sample_taken { 1 } else { 0 })?;
        }
    }

    {
        let ws = workbook.add_worksheet();
        ws.set_name("BẢN IN")?;
        let unit_label = if title_unit.trim().is_empty() {
            patients
                .first()
                .map(|p| p.unit_name.as_str())
                .unwrap_or("")
        } else {
            title_unit
        };
        let work_date_label = patients
            .first()
            .map(|p| iso_to_display_date(&p.work_date))
            .filter(|s| !s.is_empty())
            .unwrap_or_else(today_display);

        ws.write_string_with_format(
            0,
            0,
            format!("DANH SÁCH {}", unit_label.to_uppercase()),
            &title_fmt,
        )?;
        ws.write_string_with_format(0, 4, format!("Ngày: {}", work_date_label), &header_fmt)?;

        let print_headers = ["STT", "HỌ TÊN", "NĂM SINH", "GIỚI", "CCCD"];
        for (col, h) in print_headers.iter().enumerate() {
            ws.write_string_with_format(2, col as u16, *h, &header_fmt)?;
        }

        for (i, p) in patients.iter().enumerate() {
            let row = (i + 3) as u32;
            ws.write_string(row, 0, &p.stt)?;
            ws.write_string(row, 1, &p.full_name)?;
            ws.write_string(row, 2, iso_to_display_date(&p.dob))?;
            ws.write_string(row, 3, gender_code_to_display(&p.gender))?;
            ws.write_string(row, 4, &p.id_card)?;
        }
    }

    workbook.save(path)?;
    Ok(())
}
