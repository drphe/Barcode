use crate::db::Database;
use crate::models::cccd::CccdData;
use crate::models::config::{AppConfig, PrintMode};
use crate::models::patient::Patient;
use crate::services::windows_printer::LabelPrintJob;
use crate::services::{
    bartender_printer, btw_generator, cccd_scanner, excel_io, path_service, windows_printer,
};
use crate::utils::{
    format_patient_id, gender_code_to_display, iso_to_display_date, parse_date_to_iso, today_display,
    today_iso,
};
use eframe::egui;
use egui_extras::{Column, TableBuilder};

#[derive(Debug, Clone)]
pub struct PatientForm {
    pub editing_id: Option<i64>,
    pub stt: String,
    pub scan_input: String,
    pub full_name: String,
    pub dob: String,
    pub gender: String,
    pub id_card: String,
    pub address: String,
    pub unit_name: String,
    pub work_date: String,
    pub sample_taken: bool,
}

impl Default for PatientForm {
    fn default() -> Self {
        Self {
            editing_id: None,
            stt: String::new(),
            scan_input: String::new(),
            full_name: String::new(),
            dob: String::new(),
            gender: "1".to_string(),
            id_card: String::new(),
            address: String::new(),
            unit_name: String::new(),
            work_date: today_display(),
            sample_taken: false,
        }
    }
}

pub struct PatientCenterState {
    pub form: PatientForm,
    pub auto_barcode: bool,
    pub auto_unit_code: String,
    pub auto_start_serial: String,
    pub auto_tube_count: u32,
    pub keep_unit_on_refresh: bool,

    pub search_from_date: String,
    pub search_to_date: String,
    pub search_query: String,

    pub patients: Vec<Patient>,
    pub selected_id: Option<i64>,
    pub edit_mode: bool,
    pub request_focus_scan: bool,
    pub request_focus_stt: bool,
}

impl PatientCenterState {
    pub fn new(db: &Database, default_tubes: u32) -> Self {
        let mut s = Self {
            form: PatientForm::default(),
            auto_barcode: false,
            auto_unit_code: String::new(),
            auto_start_serial: String::new(),
            auto_tube_count: default_tubes.clamp(1, 5),
            keep_unit_on_refresh: true,
            search_from_date: today_display(),
            search_to_date: today_display(),
            search_query: String::new(),
            patients: Vec::new(),
            selected_id: None,
            edit_mode: false,
            request_focus_scan: false,
            request_focus_stt: false,
        };
        s.refresh_table(db);
        s
    }

    pub fn clear_patient_form(&mut self) {
        let kept_unit = if self.keep_unit_on_refresh {
            self.form.unit_name.clone()
        } else {
            String::new()
        };
        self.form = PatientForm {
            unit_name: kept_unit,
            work_date: today_display(),
            ..Default::default()
        };
        self.edit_mode = false;
        self.selected_id = None;
        if self.auto_barcode {
            self.request_focus_scan = true;
        } else {
            self.request_focus_stt = true;
        }
    }

    pub fn refresh_table(&mut self, db: &Database) {
        let from_iso = parse_date_to_iso(&self.search_from_date);
        let to_iso = parse_date_to_iso(&self.search_to_date);
        if let Ok(list) = db.search_patients(
            from_iso.as_deref(),
            to_iso.as_deref(),
            &self.search_query,
        ) {
            self.patients = list;
        }
    }

    fn apply_cccd(&mut self, data: CccdData) {
        self.form.id_card = data.id_card;
        self.form.full_name = data.full_name;
        if let Some(dob_iso) = data.dob {
            self.form.dob = iso_to_display_date(&dob_iso);
        }
        if let Some(g) = data.gender {
            self.form.gender = g;
        }
        if let Some(addr) = data.address {
            self.form.address = addr;
        }
        if self.form.work_date.trim().is_empty() {
            self.form.work_date = today_display();
        }
    }

    fn build_patient_from_form(&self) -> Patient {
        Patient {
            id: self.form.editing_id.unwrap_or(0),
            stt: self.form.stt.trim().to_string(),
            full_name: self.form.full_name.trim().to_string(),
            dob: parse_date_to_iso(&self.form.dob).unwrap_or_default(),
            address: self.form.address.trim().to_string(),
            gender: if self.form.gender == "2" { "2" } else { "1" }.to_string(),
            id_card: self.form.id_card.trim().to_string(),
            unit_name: self.form.unit_name.trim().to_string(),
            work_date: parse_date_to_iso(&self.form.work_date).unwrap_or_else(today_iso),
            sample_taken: self.form.sample_taken,
            created_at: String::new(),
            updated_at: String::new(),
        }
    }

    pub fn show(
        &mut self,
        ui: &mut egui::Ui,
        db: &Database,
        config: &AppConfig,
        status_msg: &mut Option<(bool, String)>,
        open_print_list: &mut bool,
    ) {
        ui.columns(2, |cols| {
            cols[0].group(|ui| {
                ui.label(egui::RichText::new("Control").strong());
                ui.separator();

                ui.horizontal(|ui| {
                    let prev = self.auto_barcode;
                    ui.checkbox(&mut self.auto_barcode, "Tự động cấp barcode (Quét QR là in luôn)");
                    if self.auto_barcode && !prev {
                        self.request_focus_scan = true;
                        if let Ok(Some(unit)) = db.get_unit_by_code(&self.auto_unit_code) {
                            if self.auto_start_serial.trim().is_empty() {
                                self.auto_start_serial = (unit.last_serial + 1).to_string();
                            }
                        }
                    }
                });

                if self.auto_barcode {
                    ui.horizontal(|ui| {
                        ui.label("Mã SID đơn vị (3 số):");
                        let unit_resp = ui.add(
                            egui::TextEdit::singleline(&mut self.auto_unit_code).desired_width(55.0),
                        );
                        if unit_resp.changed() && self.auto_unit_code.trim().len() == 3 {
                            if let Ok(Some(u)) = db.get_unit_by_code(&self.auto_unit_code) {
                                self.auto_start_serial = (u.last_serial + 1).to_string();
                                if self.form.unit_name.trim().is_empty() {
                                    self.form.unit_name = u.name;
                                }
                            }
                        }
                        ui.label("Số bắt đầu:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.auto_start_serial).desired_width(65.0),
                        );
                        ui.label("Số ống:");
                        egui::ComboBox::from_id_salt("auto_tube_count_combo")
                            .width(45.0)
                            .selected_text(format!("{}", self.auto_tube_count))
                            .show_ui(ui, |ui| {
                                for t in 1..=5 {
                                    ui.selectable_value(&mut self.auto_tube_count, t, format!("{}", t));
                                }
                            });
                    });
                }

                ui.add_space(4.0);

                egui::Grid::new("patient_form_grid")
                    .num_columns(4)
                    .spacing([8.0, 6.0])
                    .show(ui, |ui| {
                        ui.label("Họ Tên:");
                        let name_resp = ui.add(
                            egui::TextEdit::singleline(&mut self.form.full_name).desired_width(175.0),
                        );
                        if name_resp.has_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)) {
                            let raw = self.form.full_name.clone();
                            if raw.contains('|') {
                                self.form.full_name.clear();
                                self.handle_qr_scan(&raw, db, config, status_msg);
                            }
                        }

                        ui.horizontal(|ui| {
                            ui.label("STT (Mã ID):");
                            if ui.button("🔄").on_hover_text("Xóa trắng ô nhập bệnh nhân").clicked() {
                                self.clear_patient_form();
                            }
                        });
                        let stt_resp = ui.add_enabled(
                            !self.auto_barcode,
                            egui::TextEdit::singleline(&mut self.form.stt).desired_width(150.0),
                        );
                        if self.request_focus_stt {
                            stt_resp.request_focus();
                            self.request_focus_stt = false;
                        }
                        ui.end_row();

                        ui.label("Năm Sinh:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.form.dob)
                                .hint_text("dd/mm/yyyy")
                                .desired_width(175.0),
                        );

                        ui.label("Quét Thẻ:");
                        let scan_resp = ui.add(
                            egui::TextEdit::singleline(&mut self.form.scan_input)
                                .hint_text("Đặt trỏ vào đây để quét QR CCCD")
                                .desired_width(150.0),
                        );
                        if self.request_focus_scan {
                            scan_resp.request_focus();
                            self.request_focus_scan = false;
                        }
                        if scan_resp.has_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)) {
                            let raw = std::mem::take(&mut self.form.scan_input);
                            if !raw.trim().is_empty() {
                                self.handle_qr_scan(&raw, db, config, status_msg);
                            }
                        }
                        ui.end_row();

                        ui.label("Giới Tính:");
                        egui::ComboBox::from_id_salt("gender_combo")
                            .width(175.0)
                            .selected_text(gender_code_to_display(&self.form.gender))
                            .show_ui(ui, |ui| {
                                ui.selectable_value(&mut self.form.gender, "1".to_string(), "Nam");
                                ui.selectable_value(&mut self.form.gender, "2".to_string(), "Nữ");
                            });

                        ui.label("Địa Chỉ:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.form.address).desired_width(150.0),
                        );
                        ui.end_row();

                        ui.label("Số CCCD:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.form.id_card).desired_width(175.0),
                        );

                        ui.label("Đơn vị:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.form.unit_name).desired_width(150.0),
                        );
                        ui.end_row();

                        ui.label("Ngày làm:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.form.work_date)
                                .hint_text("dd/mm/yyyy")
                                .desired_width(175.0),
                        );

                        ui.label("Lấy mẫu:");
                        ui.checkbox(&mut self.form.sample_taken, "Đã lấy mẫu");
                        ui.end_row();
                    });

                ui.add_space(6.0);

                ui.horizontal(|ui| {
                    if self.edit_mode {
                        if ui.button("💾 Lưu").clicked() {
                            let p = self.build_patient_from_form();
                            if p.stt.is_empty() || p.full_name.is_empty() {
                                *status_msg = Some((false, "Vui lòng nhập đủ STT và Họ tên".into()));
                            } else if let Err(e) = db.update_patient(&p) {
                                *status_msg = Some((false, format!("Lỗi cập nhật: {e}")));
                            } else {
                                *status_msg = Some((true, "Đã cập nhật bệnh nhân".into()));
                                self.clear_patient_form();
                                self.refresh_table(db);
                            }
                        }
                        if ui.button("Hủy sửa").clicked() {
                            self.clear_patient_form();
                        }
                    } else {
                        if ui.button("➕ Thêm").clicked() {
                            let p = self.build_patient_from_form();
                            if p.stt.is_empty() || p.full_name.is_empty() {
                                *status_msg = Some((false, "Vui lòng nhập đủ STT và Họ tên".into()));
                            } else if let Err(e) = db.upsert_patient_by_stt(&p) {
                                *status_msg = Some((false, format!("Lỗi thêm bệnh nhân: {e}")));
                            } else {
                                *status_msg = Some((true, format!("Đã lưu bệnh nhân {}", p.stt)));
                                self.clear_patient_form();
                                self.refresh_table(db);
                            }
                        }

                        let has_sel = self.selected_id.is_some();
                        if ui.add_enabled(has_sel, egui::Button::new("✏ Sửa")).clicked() {
                            if let Some(sel_id) = self.selected_id {
                                if let Some(p) = self.patients.iter().find(|x| x.id == sel_id).cloned()
                                {
                                    self.form = PatientForm {
                                        editing_id: Some(p.id),
                                        stt: p.stt,
                                        scan_input: String::new(),
                                        full_name: p.full_name,
                                        dob: iso_to_display_date(&p.dob),
                                        gender: if p.gender == "2" { "2" } else { "1" }.to_string(),
                                        id_card: p.id_card,
                                        address: p.address,
                                        unit_name: p.unit_name,
                                        work_date: iso_to_display_date(&p.work_date),
                                        sample_taken: p.sample_taken,
                                    };
                                    self.edit_mode = true;
                                }
                            }
                        }

                        if ui.add_enabled(has_sel, egui::Button::new("🗑 Xóa")).clicked() {
                            if let Some(sel_id) = self.selected_id {
                                if let Err(e) = db.delete_patient(sel_id) {
                                    *status_msg = Some((false, format!("Lỗi xóa: {e}")));
                                } else {
                                    *status_msg = Some((true, "Đã xóa bệnh nhân".into()));
                                    self.selected_id = None;
                                    self.refresh_table(db);
                                }
                            }
                        }

                        if ui.button("📊 Xuất Excel").clicked() {
                            if let Some(path) = rfd::FileDialog::new()
                                .add_filter("Excel", &["xlsx"])
                                .set_file_name("DanhSachBenhNhan.xlsx")
                                .save_file()
                            {
                                match excel_io::export_patients_excel(&path, &self.patients, "") {
                                    Ok(_) => {
                                        *status_msg = Some((
                                            true,
                                            format!("Đã xuất Excel: {}", path.display()),
                                        ))
                                    }
                                    Err(e) => {
                                        *status_msg = Some((false, format!("Lỗi xuất Excel: {e}")))
                                    }
                                }
                            }
                        }
                    }
                });
            });

            cols[1].group(|ui| {
                ui.label(egui::RichText::new("Tìm kiếm").strong());
                ui.separator();

                egui::Grid::new("search_grid")
                    .num_columns(2)
                    .spacing([10.0, 8.0])
                    .show(ui, |ui| {
                        ui.label("Từ ngày:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.search_from_date)
                                .hint_text("dd/mm/yyyy")
                                .desired_width(180.0),
                        );
                        ui.end_row();

                        ui.label("Đến ngày:");
                        ui.add(
                            egui::TextEdit::singleline(&mut self.search_to_date)
                                .hint_text("dd/mm/yyyy")
                                .desired_width(180.0),
                        );
                        ui.end_row();

                        ui.label("Từ khóa:");
                        let q_resp = ui.add(
                            egui::TextEdit::singleline(&mut self.search_query)
                                .hint_text("STT, Họ tên, CCCD, Đơn vị...")
                                .desired_width(220.0),
                        );
                        if q_resp.has_focus() && ui.input(|i| i.key_pressed(egui::Key::Enter)) {
                            self.refresh_table(db);
                        }
                        ui.end_row();
                    });

                ui.add_space(8.0);
                ui.horizontal(|ui| {
                    if ui.button("🔍 Tìm kiếm").clicked() {
                        self.refresh_table(db);
                    }
                    if ui.button("🖨 In danh sách").clicked() {
                        *open_print_list = true;
                    }
                    ui.label(format!("Tổng: {} BN", self.patients.len()));
                });
            });
        });

        ui.add_space(6.0);

        ui.group(|ui| {
            ui.label(egui::RichText::new("Danh sách").strong());
            let avail_h = ui.available_height().max(180.0);
            TableBuilder::new(ui)
                .striped(true)
                .resizable(true)
                .max_scroll_height(avail_h)
                .column(Column::initial(75.0).at_least(60.0))
                .column(Column::initial(170.0).at_least(120.0))
                .column(Column::initial(90.0).at_least(75.0))
                .column(Column::initial(200.0).at_least(120.0))
                .column(Column::initial(65.0).at_least(50.0))
                .column(Column::initial(125.0).at_least(100.0))
                .column(Column::initial(130.0).at_least(90.0))
                .column(Column::initial(90.0).at_least(75.0))
                .column(Column::remainder().at_least(65.0))
                .header(22.0, |mut header| {
                    for h in [
                        "STT",
                        "Họ và tên",
                        "Năm sinh",
                        "Nơi cư trú",
                        "Giới tính",
                        "Số CCCD/Mã ĐD",
                        "Đơn vị",
                        "Ngày làm",
                        "Lấy mẫu",
                    ] {
                        header.col(|ui| {
                            ui.strong(h);
                        });
                    }
                })
                .body(|mut body| {
                    for p in &self.patients {
                        let is_selected = self.selected_id == Some(p.id);
                        body.row(22.0, |mut row| {
                            row.set_selected(is_selected);
                            let cells = [
                                p.stt.clone(),
                                p.full_name.clone(),
                                iso_to_display_date(&p.dob),
                                p.address.clone(),
                                gender_code_to_display(&p.gender).to_string(),
                                p.id_card.clone(),
                                p.unit_name.clone(),
                                iso_to_display_date(&p.work_date),
                                if p.sample_taken { "Có".into() } else { "Chưa".into() },
                            ];
                            for c in cells {
                                row.col(|ui| {
                                    if ui.selectable_label(is_selected, c).clicked() {
                                        self.selected_id = Some(p.id);
                                    }
                                });
                            }
                        });
                    }
                });
        });
    }

    fn handle_qr_scan(
        &mut self,
        raw: &str,
        db: &Database,
        config: &AppConfig,
        status_msg: &mut Option<(bool, String)>,
    ) {
        let data = match cccd_scanner::parse_cccd_qr(raw) {
            Ok(d) => d,
            Err(e) => {
                *status_msg = Some((false, format!("QR không hợp lệ: {e}")));
                if self.auto_barcode {
                    self.request_focus_scan = true;
                }
                return;
            }
        };

        self.apply_cccd(data);

        if self.auto_barcode {
            let unit_code = self.auto_unit_code.trim().to_string();
            if unit_code.len() != 3 || !unit_code.chars().all(|c| c.is_ascii_digit()) {
                *status_msg = Some((false, "Mã SID đơn vị phải gồm đúng 3 chữ số".into()));
                return;
            }
            let serial: u32 = match self.auto_start_serial.trim().parse() {
                Ok(n) => n,
                Err(_) => {
                    *status_msg = Some((false, "Số bắt đầu không hợp lệ".into()));
                    return;
                }
            };

            let patient_stt = format_patient_id(&unit_code, serial);
            self.form.stt = patient_stt.clone();
            let p = self.build_patient_from_form();

            if let Err(e) = db.upsert_patient_by_stt(&p) {
                *status_msg = Some((false, format!("Lỗi lưu bệnh nhân: {e}")));
                return;
            }

            let unit_sid = match db.upsert_unit(&unit_code, &self.form.unit_name, serial) {
                Ok(id) => id,
                Err(e) => {
                    *status_msg = Some((false, format!("Lỗi cập nhật đơn vị: {e}")));
                    return;
                }
            };

            let print_res = match config.print_mode {
                PrintMode::WindowsDirect => {
                    let jobs: Vec<LabelPrintJob> = (1..=self.auto_tube_count)
                        .map(|t| LabelPrintJob {
                            full_code: patient_stt.clone(),
                            patient_name: p.full_name.clone(),
                            tube_index: t,
                            tube_total: self.auto_tube_count,
                        })
                        .collect();
                    windows_printer::print_labels_direct(config, &jobs)
                }
                PrintMode::BarTender => {
                    let csv_path =
                        path_service::temp_csv_dir().join(format!("auto_{}.csv", patient_stt));
                    if let Err(e) = btw_generator::write_barcode_csv(
                        &csv_path,
                        &unit_code,
                        &[serial],
                        self.auto_tube_count,
                    ) {
                        Err(e)
                    } else {
                        let tpl = std::path::PathBuf::from(&config.template_btw_path);
                        bartender_printer::print_btw(&config.bartender_exe_path, &tpl, &csv_path)
                    }
                }
            };

            let _ = db.record_print_history(unit_sid, 1, serial, serial, self.auto_tube_count);

            self.auto_start_serial = (serial + 1).to_string();
            self.clear_patient_form();
            self.refresh_table(db);

            match print_res {
                Ok(_) => {
                    *status_msg = Some((
                        true,
                        format!(
                            "Đã lưu & in {} tem cho mã {} (tiếp theo: {})",
                            self.auto_tube_count, patient_stt, self.auto_start_serial
                        ),
                    ));
                }
                Err(e) => {
                    *status_msg = Some((
                        false,
                        format!("Đã lưu BN {} nhưng lỗi in: {e}", patient_stt),
                    ));
                }
            }
        } else if !self.form.stt.trim().is_empty() {
            let p = self.build_patient_from_form();
            if let Err(e) = db.upsert_patient_by_stt(&p) {
                *status_msg = Some((false, format!("Lỗi lưu bệnh nhân: {e}")));
            } else {
                *status_msg = Some((true, format!("Đã quét & lưu bệnh nhân {}", p.stt)));
                self.refresh_table(db);
            }
        } else {
            *status_msg = Some((true, "Đã điền thông tin từ QR CCCD".into()));
            self.request_focus_stt = true;
        }
    }
}
