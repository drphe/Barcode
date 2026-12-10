use crate::db::Database;
use crate::models::unit::Unit;
use eframe::egui;
use egui_extras::{Column, TableBuilder};

pub struct UnitListWindow {
    pub open: bool,
    pub search: String,
    pub units: Vec<Unit>,
    pub selected_sid: Option<i64>,
    pub code_input: String,
    pub name_input: String,
    pub serial_input: String,
}

impl Default for UnitListWindow {
    fn default() -> Self {
        Self {
            open: false,
            search: String::new(),
            units: Vec::new(),
            selected_sid: None,
            code_input: String::new(),
            name_input: String::new(),
            serial_input: "0".to_string(),
        }
    }
}

impl UnitListWindow {
    pub fn reload(&mut self, db: &Database) {
        if let Ok(list) = db.list_units(&self.search) {
            self.units = list;
        }
    }

    pub fn show(
        &mut self,
        ctx: &egui::Context,
        db: &Database,
        status_msg: &mut Option<(bool, String)>,
    ) {
        if !self.open {
            return;
        }
        let mut open = self.open;
        egui::Window::new("Quản lý Mã đơn vị")
            .open(&mut open)
            .default_width(680.0)
            .show(ctx, |ui| {
                ui.horizontal(|ui| {
                    ui.label("Tìm kiếm:");
                    if ui.text_edit_singleline(&mut self.search).changed() {
                        self.reload(db);
                    }
                    if ui.button("Làm mới").clicked() {
                        self.reload(db);
                    }
                });
                ui.separator();

                ui.horizontal(|ui| {
                    ui.label("Mã (3 số):");
                    ui.add(egui::TextEdit::singleline(&mut self.code_input).desired_width(60.0));
                    ui.label("Tên đơn vị:");
                    ui.add(egui::TextEdit::singleline(&mut self.name_input).desired_width(180.0));
                    ui.label("Last Serial:");
                    ui.add(egui::TextEdit::singleline(&mut self.serial_input).desired_width(60.0));

                    if ui.button("Lưu / Thêm").clicked() {
                        let code = self.code_input.trim();
                        if code.len() != 3 || !code.chars().all(|c| c.is_ascii_digit()) {
                            *status_msg = Some((false, "Mã đơn vị phải gồm 3 chữ số".into()));
                        } else {
                            let serial: u32 = self.serial_input.trim().parse().unwrap_or(0);
                            let res = if let Some(sid) = self.selected_sid {
                                db.update_unit(sid, code, &self.name_input, serial)
                            } else {
                                db.upsert_unit(code, &self.name_input, serial).map(|_| ())
                            };
                            match res {
                                Ok(_) => {
                                    *status_msg = Some((true, "Đã lưu đơn vị".into()));
                                    self.selected_sid = None;
                                    self.code_input.clear();
                                    self.name_input.clear();
                                    self.serial_input = "0".into();
                                    self.reload(db);
                                }
                                Err(e) => *status_msg = Some((false, format!("Lỗi: {e}"))),
                            }
                        }
                    }

                    if let Some(sid) = self.selected_sid {
                        if ui.button("Xóa").clicked() {
                            if let Err(e) = db.delete_unit(sid) {
                                *status_msg = Some((false, format!("Lỗi xóa: {e}")));
                            } else {
                                self.selected_sid = None;
                                self.reload(db);
                            }
                        }
                    }
                });

                ui.add_space(6.0);
                TableBuilder::new(ui)
                    .striped(true)
                    .max_scroll_height(300.0)
                    .column(Column::initial(45.0))
                    .column(Column::initial(65.0))
                    .column(Column::initial(200.0))
                    .column(Column::initial(80.0))
                    .column(Column::initial(130.0))
                    .column(Column::remainder())
                    .header(20.0, |mut h| {
                        for t in ["SID", "Mã", "Tên đơn vị", "Last Serial", "Ngày tạo", "Lần in cuối"]
                        {
                            h.col(|ui| {
                                ui.strong(t);
                            });
                        }
                    })
                    .body(|mut body| {
                        for u in &self.units {
                            let sel = self.selected_sid == Some(u.sid);
                            body.row(20.0, |mut row| {
                                row.set_selected(sel);
                                let vals = [
                                    u.sid.to_string(),
                                    u.code.clone(),
                                    u.name.clone(),
                                    u.last_serial.to_string(),
                                    u.created_at.clone(),
                                    u.last_printed_at.clone().unwrap_or_default(),
                                ];
                                for v in vals {
                                    row.col(|ui| {
                                        if ui.selectable_label(sel, v).clicked() {
                                            self.selected_sid = Some(u.sid);
                                            self.code_input = u.code.clone();
                                            self.name_input = u.name.clone();
                                            self.serial_input = u.last_serial.to_string();
                                        }
                                    });
                                }
                            });
                        }
                    });
            });
        self.open = open;
    }
}
