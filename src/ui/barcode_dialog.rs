use crate::db::Database;
use crate::models::config::{AppConfig, PrintMode};
use crate::models::unit::Unit;
use crate::services::windows_printer::LabelPrintJob;
use crate::services::{
    barcode_gen, bartender_printer, btw_generator, path_service, windows_printer,
};
use crate::utils::format_patient_id;
use eframe::egui;

pub struct BarcodeDialog {
    pub open: bool,
    pub unit_code: String,
    pub unit_name: String,
    pub quantity: String,
    pub start_serial: String,
    pub tube_count: u32,
    pub search: String,
    pub recent_units: Vec<Unit>,
    preview_texture: Option<(String, egui::TextureHandle)>,
}

impl Default for BarcodeDialog {
    fn default() -> Self {
        Self {
            open: false,
            unit_code: "100".to_string(),
            unit_name: String::new(),
            quantity: "10".to_string(),
            start_serial: "1".to_string(),
            tube_count: 4,
            search: String::new(),
            recent_units: Vec::new(),
            preview_texture: None,
        }
    }
}

impl BarcodeDialog {
    pub fn reload_recent(&mut self, db: &Database) {
        if self.search.trim().is_empty() {
            if let Ok(list) = db.list_recent_units(10) {
                self.recent_units = list;
            }
        } else if let Ok(list) = db.list_units(&self.search) {
            self.recent_units = list.into_iter().take(10).collect();
        }
    }

    pub fn show(
        &mut self,
        ctx: &egui::Context,
        db: &Database,
        config: &AppConfig,
        status_msg: &mut Option<(bool, String)>,
    ) {
        if !self.open {
            return;
        }
        let mut open = self.open;
        egui::Window::new("In Barcode")
            .open(&mut open)
            .default_width(660.0)
            .show(ctx, |ui| {
                ui.columns(2, |cols| {
                    cols[0].group(|ui| {
                        egui::Grid::new("barcode_dlg_grid")
                            .num_columns(2)
                            .spacing([8.0, 6.0])
                            .show(ui, |ui| {
                                ui.label("Mã đơn vị (3 số):");
                                let code_r = ui.text_edit_singleline(&mut self.unit_code);
                                if code_r.changed() && self.unit_code.trim().len() == 3 {
                                    if let Ok(Some(u)) = db.get_unit_by_code(&self.unit_code) {
                                        self.unit_name = u.name;
                                        self.start_serial = (u.last_serial + 1).to_string();
                                    }
                                }
                                ui.end_row();

                                ui.label("Tên đơn vị:");
                                ui.text_edit_singleline(&mut self.unit_name);
                                ui.end_row();

                                ui.label("Số lượng:");
                                ui.text_edit_singleline(&mut self.quantity);
                                ui.end_row();

                                ui.label("Số bắt đầu (serial):");
                                ui.text_edit_singleline(&mut self.start_serial);
                                ui.end_row();

                                let start_n: u32 = self.start_serial.trim().parse().unwrap_or(1);
                                let qty_n: u32 = self.quantity.trim().parse().unwrap_or(1).max(1);
                                let end_n = start_n.saturating_add(qty_n.saturating_sub(1));

                                ui.label("Số kết thúc (auto):");
                                ui.label(format!(
                                    "{} (Mã: {} .. {})",
                                    end_n,
                                    format_patient_id(&self.unit_code, start_n),
                                    format_patient_id(&self.unit_code, end_n)
                                ));
                                ui.end_row();

                                ui.label("Số ống (1-5):");
                                egui::ComboBox::from_id_salt("dlg_tube_count")
                                    .selected_text(format!("{}", self.tube_count))
                                    .show_ui(ui, |ui| {
                                        for t in 1..=5 {
                                            ui.selectable_value(&mut self.tube_count, t, format!("{}", t));
                                        }
                                    });
                                ui.end_row();
                            });

                        ui.add_space(6.0);
                        let start_n: u32 = self.start_serial.trim().parse().unwrap_or(1);
                        let sample_code = format_patient_id(&self.unit_code, start_n);
                        let need_regen = self
                            .preview_texture
                            .as_ref()
                            .map(|(c, _)| c != &sample_code)
                            .unwrap_or(true);
                        if need_regen {
                            if let Some(img) = barcode_gen::generate_code128_preview(&sample_code, 48) {
                                let tex = ctx.load_texture(
                                    "barcode_preview",
                                    img,
                                    egui::TextureOptions::NEAREST,
                                );
                                self.preview_texture = Some((sample_code.clone(), tex));
                            }
                        }
                        if let Some((_, tex)) = &self.preview_texture {
                            ui.image((tex.id(), tex.size_vec2()));
                            ui.label(egui::RichText::new(sample_code).monospace());
                        }

                        ui.add_space(8.0);
                        if ui.button("🖨 IN BARCODE").clicked() {
                            let code = self.unit_code.trim().to_string();
                            let qty: u32 = self.quantity.trim().parse().unwrap_or(0);
                            let start: u32 = self.start_serial.trim().parse().unwrap_or(0);
                            if code.len() != 3 || !code.chars().all(|c| c.is_ascii_digit()) {
                                *status_msg = Some((false, "Mã đơn vị phải gồm 3 chữ số".into()));
                            } else if qty == 0 {
                                *status_msg = Some((false, "Số lượng phải > 0".into()));
                            } else {
                                let end = start + qty - 1;
                                let serials: Vec<u32> = (start..=end).collect();

                                match db.upsert_unit(&code, &self.unit_name, end) {
                                    Ok(sid) => {
                                        let print_res = match config.print_mode {
                                            PrintMode::WindowsDirect => {
                                                let mut jobs = Vec::new();
                                                for s in &serials {
                                                    let full = format_patient_id(&code, *s);
                                                    for t in 1..=self.tube_count {
                                                        jobs.push(LabelPrintJob {
                                                            full_code: full.clone(),
                                                            patient_name: self.unit_name.clone(),
                                                            tube_index: t,
                                                            tube_total: self.tube_count,
                                                        });
                                                    }
                                                }
                                                windows_printer::print_labels_direct(config, &jobs)
                                            }
                                            PrintMode::BarTender => {
                                                let csv_path = path_service::temp_csv_dir()
                                                    .join(format!("batch_{}_{}_{}.csv", code, start, end));
                                                if let Err(e) = btw_generator::write_barcode_csv(
                                                    &csv_path,
                                                    &code,
                                                    &serials,
                                                    self.tube_count,
                                                ) {
                                                    Err(e)
                                                } else {
                                                    let tpl = std::path::PathBuf::from(
                                                        &config.template_btw_path,
                                                    );
                                                    bartender_printer::print_btw(
                                                        &config.bartender_exe_path,
                                                        &tpl,
                                                        &csv_path,
                                                    )
                                                }
                                            }
                                        };

                                        let _ = db.record_print_history(
                                            sid,
                                            qty,
                                            start,
                                            end,
                                            self.tube_count,
                                        );

                                        match print_res {
                                            Ok(_) => {
                                                *status_msg = Some((
                                                    true,
                                                    format!("Đã in {} mã ({}-{})", qty, start, end),
                                                ));
                                            }
                                            Err(e) => {
                                                *status_msg = Some((false, format!("{e}")));
                                            }
                                        }
                                        self.reload_recent(db);
                                    }
                                    Err(e) => {
                                        *status_msg = Some((false, format!("Lỗi DB: {e}")));
                                    }
                                }
                            }
                        }
                    });

                    cols[1].group(|ui| {
                        ui.label(egui::RichText::new("10 đơn vị gần đây").strong());
                        ui.horizontal(|ui| {
                            ui.label("Tìm:");
                            if ui.text_edit_singleline(&mut self.search).changed() {
                                self.reload_recent(db);
                            }
                        });
                        ui.separator();
                        egui::ScrollArea::vertical().max_height(240.0).show(ui, |ui| {
                            for u in &self.recent_units {
                                let label = format!(
                                    "[{}] {} (Serial: {})",
                                    u.code, u.name, u.last_serial
                                );
                                if ui.selectable_label(false, label).clicked() {
                                    self.unit_code = u.code.clone();
                                    self.unit_name = u.name.clone();
                                    self.start_serial = (u.last_serial + 1).to_string();
                                }
                            }
                        });
                    });
                });
            });
        self.open = open;
    }
}
