use crate::models::config::{AppConfig, PrintMode};
use crate::services::{path_service, windows_printer};
use eframe::egui;

#[derive(Default)]
pub struct SettingsDialog {
    pub open: bool,
    pub available_printers: Vec<String>,
}

impl SettingsDialog {
    pub fn refresh_printers(&mut self) {
        self.available_printers = windows_printer::list_windows_printers();
    }

    pub fn show(
        &mut self,
        ctx: &egui::Context,
        config: &mut AppConfig,
        status_msg: &mut Option<(bool, String)>,
    ) {
        if !self.open {
            return;
        }
        let mut open = self.open;
        egui::Window::new("Cài đặt Máy in & Hệ thống")
            .open(&mut open)
            .default_width(540.0)
            .show(ctx, |ui| {
                ui.label(egui::RichText::new("Chế độ in tem barcode").strong());
                ui.radio_value(
                    &mut config.print_mode,
                    PrintMode::WindowsDirect,
                    "In trực tiếp máy in Windows (Không cần cài BarTender)",
                );
                ui.radio_value(
                    &mut config.print_mode,
                    PrintMode::BarTender,
                    "Dùng BarTender (.btw + bartend.exe)",
                );
                ui.separator();

                if config.print_mode == PrintMode::WindowsDirect {
                    egui::Grid::new("win_print_grid")
                        .num_columns(3)
                        .spacing([8.0, 8.0])
                        .show(ui, |ui| {
                            ui.label("Máy in Windows:");
                            egui::ComboBox::from_id_salt("win_printer_combo")
                                .width(260.0)
                                .selected_text(if config.windows_printer_name.trim().is_empty() {
                                    "(Máy in mặc định Windows)"
                                } else {
                                    &config.windows_printer_name
                                })
                                .show_ui(ui, |ui| {
                                    ui.selectable_value(
                                        &mut config.windows_printer_name,
                                        String::new(),
                                        "(Máy in mặc định Windows)",
                                    );
                                    for p in &self.available_printers {
                                        ui.selectable_value(
                                            &mut config.windows_printer_name,
                                            p.clone(),
                                            p,
                                        );
                                    }
                                });
                            if ui.button("Quét lại").clicked() {
                                self.refresh_printers();
                            }
                            ui.end_row();

                            ui.label("Khổ tem rộng (mm):");
                            ui.add(egui::DragValue::new(&mut config.label_width_mm).range(20.0..=110.0).speed(0.5));
                            ui.label("");
                            ui.end_row();

                            ui.label("Khổ tem cao (mm):");
                            ui.add(egui::DragValue::new(&mut config.label_height_mm).range(12.0..=80.0).speed(0.5));
                            ui.label("");
                            ui.end_row();

                            ui.label("Nội dung tem:");
                            ui.checkbox(&mut config.print_patient_name, "In tên bệnh nhân lên tem");
                            ui.label("");
                            ui.end_row();
                        });
                } else {
                    egui::Grid::new("bartender_grid")
                        .num_columns(3)
                        .spacing([8.0, 8.0])
                        .show(ui, |ui| {
                            ui.label("Đường dẫn bartend.exe:");
                            ui.add(
                                egui::TextEdit::singleline(&mut config.bartender_exe_path)
                                    .desired_width(280.0),
                            );
                            if ui.button("Chọn...").clicked() {
                                if let Some(p) = rfd::FileDialog::new()
                                    .add_filter("Executable", &["exe"])
                                    .pick_file()
                                {
                                    config.bartender_exe_path = p.to_string_lossy().to_string();
                                }
                            }
                            ui.end_row();

                            ui.label("File mẫu .btw:");
                            ui.add(
                                egui::TextEdit::singleline(&mut config.template_btw_path)
                                    .desired_width(280.0),
                            );
                            if ui.button("Chọn...").clicked() {
                                if let Some(p) = rfd::FileDialog::new()
                                    .add_filter("BarTender", &["btw"])
                                    .pick_file()
                                {
                                    config.template_btw_path = p.to_string_lossy().to_string();
                                }
                            }
                            ui.end_row();
                        });
                }

                ui.separator();
                egui::Grid::new("common_cfg_grid")
                    .num_columns(2)
                    .spacing([8.0, 8.0])
                    .show(ui, |ui| {
                        ui.label("Số ống mặc định (1-5):");
                        ui.add(egui::Slider::new(&mut config.default_tube_count, 1..=5));
                        ui.end_row();

                        ui.label("Độ dài đầu mã (group):");
                        ui.add(egui::Slider::new(&mut config.prefix_length, 2..=4));
                        ui.end_row();
                    });

                ui.add_space(8.0);
                if ui.button("💾 Lưu cài đặt").clicked() {
                    match path_service::save_config(config) {
                        Ok(_) => *status_msg = Some((true, "Đã lưu cấu hình".into())),
                        Err(e) => *status_msg = Some((false, format!("Lỗi lưu cấu hình: {e}"))),
                    }
                }
            });
        self.open = open;
    }
}
