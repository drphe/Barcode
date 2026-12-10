use crate::db::Database;
use crate::models::config::AppConfig;
use crate::services::{excel_io, path_service};
use crate::ui::barcode_dialog::BarcodeDialog;
use crate::ui::patient_center::PatientCenterState;
use crate::ui::print_dialog::PrintListDialog;
use crate::ui::settings_dialog::SettingsDialog;
use crate::ui::unit_list::UnitListWindow;
use eframe::egui;

pub struct BarcodeApp {
    db: Database,
    config: AppConfig,
    patient_center: PatientCenterState,
    unit_list: UnitListWindow,
    barcode_dialog: BarcodeDialog,
    print_dialog: PrintListDialog,
    settings_dialog: SettingsDialog,
    status_msg: Option<(bool, String)>,
}

impl BarcodeApp {
    pub fn new(_cc: &eframe::CreationContext<'_>) -> Self {
        let db = Database::open(&path_service::db_path()).expect("Không thể mở SQLite DB");
        let config = path_service::load_config();
        let patient_center = PatientCenterState::new(&db, config.default_tube_count);
        let mut barcode_dialog = BarcodeDialog::default();
        barcode_dialog.tube_count = config.default_tube_count.clamp(1, 5);

        Self {
            db,
            config,
            patient_center,
            unit_list: UnitListWindow::default(),
            barcode_dialog,
            print_dialog: PrintListDialog::default(),
            settings_dialog: SettingsDialog::default(),
            status_msg: None,
        }
    }
}

impl eframe::App for BarcodeApp {
    fn update(&mut self, ctx: &egui::Context, _frame: &mut eframe::Frame) {
        egui::TopBottomPanel::top("top_menu_bar").show(ctx, |ui| {
            egui::menu::bar(ui, |ui| {
                ui.menu_button("File", |ui| {
                    if ui.button("Cài đặt máy in...").clicked() {
                        self.settings_dialog.refresh_printers();
                        self.settings_dialog.open = true;
                        ui.close_menu();
                    }
                    if ui.button("Thoát").clicked() {
                        ctx.send_viewport_cmd(egui::ViewportCommand::Close);
                    }
                });

                ui.menu_button("File Excel", |ui| {
                    if ui.button("Nhập DS").clicked() {
                        if let Some(path) = rfd::FileDialog::new()
                            .add_filter("Excel", &["xlsx", "xls"])
                            .pick_file()
                        {
                            match excel_io::import_patients_excel(&path) {
                                Ok(list) => {
                                    let mut count = 0usize;
                                    for p in &list {
                                        if self.db.upsert_patient_by_stt(p).is_ok() {
                                            count += 1;
                                        }
                                    }
                                    self.patient_center.refresh_table(&self.db);
                                    self.status_msg = Some((
                                        true,
                                        format!("Đã nhập {} bệnh nhân từ Excel", count),
                                    ));
                                }
                                Err(e) => {
                                    self.status_msg =
                                        Some((false, format!("Lỗi nhập Excel: {e}")));
                                }
                            }
                        }
                        ui.close_menu();
                    }
                    if ui.button("Load DS (Xuất Excel)").clicked() {
                        if let Some(path) = rfd::FileDialog::new()
                            .add_filter("Excel", &["xlsx"])
                            .set_file_name("DanhSachBenhNhan.xlsx")
                            .save_file()
                        {
                            match excel_io::export_patients_excel(
                                &path,
                                &self.patient_center.patients,
                                "",
                            ) {
                                Ok(_) => {
                                    self.status_msg = Some((
                                        true,
                                        format!("Đã xuất Excel: {}", path.display()),
                                    ));
                                }
                                Err(e) => {
                                    self.status_msg =
                                        Some((false, format!("Lỗi xuất Excel: {e}")));
                                }
                            }
                        }
                        ui.close_menu();
                    }
                });

                ui.menu_button("BarCode", |ui| {
                    if ui.button("Tạo Barcode (Quản lý Đơn vị)").clicked() {
                        self.unit_list.reload(&self.db);
                        self.unit_list.open = true;
                        ui.close_menu();
                    }
                    if ui.button("In Barcode").clicked() {
                        self.barcode_dialog.tube_count = self.config.default_tube_count.clamp(1, 5);
                        self.barcode_dialog.reload_recent(&self.db);
                        self.barcode_dialog.open = true;
                        ui.close_menu();
                    }
                    if ui.button("In Danh sách").clicked() {
                        self.print_dialog.open = true;
                        ui.close_menu();
                    }
                });
            });
        });

        if let Some((ok, msg)) = &self.status_msg {
            egui::TopBottomPanel::bottom("status_bar").show(ctx, |ui| {
                let color = if *ok {
                    egui::Color32::DARK_GREEN
                } else {
                    egui::Color32::RED
                };
                ui.colored_label(color, msg);
            });
        }

        egui::CentralPanel::default()
            .frame(egui::Frame::central_panel(&ctx.style()).fill(egui::Color32::from_rgb(205, 205, 245)))
            .show(ctx, |ui| {
                ui.vertical_centered(|ui| {
                    ui.add_space(4.0);
                    ui.label(
                        egui::RichText::new("KHOA XÉT NGHIỆM - VIỆN Y HỌC HẢI QUÂN")
                            .size(26.0)
                            .strong()
                            .color(egui::Color32::from_rgb(190, 60, 10)),
                    );
                    ui.add_space(6.0);
                });

                let mut open_print = false;
                self.patient_center.show(
                    ui,
                    &self.db,
                    &self.config,
                    &mut self.status_msg,
                    &mut open_print,
                );
                if open_print {
                    self.print_dialog.open = true;
                }
            });

        self.unit_list.show(ctx, &self.db, &mut self.status_msg);
        self.barcode_dialog
            .show(ctx, &self.db, &self.config, &mut self.status_msg);
        self.print_dialog.show(
            ctx,
            &self.patient_center.patients,
            self.config.prefix_length,
            &mut self.status_msg,
        );
        self.settings_dialog
            .show(ctx, &mut self.config, &mut self.status_msg);
    }
}
