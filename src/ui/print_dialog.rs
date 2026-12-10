use crate::models::patient::Patient;
use crate::services::{excel_io, print_service};
use eframe::egui;

pub struct PrintListDialog {
    pub open: bool,
    pub group_by_prefix: bool,
    pub export_pdf: bool,
}

impl Default for PrintListDialog {
    fn default() -> Self {
        Self {
            open: false,
            group_by_prefix: true,
            export_pdf: true,
        }
    }
}

impl PrintListDialog {
    pub fn show(
        &mut self,
        ctx: &egui::Context,
        patients: &[Patient],
        prefix_len: usize,
        status_msg: &mut Option<(bool, String)>,
    ) {
        if !self.open {
            return;
        }
        let mut open = self.open;
        let prefixes = print_service::collect_prefixes(patients, prefix_len);

        egui::Window::new("In danh sách bệnh nhân")
            .open(&mut open)
            .default_width(420.0)
            .show(ctx, |ui| {
                ui.label(format!("Số bệnh nhân đang lọc: {}", patients.len()));
                ui.label(format!(
                    "Các đầu mã ({} ký tự): {}",
                    prefix_len,
                    if prefixes.is_empty() {
                        "(Không có)".into()
                    } else {
                        prefixes.join(", ")
                    }
                ));
                ui.separator();

                ui.radio_value(&mut self.group_by_prefix, false, "In gộp chung 1 danh sách");
                ui.radio_value(
                    &mut self.group_by_prefix,
                    true,
                    "In tách theo từng đầu mã (mỗi đầu mã 1 trang)",
                );
                ui.separator();

                ui.radio_value(&mut self.export_pdf, true, "Xuất file PDF (BẢN IN)");
                ui.radio_value(&mut self.export_pdf, false, "Xuất file Excel (DATA + BẢN IN)");
                ui.add_space(8.0);

                if ui.button("📄 Xuất file").clicked() {
                    if self.export_pdf {
                        if let Some(path) = rfd::FileDialog::new()
                            .add_filter("PDF", &["pdf"])
                            .set_file_name("BanInDanhSach.pdf")
                            .save_file()
                        {
                            match print_service::export_print_pdf(
                                &path,
                                patients,
                                self.group_by_prefix,
                                prefix_len,
                            ) {
                                Ok(_) => {
                                    *status_msg =
                                        Some((true, format!("Đã xuất PDF: {}", path.display())));
                                }
                                Err(e) => {
                                    *status_msg = Some((false, format!("Lỗi xuất PDF: {e}")));
                                }
                            }
                        }
                    } else if let Some(path) = rfd::FileDialog::new()
                        .add_filter("Excel", &["xlsx"])
                        .set_file_name("BanInDanhSach.xlsx")
                        .save_file()
                    {
                        match excel_io::export_patients_excel(&path, patients, "") {
                            Ok(_) => {
                                *status_msg =
                                    Some((true, format!("Đã xuất Excel: {}", path.display())));
                            }
                            Err(e) => {
                                *status_msg = Some((false, format!("Lỗi xuất Excel: {e}")));
                            }
                        }
                    }
                }
            });
        self.open = open;
    }
}
