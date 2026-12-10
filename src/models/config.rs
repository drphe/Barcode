use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub enum PrintMode {
    WindowsDirect,
    BarTender,
}

impl Default for PrintMode {
    fn default() -> Self {
        Self::WindowsDirect
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(default)]
pub struct AppConfig {
    pub print_mode: PrintMode,
    pub windows_printer_name: String,
    pub label_width_mm: f32,
    pub label_height_mm: f32,
    pub print_patient_name: bool,
    pub bartender_exe_path: String,
    pub template_btw_path: String,
    pub default_tube_count: u32,
    pub prefix_length: usize,
}

impl Default for AppConfig {
    fn default() -> Self {
        Self {
            print_mode: PrintMode::WindowsDirect,
            windows_printer_name: String::new(), // rỗng = máy in mặc định Windows
            label_width_mm: 50.0,
            label_height_mm: 25.0,
            print_patient_name: true,
            bartender_exe_path: r"C:\Program Files\Seagull\BarTender Suite\bartend.exe".to_string(),
            template_btw_path: String::new(),
            default_tube_count: 4,
            prefix_length: 3,
        }
    }
}
