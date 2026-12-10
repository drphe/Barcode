use crate::models::config::AppConfig;
use anyhow::Result;
use directories::ProjectDirs;
use std::path::PathBuf;

pub fn app_data_dir() -> PathBuf {
    if let Some(proj) = ProjectDirs::from("vn", "VienYHocHaiQuan", "BarcodeManager") {
        proj.data_local_dir().to_path_buf()
    } else {
        PathBuf::from(".")
    }
}

pub fn db_path() -> PathBuf {
    app_data_dir().join("data.db")
}

pub fn config_path() -> PathBuf {
    app_data_dir().join("config.json")
}

pub fn temp_csv_dir() -> PathBuf {
    let dir = app_data_dir().join("print_jobs");
    let _ = std::fs::create_dir_all(&dir);
    dir
}

pub fn default_template_btw_path() -> PathBuf {
    if let Ok(exe) = std::env::current_exe() {
        if let Some(dir) = exe.parent() {
            let candidate = dir.join("assets").join("templates").join("label_template.btw");
            if candidate.exists() {
                return candidate;
            }
        }
    }
    PathBuf::from("assets/templates/label_template.btw")
}

pub fn load_config() -> AppConfig {
    let path = config_path();
    if let Ok(content) = std::fs::read_to_string(&path) {
        if let Ok(mut cfg) = serde_json::from_str::<AppConfig>(&content) {
            if cfg.template_btw_path.trim().is_empty() {
                cfg.template_btw_path = default_template_btw_path().to_string_lossy().to_string();
            }
            return cfg;
        }
    }
    let mut cfg = AppConfig::default();
    cfg.template_btw_path = default_template_btw_path().to_string_lossy().to_string();
    cfg
}

pub fn save_config(cfg: &AppConfig) -> Result<()> {
    let path = config_path();
    if let Some(parent) = path.parent() {
        std::fs::create_dir_all(parent)?;
    }
    let json = serde_json::to_string_pretty(cfg)?;
    std::fs::write(path, json)?;
    Ok(())
}
