use anyhow::{bail, Result};
use std::path::{Path, PathBuf};

pub fn find_bartender_exe(configured: &str) -> Option<PathBuf> {
    let trimmed = configured.trim();
    if !trimmed.is_empty() {
        let p = PathBuf::from(trimmed);
        if p.exists() {
            return Some(p);
        }
    }
    let candidates = [
        r"C:\Program Files\Seagull\BarTender Suite\bartend.exe",
        r"C:\Program Files (x86)\Seagull\BarTender Suite\bartend.exe",
        r"C:\Program Files\Seagull\BarTender 2022\bartend.exe",
        r"C:\Program Files\Seagull\BarTender 2021\bartend.exe",
        r"C:\Program Files\Seagull\BarTender 2019\bartend.exe",
    ];
    for c in candidates {
        let p = PathBuf::from(c);
        if p.exists() {
            return Some(p);
        }
    }
    None
}

#[cfg(target_os = "windows")]
pub fn print_btw(bartender_exe: &str, template: &Path, csv: &Path) -> Result<()> {
    let exe = match find_bartender_exe(bartender_exe) {
        Some(p) => p,
        None => bail!(
            "Không tìm thấy bartend.exe. Đã xuất CSV tại: {}",
            csv.display()
        ),
    };
    if !template.exists() {
        bail!(
            "Không tìm thấy file mẫu .btw tại {}. Đã xuất CSV tại: {}",
            template.display(),
            csv.display()
        );
    }

    let status = std::process::Command::new(exe)
        .arg(format!("/F={}", template.display()))
        .arg(format!("/D={}", csv.display()))
        .arg("/P")
        .arg("/X")
        .status()?;

    if !status.success() {
        bail!("BarTender thoát với mã lỗi: {:?}", status.code());
    }
    Ok(())
}

#[cfg(not(target_os = "windows"))]
pub fn print_btw(_bartender_exe: &str, template: &Path, csv: &Path) -> Result<()> {
    bail!(
        "In BarTender (.btw) chỉ hỗ trợ trên Windows. File CSV đã được tạo tại: {} (template: {})",
        csv.display(),
        template.display()
    )
}
