use crate::utils::format_patient_id;
use anyhow::Result;
use std::io::Write;
use std::path::Path;

/// Sinh file CSV nguồn cho BarTender template (.btw).
/// Mỗi dòng: unit_code,serial,full_code,tube_index
pub fn write_barcode_csv(
    path: &Path,
    unit_code: &str,
    serials: &[u32],
    tube_count: u32,
) -> Result<()> {
    if let Some(parent) = path.parent() {
        std::fs::create_dir_all(parent)?;
    }
    let mut file = std::fs::File::create(path)?;
    file.write_all(&[0xEF, 0xBB, 0xBF])?;
    writeln!(file, "unit_code,serial,full_code,tube_index")?;

    let tubes = tube_count.clamp(1, 5);
    for &serial in serials {
        let full_code = format_patient_id(unit_code, serial);
        for tube in 1..=tubes {
            writeln!(file, "{},{},{},{}", unit_code.trim(), serial, full_code, tube)?;
        }
    }
    Ok(())
}
