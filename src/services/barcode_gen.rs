use barcoders::sym::code128::Code128;
use eframe::egui::ColorImage;

/// Sinh ảnh preview Code128 từ chuỗi mã (ví dụ "100430")
pub fn generate_code128_preview(code: &str, bar_height: usize) -> Option<ColorImage> {
    let trimmed = code.trim();
    if trimmed.is_empty() {
        return None;
    }
    let encoded_input = format!("\u{0181}{}", trimmed);
    let barcode = Code128::new(encoded_input).ok()?;
    let bits = barcode.encode();
    if bits.is_empty() {
        return None;
    }

    let scale_x = 2usize;
    let quiet_zone = 10usize;
    let width = bits.len() * scale_x + quiet_zone * 2;
    let height = bar_height.max(32);

    let mut pixels = vec![255u8; width * height * 4];
    for y in 0..height {
        for (i, &bit) in bits.iter().enumerate() {
            let color = if bit == 1 { 0u8 } else { 255u8 };
            for sx in 0..scale_x {
                let x = quiet_zone + i * scale_x + sx;
                let idx = (y * width + x) * 4;
                pixels[idx] = color;
                pixels[idx + 1] = color;
                pixels[idx + 2] = color;
                pixels[idx + 3] = 255;
            }
        }
    }

    Some(ColorImage::from_rgba_unmultiplied([width, height], &pixels))
}
