use crate::models::config::AppConfig;
use anyhow::Result;

#[derive(Debug, Clone)]
pub struct LabelPrintJob {
    pub full_code: String,
    pub patient_name: String,
    pub tube_index: u32,
    pub tube_total: u32,
}

/// Liệt kê các máy in đang cài trên Windows (dùng cho ô chọn máy in trong Cài đặt)
#[cfg(target_os = "windows")]
pub fn list_windows_printers() -> Vec<String> {
    use windows_sys::Win32::Graphics::Printing::{
        EnumPrintersW, PRINTER_ENUM_CONNECTIONS, PRINTER_ENUM_LOCAL, PRINTER_INFO_2W,
    };

    let flags = PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS;
    let mut needed: u32 = 0;
    let mut returned: u32 = 0;
    unsafe {
        EnumPrintersW(
            flags,
            std::ptr::null_mut(),
            2,
            std::ptr::null_mut(),
            0,
            &mut needed,
            &mut returned,
        );
    }
    if needed == 0 {
        return Vec::new();
    }
    let mut buf = vec![0u8; needed as usize];
    let ok = unsafe {
        EnumPrintersW(
            flags,
            std::ptr::null_mut(),
            2,
            buf.as_mut_ptr(),
            needed,
            &mut needed,
            &mut returned,
        )
    };
    if ok == 0 {
        return Vec::new();
    }
    let infos = unsafe {
        std::slice::from_raw_parts(buf.as_ptr() as *const PRINTER_INFO_2W, returned as usize)
    };
    let mut names = Vec::new();
    for info in infos {
        if !info.pPrinterName.is_null() {
            let mut len = 0usize;
            unsafe {
                while *info.pPrinterName.add(len) != 0 {
                    len += 1;
                }
                let slice = std::slice::from_raw_parts(info.pPrinterName, len);
                names.push(String::from_utf16_lossy(slice));
            }
        }
    }
    names
}

#[cfg(not(target_os = "windows"))]
pub fn list_windows_printers() -> Vec<String> {
    Vec::new()
}

/// In trực tiếp danh sách tem Code128 qua Windows GDI Print API (không cần BarTender).
#[cfg(target_os = "windows")]
pub fn print_labels_direct(config: &AppConfig, jobs: &[LabelPrintJob]) -> Result<()> {
    use anyhow::bail;
    use barcoders::sym::code128::Code128;
    use std::ffi::OsStr;
    use std::os::windows::ffi::OsStrExt;
    use windows_sys::Win32::Graphics::Gdi::{
        CreateDCW, CreateFontW, DeleteDC, DeleteObject, GetDeviceCaps, SelectObject, SetBkMode,
        SetTextAlign, StretchDIBits, TextOutW, BITMAPINFO, BITMAPINFOHEADER, BI_RGB,
        CLIP_DEFAULT_PRECIS, DEFAULT_CHARSET, DEFAULT_PITCH, DIB_RGB_COLORS, FF_SWISS, FW_BOLD,
        FW_NORMAL, HORZRES, LOGPIXELSX, LOGPIXELSY, OUT_DEFAULT_PRECIS, PROOF_QUALITY, SRCCOPY,
        TA_CENTER, TRANSPARENT, VERTRES,
    };
    use windows_sys::Win32::Graphics::Printing::GetDefaultPrinterW;
    use windows_sys::Win32::Storage::Xps::{EndDoc, EndPage, StartDocW, StartPage, DOCINFOW};

    if jobs.is_empty() {
        return Ok(());
    }

    fn to_wide(s: &str) -> Vec<u16> {
        OsStr::new(s).encode_wide().chain(std::iter::once(0)).collect()
    }

    let printer_name = if !config.windows_printer_name.trim().is_empty() {
        config.windows_printer_name.trim().to_string()
    } else {
        let mut len: u32 = 260;
        let mut buf = vec![0u16; len as usize];
        let ok = unsafe { GetDefaultPrinterW(buf.as_mut_ptr(), &mut len) };
        if ok == 0 {
            bail!("Không tìm thấy máy in mặc định trên Windows. Hãy chọn máy in trong File -> Cài đặt.");
        }
        let actual_len = buf.iter().position(|&c| c == 0).unwrap_or(buf.len());
        String::from_utf16_lossy(&buf[..actual_len])
    };

    let driver_w = to_wide("WINSPOOL");
    let device_w = to_wide(&printer_name);
    let hdc = unsafe {
        CreateDCW(
            driver_w.as_ptr(),
            device_w.as_ptr(),
            std::ptr::null(),
            std::ptr::null(),
        )
    };
    if hdc == 0 {
        bail!("Không thể kết nối tới máy in '{}'", printer_name);
    }

    struct DcGuard(windows_sys::Win32::Graphics::Gdi::HDC);
    impl Drop for DcGuard {
        fn drop(&mut self) {
            unsafe {
                DeleteDC(self.0);
            }
        }
    }
    let _guard = DcGuard(hdc);

    let doc_name_w = to_wide("Barcode Manager Label");
    let doc_info = DOCINFOW {
        cbSize: std::mem::size_of::<DOCINFOW>() as i32,
        lpszDocName: doc_name_w.as_ptr(),
        lpszOutput: std::ptr::null(),
        lpszDatatype: std::ptr::null(),
        fwType: 0,
    };

    if unsafe { StartDocW(hdc, &doc_info) } <= 0 {
        bail!("StartDocW thất bại khi gửi lệnh in tới '{}'", printer_name);
    }

    let dpi_x = unsafe { GetDeviceCaps(hdc, LOGPIXELSX as i32) }.max(203) as f32;
    let dpi_y = unsafe { GetDeviceCaps(hdc, LOGPIXELSY as i32) }.max(203) as f32;
    let page_w = unsafe { GetDeviceCaps(hdc, HORZRES as i32) };
    let page_h = unsafe { GetDeviceCaps(hdc, VERTRES as i32) };

    let label_w = ((config.label_width_mm.max(20.0) / 25.4) * dpi_x)
        .round()
        .min(page_w as f32) as i32;
    let label_h = ((config.label_height_mm.max(12.0) / 25.4) * dpi_y)
        .round()
        .min(page_h as f32) as i32;

    let font_face = to_wide("Arial");
    let code_font_h = (label_h as f32 * 0.17).round().max(16.0) as i32;
    let sub_font_h = (label_h as f32 * 0.13).round().max(12.0) as i32;

    let code_font = unsafe {
        CreateFontW(
            -code_font_h,
            0,
            0,
            0,
            FW_BOLD as i32,
            0,
            0,
            0,
            DEFAULT_CHARSET as u32,
            OUT_DEFAULT_PRECIS as u32,
            CLIP_DEFAULT_PRECIS as u32,
            PROOF_QUALITY as u32,
            (DEFAULT_PITCH | FF_SWISS) as u32,
            font_face.as_ptr(),
        )
    };
    let sub_font = unsafe {
        CreateFontW(
            -sub_font_h,
            0,
            0,
            0,
            FW_NORMAL as i32,
            0,
            0,
            0,
            DEFAULT_CHARSET as u32,
            OUT_DEFAULT_PRECIS as u32,
            CLIP_DEFAULT_PRECIS as u32,
            PROOF_QUALITY as u32,
            (DEFAULT_PITCH | FF_SWISS) as u32,
            font_face.as_ptr(),
        )
    };

    for job in jobs {
        if unsafe { StartPage(hdc) } <= 0 {
            continue;
        }

        // 1. Vẽ Code128 vào buffer BGRA
        let encoded_input = format!("\u{0181}{}", job.full_code.trim());
        if let Ok(bc) = Code128::new(encoded_input) {
            let bits = bc.encode();
            if !bits.is_empty() {
                let quiet = 4usize;
                let src_w = bits.len() + quiet * 2;
                let src_h = 1usize;
                let mut bgra = vec![255u8; src_w * src_h * 4];
                for (i, &bit) in bits.iter().enumerate() {
                    let v = if bit == 1 { 0u8 } else { 255u8 };
                    let idx = (quiet + i) * 4;
                    bgra[idx] = v;
                    bgra[idx + 1] = v;
                    bgra[idx + 2] = v;
                    bgra[idx + 3] = 255;
                }

                let bmi = BITMAPINFO {
                    bmiHeader: BITMAPINFOHEADER {
                        biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                        biWidth: src_w as i32,
                        biHeight: -(src_h as i32),
                        biPlanes: 1,
                        biBitCount: 32,
                        biCompression: BI_RGB as u32,
                        biSizeImage: 0,
                        biXPelsPerMeter: 0,
                        biYPelsPerMeter: 0,
                        biClrUsed: 0,
                        biClrImportant: 0,
                    },
                    bmiColors: [unsafe { std::mem::zeroed() }],
                };

                let margin_x = (label_w as f32 * 0.06).round() as i32;
                let top_y = if config.print_patient_name && !job.patient_name.trim().is_empty() {
                    (label_h as f32 * 0.20).round() as i32
                } else {
                    (label_h as f32 * 0.08).round() as i32
                };
                let bar_h = (label_h as f32 * 0.48).round() as i32;
                let bar_w = (label_w - margin_x * 2).max(20);

                unsafe {
                    StretchDIBits(
                        hdc,
                        margin_x,
                        top_y,
                        bar_w,
                        bar_h,
                        0,
                        0,
                        src_w as i32,
                        src_h as i32,
                        bgra.as_ptr() as *const _,
                        &bmi,
                        DIB_RGB_COLORS,
                        SRCCOPY,
                    );
                }
            }
        }

        // 2. Vẽ chữ (tên bệnh nhân ở trên nếu bật, mã số + ống ở dưới)
        unsafe {
            SetBkMode(hdc, TRANSPARENT as i32);
            SetTextAlign(hdc, TA_CENTER);
        }
        let center_x = label_w / 2;

        if config.print_patient_name && !job.patient_name.trim().is_empty() {
            let name_str = format!("{}", job.patient_name.trim());
            let name_w: Vec<u16> = name_str.encode_utf16().collect();
            unsafe {
                SelectObject(hdc, sub_font);
                TextOutW(
                    hdc,
                    center_x,
                    (label_h as f32 * 0.04).round() as i32,
                    name_w.as_ptr(),
                    name_w.len() as i32,
                );
            }
        }

        let code_line = format!("{}  ({}/{})", job.full_code, job.tube_index, job.tube_total);
        let code_w: Vec<u16> = code_line.encode_utf16().collect();
        unsafe {
            SelectObject(hdc, code_font);
            TextOutW(
                hdc,
                center_x,
                (label_h as f32 * 0.72).round() as i32,
                code_w.as_ptr(),
                code_w.len() as i32,
            );
            EndPage(hdc);
        }
    }

    unsafe {
        DeleteObject(code_font);
        DeleteObject(sub_font);
        EndDoc(hdc);
    }

    Ok(())
}

#[cfg(not(target_os = "windows"))]
pub fn print_labels_direct(_config: &AppConfig, jobs: &[LabelPrintJob]) -> Result<()> {
    anyhow::bail!(
        "In trực tiếp Windows GDI chỉ chạy trên Windows (đã chuẩn bị {} tem).",
        jobs.len()
    )
}
