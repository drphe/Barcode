use crate::models::patient::Patient;
use crate::utils::{gender_code_to_display, group_prefix, iso_to_display_date};
use anyhow::Result;
use printpdf::{BuiltinFont, Mm, PdfDocument};
use std::collections::BTreeMap;
use std::fs::File;
use std::io::BufWriter;
use std::path::Path;

pub fn collect_prefixes(patients: &[Patient], prefix_len: usize) -> Vec<String> {
    let mut set = std::collections::BTreeSet::new();
    for p in patients {
        let pre = group_prefix(&p.stt, prefix_len);
        if !pre.is_empty() {
            set.insert(pre);
        }
    }
    set.into_iter().collect()
}

pub fn export_print_pdf(
    path: &Path,
    patients: &[Patient],
    group_by_prefix: bool,
    prefix_len: usize,
) -> Result<()> {
    let (doc, page1, layer1) = PdfDocument::new("Danh sach benh nhan", Mm(210.0), Mm(297.0), "Layer 1");
    let font = doc.add_builtin_font(BuiltinFont::Helvetica)?;
    let font_bold = doc.add_builtin_font(BuiltinFont::HelveticaBold)?;

    let mut groups: BTreeMap<String, Vec<&Patient>> = BTreeMap::new();
    if group_by_prefix {
        for p in patients {
            let pre = group_prefix(&p.stt, prefix_len);
            groups.entry(pre).or_default().push(p);
        }
    } else {
        groups.insert("ALL".to_string(), patients.iter().collect());
    }

    let mut first_page = true;
    let mut current_layer = doc.get_page(page1).get_layer(layer1);

    for (key, list) in groups {
        if !first_page {
            let (p, l) = doc.add_page(Mm(210.0), Mm(297.0), "Layer 1");
            current_layer = doc.get_page(p).get_layer(l);
        }
        first_page = false;

        let mut y = 280.0_f32;
        let title = if key == "ALL" {
            "DANH SACH BENH NHAN".to_string()
        } else {
            format!("DANH SACH BENH NHAN - DAU MA {}", key)
        };
        current_layer.use_text(title, 13.0, Mm(15.0), Mm(y), &font_bold);
        y -= 10.0;

        current_layer.use_text("STT", 9.5, Mm(15.0), Mm(y), &font_bold);
        current_layer.use_text("HO TEN", 9.5, Mm(35.0), Mm(y), &font_bold);
        current_layer.use_text("NAM SINH", 9.5, Mm(105.0), Mm(y), &font_bold);
        current_layer.use_text("GIOI", 9.5, Mm(135.0), Mm(y), &font_bold);
        current_layer.use_text("CCCD", 9.5, Mm(152.0), Mm(y), &font_bold);
        y -= 6.0;

        for p in list {
            if y < 20.0 {
                let (np, nl) = doc.add_page(Mm(210.0), Mm(297.0), "Layer 1");
                current_layer = doc.get_page(np).get_layer(nl);
                y = 280.0;
            }
            current_layer.use_text(&p.stt, 9.0, Mm(15.0), Mm(y), &font);
            current_layer.use_text(&p.full_name, 9.0, Mm(35.0), Mm(y), &font);
            current_layer.use_text(iso_to_display_date(&p.dob), 9.0, Mm(105.0), Mm(y), &font);
            current_layer.use_text(gender_code_to_display(&p.gender), 9.0, Mm(135.0), Mm(y), &font);
            current_layer.use_text(&p.id_card, 9.0, Mm(152.0), Mm(y), &font);
            y -= 6.0;
        }
    }

    doc.save(&mut BufWriter::new(File::create(path)?))?;
    Ok(())
}
