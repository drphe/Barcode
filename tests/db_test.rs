#![allow(dead_code)]

#[path = "../src/utils.rs"]
mod utils;
#[path = "../src/models/mod.rs"]
mod models;
#[path = "../src/db/mod.rs"]
mod db;

#[path = "../src/services/cccd_scanner.rs"]
mod cccd_scanner;

use db::Database;
use models::patient::Patient;

#[test]
fn test_parse_cccd_qr_valid() {
    let raw = "031165008022|031234567|VŨ THỊ THỦY|10061965|Nữ|Hải Phòng|15052021";
    let parsed = cccd_scanner::parse_cccd_qr(raw).expect("Parse thành công");
    assert_eq!(parsed.id_card, "031165008022");
    assert_eq!(parsed.full_name, "VŨ THỊ THỦY");
    assert_eq!(parsed.dob.as_deref(), Some("1965-06-10"));
    assert_eq!(parsed.gender.as_deref(), Some("2"));
    assert_eq!(parsed.address.as_deref(), Some("Hải Phòng"));
}

#[test]
fn test_parse_cccd_qr_invalid() {
    assert!(cccd_scanner::parse_cccd_qr("invalid_string").is_err());
    assert!(cccd_scanner::parse_cccd_qr("123||Nguyen Van A|01011990|Nam").is_err());
}

#[test]
fn test_format_patient_id_and_prefix() {
    assert_eq!(utils::format_patient_id("100", 430), "100430");
    assert_eq!(utils::format_patient_id("100", 5), "100005");
    assert_eq!(utils::group_prefix("100430", 3), "100");
    let start = 10u32;
    let qty = 5u32;
    let end = start + qty - 1;
    assert_eq!(end, 14);
}

#[test]
fn test_db_unit_and_patient_crud() {
    let db = Database::open_in_memory().unwrap();
    let sid = db.upsert_unit("100", "Khoa Nội", 429).unwrap();
    db.record_print_history(sid, 1, 430, 430, 4).unwrap();
    let unit = db.get_unit_by_code("100").unwrap().unwrap();
    assert_eq!(unit.last_serial, 430);

    let p = Patient {
        stt: "100430".into(),
        full_name: "VŨ THỊ THỦY".into(),
        dob: "1965-06-10".into(),
        address: "Hải Phòng".into(),
        gender: "2".into(),
        id_card: "031165008022".into(),
        unit_name: "Khoa Nội".into(),
        work_date: "2026-12-10".into(),
        sample_taken: true,
        ..Default::default()
    };
    db.upsert_patient_by_stt(&p).unwrap();
    let found = db
        .search_patients(Some("2026-12-10"), Some("2026-12-10"), "100430")
        .unwrap();
    assert_eq!(found.len(), 1);
    assert_eq!(found[0].full_name, "VŨ THỊ THỦY");
}
