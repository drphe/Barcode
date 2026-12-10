#[derive(Debug, Clone, Default)]
pub struct Patient {
    pub id: i64,
    pub stt: String,
    pub full_name: String,
    pub dob: String,         // ISO yyyy-mm-dd
    pub address: String,
    pub gender: String,      // "1" (Nam) / "2" (Nữ)
    pub id_card: String,
    pub unit_name: String,
    pub work_date: String,   // ISO yyyy-mm-dd
    pub sample_taken: bool,
    pub created_at: String,
    pub updated_at: String,
}
