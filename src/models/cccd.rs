#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CccdData {
    pub id_card: String,
    pub old_id_card: Option<String>,
    pub full_name: String,
    pub dob: Option<String>,     // ISO yyyy-mm-dd
    pub gender: Option<String>,  // "1" (Nam) / "2" (Nữ)
    pub address: Option<String>,
    pub issue_date: Option<String>,
}
