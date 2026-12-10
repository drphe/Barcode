#[derive(Debug, Clone)]
pub struct Unit {
    pub sid: i64,
    pub code: String,
    pub name: String,
    pub last_serial: u32,
    pub created_at: String,
    pub last_printed_at: Option<String>,
}
