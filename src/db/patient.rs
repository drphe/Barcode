use crate::db::Database;
use crate::models::patient::Patient;
use anyhow::Result;
use chrono::Local;
use rusqlite::params;

impl Database {
    pub fn insert_patient(&self, p: &Patient) -> Result<i64> {
        let now = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
        self.conn.execute(
            "INSERT INTO patients (stt, full_name, dob, address, gender, id_card, unit_name, work_date, sample_taken, created_at, updated_at)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11)",
            params![
                p.stt.trim(),
                p.full_name.trim(),
                p.dob.trim(),
                p.address.trim(),
                p.gender.trim(),
                p.id_card.trim(),
                p.unit_name.trim(),
                p.work_date.trim(),
                if p.sample_taken { 1 } else { 0 },
                now,
                now
            ],
        )?;
        Ok(self.conn.last_insert_rowid())
    }

    pub fn update_patient(&self, p: &Patient) -> Result<()> {
        let now = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
        self.conn.execute(
            "UPDATE patients
             SET stt = ?1, full_name = ?2, dob = ?3, address = ?4, gender = ?5,
                 id_card = ?6, unit_name = ?7, work_date = ?8, sample_taken = ?9, updated_at = ?10
             WHERE id = ?11",
            params![
                p.stt.trim(),
                p.full_name.trim(),
                p.dob.trim(),
                p.address.trim(),
                p.gender.trim(),
                p.id_card.trim(),
                p.unit_name.trim(),
                p.work_date.trim(),
                if p.sample_taken { 1 } else { 0 },
                now,
                p.id
            ],
        )?;
        Ok(())
    }

    pub fn upsert_patient_by_stt(&self, p: &Patient) -> Result<i64> {
        let existing_id: Option<i64> = self
            .conn
            .query_row(
                "SELECT id FROM patients WHERE stt = ?1 LIMIT 1",
                params![p.stt.trim()],
                |row| row.get(0),
            )
            .ok();

        if let Some(id) = existing_id {
            let mut updated = p.clone();
            updated.id = id;
            self.update_patient(&updated)?;
            Ok(id)
        } else {
            self.insert_patient(p)
        }
    }

    pub fn delete_patient(&self, id: i64) -> Result<()> {
        self.conn.execute("DELETE FROM patients WHERE id = ?1", params![id])?;
        Ok(())
    }

    pub fn search_patients(
        &self,
        from_date_iso: Option<&str>,
        to_date_iso: Option<&str>,
        query: &str,
    ) -> Result<Vec<Patient>> {
        let q = format!("%{}%", query.trim());
        let from = from_date_iso.unwrap_or("").trim();
        let to = to_date_iso.unwrap_or("").trim();

        let mut stmt = self.conn.prepare(
            "SELECT id, stt, full_name, COALESCE(dob, ''), COALESCE(address, ''),
                    COALESCE(gender, ''), COALESCE(id_card, ''), COALESCE(unit_name, ''),
                    COALESCE(work_date, ''), sample_taken, created_at, updated_at
             FROM patients
             WHERE (?1 = '' OR work_date >= ?1)
               AND (?2 = '' OR work_date <= ?2)
               AND (?3 = '%%' OR full_name LIKE ?3 OR stt LIKE ?3 OR id_card LIKE ?3 OR unit_name LIKE ?3)
             ORDER BY id DESC",
        )?;

        let rows = stmt.query_map(params![from, to, q], |row| {
            Ok(Patient {
                id: row.get(0)?,
                stt: row.get(1)?,
                full_name: row.get(2)?,
                dob: row.get(3)?,
                address: row.get(4)?,
                gender: row.get(5)?,
                id_card: row.get(6)?,
                unit_name: row.get(7)?,
                work_date: row.get(8)?,
                sample_taken: row.get::<_, i64>(9)? != 0,
                created_at: row.get(10)?,
                updated_at: row.get(11)?,
            })
        })?;

        let mut out = Vec::new();
        for r in rows {
            out.push(r?);
        }
        Ok(out)
    }
}
