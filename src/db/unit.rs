use crate::db::Database;
use crate::models::unit::Unit;
use anyhow::Result;
use chrono::Local;
use rusqlite::params;

impl Database {
    pub fn list_units(&self, query: &str) -> Result<Vec<Unit>> {
        let q = format!("%{}%", query.trim());
        let mut stmt = self.conn.prepare(
            "SELECT sid, code, name, last_serial, created_at, last_printed_at
             FROM units
             WHERE code LIKE ?1 OR name LIKE ?1
             ORDER BY sid DESC",
        )?;
        let rows = stmt.query_map(params![q], |row| {
            Ok(Unit {
                sid: row.get(0)?,
                code: row.get(1)?,
                name: row.get(2)?,
                last_serial: row.get::<_, i64>(3)? as u32,
                created_at: row.get(4)?,
                last_printed_at: row.get(5)?,
            })
        })?;
        let mut out = Vec::new();
        for r in rows {
            out.push(r?);
        }
        Ok(out)
    }

    pub fn list_recent_units(&self, limit: usize) -> Result<Vec<Unit>> {
        let mut stmt = self.conn.prepare(
            "SELECT sid, code, name, last_serial, created_at, last_printed_at
             FROM units
             ORDER BY COALESCE(last_printed_at, created_at) DESC, sid DESC
             LIMIT ?1",
        )?;
        let rows = stmt.query_map(params![limit as i64], |row| {
            Ok(Unit {
                sid: row.get(0)?,
                code: row.get(1)?,
                name: row.get(2)?,
                last_serial: row.get::<_, i64>(3)? as u32,
                created_at: row.get(4)?,
                last_printed_at: row.get(5)?,
            })
        })?;
        let mut out = Vec::new();
        for r in rows {
            out.push(r?);
        }
        Ok(out)
    }

    pub fn get_unit_by_code(&self, code: &str) -> Result<Option<Unit>> {
        let mut stmt = self.conn.prepare(
            "SELECT sid, code, name, last_serial, created_at, last_printed_at
             FROM units WHERE code = ?1",
        )?;
        let mut rows = stmt.query(params![code.trim()])?;
        if let Some(row) = rows.next()? {
            Ok(Some(Unit {
                sid: row.get(0)?,
                code: row.get(1)?,
                name: row.get(2)?,
                last_serial: row.get::<_, i64>(3)? as u32,
                created_at: row.get(4)?,
                last_printed_at: row.get(5)?,
            }))
        } else {
            Ok(None)
        }
    }

    pub fn upsert_unit(&self, code: &str, name: &str, last_serial: u32) -> Result<i64> {
        let now = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
        if let Some(existing) = self.get_unit_by_code(code)? {
            let final_name = if name.trim().is_empty() {
                existing.name
            } else {
                name.trim().to_string()
            };
            self.conn.execute(
                "UPDATE units SET name = ?1, last_serial = ?2 WHERE sid = ?3",
                params![final_name, last_serial as i64, existing.sid],
            )?;
            Ok(existing.sid)
        } else {
            self.conn.execute(
                "INSERT INTO units (code, name, last_serial, created_at) VALUES (?1, ?2, ?3, ?4)",
                params![code.trim(), name.trim(), last_serial as i64, now],
            )?;
            Ok(self.conn.last_insert_rowid())
        }
    }

    pub fn update_unit(&self, sid: i64, code: &str, name: &str, last_serial: u32) -> Result<()> {
        self.conn.execute(
            "UPDATE units SET code = ?1, name = ?2, last_serial = ?3 WHERE sid = ?4",
            params![code.trim(), name.trim(), last_serial as i64, sid],
        )?;
        Ok(())
    }

    pub fn delete_unit(&self, sid: i64) -> Result<()> {
        self.conn.execute("DELETE FROM print_history WHERE unit_sid = ?1", params![sid])?;
        self.conn.execute("DELETE FROM units WHERE sid = ?1", params![sid])?;
        Ok(())
    }

    pub fn record_print_history(
        &self,
        unit_sid: i64,
        quantity: u32,
        start_no: u32,
        end_no: u32,
        tube_count: u32,
    ) -> Result<()> {
        let now = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
        self.conn.execute(
            "UPDATE units SET last_serial = ?1, last_printed_at = ?2 WHERE sid = ?3",
            params![end_no as i64, now, unit_sid],
        )?;
        self.conn.execute(
            "INSERT INTO print_history (unit_sid, printed_at, quantity, start_no, end_no, tube_count)
             VALUES (?1, ?2, ?3, ?4, ?5, ?6)",
            params![
                unit_sid,
                now,
                quantity as i64,
                start_no as i64,
                end_no as i64,
                tube_count as i64
            ],
        )?;
        Ok(())
    }
}
