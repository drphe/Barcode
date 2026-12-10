use anyhow::Result;
use rusqlite::Connection;

pub fn init_schema(conn: &Connection) -> Result<()> {
    conn.execute_batch(
        r#"
        PRAGMA foreign_keys = ON;

        CREATE TABLE IF NOT EXISTS units (
            sid             INTEGER PRIMARY KEY AUTOINCREMENT,
            code            TEXT NOT NULL UNIQUE,
            name            TEXT NOT NULL,
            last_serial     INTEGER NOT NULL DEFAULT 0,
            created_at      TEXT NOT NULL,
            last_printed_at TEXT
        );

        CREATE TABLE IF NOT EXISTS patients (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            stt             TEXT NOT NULL,
            full_name       TEXT NOT NULL,
            dob             TEXT,
            address         TEXT,
            gender          TEXT,
            id_card         TEXT,
            unit_name       TEXT,
            work_date       TEXT,
            sample_taken    INTEGER NOT NULL DEFAULT 0,
            created_at      TEXT NOT NULL,
            updated_at      TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_patients_stt ON patients(stt);
        CREATE INDEX IF NOT EXISTS idx_patients_date ON patients(work_date);

        CREATE TABLE IF NOT EXISTS print_history (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            unit_sid    INTEGER NOT NULL,
            printed_at  TEXT NOT NULL,
            quantity    INTEGER NOT NULL,
            start_no    INTEGER NOT NULL,
            end_no      INTEGER NOT NULL,
            tube_count  INTEGER NOT NULL,
            FOREIGN KEY (unit_sid) REFERENCES units(sid)
        );
        "#,
    )?;
    Ok(())
}
