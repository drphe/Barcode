using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SQLite;
using System.IO;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class PatientModel
    {
        public long Id { get; set; }
        public string Stt { get; set; }
        public string FullName { get; set; }
        public string Dob { get; set; }      // yyyy-MM-dd
        public string Gender { get; set; }   // "Nam" / "Nữ"
        public string IdCard { get; set; }
        public string Address { get; set; }
        public string UnitName { get; set; }
        public string WorkDate { get; set; } // yyyy-MM-dd
        public string Note { get; set; }
    }

    public static class DatabaseHelper
    {
        public static string DbFilePath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "CongCuKSK");
                Directory.CreateDirectory(dir);
                return Path.Combine(dir, "data.db");
            }
        }

        private static SQLiteConnection OpenConn()
        {
            var conn = new SQLiteConnection("Data Source=" + DbFilePath + ";Version=3;");
            conn.Open();
            return conn;
        }

        public static void InitDatabase()
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    CREATE TABLE IF NOT EXISTS patients (
                        id         INTEGER PRIMARY KEY AUTOINCREMENT,
                        stt        TEXT NOT NULL,
                        full_name  TEXT NOT NULL,
                        dob        TEXT,
                        gender     TEXT,
                        id_card    TEXT,
                        address    TEXT,
                        unit_name  TEXT,
                        work_date  TEXT,
                        note       TEXT,
                        created_at TEXT NOT NULL
                    );
                    CREATE INDEX IF NOT EXISTS idx_patients_stt ON patients(stt);
                    CREATE INDEX IF NOT EXISTS idx_patients_date ON patients(work_date);

                    CREATE TABLE IF NOT EXISTS units (
                        sid             INTEGER PRIMARY KEY AUTOINCREMENT,
                        code            TEXT NOT NULL UNIQUE,
                        name            TEXT NOT NULL,
                        last_serial     INTEGER NOT NULL DEFAULT 0,
                        last_printed_at TEXT
                    );";
                cmd.ExecuteNonQuery();
            }
        }

        public static string ToIsoDate(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return "";
            DateTime dt;
            if (DateTime.TryParseExact(input.Trim(), new[] { "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd", "dd-MM-yyyy" },
                System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out dt))
                return dt.ToString("yyyy-MM-dd");
            if (DateTime.TryParse(input.Trim(), out dt))
                return dt.ToString("yyyy-MM-dd");
            return input.Trim();
        }

        public static string ToDisplayDate(string iso)
        {
            if (string.IsNullOrWhiteSpace(iso)) return "";
            DateTime dt;
            if (DateTime.TryParseExact(iso.Trim(), "yyyy-MM-dd",
                System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out dt))
                return dt.ToString("dd/MM/yyyy");
            return iso.Trim();
        }

        public static void InsertPatient(PatientModel p)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    INSERT INTO patients (stt, full_name, dob, gender, id_card, address, unit_name, work_date, note, created_at)
                    VALUES (@stt, @name, @dob, @gender, @cccd, @addr, @unit, @wdate, @note, @created)";
                cmd.Parameters.AddWithValue("@stt", p.Stt ?? "");
                cmd.Parameters.AddWithValue("@name", p.FullName ?? "");
                cmd.Parameters.AddWithValue("@dob", ToIsoDate(p.Dob));
                cmd.Parameters.AddWithValue("@gender", p.Gender ?? "");
                cmd.Parameters.AddWithValue("@cccd", p.IdCard ?? "");
                cmd.Parameters.AddWithValue("@addr", p.Address ?? "");
                cmd.Parameters.AddWithValue("@unit", p.UnitName ?? "");
                cmd.Parameters.AddWithValue("@wdate", string.IsNullOrWhiteSpace(p.WorkDate) ? DateTime.Now.ToString("yyyy-MM-dd") : ToIsoDate(p.WorkDate));
                cmd.Parameters.AddWithValue("@note", p.Note ?? "");
                cmd.Parameters.AddWithValue("@created", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                cmd.ExecuteNonQuery();
            }
        }

        public static void UpdatePatient(PatientModel p)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    UPDATE patients
                    SET stt=@stt, full_name=@name, dob=@dob, gender=@gender, id_card=@cccd,
                        address=@addr, unit_name=@unit, work_date=@wdate, note=@note
                    WHERE id=@id";
                cmd.Parameters.AddWithValue("@stt", p.Stt ?? "");
                cmd.Parameters.AddWithValue("@name", p.FullName ?? "");
                cmd.Parameters.AddWithValue("@dob", ToIsoDate(p.Dob));
                cmd.Parameters.AddWithValue("@gender", p.Gender ?? "");
                cmd.Parameters.AddWithValue("@cccd", p.IdCard ?? "");
                cmd.Parameters.AddWithValue("@addr", p.Address ?? "");
                cmd.Parameters.AddWithValue("@unit", p.UnitName ?? "");
                cmd.Parameters.AddWithValue("@wdate", ToIsoDate(p.WorkDate));
                cmd.Parameters.AddWithValue("@note", p.Note ?? "");
                cmd.Parameters.AddWithValue("@id", p.Id);
                cmd.ExecuteNonQuery();
            }
        }

        public static void DeletePatient(long id)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "DELETE FROM patients WHERE id=@id";
                cmd.Parameters.AddWithValue("@id", id);
                cmd.ExecuteNonQuery();
            }
        }

        public static bool ExistsSttOrCccd(string stt, string cccd)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    SELECT COUNT(1) FROM patients
                    WHERE (stt = @stt AND @stt <> '')
                       OR (id_card = @cccd AND @cccd <> '')";
                cmd.Parameters.AddWithValue("@stt", stt ?? "");
                cmd.Parameters.AddWithValue("@cccd", cccd ?? "");
                long cnt = (long)cmd.ExecuteScalar();
                return cnt > 0;
            }
        }

        public static DataTable SearchPatients(DateTime fromDate, DateTime toDate, string keyword)
        {
            string fromIso = fromDate.ToString("yyyy-MM-dd");
            string toIso = toDate.ToString("yyyy-MM-dd");
            string kw = "%" + (keyword ?? "").Trim() + "%";

            var dt = new DataTable();
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    SELECT id, stt, full_name, dob, gender, id_card, address, unit_name, work_date, note
                    FROM patients
                    WHERE work_date >= @from AND work_date <= @to
                      AND (@kw = '%%' OR stt LIKE @kw OR full_name LIKE @kw OR id_card LIKE @kw OR unit_name LIKE @kw OR address LIKE @kw)
                    ORDER BY id DESC";
                cmd.Parameters.AddWithValue("@from", fromIso);
                cmd.Parameters.AddWithValue("@to", toIso);
                cmd.Parameters.AddWithValue("@kw", kw);

                using (var adapter = new SQLiteDataAdapter(cmd))
                {
                    adapter.Fill(dt);
                }
            }

            foreach (DataRow row in dt.Rows)
            {
                row["dob"] = ToDisplayDate(row["dob"]?.ToString());
                row["work_date"] = ToDisplayDate(row["work_date"]?.ToString());
            }
            return dt;
        }
    }
}
