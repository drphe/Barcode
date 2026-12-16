using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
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
                    "TubeCode");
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

        public static HashSet<string> GetAllExistingSttDateKeys()
        {
            var keys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT stt, work_date FROM patients";
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read())
                    {
                        string s = rd.IsDBNull(0) ? "" : rd.GetString(0).Trim();
                        string d = rd.IsDBNull(1) ? "" : rd.GetString(1).Trim();
                        if (!string.IsNullOrEmpty(s))
                            keys.Add(s + "|" + d);
                    }
                }
            }
            return keys;
        }

        public static void UpsertPatientsBatch(List<PatientModel> items, out int insertedCount, out int updatedCount)
        {
            insertedCount = 0;
            updatedCount = 0;
            if (items == null || items.Count == 0) return;
            using (var conn = OpenConn())
            using (var tx = conn.BeginTransaction())
            using (var checkCmd = conn.CreateCommand())
            using (var updCmd = conn.CreateCommand())
            using (var insCmd = conn.CreateCommand())
            {
                checkCmd.Transaction = tx;
                checkCmd.CommandText = "SELECT id FROM patients WHERE stt = @stt AND work_date = @wdate LIMIT 1";
                var cStt = checkCmd.Parameters.Add("@stt", DbType.String);
                var cWdate = checkCmd.Parameters.Add("@wdate", DbType.String);

                updCmd.Transaction = tx;
                updCmd.CommandText = @"
                    UPDATE patients
                    SET full_name=@name, dob=@dob, gender=@gender, id_card=@cccd,
                        address=@addr, unit_name=@unit, note=@note
                    WHERE id=@id";
                var uName = updCmd.Parameters.Add("@name", DbType.String);
                var uDob = updCmd.Parameters.Add("@dob", DbType.String);
                var uGender = updCmd.Parameters.Add("@gender", DbType.String);
                var uCccd = updCmd.Parameters.Add("@cccd", DbType.String);
                var uAddr = updCmd.Parameters.Add("@addr", DbType.String);
                var uUnit = updCmd.Parameters.Add("@unit", DbType.String);
                var uNote = updCmd.Parameters.Add("@note", DbType.String);
                var uId = updCmd.Parameters.Add("@id", DbType.Int64);

                insCmd.Transaction = tx;
                insCmd.CommandText = @"
                    INSERT INTO patients (stt, full_name, dob, gender, id_card, address, unit_name, work_date, note, created_at)
                    VALUES (@stt, @name, @dob, @gender, @cccd, @addr, @unit, @wdate, @note, @created)";
                var pStt = insCmd.Parameters.Add("@stt", DbType.String);
                var pName = insCmd.Parameters.Add("@name", DbType.String);
                var pDob = insCmd.Parameters.Add("@dob", DbType.String);
                var pGender = insCmd.Parameters.Add("@gender", DbType.String);
                var pCccd = insCmd.Parameters.Add("@cccd", DbType.String);
                var pAddr = insCmd.Parameters.Add("@addr", DbType.String);
                var pUnit = insCmd.Parameters.Add("@unit", DbType.String);
                var pWdate = insCmd.Parameters.Add("@wdate", DbType.String);
                var pNote = insCmd.Parameters.Add("@note", DbType.String);
                var pCreated = insCmd.Parameters.Add("@created", DbType.String);

                string nowStr = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                string todayIso = DateTime.Now.ToString("yyyy-MM-dd");

                foreach (var p in items)
                {
                    string sttVal = (p.Stt ?? "").Trim();
                    string wdateVal = string.IsNullOrWhiteSpace(p.WorkDate) ? todayIso : ToIsoDate(p.WorkDate);
                    object existingIdObj = null;
                    if (!string.IsNullOrEmpty(sttVal))
                    {
                        cStt.Value = sttVal;
                        cWdate.Value = wdateVal;
                        existingIdObj = checkCmd.ExecuteScalar();
                    }

                    if (existingIdObj != null && existingIdObj != DBNull.Value)
                    {
                        uName.Value = p.FullName ?? "";
                        uDob.Value = ToIsoDate(p.Dob);
                        uGender.Value = p.Gender ?? "";
                        uCccd.Value = p.IdCard ?? "";
                        uAddr.Value = p.Address ?? "";
                        uUnit.Value = p.UnitName ?? "";
                        uNote.Value = p.Note ?? "";
                        uId.Value = Convert.ToInt64(existingIdObj);
                        updCmd.ExecuteNonQuery();
                        updatedCount++;
                    }
                    else
                    {
                        pStt.Value = sttVal;
                        pName.Value = p.FullName ?? "";
                        pDob.Value = ToIsoDate(p.Dob);
                        pGender.Value = p.Gender ?? "";
                        pCccd.Value = p.IdCard ?? "";
                        pAddr.Value = p.Address ?? "";
                        pUnit.Value = p.UnitName ?? "";
                        pWdate.Value = wdateVal;
                        pNote.Value = p.Note ?? "";
                        pCreated.Value = nowStr;
                        insCmd.ExecuteNonQuery();
                        insertedCount++;
                    }
                }
                tx.Commit();
            }
        }

        public static void InsertPatientsBatch(List<PatientModel> items)
        {
            if (items == null || items.Count == 0) return;
            using (var conn = OpenConn())
            using (var tx = conn.BeginTransaction())
            using (var cmd = conn.CreateCommand())
            {
                cmd.Transaction = tx;
                cmd.CommandText = @"
                    INSERT INTO patients (stt, full_name, dob, gender, id_card, address, unit_name, work_date, note, created_at)
                    VALUES (@stt, @name, @dob, @gender, @cccd, @addr, @unit, @wdate, @note, @created)";
                var pStt = cmd.Parameters.Add("@stt", DbType.String);
                var pName = cmd.Parameters.Add("@name", DbType.String);
                var pDob = cmd.Parameters.Add("@dob", DbType.String);
                var pGender = cmd.Parameters.Add("@gender", DbType.String);
                var pCccd = cmd.Parameters.Add("@cccd", DbType.String);
                var pAddr = cmd.Parameters.Add("@addr", DbType.String);
                var pUnit = cmd.Parameters.Add("@unit", DbType.String);
                var pWdate = cmd.Parameters.Add("@wdate", DbType.String);
                var pNote = cmd.Parameters.Add("@note", DbType.String);
                var pCreated = cmd.Parameters.Add("@created", DbType.String);
                string nowStr = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                foreach (var p in items)
                {
                    pStt.Value = p.Stt ?? "";
                    pName.Value = p.FullName ?? "";
                    pDob.Value = ToIsoDate(p.Dob);
                    pGender.Value = p.Gender ?? "";
                    pCccd.Value = p.IdCard ?? "";
                    pAddr.Value = p.Address ?? "";
                    pUnit.Value = p.UnitName ?? "";
                    pWdate.Value = string.IsNullOrWhiteSpace(p.WorkDate) ? DateTime.Now.ToString("yyyy-MM-dd") : ToIsoDate(p.WorkDate);
                    pNote.Value = p.Note ?? "";
                    pCreated.Value = nowStr;
                    cmd.ExecuteNonQuery();
                }
                tx.Commit();
            }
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

        public static bool ExistsBarcodeOnDate(string stt, string workDateIso)
        {
            if (string.IsNullOrWhiteSpace(stt)) return false;
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT COUNT(1) FROM patients WHERE stt = @stt AND work_date = @wdate";
                cmd.Parameters.AddWithValue("@stt", stt.Trim());
                cmd.Parameters.AddWithValue("@wdate", workDateIso);
                long cnt = (long)cmd.ExecuteScalar();
                return cnt > 0;
            }
        }

        public static string GetNextAvailableBarcodeOnDate(string startId, string workDateIso)
        {
            string candidate = (startId ?? "").Trim();
            if (string.IsNullOrEmpty(candidate)) return candidate;

            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT stt FROM patients WHERE work_date = @wdate";
                cmd.Parameters.AddWithValue("@wdate", workDateIso);
                using (var rd = cmd.ExecuteReader())
                {
                    while (rd.Read())
                    {
                        string v = rd.IsDBNull(0) ? "" : rd.GetString(0).Trim();
                        if (!string.IsNullOrEmpty(v)) used.Add(v);
                    }
                }
            }

            int safety = 0;
            while (used.Contains(candidate) && safety < 100000)
            {
                long num;
                if (long.TryParse(candidate, out num))
                    candidate = (num + 1).ToString().PadLeft(candidate.Length, '0');
                else
                    break;
                safety++;
            }
            return candidate;
        }


        public static bool ExistsPatientNameAndDob(string fullName, string dob, string workDateIso, long? excludeId, out string existingStt)
        {
            existingStt = "";
            string n = (fullName ?? "").Trim();
            string d = (dob ?? "").Trim();
            if (string.IsNullOrEmpty(n) || string.IsNullOrEmpty(d)) return false;

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = @"SELECT stt FROM patients
                        WHERE LOWER(TRIM(full_name)) = LOWER(@n)
                          AND LOWER(TRIM(dob)) = LOWER(@d)
                          AND (@wd = '' OR work_date = @wd)
                          AND (@exId = -1 OR id <> @exId)
                        LIMIT 1";
                    cmd.Parameters.AddWithValue("@n", n);
                    cmd.Parameters.AddWithValue("@d", d);
                    cmd.Parameters.AddWithValue("@wd", (workDateIso ?? "").Trim());
                    cmd.Parameters.AddWithValue("@exId", excludeId ?? -1);
                    object val = cmd.ExecuteScalar();
                    if (val != null && val != DBNull.Value)
                    {
                        existingStt = val.ToString();
                        return true;
                    }
                }
            }
            return false;
        }

        public static string GetNextAvailableBarcodeInYear(string unitCode3, int year)
        {
            string prefix = (unitCode3 ?? "").Trim();
            if (prefix.Length != 3) return prefix + "001";

            string startIso = string.Format("{0:0000}-01-01", year);
            string endIso = string.Format("{0:0000}-12-31", year);
            long maxNum = 0;
            long baseMin = 0;
            long.TryParse(prefix + "000", out baseMin);

            using (var conn = new SQLiteConnection(ConnStr))
            {
                conn.Open();
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = @"SELECT stt FROM patients
                        WHERE work_date >= @s AND work_date <= @e AND stt LIKE @p";
                    cmd.Parameters.AddWithValue("@s", startIso);
                    cmd.Parameters.AddWithValue("@e", endIso);
                    cmd.Parameters.AddWithValue("@p", prefix + "%");
                    using (var rd = cmd.ExecuteReader())
                    {
                        while (rd.Read())
                        {
                            string s = rd["stt"] == DBNull.Value ? "" : rd["stt"].ToString().Trim();
                            long val;
                            if (s.Length == 6 && long.TryParse(s, out val) && val > maxNum)
                                maxNum = val;
                        }
                    }
                }
            }

            long nextNum = (maxNum >= baseMin + 1) ? (maxNum + 1) : (baseMin + 1);
            return nextNum.ToString().PadLeft(6, '0');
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

        public static DataTable SearchPatients(DateTime fromDate, DateTime toDate, string keyword, bool unitCodePrefixOnly = false)
        {
            string fromIso = fromDate.ToString("yyyy-MM-dd");
            string toIso = toDate.ToString("yyyy-MM-dd");
            string kwRaw = (keyword ?? "").Trim();
            string kw = unitCodePrefixOnly ? (kwRaw + "%") : ("%" + kwRaw + "%");

            var dt = new DataTable();
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = unitCodePrefixOnly
                    ? @"
                    SELECT id, stt, full_name, dob, gender, id_card, address, unit_name, work_date, note
                    FROM patients
                    WHERE work_date >= @from AND work_date <= @to
                      AND (@kwRaw = '' OR stt LIKE @kw)
                    ORDER BY id DESC"
                    : @"
                    SELECT id, stt, full_name, dob, gender, id_card, address, unit_name, work_date, note
                    FROM patients
                    WHERE work_date >= @from AND work_date <= @to
                      AND (@kwRaw = '' OR stt LIKE @kw OR full_name LIKE @kw OR id_card LIKE @kw OR unit_name LIKE @kw OR address LIKE @kw)
                    ORDER BY id DESC";
                cmd.Parameters.AddWithValue("@from", fromIso);
                cmd.Parameters.AddWithValue("@to", toIso);
                cmd.Parameters.AddWithValue("@kwRaw", kwRaw);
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

        public static DataTable GetPatientsForStats(DateTime fromDate, DateTime toDate)
        {
            string fromIso = fromDate.ToString("yyyy-MM-dd");
            string toIso = toDate.ToString("yyyy-MM-dd");
            var dt = new DataTable();
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    SELECT stt, unit_name, work_date
                    FROM patients
                    WHERE work_date >= @from AND work_date <= @to
                    ORDER BY work_date DESC, stt ASC";
                cmd.Parameters.AddWithValue("@from", fromIso);
                cmd.Parameters.AddWithValue("@to", toIso);
                using (var adapter = new SQLiteDataAdapter(cmd))
                {
                    adapter.Fill(dt);
                }
            }
            return dt;
        }

        public static Dictionary<string, string> GetUnitNameMap()
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT code, name FROM units";
                using (var r = cmd.ExecuteReader())
                {
                    while (r.Read())
                    {
                        string code = r["code"]?.ToString()?.Trim() ?? "";
                        string name = r["name"]?.ToString()?.Trim() ?? "";
                        if (!string.IsNullOrEmpty(code) && !string.IsNullOrEmpty(name))
                            map[code] = name;
                    }
                }
            }
            return map;
        }

        public static DataTable SearchUnits(string keyword)
        {
            string kw = "%" + (keyword ?? "").Trim() + "%";
            var dt = new DataTable();
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = @"
                    SELECT sid, code, name, last_serial, last_printed_at
                    FROM units
                    WHERE (@kw = '%%' OR code LIKE @kw OR name LIKE @kw)
                    ORDER BY code ASC";
                cmd.Parameters.AddWithValue("@kw", kw);
                using (var adapter = new SQLiteDataAdapter(cmd))
                {
                    adapter.Fill(dt);
                }
            }
            return dt;
        }

        public static void UpsertUnitsBatch(List<KeyValuePair<string, string>> items)
        {
            if (items == null || items.Count == 0) return;
            using (var conn = OpenConn())
            using (var tx = conn.BeginTransaction())
            using (var cmd = conn.CreateCommand())
            {
                cmd.Transaction = tx;
                cmd.CommandText = @"
                    INSERT INTO units (code, name, last_serial)
                    VALUES (@code, @name, 0)
                    ON CONFLICT(code) DO UPDATE SET name = excluded.name";
                var pCode = cmd.Parameters.Add("@code", DbType.String);
                var pName = cmd.Parameters.Add("@name", DbType.String);
                foreach (var kv in items)
                {
                    pCode.Value = kv.Key.Trim();
                    pName.Value = kv.Value.Trim();
                    cmd.ExecuteNonQuery();
                }
                tx.Commit();
            }
        }

        public static void InsertUnit(string code, string name)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "INSERT INTO units (code, name, last_serial) VALUES (@code, @name, 0)";
                cmd.Parameters.AddWithValue("@code", code.Trim());
                cmd.Parameters.AddWithValue("@name", name.Trim());
                cmd.ExecuteNonQuery();
            }
        }

        public static void UpdateUnit(long sid, string code, string name)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "UPDATE units SET code=@code, name=@name WHERE sid=@sid";
                cmd.Parameters.AddWithValue("@code", code.Trim());
                cmd.Parameters.AddWithValue("@name", name.Trim());
                cmd.Parameters.AddWithValue("@sid", sid);
                cmd.ExecuteNonQuery();
            }
        }

        public static void DeleteUnit(long sid)
        {
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "DELETE FROM units WHERE sid=@sid";
                cmd.Parameters.AddWithValue("@sid", sid);
                cmd.ExecuteNonQuery();
            }
        }

        public static string GetUnitNameByCode(string code3)
        {
            if (string.IsNullOrWhiteSpace(code3)) return null;
            using (var conn = OpenConn())
            using (var cmd = conn.CreateCommand())
            {
                cmd.CommandText = "SELECT name FROM units WHERE code = @code LIMIT 1";
                cmd.Parameters.AddWithValue("@code", code3.Trim());
                object res = cmd.ExecuteScalar();
                return res == null || res == DBNull.Value ? null : res.ToString();
            }
        }
    }
}
