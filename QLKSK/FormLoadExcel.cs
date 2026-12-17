using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExcelDataReader;

namespace QLKhamsuckhoe
{
    public class FormLoadExcel : Form
    {
        private DataGridView dgvExcel;
        private TextBox txtSearch;
        private TextBox txtDefaultUnit;
        private DataTable sourceTable;
        public int ImportedCount { get; private set; }

        public FormLoadExcel(string filePath)
        {
            BuildUI();
            LoadExcelFile(filePath);
        }

        private void BuildUI()
        {
            this.Text = "Chọn bệnh nhân từ Excel để thêm vào CSDL";
            this.Size = new Size(1080, 650);
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 12f);

            var top = new Panel { Dock = DockStyle.Top, Height = 54, BorderStyle = BorderStyle.FixedSingle };
            top.Controls.Add(new Label { Text = "Tìm nhanh:", Location = new Point(12, 16), AutoSize = true });
            txtSearch = new TextBox { Location = new Point(98, 12), Width = 190 };
            txtSearch.TextChanged += (s, e) => ApplyFilter();
            top.Controls.Add(txtSearch);

            top.Controls.Add(new Label { Text = "Đơn vị mặc định:", Location = new Point(300, 16), AutoSize = true });
            txtDefaultUnit = new TextBox { Location = new Point(425, 12), Width = 165 };
            top.Controls.Add(txtDefaultUnit);

            var btnAll = new Button { Text = "Chọn tất cả", Location = new Point(602, 10), Size = new Size(105, 32), UseVisualStyleBackColor = true };
            btnAll.Click += (s, e) => SetAllChecked(true);
            var btnNone = new Button { Text = "Bỏ chọn", Location = new Point(714, 10), Size = new Size(90, 32), UseVisualStyleBackColor = true };
            btnNone.Click += (s, e) => SetAllChecked(false);
            var btnImport = new Button
            {
                Text = "Thêm dòng đã chọn",
                Location = new Point(812, 10),
                Size = new Size(180, 32),
                Font = new Font("Times New Roman", 11.25f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnImport.Click += BtnImport_Click;

            top.Controls.Add(btnAll);
            top.Controls.Add(btnNone);
            top.Controls.Add(btnImport);

            dgvExcel = new DataGridView
            {
                Dock = DockStyle.Fill,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 40
            };
            dgvExcel.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11.25f, FontStyle.Bold);
            dgvExcel.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;

            this.Controls.Add(dgvExcel);
            this.Controls.Add(top);
            UIHelper.ApplyFormStyle(this);
        }

        private static string FormatExcelValue(object val)
        {
            if (val == null || val == DBNull.Value) return "";
            if (val is DateTime dt) return dt.ToString("dd/MM/yyyy");
            if (val is double d)
            {
                if (Math.Abs(d - Math.Round(d)) < 1e-9)
                    return Math.Round(d).ToString("0", CultureInfo.InvariantCulture);
                return d.ToString(CultureInfo.InvariantCulture);
            }
            return val.ToString().Trim();
        }

        private void LoadExcelFile(string filePath)
        {
            using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                IExcelDataReader reader = null;
                try
                {
                    if (string.Equals(Path.GetExtension(filePath), ".csv", StringComparison.OrdinalIgnoreCase))
                        reader = ExcelReaderFactory.CreateCsvReader(stream);
                    else
                        reader = ExcelReaderFactory.CreateReader(stream);

                    var ds = reader.AsDataSet(new ExcelDataSetConfiguration
                    {
                        ConfigureDataTable = _ => new ExcelDataTableConfiguration
                        {
                            UseHeaderRow = true
                        }
                    });
                    if (ds.Tables.Count == 0)
                        throw new Exception("File Excel không có sheet dữ liệu.");

                    DataTable raw = ds.Tables.Contains("DATA") ? ds.Tables["DATA"] : ds.Tables[0];

                    // Chuyển sang DataTable toàn string + cột bool "Chọn" để hiển thị & lọc an toàn 100%
                    sourceTable = new DataTable();
                    sourceTable.Columns.Add("Chọn", typeof(bool));
                    var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Chọn" };

                    for (int i = 0; i < raw.Columns.Count; i++)
                    {
                        string colName = (raw.Columns[i].ColumnName ?? "").Trim();
                        if (string.IsNullOrEmpty(colName)) colName = "Cot_" + (i + 1);
                        string uniqueName = colName;
                        int suffix = 2;
                        while (usedNames.Contains(uniqueName))
                            uniqueName = colName + "_" + (suffix++);
                        usedNames.Add(uniqueName);
                        sourceTable.Columns.Add(uniqueName, typeof(string));
                    }

                    var existingKeys = DatabaseHelper.GetAllExistingSttDateKeys();
                    string todayIso = DateTime.Now.ToString("yyyy-MM-dd");

                    foreach (DataRow r in raw.Rows)
                    {
                        var nr = sourceTable.NewRow();
                        bool anyData = false;
                        for (int i = 0; i < raw.Columns.Count; i++)
                        {
                            string s = FormatExcelValue(r[i]);
                            if (!string.IsNullOrEmpty(s)) anyData = true;
                            nr[i + 1] = s;
                        }
                        if (anyData)
                        {
                            string rowStt = GetCell(nr, "STT", "Mã ID", "ID");
                            string rowWdateRaw = GetCell(nr, "Ngày làm");
                            string rowWdateIso = string.IsNullOrWhiteSpace(rowWdateRaw) ? todayIso : DatabaseHelper.ToIsoDate(rowWdateRaw);
                            bool isDup = !string.IsNullOrEmpty(rowStt) && existingKeys.Contains(rowStt + "|" + rowWdateIso);
                            nr["Chọn"] = !isDup;
                            sourceTable.Rows.Add(nr);
                        }
                    }

                    dgvExcel.DataSource = sourceTable;
                    if (dgvExcel.Columns.Count > 0)
                        dgvExcel.Columns[0].Width = 55;
                }
                finally
                {
                    if (reader != null) reader.Dispose();
                }
            }
        }

        private void ApplyFilter()
        {
            if (sourceTable == null) return;
            string q = txtSearch.Text.Trim();
            if (string.IsNullOrEmpty(q))
            {
                dgvExcel.DataSource = sourceTable;
                return;
            }
            DataTable filtered = sourceTable.Clone();
            foreach (DataRow r in sourceTable.Rows)
            {
                bool match = false;
                for (int i = 1; i < sourceTable.Columns.Count; i++)
                {
                    string val = r[i] == null ? "" : r[i].ToString();
                    if (val.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        match = true;
                        break;
                    }
                }
                if (match) filtered.ImportRow(r);
            }
            dgvExcel.DataSource = filtered;
        }

        private void SetAllChecked(bool val)
        {
            DataTable active = dgvExcel.DataSource as DataTable;
            if (active == null) return;
            foreach (DataRow r in active.Rows)
                r["Chọn"] = val;
        }

        private static string GetCell(DataRow r, params string[] names)
        {
            foreach (string n in names)
            {
                foreach (DataColumn c in r.Table.Columns)
                {
                    if (string.Equals(c.ColumnName.Trim(), n, StringComparison.OrdinalIgnoreCase))
                        return (r[c] == null ? "" : r[c].ToString()).Trim();
                }
            }
            return "";
        }

        private void BtnImport_Click(object sender, EventArgs e)
        {
            DataTable active = dgvExcel.DataSource as DataTable;
            if (active == null) return;

            try
            {
                var batch = new List<PatientModel>();
                var seenNameDob = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var skippedDup = new List<string>();
                foreach (DataRow r in active.Rows)
                {
                    bool chosen = r["Chọn"] != DBNull.Value && Convert.ToBoolean(r["Chọn"]);
                    if (!chosen) continue;

                    string stt = GetCell(r, "STT", "Mã ID", "ID");
                    string name = GetCell(r, "Họ và tên", "Họ tên", "Tên");
                    if (string.IsNullOrWhiteSpace(stt) && string.IsNullOrWhiteSpace(name))
                        continue;

                    string dob = GetCell(r, "Năm sinh", "Ngày sinh");
                    string addr = GetCell(r, "Nơi cư trú", "Địa chỉ");
                    string genderRaw = GetCell(r, "Giới tính", "Giới");
                    string gender = (genderRaw == "2" || genderRaw.ToLower().Contains("nữ") || genderRaw.ToLower() == "f") ? "Nữ" : "Nam";
                    string cccd = GetCell(r, "Số CCCD/Mã ĐD", "Số CCCD", "CCCD", "Số thẻ");
                    string unit = GetCell(r, "Đơn vị");
                    if (string.IsNullOrWhiteSpace(unit)) unit = txtDefaultUnit.Text.Trim();
                    string wdate = GetCell(r, "Ngày làm");
                    string note = GetCell(r, "Ghi chú", "Lấy mẫu");

                    string wdateIso = DatabaseHelper.ToIsoDate(wdate);
                    if (!string.IsNullOrWhiteSpace(name) && !string.IsNullOrWhiteSpace(dob))
                    {
                        string key = name.Trim() + "|" + dob.Trim() + "|" + wdateIso;
                        string dbDupStt;
                        if (seenNameDob.Contains(key) || DatabaseHelper.ExistsPatientNameAndDob(name, dob, wdateIso, null, out dbDupStt))
                        {
                            skippedDup.Add(string.Format("{0} ({1})", name.Trim(), dob.Trim()));
                            continue;
                        }
                        seenNameDob.Add(key);
                    }

                    batch.Add(new PatientModel
                    {
                        Stt = stt,
                        FullName = name,
                        Dob = dob,
                        Address = addr,
                        Gender = gender,
                        IdCard = cccd,
                        UnitName = unit,
                        WorkDate = wdate,
                        Note = note
                    });
                }

                int insertedCnt, updatedCnt;
                DatabaseHelper.UpsertPatientsBatch(batch, out insertedCnt, out updatedCnt);
                ImportedCount = insertedCnt + updatedCnt;
                string msg = string.Format("Đã thêm mới {0} bệnh nhân, ghi đè {1} bệnh nhân vào cơ sở dữ liệu.", insertedCnt, updatedCnt);
                if (skippedDup.Count > 0)
                {
                    msg += string.Format("\n\nĐã bỏ qua (không lưu, không cấp ID) {0} ca trùng Họ tên + Ngày sinh:\n- ", skippedDup.Count)
                        + string.Join("\n- ", skippedDup.Take(10));
                    if (skippedDup.Count > 10) msg += string.Format("\n... và {0} ca khác", skippedDup.Count - 10);
                }
                MessageBox.Show(msg, skippedDup.Count > 0 ? "Hoàn tất (có ca trùng)" : "Hoàn tất",
                    MessageBoxButtons.OK, skippedDup.Count > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
                this.DialogResult = DialogResult.OK;
                this.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi thêm vào cơ sở dữ liệu: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
