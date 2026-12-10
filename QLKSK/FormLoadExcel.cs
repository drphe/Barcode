using System;
using System.Data;
using System.Drawing;
using System.IO;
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
            this.Text = "CHỌN BỆNH NHÂN TỪ EXCEL ĐỂ THÊM VÀO CSDL";
            this.Size = new Size(980, 580);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Segoe UI", 9.5f);

            var top = new Panel { Dock = DockStyle.Top, Height = 52, BackColor = Color.FromArgb(235, 238, 250) };
            top.Controls.Add(new Label { Text = "Tìm nhanh:", Location = new Point(12, 16), AutoSize = true });
            txtSearch = new TextBox { Location = new Point(88, 12), Size = new Size(200, 25) };
            txtSearch.TextChanged += (s, e) => ApplyFilter();
            top.Controls.Add(txtSearch);

            top.Controls.Add(new Label { Text = "Đơn vị mặc định:", Location = new Point(305, 16), AutoSize = true });
            txtDefaultUnit = new TextBox { Location = new Point(420, 12), Size = new Size(160, 25) };
            top.Controls.Add(txtDefaultUnit);

            var btnAll = new Button { Text = "Chọn tất cả", Location = new Point(595, 11), Size = new Size(95, 28) };
            btnAll.Click += (s, e) => SetAllChecked(true);
            var btnNone = new Button { Text = "Bỏ chọn", Location = new Point(698, 11), Size = new Size(80, 28) };
            btnNone.Click += (s, e) => SetAllChecked(false);
            var btnImport = new Button
            {
                Text = "➕ Thêm dòng đã chọn",
                Location = new Point(790, 10),
                Size = new Size(165, 30),
                BackColor = Color.FromArgb(40, 130, 80),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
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
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            };

            this.Controls.Add(dgvExcel);
            this.Controls.Add(top);
        }

        private void LoadExcelFile(string filePath)
        {
            using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                var ds = reader.AsDataSet(new ExcelDataSetConfiguration
                {
                    ConfigureDataTable = _ => new ExcelDataTableConfiguration { UseHeaderRow = true }
                });
                if (ds.Tables.Count == 0)
                    throw new Exception("File Excel không có sheet dữ liệu.");

                DataTable raw = ds.Tables.Contains("DATA") ? ds.Tables["DATA"] : ds.Tables[0];
                sourceTable = raw.Copy();

                var chkCol = new DataColumn("Chọn", typeof(bool)) { DefaultValue = true };
                sourceTable.Columns.Add(chkCol);
                chkCol.SetOrdinal(0);
                foreach (DataRow r in sourceTable.Rows)
                    r["Chọn"] = true;

                dgvExcel.DataSource = sourceTable;
                if (dgvExcel.Columns.Count > 0)
                    dgvExcel.Columns[0].Width = 55;
            }
        }

        private void ApplyFilter()
        {
            if (sourceTable == null) return;
            string q = txtSearch.Text.Trim().Replace("'", "''");
            if (string.IsNullOrEmpty(q))
            {
                sourceTable.DefaultView.RowFilter = "";
                return;
            }
            var parts = new System.Collections.Generic.List<string>();
            foreach (DataColumn col in sourceTable.Columns)
            {
                if (col.DataType == typeof(string))
                    parts.Add(string.Format("[{0}] LIKE '%{1}%'", col.ColumnName, q));
            }
            sourceTable.DefaultView.RowFilter = string.Join(" OR ", parts);
        }

        private void SetAllChecked(bool val)
        {
            if (sourceTable == null) return;
            foreach (DataRowView rv in sourceTable.DefaultView)
                rv["Chọn"] = val;
        }

        private static string GetCell(DataRow r, params string[] names)
        {
            foreach (string n in names)
            {
                foreach (DataColumn c in r.Table.Columns)
                {
                    if (string.Equals(c.ColumnName.Trim(), n, StringComparison.OrdinalIgnoreCase))
                        return (r[c]?.ToString() ?? "").Trim();
                }
            }
            return "";
        }

        private void BtnImport_Click(object sender, EventArgs e)
        {
            if (sourceTable == null) return;
            int added = 0;
            foreach (DataRow r in sourceTable.Rows)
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
                string note = GetCell(r, "Ghi chú");

                DatabaseHelper.InsertPatient(new PatientModel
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
                added++;
            }
            ImportedCount = added;
            MessageBox.Show(string.Format("Đã thêm {0} bệnh nhân vào cơ sở dữ liệu SQLite.", added),
                "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
