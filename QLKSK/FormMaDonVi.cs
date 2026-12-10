using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ExcelDataReader;

namespace QLKhamsuckhoe
{
    public class FormMaDonVi : Form
    {
        private TextBox txtCode;
        private TextBox txtName;
        private TextBox txtSearch;
        private Button btnThem;
        private Button btnSua;
        private Button btnXoa;
        private Button btnLamMoi;
        private DataGridView dgvUnits;
        private long? editingSid = null;

        public FormMaDonVi()
        {
            BuildUI();
            LoadUnits();
        }

        private void BuildUI()
        {
            this.Text = "Quản lý Mã đơn vị";
            this.Size = new Size(800, 540);
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 12f, FontStyle.Regular);

            var top = new Panel
            {
                Dock = DockStyle.Top,
                Height = 152,
                Padding = new Padding(10),
                BorderStyle = BorderStyle.FixedSingle
            };

            top.Controls.Add(new Label { Text = "Mã đơn vị (3 số):", Location = new Point(12, 16), AutoSize = true });
            txtCode = new TextBox
            {
                Location = new Point(155, 12),
                Width = 90,
                MaxLength = 3,
                Font = new Font("Times New Roman", 13f, FontStyle.Bold)
            };
            top.Controls.Add(txtCode);

            top.Controls.Add(new Label { Text = "Tên đơn vị:", Location = new Point(260, 16), AutoSize = true });
            txtName = new TextBox
            {
                Location = new Point(355, 12),
                Width = 410,
                Font = new Font("Times New Roman", 13f, FontStyle.Regular)
            };
            top.Controls.Add(txtName);

            var btnFont = new Font("Times New Roman", 11.5f, FontStyle.Bold);
            btnThem = new Button { Text = "Thêm", Location = new Point(12, 54), Size = new Size(90, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnThem.Click += BtnThem_Click;

            btnSua = new Button { Text = "Sửa", Location = new Point(110, 54), Size = new Size(90, 34), Font = btnFont, Enabled = false, UseVisualStyleBackColor = true };
            btnSua.Click += BtnSua_Click;

            btnXoa = new Button { Text = "Xóa", Location = new Point(208, 54), Size = new Size(90, 34), Font = btnFont, Enabled = false, UseVisualStyleBackColor = true };
            btnXoa.Click += BtnXoa_Click;

            btnLamMoi = new Button { Text = "Làm mới", Location = new Point(306, 54), Size = new Size(100, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnLamMoi.Click += (s, e) => ClearInputs();

            var btnNhapExcel = new Button { Text = "Nhập Excel", Location = new Point(515, 54), Size = new Size(120, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnNhapExcel.Click += BtnNhapExcel_Click;

            var btnXuatExcel = new Button { Text = "Xuất Excel", Location = new Point(645, 54), Size = new Size(120, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnXuatExcel.Click += BtnXuatExcel_Click;

            top.Controls.Add(btnThem);
            top.Controls.Add(btnSua);
            top.Controls.Add(btnXoa);
            top.Controls.Add(btnLamMoi);
            top.Controls.Add(btnNhapExcel);
            top.Controls.Add(btnXuatExcel);

            top.Controls.Add(new Label { Text = "Tìm kiếm:", Location = new Point(12, 106), AutoSize = true });
            txtSearch = new TextBox
            {
                Location = new Point(98, 102),
                Width = 340,
                Font = new Font("Times New Roman", 12.5f, FontStyle.Regular)
            };
            txtSearch.TextChanged += (s, e) => LoadUnits();
            top.Controls.Add(txtSearch);

            var btnTim = new Button { Text = "Tìm", Location = new Point(448, 100), Size = new Size(80, 32), Font = btnFont, UseVisualStyleBackColor = true };
            btnTim.Click += (s, e) => LoadUnits();
            top.Controls.Add(btnTim);

            dgvUnits = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 12.5f, FontStyle.Regular)
            };
            dgvUnits.RowTemplate.Height = 28;
            dgvUnits.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing;
            dgvUnits.ColumnHeadersHeight = 40;
            dgvUnits.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 12f, FontStyle.Bold);
            dgvUnits.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgvUnits.CellClick += DgvUnits_CellClick;

            this.Controls.Add(dgvUnits);
            this.Controls.Add(top);
            UIHelper.ApplyFormStyle(this);
        }

        private void LoadUnits()
        {
            DataTable dt = DatabaseHelper.SearchUnits(txtSearch != null ? txtSearch.Text : "");
            dgvUnits.DataSource = dt;
            if (dgvUnits.Columns.Contains("sid")) dgvUnits.Columns["sid"].Visible = false;
            if (dgvUnits.Columns.Contains("code")) { dgvUnits.Columns["code"].HeaderText = "Mã đơn vị"; dgvUnits.Columns["code"].FillWeight = 20; }
            if (dgvUnits.Columns.Contains("name")) { dgvUnits.Columns["name"].HeaderText = "Tên đơn vị"; dgvUnits.Columns["name"].FillWeight = 45; }
            if (dgvUnits.Columns.Contains("last_serial")) { dgvUnits.Columns["last_serial"].HeaderText = "STT gần nhất"; dgvUnits.Columns["last_serial"].FillWeight = 15; }
            if (dgvUnits.Columns.Contains("last_printed_at")) { dgvUnits.Columns["last_printed_at"].HeaderText = "Lần in gần nhất"; dgvUnits.Columns["last_printed_at"].FillWeight = 20; }
        }

        private bool ValidateInputs(out string code, out string name)
        {
            code = txtCode.Text.Trim();
            name = txtName.Text.Trim();
            if (!Regex.IsMatch(code, @"^\d{3}$"))
            {
                MessageBox.Show("Mã đơn vị phải gồm đúng 3 chữ số (ví dụ: 101).", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtCode.Focus();
                return false;
            }
            if (string.IsNullOrWhiteSpace(name))
            {
                MessageBox.Show("Vui lòng nhập tên đơn vị.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtName.Focus();
                return false;
            }
            return true;
        }

        private void BtnThem_Click(object sender, EventArgs e)
        {
            string code, name;
            if (!ValidateInputs(out code, out name)) return;
            try
            {
                DatabaseHelper.InsertUnit(code, name);
                ClearInputs();
                LoadUnits();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể thêm mã đơn vị (có thể mã đã tồn tại): " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnSua_Click(object sender, EventArgs e)
        {
            if (editingSid == null) return;
            string code, name;
            if (!ValidateInputs(out code, out name)) return;
            try
            {
                DatabaseHelper.UpdateUnit(editingSid.Value, code, name);
                ClearInputs();
                LoadUnits();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể cập nhật mã đơn vị: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnXoa_Click(object sender, EventArgs e)
        {
            if (editingSid == null) return;
            if (MessageBox.Show("Xóa mã đơn vị '" + txtCode.Text + " - " + txtName.Text + "'?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                DatabaseHelper.DeleteUnit(editingSid.Value);
                ClearInputs();
                LoadUnits();
            }
        }

        private void BtnNhapExcel_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls;*.csv", Title = "Chọn file Excel danh sách mã đơn vị" })
            {
                if (ofd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var items = new List<KeyValuePair<string, string>>();
                    using (var stream = File.Open(ofd.FileName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    {
                        IExcelDataReader reader = string.Equals(Path.GetExtension(ofd.FileName), ".csv", StringComparison.OrdinalIgnoreCase)
                            ? ExcelReaderFactory.CreateCsvReader(stream)
                            : ExcelReaderFactory.CreateReader(stream);
                        using (reader)
                        {
                            var ds = reader.AsDataSet(new ExcelDataSetConfiguration
                            {
                                ConfigureDataTable = _ => new ExcelDataTableConfiguration { UseHeaderRow = true }
                            });
                            if (ds.Tables.Count == 0) throw new Exception("File không có dữ liệu.");
                            DataTable tbl = ds.Tables[0];

                            int colCode = -1, colName = -1;
                            for (int i = 0; i < tbl.Columns.Count; i++)
                            {
                                string h = (tbl.Columns[i].ColumnName ?? "").Trim().ToLower();
                                if (colCode < 0 && (h.Contains("mã") || h.Contains("code"))) colCode = i;
                                else if (colName < 0 && (h.Contains("tên") || h.Contains("đơn vị") || h.Contains("name"))) colName = i;
                            }
                            if (colCode < 0) colCode = 0;
                            if (colName < 0) colName = tbl.Columns.Count > 1 ? 1 : 0;

                            foreach (DataRow r in tbl.Rows)
                            {
                                string rawCode = (r[colCode] == null ? "" : r[colCode].ToString()).Trim();
                                string rawName = (r[colName] == null ? "" : r[colName].ToString()).Trim();
                                if (string.IsNullOrEmpty(rawCode) || string.IsNullOrEmpty(rawName)) continue;

                                long num;
                                if (long.TryParse(rawCode, out num))
                                    rawCode = num.ToString().PadLeft(3, '0');
                                if (rawCode.Length > 3) rawCode = rawCode.Substring(0, 3);
                                if (!Regex.IsMatch(rawCode, @"^\d{3}$")) continue;

                                items.Add(new KeyValuePair<string, string>(rawCode, rawName));
                            }
                        }
                    }

                    DatabaseHelper.UpsertUnitsBatch(items);
                    LoadUnits();
                    MessageBox.Show(string.Format("Đã nhập {0} mã đơn vị vào cơ sở dữ liệu.", items.Count),
                        "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi nhập Excel mã đơn vị: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnXuatExcel_Click(object sender, EventArgs e)
        {
            if (dgvUnits.Rows.Count == 0)
            {
                MessageBox.Show("Không có mã đơn vị nào để xuất.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = "DanhSach_MaDonVi_" + DateTime.Now.ToString("yyyyMMdd") + ".xlsx"
            })
            {
                if (sfd.ShowDialog(this) == DialogResult.OK)
                {
                    try
                    {
                        ExcelExporter.ExportUnitsSheet(sfd.FileName, dgvUnits);
                        MessageBox.Show("Đã xuất file Excel: " + sfd.FileName, "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Lỗi xuất Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void DgvUnits_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (dgvUnits.CurrentRow == null || dgvUnits.CurrentRow.IsNewRow) return;
            long sid;
            if (!long.TryParse(dgvUnits.CurrentRow.Cells["sid"].Value?.ToString(), out sid)) return;
            editingSid = sid;
            txtCode.Text = dgvUnits.CurrentRow.Cells["code"].Value?.ToString() ?? "";
            txtName.Text = dgvUnits.CurrentRow.Cells["name"].Value?.ToString() ?? "";
            btnSua.Enabled = true;
            btnXoa.Enabled = true;
        }

        private void ClearInputs()
        {
            editingSid = null;
            txtCode.Text = "";
            txtName.Text = "";
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            txtCode.Focus();
        }
    }
}
