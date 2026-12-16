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
            this.Size = new Size(640, 540);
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
                Location = new Point(150, 12),
                Width = 80,
                MaxLength = 3,
                Font = new Font("Times New Roman", 13f, FontStyle.Bold)
            };
            top.Controls.Add(txtCode);

            top.Controls.Add(new Label { Text = "Tên đơn vị:", Location = new Point(242, 16), AutoSize = true });
            txtName = new TextBox
            {
                Location = new Point(332, 12),
                Width = 276,
                Font = new Font("Times New Roman", 13f, FontStyle.Regular)
            };
            top.Controls.Add(txtName);

            var btnFont = new Font("Times New Roman", 11.5f, FontStyle.Bold);
            btnThem = new Button { Text = "Thêm", Location = new Point(12, 54), Size = new Size(76, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnThem.Click += BtnThem_Click;

            btnSua = new Button { Text = "Sửa", Location = new Point(94, 54), Size = new Size(76, 34), Font = btnFont, Enabled = false, UseVisualStyleBackColor = true };
            btnSua.Click += BtnSua_Click;

            btnXoa = new Button { Text = "Xóa", Location = new Point(176, 54), Size = new Size(76, 34), Font = btnFont, Enabled = false, UseVisualStyleBackColor = true };
            btnXoa.Click += BtnXoa_Click;

            btnLamMoi = new Button { Text = "Làm mới", Location = new Point(258, 54), Size = new Size(90, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnLamMoi.Click += (s, e) => ClearInputs();

            var btnNhapExcel = new Button { Text = "Nhập Excel", Location = new Point(378, 54), Size = new Size(112, 34), Font = btnFont, UseVisualStyleBackColor = true };
            btnNhapExcel.Click += BtnNhapExcel_Click;

            var btnXuatExcel = new Button { Text = "Xuất Excel", Location = new Point(496, 54), Size = new Size(112, 34), Font = btnFont, UseVisualStyleBackColor = true };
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
            if (dgvUnits.Columns.Contains("code")) { dgvUnits.Columns["code"].HeaderText = "Mã đơn vị"; dgvUnits.Columns["code"].FillWeight = 25; }
            if (dgvUnits.Columns.Contains("name")) { dgvUnits.Columns["name"].HeaderText = "Tên đơn vị"; dgvUnits.Columns["name"].FillWeight = 75; }
            if (dgvUnits.Columns.Contains("last_serial")) dgvUnits.Columns["last_serial"].Visible = false;
            if (dgvUnits.Columns.Contains("last_printed_at")) dgvUnits.Columns["last_printed_at"].Visible = false;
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

                    if (items.Count == 0)
                    {
                        MessageBox.Show("Không tìm thấy mã đơn vị hợp lệ (3 chữ số) trong file Excel.",
                            "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }

                    var uniqueMap = new Dictionary<string, string>();
                    foreach (var kv in items)
                        uniqueMap[kv.Key] = kv.Value;

                    var existingMap = DatabaseHelper.GetUnitNameMap();
                    var selectedItems = ShowImportUnitsSelectionPopup(uniqueMap, existingMap);
                    if (selectedItems != null && selectedItems.Count > 0)
                    {
                        DatabaseHelper.UpsertUnitsBatch(selectedItems);
                        LoadUnits();
                        MessageBox.Show(string.Format("Đã lưu {0} mã đơn vị vào cơ sở dữ liệu.", selectedItems.Count),
                            "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi nhập Excel mã đơn vị: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }


        private List<KeyValuePair<string, string>> ShowImportUnitsSelectionPopup(
            Dictionary<string, string> excelItems,
            Dictionary<string, string> existingMap)
        {
            using (var dlg = new Form
            {
                Text = "Chọn mã đơn vị nhập từ Excel",
                Size = new Size(760, 520),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Times New Roman", 11.5f)
            })
            {
                int newCount = 0, dupCount = 0;
                foreach (var kv in excelItems)
                {
                    if (existingMap.ContainsKey(kv.Key)) dupCount++;
                    else newCount++;
                }

                var btnAll = new Button { Text = "Chọn tất cả", Location = new Point(14, 12), Size = new Size(110, 32), UseVisualStyleBackColor = true, Cursor = Cursors.Hand };
                var btnNone = new Button { Text = "Bỏ chọn", Location = new Point(132, 12), Size = new Size(96, 32), UseVisualStyleBackColor = true, Cursor = Cursors.Hand };
                var lblInfo = new Label
                {
                    Text = string.Format("Tổng: {0}  |  Mã mới (tích sẵn): {1}  |  Mã trùng (bỏ tích): {2}", excelItems.Count, newCount, dupCount),
                    Location = new Point(240, 18),
                    AutoSize = true,
                    Font = new Font("Times New Roman", 11f, FontStyle.Bold),
                    ForeColor = Color.FromArgb(30, 64, 175)
                };
                dlg.Controls.Add(btnAll);
                dlg.Controls.Add(btnNone);
                dlg.Controls.Add(lblInfo);

                var grid = new DataGridView
                {
                    Location = new Point(14, 52),
                    Size = new Size(716, 368),
                    AllowUserToAddRows = false,
                    AllowUserToDeleteRows = false,
                    RowHeadersVisible = false,
                    AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                    BackgroundColor = SystemColors.Window,
                    Font = new Font("Times New Roman", 11.5f),
                    ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                    ColumnHeadersHeight = 34
                };
                grid.RowTemplate.Height = 28;
                grid.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11.5f, FontStyle.Bold);

                var colChk = new DataGridViewCheckBoxColumn { Name = "Chon", HeaderText = "Chọn", FillWeight = 10 };
                var colCode = new DataGridViewTextBoxColumn { Name = "Code", HeaderText = "Mã đơn vị", FillWeight = 16, ReadOnly = true };
                var colName = new DataGridViewTextBoxColumn { Name = "Name", HeaderText = "Tên đơn vị (Excel)", FillWeight = 44, ReadOnly = true };
                var colStatus = new DataGridViewTextBoxColumn { Name = "Status", HeaderText = "Trạng thái", FillWeight = 30, ReadOnly = true };
                grid.Columns.AddRange(colChk, colCode, colName, colStatus);

                foreach (var kv in excelItems)
                {
                    bool isDup = existingMap.ContainsKey(kv.Key);
                    string status = isDup ? ("Trùng (đang có: " + existingMap[kv.Key] + ")") : "Mã mới";
                    int idx = grid.Rows.Add(!isDup, kv.Key, kv.Value, status);
                    if (isDup)
                    {
                        grid.Rows[idx].DefaultCellStyle.BackColor = Color.FromArgb(254, 249, 195);
                        grid.Rows[idx].Cells["Status"].Style.ForeColor = Color.FromArgb(180, 83, 9);
                    }
                    else
                    {
                        grid.Rows[idx].Cells["Status"].Style.ForeColor = Color.FromArgb(22, 163, 74);
                    }
                }
                dlg.Controls.Add(grid);

                btnAll.Click += (s, e) =>
                {
                    foreach (DataGridViewRow r in grid.Rows) r.Cells["Chon"].Value = true;
                };
                btnNone.Click += (s, e) =>
                {
                    foreach (DataGridViewRow r in grid.Rows) r.Cells["Chon"].Value = false;
                };

                var btnSave = new Button
                {
                    Text = "Lưu các mã đã chọn",
                    Location = new Point(458, 430),
                    Size = new Size(170, 36),
                    BackColor = Color.FromArgb(22, 163, 74),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                var btnCancel = new Button
                {
                    Text = "Hủy",
                    Location = new Point(636, 430),
                    Size = new Size(94, 36),
                    UseVisualStyleBackColor = true,
                    Cursor = Cursors.Hand
                };
                var result = new List<KeyValuePair<string, string>>();
                btnSave.Click += (s, e) =>
                {
                    grid.EndEdit();
                    foreach (DataGridViewRow r in grid.Rows)
                    {
                        bool ch = r.Cells["Chon"].Value != null && Convert.ToBoolean(r.Cells["Chon"].Value);
                        if (ch)
                        {
                            result.Add(new KeyValuePair<string, string>(
                                r.Cells["Code"].Value?.ToString() ?? "",
                                r.Cells["Name"].Value?.ToString() ?? ""));
                        }
                    }
                    dlg.DialogResult = DialogResult.OK;
                    dlg.Close();
                };
                btnCancel.Click += (s, e) =>
                {
                    dlg.DialogResult = DialogResult.Cancel;
                    dlg.Close();
                };
                dlg.Controls.Add(btnSave);
                dlg.Controls.Add(btnCancel);

                if (dlg.ShowDialog(this) == DialogResult.OK)
                    return result;
                return null;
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
