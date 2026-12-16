using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class FormInBarcode : Form
    {
        private class UnitRecord
        {
            public string Code { get; set; }
            public string Name { get; set; }
            public long LastSerial { get; set; }
            public string LastDate { get; set; }
        }

        private TextBox txtUnitCode;
        private TextBox txtUnitName;
        private TextBox txtQuantity;
        private TextBox txtStartNo;
        private TextBox txtEndNo;
        private ComboBox cboTubes;
        private Button btnPrint;
        private TextBox txtSearch;
        private Button btnAddUnitToDb;
        private Button btnDeleteRecent;
        private DataGridView dgvRecent;
        private Label lblNextIdInfo;

        private List<UnitRecord> allUnits = new List<UnitRecord>();
        private string selectedPrinter;

        public FormInBarcode(string printerName)
        {
            selectedPrinter = printerName ?? "";
            BuildUI();
            LoadUnits();
            RefreshGrid("");
            UpdateEndNo();
        }

        private void BuildUI()
        {
            this.Text = "IN BARCODE";
            this.Size = new Size(920, 478);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 12f, FontStyle.Regular);

            var pnlLeft = new GroupBox
            {
                Text = "Thông tin in barcode",
                Location = new Point(12, 12),
                Size = new Size(410, 414),
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };

            int y = 30;
            AddField(pnlLeft, "Mã đơn vị (3 số):", ref txtUnitCode, y, "100");
            txtUnitCode.TextChanged += (s, e) => OnUnitCodeChanged();
            lblNextIdInfo = new Label
            {
                Text = "",
                Location = new Point(176, y + 30),
                Size = new Size(224, 18),
                Font = new Font("Times New Roman", 9.5f, FontStyle.Italic | FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 64, 175)
            };
            pnlLeft.Controls.Add(lblNextIdInfo);
            y += 54;
            AddField(pnlLeft, "Tên đơn vị:", ref txtUnitName, y, "");
            y += 42;
            AddField(pnlLeft, "Số lượng:", ref txtQuantity, y, "10");
            txtQuantity.TextChanged += (s, e) => UpdateEndNo();
            y += 42;
            AddField(pnlLeft, "Số bắt đầu:", ref txtStartNo, y, "100001");
            txtStartNo.TextChanged += (s, e) => UpdateEndNo();
            y += 42;
            AddField(pnlLeft, "Số kết thúc (auto):", ref txtEndNo, y, "");
            txtEndNo.ReadOnly = true;
            txtEndNo.BackColor = Color.WhiteSmoke;
            y += 42;

            pnlLeft.Controls.Add(new Label
            {
                Text = "Số ống (1-5):",
                Location = new Point(14, y + 4),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular)
            });
            cboTubes = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(176, y),
                Size = new Size(216, 28),
                Font = new Font("Times New Roman", 12.5f, FontStyle.Regular)
            };
            for (int t = 1; t <= 5; t++) cboTubes.Items.Add(t.ToString());
            cboTubes.SelectedIndex = 0;
            pnlLeft.Controls.Add(cboTubes);
            y += 46;

            btnPrint = new Button
            {
                Text = "IN BARCODE",
                Font = new Font("Times New Roman", 12.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(40, 120, 200),
                ForeColor = Color.White,
                Location = new Point(105, y),
                Size = new Size(200, 40)
            };
            btnPrint.Click += BtnPrint_Click;
            pnlLeft.Controls.Add(btnPrint);

            var pnlRight = new GroupBox
            {
                Text = "Đã in gần đây",
                Location = new Point(434, 12),
                Size = new Size(458, 414),
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };

            pnlRight.Controls.Add(new Label
            {
                Text = "Tìm kiếm:",
                Location = new Point(12, 34),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular)
            });
            txtSearch = new TextBox
            {
                Location = new Point(94, 30),
                Size = new Size(162, 28),
                Font = new Font("Times New Roman", 12.5f, FontStyle.Regular)
            };
            txtSearch.TextChanged += (s, e) => RefreshGrid(txtSearch.Text);
            pnlRight.Controls.Add(txtSearch);

            btnAddUnitToDb = new Button
            {
                Text = "Thêm vào DS",
                Location = new Point(262, 29),
                Size = new Size(110, 30),
                Font = new Font("Times New Roman", 11f, FontStyle.Bold),
                Enabled = false,
                UseVisualStyleBackColor = true
            };
            btnAddUnitToDb.Click += BtnAddUnitToDb_Click;
            pnlRight.Controls.Add(btnAddUnitToDb);

            btnDeleteRecent = new Button
            {
                Text = "Xóa",
                Location = new Point(378, 29),
                Size = new Size(66, 30),
                Font = new Font("Times New Roman", 11f, FontStyle.Bold),
                Enabled = false,
                UseVisualStyleBackColor = true
            };
            btnDeleteRecent.Click += BtnDeleteRecent_Click;
            pnlRight.Controls.Add(btnDeleteRecent);

            dgvRecent = new DataGridView
            {
                Location = new Point(12, 68),
                Size = new Size(432, 332),
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular),
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 38
            };
            dgvRecent.RowTemplate.Height = 28;
            dgvRecent.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11.5f, FontStyle.Bold);
            dgvRecent.Columns.Add("Code", "Mã");
            dgvRecent.Columns.Add("Name", "Tên đơn vị");
            dgvRecent.Columns.Add("Serial", "Serial cuối");
            dgvRecent.Columns.Add("Date", "Ngày in");
            dgvRecent.CellClick += DgvRecent_CellClick;
            dgvRecent.SelectionChanged += (s, e) => UpdateRecentRowButtons();
            pnlRight.Controls.Add(dgvRecent);

            this.Controls.Add(pnlLeft);
            this.Controls.Add(pnlRight);
            UIHelper.ApplyFormStyle(this);
        }

        private void AddField(Control parent, string label, ref TextBox tb, int y, string def)
        {
            parent.Controls.Add(new Label
            {
                Text = label,
                Location = new Point(14, y + 4),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular)
            });
            tb = new TextBox
            {
                Location = new Point(176, y),
                Size = new Size(216, 28),
                Text = def,
                Font = new Font("Times New Roman", 12.5f, FontStyle.Regular)
            };
            parent.Controls.Add(tb);
        }

        private void UpdateEndNo()
        {
            long start, qty;
            if (long.TryParse(txtStartNo.Text.Trim(), out start) && long.TryParse(txtQuantity.Text.Trim(), out qty) && qty > 0)
            {
                long end = start + qty - 1;
                txtEndNo.Text = end.ToString().PadLeft(txtStartNo.Text.Trim().Length, '0');
            }
            else
            {
                txtEndNo.Text = "";
            }
        }

        private void OnUnitCodeChanged()
        {
            string code = txtUnitCode.Text.Trim();
            if (code.Length == 3 && code.All(char.IsDigit))
            {
                var match = allUnits.FirstOrDefault(u => u.Code == code);
                string dbName = DatabaseHelper.GetUnitNameByCode(code);
                if (!string.IsNullOrEmpty(dbName))
                    txtUnitName.Text = dbName;
                else if (match != null && !string.IsNullOrEmpty(match.Name))
                    txtUnitName.Text = match.Name;

                int yr = DateTime.Now.Year;
                string nextInYear = DatabaseHelper.GetNextAvailableBarcodeInYear(code, yr);
                if (lblNextIdInfo != null)
                    lblNextIdInfo.Text = string.Format("Số tiếp theo (từ 01/01/{0}): {1}", yr, nextInYear);
                txtStartNo.Text = nextInYear;
            }
            else
            {
                if (lblNextIdInfo != null) lblNextIdInfo.Text = "";
            }
        }

        private void DgvRecent_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            var row = dgvRecent.Rows[e.RowIndex];
            string code = row.Cells[0].Value?.ToString() ?? "";
            string name = row.Cells[1].Value?.ToString() ?? "";
            long lastSerial = 0;
            long.TryParse(row.Cells[2].Value?.ToString() ?? "0", out lastSerial);

            txtUnitCode.Text = code;
            txtUnitName.Text = name;
            txtStartNo.Text = (lastSerial + 1).ToString().PadLeft(6, '0');
            UpdateRecentRowButtons();
        }

        private void UpdateRecentRowButtons()
        {
            if (btnAddUnitToDb == null || btnDeleteRecent == null || dgvRecent == null) return;
            bool hasRow = dgvRecent.CurrentRow != null && !dgvRecent.CurrentRow.IsNewRow;
            btnDeleteRecent.Enabled = hasRow;
            if (!hasRow)
            {
                btnAddUnitToDb.Enabled = false;
                return;
            }
            string code = (dgvRecent.CurrentRow.Cells[0].Value?.ToString() ?? "").Trim();
            bool validCode = code.Length == 3 && code.All(char.IsDigit);
            bool existsInDb = validCode && !string.IsNullOrEmpty(DatabaseHelper.GetUnitNameByCode(code));
            btnAddUnitToDb.Enabled = validCode && !existsInDb;
        }

        private void BtnAddUnitToDb_Click(object sender, EventArgs e)
        {
            if (dgvRecent.CurrentRow == null || dgvRecent.CurrentRow.IsNewRow) return;
            string code = (dgvRecent.CurrentRow.Cells[0].Value?.ToString() ?? "").Trim();
            string name = (dgvRecent.CurrentRow.Cells[1].Value?.ToString() ?? "").Trim();
            if (string.IsNullOrEmpty(name))
                name = txtUnitName.Text.Trim();

            if (string.IsNullOrEmpty(name))
            {
                MessageBox.Show("Đơn vị này chưa có tên. Vui lòng nhập Tên đơn vị ở khung bên trái rồi bấm lại.",
                    "Thiếu tên đơn vị", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtUnitName.Focus();
                return;
            }

            try
            {
                DatabaseHelper.InsertUnit(code, name);
                btnAddUnitToDb.Enabled = false;
                MessageBox.Show(string.Format("Đã thêm mã đơn vị '{0} - {1}' vào bảng Mã đơn vị!", code, name),
                    "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không thể thêm mã đơn vị: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnDeleteRecent_Click(object sender, EventArgs e)
        {
            if (dgvRecent.CurrentRow == null || dgvRecent.CurrentRow.IsNewRow) return;
            string code = (dgvRecent.CurrentRow.Cells[0].Value?.ToString() ?? "").Trim();
            string name = (dgvRecent.CurrentRow.Cells[1].Value?.ToString() ?? "").Trim();

            if (MessageBox.Show(string.Format("Xóa lịch sử mã đã in '{0} - {1}'?", code, name),
                "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            allUnits.RemoveAll(u => u.Code == code);
            var lines = allUnits.Select(u => string.Format("{0}	{1}	{2}	{3}", u.Code, u.Name, u.LastSerial, u.LastDate));
            File.WriteAllLines(UnitsFilePath(), lines, Encoding.UTF8);

            if (txtUnitCode.Text.Trim() == code)
                txtStartNo.Text = code + "001";

            RefreshGrid(txtSearch.Text);
            UpdateRecentRowButtons();
        }

        private string UnitsFilePath()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "TubeCode");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "units_history.tsv");
        }

        private void LoadUnits()
        {
            allUnits.Clear();
            string path = UnitsFilePath();
            if (!File.Exists(path)) return;
            foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
            {
                var parts = line.Split('\t');
                if (parts.Length >= 4)
                {
                    long ser = 0;
                    long.TryParse(parts[2], out ser);
                    allUnits.Add(new UnitRecord
                    {
                        Code = parts[0],
                        Name = parts[1],
                        LastSerial = ser,
                        LastDate = parts[3]
                    });
                }
            }
        }

        private void SaveUnit(string code, string name, long endSerial)
        {
            string today = DateTime.Now.ToString("dd/MM/yyyy");
            allUnits.RemoveAll(u => u.Code == code);
            allUnits.Insert(0, new UnitRecord
            {
                Code = code,
                Name = name,
                LastSerial = endSerial,
                LastDate = today
            });
            var lines = allUnits.Select(u => string.Format("{0}\t{1}\t{2}\t{3}", u.Code, u.Name, u.LastSerial, u.LastDate));
            File.WriteAllLines(UnitsFilePath(), lines, Encoding.UTF8);
        }

        private void RefreshGrid(string filter)
        {
            dgvRecent.Rows.Clear();
            string q = (filter ?? "").Trim().ToLower();
            var list = allUnits
                .Where(u => string.IsNullOrEmpty(q) || u.Code.ToLower().Contains(q) || u.Name.ToLower().Contains(q));
            foreach (var u in list)
                dgvRecent.Rows.Add(u.Code, u.Name, u.LastSerial.ToString(), u.LastDate);
            UpdateRecentRowButtons();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            string code = txtUnitCode.Text.Trim();
            string name = txtUnitName.Text.Trim();
            long qty, start;
            if (code.Length != 3 || !code.All(char.IsDigit))
            {
                MessageBox.Show("Mã đơn vị phải gồm 3 chữ số (VD: 100)", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!long.TryParse(txtQuantity.Text.Trim(), out qty) || qty <= 0)
            {
                MessageBox.Show("Số lượng phải > 0", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (!long.TryParse(txtStartNo.Text.Trim(), out start) || txtStartNo.Text.Trim().Length < 4)
            {
                MessageBox.Show("Số bắt đầu không hợp lệ (VD: 100001)", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            int tubes = cboTubes.SelectedIndex + 1;
            long end = start + qty - 1;
            int padLen = txtStartNo.Text.Trim().Length;

            var items = new List<BarcodePrintItem>();
            long countInRound = end - start + 1;
            string unitUpper = (name ?? "").Trim().ToUpper();
            for (int t = 1; t <= tubes; t++)
            {
                for (long s = start; s <= end; s++)
                {
                    string fullCode = s.ToString().PadLeft(padLen, '0');
                    items.Add(new BarcodePrintItem
                    {
                        Code = fullCode,
                        Title = unitUpper,
                        TubeIndex = t,
                        TubeTotal = tubes
                    });
                }
                if (countInRound % 2 != 0)
                {
                    items.Add(new BarcodePrintItem { Code = "", Title = "", SubTitle = "" });
                }
            }

            try
            {
                BarcodeHelper.PrintBatchWindows(items, selectedPrinter);

                SaveUnit(code, name, end);
                RefreshGrid(txtSearch.Text);
                MessageBox.Show("Đã gửi lệnh in hàng loạt.",
                    "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi in barcode: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
