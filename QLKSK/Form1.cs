using System;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class Form1 : Form
    {
        private TextBox txtStt;
        private Button btnRefresh;
        private TextBox txtTen;
        private TextBox txtNamSinh;
        private ComboBox cboGioiTinh;
        private TextBox txtCccd;
        private TextBox txtDiaChi;
        private TextBox txtDonVi;

        private Button btnThem;
        private Button btnSua;
        private Button btnXoa;
        private Button btnXuatExcel;
        private Button btnInDanhSach;

        private CheckBox chkAutoId;
        private TextBox txtAutoStartId;
        private ComboBox cboPrintMode;
        private Button btnPickPrinter;

        private DateTimePicker dtTuNgay;
        private DateTimePicker dtDenNgay;
        private TextBox txtTimKiem;
        private Button btnTimKiem;
        private Label lblTong;

        private DataGridView dgvDanhSach;

        private long? editingId = null;
        private string selectedPrinterName = "";

        public Form1()
        {
            DatabaseHelper.InitDatabase();
            selectedPrinterName = BarcodeHelper.LoadSavedPrinterName();
            BuildUI();
            LoadTable();
        }

        private void BuildUI()
        {
            this.Text = "Công cụ KSK";
            this.Size = new Size(1220, 740);
            this.MinimumSize = new Size(1020, 620);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(205, 208, 246);
            this.Font = new Font("Segoe UI", 10f);

            // 1. Menu trên cùng: File (Load Excel, Thoát) | BarCode (Tạo Barcode, In Barcode)
            var menu = new MenuStrip();
            var mFile = new ToolStripMenuItem("File");
            var mLoadExcel = new ToolStripMenuItem("Load Excel...");
            mLoadExcel.Click += MLoadExcel_Click;
            var mExit = new ToolStripMenuItem("Thoát");
            mExit.Click += (s, e) => Application.Exit();
            mFile.DropDownItems.Add(mLoadExcel);
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add(mExit);

            var mBarcode = new ToolStripMenuItem("BarCode");
            var mTaoBarcode = new ToolStripMenuItem("Tạo Barcode");
            mTaoBarcode.Click += OpenBarcodePopup;
            var mInBarcode = new ToolStripMenuItem("In Barcode");
            mInBarcode.Click += OpenBarcodePopup;
            mBarcode.DropDownItems.Add(mTaoBarcode);
            mBarcode.DropDownItems.Add(mInBarcode);

            menu.Items.Add(mFile);
            menu.Items.Add(mBarcode);
            this.MainMenuStrip = menu;
            this.Controls.Add(menu);

            // 2. Banner tiêu đề
            var lblBanner = new Label
            {
                Text = "CÔNG CỤ KSK — KHOA XÉT NGHIỆM",
                Dock = DockStyle.Top,
                Height = 38,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 16f, FontStyle.Bold),
                ForeColor = Color.FromArgb(190, 55, 10),
                BackColor = Color.FromArgb(205, 208, 246)
            };
            this.Controls.Add(lblBanner);
            lblBanner.BringToFront();

            // 3. Khu vực trên (Thông tin bên trái + Tìm kiếm bên phải)
            var topContainer = new Panel
            {
                Dock = DockStyle.Top,
                Height = 225,
                Padding = new Padding(8, 2, 8, 4)
            };

            var grpInfo = new GroupBox
            {
                Text = "Thông tin",
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };

            var grpSearch = new GroupBox
            {
                Text = "Tìm kiếm",
                Dock = DockStyle.Right,
                Width = 310,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };

            BuildInfoGroup(grpInfo);
            BuildSearchGroup(grpSearch);

            topContainer.Controls.Add(grpInfo);
            topContainer.Controls.Add(grpSearch);
            this.Controls.Add(topContainer);
            topContainer.BringToFront();

            // 4. Bảng Danh sách bên dưới
            var grpList = new GroupBox
            {
                Text = "Danh sách",
                Dock = DockStyle.Fill,
                Padding = new Padding(6),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };

            dgvDanhSach = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.FromArgb(0, 120, 120),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            dgvDanhSach.CellClick += DgvDanhSach_CellClick;
            grpList.Controls.Add(dgvDanhSach);

            this.Controls.Add(grpList);
            grpList.BringToFront();
        }

        private TextBox MakeInput(int x, int y, int w)
        {
            return new TextBox
            {
                Location = new Point(x, y),
                Size = new Size(w, 25),
                Font = new Font("Segoe UI", 10f, FontStyle.Regular)
            };
        }

        private Label MakeLabel(string text, int x, int y)
        {
            return new Label
            {
                Text = text,
                Location = new Point(x, y + 3),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
        }

        private void BuildInfoGroup(GroupBox grp)
        {
            // Hàng 1: STT | Nút Refresh | Tên (Quét QR CCCD) | Năm sinh
            int y1 = 26;
            grp.Controls.Add(MakeLabel("STT:", 12, y1));
            txtStt = MakeInput(52, y1, 125);
            txtStt.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    txtTen.Focus();
                }
            };
            grp.Controls.Add(txtStt);

            btnRefresh = new Button
            {
                Text = "🔄",
                Location = new Point(182, y1 - 1),
                Size = new Size(34, 27),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            btnRefresh.Click += (s, e) => ClearForm();
            grp.Controls.Add(btnRefresh);

            grp.Controls.Add(MakeLabel("Tên:", 228, y1));
            txtTen = MakeInput(268, y1, 310);
            txtTen.KeyDown += TxtTen_KeyDown;
            grp.Controls.Add(txtTen);

            grp.Controls.Add(MakeLabel("Năm sinh:", 592, y1));
            txtNamSinh = MakeInput(668, y1, 145);
            grp.Controls.Add(txtNamSinh);

            // Hàng 2: Giới tính | Căn cước | Địa chỉ | Đơn vị
            int y2 = 64;
            grp.Controls.Add(MakeLabel("Giới tính:", 12, y2));
            cboGioiTinh = new ComboBox
            {
                Location = new Point(82, y2),
                Size = new Size(95, 26),
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            cboGioiTinh.Items.AddRange(new object[] { "Nam", "Nữ" });
            cboGioiTinh.SelectedIndex = 0;
            grp.Controls.Add(cboGioiTinh);

            grp.Controls.Add(MakeLabel("Căn cước:", 190, y2));
            txtCccd = MakeInput(268, y2, 145);
            grp.Controls.Add(txtCccd);

            grp.Controls.Add(MakeLabel("Địa chỉ:", 425, y2));
            txtDiaChi = MakeInput(485, y2, 165);
            grp.Controls.Add(txtDiaChi);

            grp.Controls.Add(MakeLabel("Đơn vị:", 662, y2));
            txtDonVi = MakeInput(720, y2, 140);
            grp.Controls.Add(txtDonVi);

            // Hàng 3: Các nút chức năng (Thêm, Sửa, Xóa, Xuất Excel, In danh sách)
            int y3 = 108;
            var btnFont = new Font("Segoe UI", 9.5f, FontStyle.Bold);
            btnThem = new Button { Text = "➕ Thêm", Location = new Point(12, y3), Size = new Size(105, 34), Font = btnFont };
            btnThem.Click += BtnThem_Click;

            btnSua = new Button { Text = "✏ Sửa", Location = new Point(126, y3), Size = new Size(100, 34), Font = btnFont, Enabled = false };
            btnSua.Click += BtnSua_Click;

            btnXoa = new Button { Text = "🗑 Xóa", Location = new Point(235, y3), Size = new Size(100, 34), Font = btnFont, Enabled = false };
            btnXoa.Click += BtnXoa_Click;

            btnXuatExcel = new Button { Text = "📊 Xuất Excel", Location = new Point(344, y3), Size = new Size(125, 34), Font = btnFont };
            btnXuatExcel.Click += BtnXuatExcel_Click;

            btnInDanhSach = new Button
            {
                Text = "🖨 In danh sách",
                Location = new Point(478, y3),
                Size = new Size(140, 34),
                Font = btnFont,
                BackColor = Color.FromArgb(40, 120, 200),
                ForeColor = Color.White
            };
            btnInDanhSach.Click += (s, e) =>
            {
                using (var dlg = new FormInDanhSach(dgvDanhSach))
                    dlg.ShowDialog(this);
            };

            grp.Controls.Add(btnThem);
            grp.Controls.Add(btnSua);
            grp.Controls.Add(btnXoa);
            grp.Controls.Add(btnXuatExcel);
            grp.Controls.Add(btnInDanhSach);

            // Hàng 4: Checkbox tăng ID & mã ID bắt đầu cùng khung Thông tin
            int y4 = 158;
            chkAutoId = new CheckBox
            {
                Text = "Tự động tăng ID & in 4 barcode",
                Location = new Point(14, y4 + 3),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.DarkBlue
            };
            chkAutoId.CheckedChanged += ChkAutoId_CheckedChanged;
            grp.Controls.Add(chkAutoId);

            grp.Controls.Add(MakeLabel("Mã ID bắt đầu:", 245, y4));
            txtAutoStartId = MakeInput(348, y4, 105);
            txtAutoStartId.Text = "100001";
            txtAutoStartId.TextChanged += (s, e) =>
            {
                if (chkAutoId.Checked)
                    txtStt.Text = txtAutoStartId.Text.Trim();
            };
            grp.Controls.Add(txtAutoStartId);

            cboPrintMode = new ComboBox
            {
                Location = new Point(465, y4),
                Size = new Size(190, 26),
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            cboPrintMode.Items.Add("Máy in phổ thông (4 tem)");
            cboPrintMode.Items.Add("BarTender (.btw - 4 tem)");
            cboPrintMode.SelectedIndex = 0;
            grp.Controls.Add(cboPrintMode);

            btnPickPrinter = new Button
            {
                Text = string.IsNullOrEmpty(selectedPrinterName) ? "Chọn máy in..." : "Máy in: " + selectedPrinterName,
                Location = new Point(665, y4 - 1),
                Size = new Size(195, 28),
                Font = new Font("Segoe UI", 9f, FontStyle.Regular)
            };
            btnPickPrinter.Click += BtnPickPrinter_Click;
            grp.Controls.Add(btnPickPrinter);
        }

        private void BuildSearchGroup(GroupBox grp)
        {
            grp.Controls.Add(MakeLabel("Từ ngày:", 14, 28));
            dtTuNgay = new DateTimePicker
            {
                Location = new Point(88, 25),
                Size = new Size(200, 25),
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "dd/MM/yyyy",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            grp.Controls.Add(dtTuNgay);

            grp.Controls.Add(MakeLabel("Đến ngày:", 14, 64));
            dtDenNgay = new DateTimePicker
            {
                Location = new Point(88, 61),
                Size = new Size(200, 25),
                Format = DateTimePickerFormat.Custom,
                CustomFormat = "dd/MM/yyyy",
                Font = new Font("Segoe UI", 9.5f, FontStyle.Regular)
            };
            grp.Controls.Add(dtDenNgay);

            grp.Controls.Add(MakeLabel("Từ khóa:", 14, 100));
            txtTimKiem = MakeInput(88, 97, 200);
            txtTimKiem.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter) LoadTable();
            };
            grp.Controls.Add(txtTimKiem);

            btnTimKiem = new Button
            {
                Text = "🔍 Tìm kiếm",
                Location = new Point(88, 136),
                Size = new Size(120, 32),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };
            btnTimKiem.Click += (s, e) => LoadTable();
            grp.Controls.Add(btnTimKiem);

            lblTong = new Label
            {
                Text = "Tổng: 0 BN",
                Location = new Point(218, 143),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.DarkBlue
            };
            grp.Controls.Add(lblTong);
        }

        private void ClearForm()
        {
            editingId = null;
            if (!chkAutoId.Checked)
                txtStt.Clear();
            txtTen.Clear();
            txtNamSinh.Clear();
            cboGioiTinh.SelectedIndex = 0;
            txtCccd.Clear();
            txtDiaChi.Clear();
            btnThem.Text = "➕ Thêm";
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            if (chkAutoId.Checked)
                txtTen.Focus();
            else
                txtStt.Focus();
        }

        private void ChkAutoId_CheckedChanged(object sender, EventArgs e)
        {
            if (chkAutoId.Checked)
            {
                txtStt.Text = txtAutoStartId.Text.Trim();
                txtStt.ReadOnly = true;
                txtTen.Focus();
            }
            else
            {
                txtStt.ReadOnly = false;
                txtStt.Focus();
            }
        }

        private void BtnPickPrinter_Click(object sender, EventArgs e)
        {
            using (var dlg = new PrintDialog())
            {
                if (!string.IsNullOrEmpty(selectedPrinterName))
                    dlg.PrinterSettings.PrinterName = selectedPrinterName;
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    selectedPrinterName = dlg.PrinterSettings.PrinterName;
                    BarcodeHelper.SavePrinterName(selectedPrinterName);
                    btnPickPrinter.Text = "Máy in: " + selectedPrinterName;
                }
            }
        }

        // Quét QR CCCD ngay khi con trỏ ở ô Tên
        private void TxtTen_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            string raw = txtTen.Text.Trim();
            if (!raw.Contains("|")) return;

            e.SuppressKeyPress = true;
            string[] parts = raw.Split('|');
            if (parts.Length < 5 || string.IsNullOrWhiteSpace(parts[0]) || string.IsNullOrWhiteSpace(parts[2]))
            {
                MessageBox.Show("QR CCCD không hợp lệ!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtTen.Clear();
                txtTen.Focus();
                return;
            }

            txtCccd.Text = parts[0].Trim();
            txtTen.Text = parts[2].Trim();

            string dobRaw = parts[3].Trim();
            if (dobRaw.Length == 8)
                txtNamSinh.Text = dobRaw.Substring(0, 2) + "/" + dobRaw.Substring(2, 2) + "/" + dobRaw.Substring(4, 4);
            else
                txtNamSinh.Text = dobRaw;

            string g = parts[4].Trim().ToLower();
            cboGioiTinh.SelectedIndex = (g == "nữ" || g == "nu" || g == "2" || g == "f") ? 1 : 0;

            if (parts.Length > 5 && !string.IsNullOrWhiteSpace(parts[5]))
                txtDiaChi.Text = parts[5].Trim();

            if (chkAutoId.Checked)
            {
                string currentId = txtAutoStartId.Text.Trim();
                txtStt.Text = currentId;
                if (SaveCurrentPatient(false))
                {
                    try
                    {
                        if (cboPrintMode.SelectedIndex == 1)
                            BarcodeHelper.Print4LabelsBarTender(currentId, txtTen.Text.Trim());
                        else
                            BarcodeHelper.Print4LabelsWindows(currentId, txtTen.Text.Trim(), selectedPrinterName);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Đã lưu BN nhưng lỗi in barcode: " + ex.Message, "Cảnh báo in", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }

                    long nextNum;
                    if (long.TryParse(currentId, out nextNum))
                    {
                        string nextStr = (nextNum + 1).ToString().PadLeft(currentId.Length, '0');
                        txtAutoStartId.Text = nextStr;
                        txtStt.Text = nextStr;
                    }
                    ClearForm();
                    LoadTable();
                }
            }
            else if (!string.IsNullOrWhiteSpace(txtStt.Text))
            {
                if (SaveCurrentPatient(false))
                {
                    ClearForm();
                    LoadTable();
                }
            }
        }

        private bool SaveCurrentPatient(bool isUpdate)
        {
            string stt = txtStt.Text.Trim();
            string name = txtTen.Text.Trim();
            if (string.IsNullOrEmpty(stt) || string.IsNullOrEmpty(name))
            {
                MessageBox.Show("Vui lòng nhập đủ STT và Tên bệnh nhân.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (!isUpdate && DatabaseHelper.ExistsSttOrCccd(stt, txtCccd.Text.Trim()))
            {
                MessageBox.Show("Mã STT hoặc Số CCCD này đã tồn tại trong CSDL!", "Trùng dữ liệu", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            var model = new PatientModel
            {
                Id = editingId ?? 0,
                Stt = stt,
                FullName = name,
                Dob = txtNamSinh.Text.Trim(),
                Gender = cboGioiTinh.SelectedItem?.ToString() ?? "Nam",
                IdCard = txtCccd.Text.Trim(),
                Address = txtDiaChi.Text.Trim(),
                UnitName = txtDonVi.Text.Trim(),
                WorkDate = DateTime.Now.ToString("yyyy-MM-dd"),
                Note = ""
            };

            if (isUpdate && editingId.HasValue)
                DatabaseHelper.UpdatePatient(model);
            else
                DatabaseHelper.InsertPatient(model);

            return true;
        }

        private void BtnThem_Click(object sender, EventArgs e)
        {
            bool isUpdate = editingId.HasValue;
            if (SaveCurrentPatient(isUpdate))
            {
                ClearForm();
                LoadTable();
            }
        }

        private void BtnSua_Click(object sender, EventArgs e)
        {
            if (dgvDanhSach.CurrentRow == null) return;
            var r = dgvDanhSach.CurrentRow;
            long id;
            if (!long.TryParse(r.Cells["id"].Value?.ToString(), out id)) return;

            editingId = id;
            txtStt.Text = r.Cells["stt"].Value?.ToString() ?? "";
            txtTen.Text = r.Cells["full_name"].Value?.ToString() ?? "";
            txtNamSinh.Text = r.Cells["dob"].Value?.ToString() ?? "";
            string g = r.Cells["gender"].Value?.ToString() ?? "Nam";
            cboGioiTinh.SelectedIndex = g == "Nữ" ? 1 : 0;
            txtCccd.Text = r.Cells["id_card"].Value?.ToString() ?? "";
            txtDiaChi.Text = r.Cells["address"].Value?.ToString() ?? "";
            txtDonVi.Text = r.Cells["unit_name"].Value?.ToString() ?? "";
            btnThem.Text = "💾 Lưu";
            txtTen.Focus();
        }

        private void BtnXoa_Click(object sender, EventArgs e)
        {
            if (dgvDanhSach.CurrentRow == null) return;
            long id;
            if (!long.TryParse(dgvDanhSach.CurrentRow.Cells["id"].Value?.ToString(), out id)) return;
            string name = dgvDanhSach.CurrentRow.Cells["full_name"].Value?.ToString() ?? "";

            if (MessageBox.Show("Bạn có chắc muốn xóa bệnh nhân: " + name + "?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
            {
                DatabaseHelper.DeletePatient(id);
                ClearForm();
                LoadTable();
            }
        }

        private void DgvDanhSach_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            bool hasRow = dgvDanhSach.CurrentRow != null && !dgvDanhSach.CurrentRow.IsNewRow;
            btnSua.Enabled = hasRow;
            btnXoa.Enabled = hasRow;
        }

        private void LoadTable()
        {
            DataTable dt = DatabaseHelper.SearchPatients(dtTuNgay.Value.Date, dtDenNgay.Value.Date, txtTimKiem.Text);
            dgvDanhSach.DataSource = dt;

            if (dgvDanhSach.Columns.Contains("id")) dgvDanhSach.Columns["id"].Visible = false;
            if (dgvDanhSach.Columns.Contains("stt")) dgvDanhSach.Columns["stt"].HeaderText = "STT";
            if (dgvDanhSach.Columns.Contains("full_name")) dgvDanhSach.Columns["full_name"].HeaderText = "Họ và tên";
            if (dgvDanhSach.Columns.Contains("dob")) dgvDanhSach.Columns["dob"].HeaderText = "Năm sinh";
            if (dgvDanhSach.Columns.Contains("gender")) dgvDanhSach.Columns["gender"].HeaderText = "Giới tính";
            if (dgvDanhSach.Columns.Contains("id_card")) dgvDanhSach.Columns["id_card"].HeaderText = "Số CCCD";
            if (dgvDanhSach.Columns.Contains("address")) dgvDanhSach.Columns["address"].HeaderText = "Nơi cư trú";
            if (dgvDanhSach.Columns.Contains("unit_name")) dgvDanhSach.Columns["unit_name"].HeaderText = "Đơn vị";
            if (dgvDanhSach.Columns.Contains("work_date")) dgvDanhSach.Columns["work_date"].HeaderText = "Ngày làm";
            if (dgvDanhSach.Columns.Contains("note")) dgvDanhSach.Columns["note"].HeaderText = "Ghi chú";

            lblTong.Text = "Tổng: " + dt.Rows.Count + " BN";
        }

        private void MLoadExcel_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls", Title = "Chọn file Excel danh sách bệnh nhân" })
            {
                if (ofd.ShowDialog(this) == DialogResult.OK)
                {
                    try
                    {
                        using (var dlg = new FormLoadExcel(ofd.FileName))
                        {
                            if (dlg.ShowDialog(this) == DialogResult.OK)
                                LoadTable();
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Lỗi đọc file Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void OpenBarcodePopup(object sender, EventArgs e)
        {
            using (var dlg = new FormInBarcode(selectedPrinterName))
                dlg.ShowDialog(this);
        }

        private void BtnXuatExcel_Click(object sender, EventArgs e)
        {
            using (var sfd = new SaveFileDialog { Filter = "Excel (*.xlsx)|*.xlsx|Excel 2003 (*.xls)|*.xls", FileName = "DanhSachKSK.xlsx" })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var excelApp = new Microsoft.Office.Interop.Excel.Application();
                    excelApp.Workbooks.Add(Type.Missing);
                    int colIdx = 1;
                    for (int j = 0; j < dgvDanhSach.Columns.Count; j++)
                    {
                        if (!dgvDanhSach.Columns[j].Visible) continue;
                        excelApp.Cells[1, colIdx] = dgvDanhSach.Columns[j].HeaderText;
                        excelApp.Cells[1, colIdx].Font.Bold = true;
                        colIdx++;
                    }
                    for (int i = 0; i < dgvDanhSach.Rows.Count; i++)
                    {
                        colIdx = 1;
                        for (int j = 0; j < dgvDanhSach.Columns.Count; j++)
                        {
                            if (!dgvDanhSach.Columns[j].Visible) continue;
                            excelApp.Cells[i + 2, colIdx] = dgvDanhSach.Rows[i].Cells[j].Value?.ToString() ?? "";
                            colIdx++;
                        }
                    }
                    excelApp.ActiveWorkbook.SaveCopyAs(sfd.FileName);
                    excelApp.ActiveWorkbook.Saved = true;
                    excelApp.Quit();
                    MessageBox.Show("Xuất Excel thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi xuất Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
    }
}
