using System;
using System.Collections.Generic;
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
        private UpperTextBox txtTen;
        private TextBox txtNamSinh;
        private ComboBox cboGioiTinh;
        private TextBox txtCccd;
        private TextBox txtDiaChi;
        private TextBox txtDonVi;
        private TextBox txtGhiChu;

        private Button btnThem;
        private Button btnSua;
        private Button btnXoa;
        private Button btnXuatExcel;
        private Button btnInDanhSach;
        private Button btnInBarcodeRow;
        private Button btnKhopHis;
        private Label lblBanner;
        private bool suppressBannerSelectionUpdate;
        private const string DefaultBannerText = "KHOA XÉT NGHIỆM - GIẢI PHẪU BỆNH LÝ";

        private CheckBox chkAutoId;
        private CheckBox chkIn2Tem;
        private CheckBox chkLocMaDonVi;
        private TextBox txtAutoStartId;
        private DateTimePicker dtNgayLam;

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
            this.Shown += (s, e) => FitBannerFont();
            LoadTable();
        }

        private void BuildUI()
        {
            this.Text = "TubeCode";
            this.Size = new Size(1280, 760);
            this.MinimumSize = new Size(1120, 650);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 12f, FontStyle.Regular);

            // 1. Menu trên cùng: File (Load Excel, Thoát) | BarCode (In Barcode)
            var menu = new MenuStrip
            {
                BackColor = Color.FromArgb(192, 192, 255),
                Font = new Font("Times New Roman", 11.25f, FontStyle.Regular)
            };
            var mFile = new ToolStripMenuItem("File");
            var mLoadExcel = new ToolStripMenuItem("Load Excel...");
            mLoadExcel.Click += MLoadExcel_Click;
            var mPickPrinter = new ToolStripMenuItem("Chọn máy in...");
            mPickPrinter.Click += MPickPrinter_Click;
            var mExit = new ToolStripMenuItem("Thoát");
            mExit.Click += (s, e) => Application.Exit();
            mFile.DropDownItems.Add(mLoadExcel);
            mFile.DropDownItems.Add(mPickPrinter);
            mFile.DropDownItems.Add(new ToolStripSeparator());
            mFile.DropDownItems.Add(mExit);

            var mBarcode = new ToolStripMenuItem("BarCode");
            var mDoanKham = new ToolStripMenuItem("Đoàn khám");
            mDoanKham.Click += OpenBarcodePopup;
            var mKhamLe = new ToolStripMenuItem("Khám lẻ");
            mKhamLe.Click += OpenKhamLePopup;
            mBarcode.DropDownItems.Add(mDoanKham);
            mBarcode.DropDownItems.Add(mKhamLe);

            var mMaDonVi = new ToolStripMenuItem("Mã đơn vị");
            mMaDonVi.Click += OpenMaDonViPopup;

            var mThongKe = new ToolStripMenuItem("Thống kê");
            mThongKe.Click += OpenThongKePopup;

            var mAbout = new ToolStripMenuItem("Giới thiệu");
            mAbout.Click += OpenAboutPopup;

            menu.Items.Add(mFile);
            menu.Items.Add(mBarcode);
            menu.Items.Add(mMaDonVi);
            menu.Items.Add(mThongKe);
            menu.Items.Add(mAbout);

            // Đồng bộ con trỏ chuột (mũi tên <-> bàn tay) cho toàn bộ các nút trên thanh menu
            Action<Point> updateMenuCursor = pt =>
            {
                var hit = menu.GetItemAt(pt);
                var want = (hit != null && hit.Enabled) ? Cursors.Hand : Cursors.Default;
                if (menu.Cursor != want) menu.Cursor = want;
            };
            menu.MouseMove += (s, e) => updateMenuCursor(e.Location);
            menu.MouseEnter += (s, e) => updateMenuCursor(menu.PointToClient(Cursor.Position));
            menu.MouseLeave += (s, e) => menu.Cursor = Cursors.Default;
            menu.MouseUp += (s, e) => updateMenuCursor(e.Location);
            menu.MenuDeactivate += (s, e) => menu.Cursor = Cursors.Default;
            foreach (ToolStripItem topItem in menu.Items)
            {
                topItem.MouseEnter += (s, e) => menu.Cursor = Cursors.Hand;
                topItem.MouseLeave += (s, e) => updateMenuCursor(menu.PointToClient(Cursor.Position));
                var ddItem = topItem as ToolStripDropDownItem;
                if (ddItem != null)
                {
                    ddItem.DropDown.Cursor = Cursors.Hand;
                    ddItem.DropDownClosed += (s, e) =>
                    {
                        var pt = menu.PointToClient(Cursor.Position);
                        if (menu.ClientRectangle.Contains(pt)) updateMenuCursor(pt);
                        else menu.Cursor = Cursors.Default;
                    };
                }
            }

            this.MainMenuStrip = menu;
            this.Controls.Add(menu);

            // 2. Banner tiêu đề kèm Logo Viện Y Học Hải Quân
            var pnlBanner = new Panel
            {
                Dock = DockStyle.Top,
                Height = 56,
                BackColor = Color.FromArgb(192, 192, 255)
            };
            var pnlLogo = new Panel
            {
                Dock = DockStyle.Left,
                Width = 68,
                BackColor = Color.FromArgb(192, 192, 255)
            };
            var picLogo = new PictureBox
            {
                Location = new Point(14, 4),
                Size = new Size(48, 48),
                SizeMode = PictureBoxSizeMode.Zoom,
                Image = UIHelper.AppLogo
            };
            pnlLogo.Controls.Add(picLogo);
            lblBanner = new Label
            {
                Text = DefaultBannerText,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Times New Roman", 24f, FontStyle.Bold),
                ForeColor = Color.FromArgb(192, 64, 0),
                BackColor = Color.FromArgb(192, 192, 255)
            };
            pnlBanner.Controls.Add(lblBanner);
            pnlBanner.Controls.Add(pnlLogo);
            lblBanner.BringToFront();
            this.Controls.Add(pnlBanner);
            pnlBanner.BringToFront();

            // 3. Khu vực trên (Thông tin bên trái + Tìm kiếm bên phải)
            var topContainer = new Panel
            {
                Dock = DockStyle.Top,
                Height = 282,
                Padding = new Padding(8, 4, 8, 4)
            };

            var grpInfo = new GroupBox
            {
                Text = "Thông tin",
                Dock = DockStyle.Fill,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };

            var grpSearch = new GroupBox
            {
                Text = "Tìm kiếm",
                Dock = DockStyle.Right,
                Width = 330,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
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
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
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
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 13.5f, FontStyle.Regular)
            };
            dgvDanhSach.RowTemplate.Height = 30;
            dgvDanhSach.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing;
            dgvDanhSach.ColumnHeadersHeight = 42;
            dgvDanhSach.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 12f, FontStyle.Bold);
            dgvDanhSach.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgvDanhSach.CellClick += DgvDanhSach_CellClick;
            dgvDanhSach.SelectionChanged += DgvDanhSach_SelectionChanged;
            grpList.Controls.Add(dgvDanhSach);

            this.Controls.Add(grpList);
            grpList.BringToFront();
            UIHelper.ApplyFormStyle(this);
        }

        private TextBox MakeInput(int x, int y, int w)
        {
            return new TextBox
            {
                Location = new Point(x, y),
                Width = w,
                Font = new Font("Times New Roman", 13.5f, FontStyle.Regular)
            };
        }

        private Label MakeLabel(string text, int x, int y)
        {
            return new Label
            {
                Text = text,
                Location = new Point(x, y + 3),
                AutoSize = true,
                Font = new Font("Times New Roman", 13.5f, FontStyle.Regular)
            };
        }

        private void BuildInfoGroup(GroupBox grp)
        {
            // Hàng 1: STT | Nút Refresh | Tên (Quét QR CCCD) | Năm sinh
            int y1 = 30;
            grp.Controls.Add(MakeLabel("STT:", 12, y1));
            txtStt = MakeInput(58, y1, 130);
            txtStt.MaxLength = 6;
            txtStt.TextChanged += (s, e) => AutoFillUnitFromId(txtStt.Text);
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
                Text = "↻",
                Location = new Point(194, y1 - 1),
                Size = new Size(36, 30),
                Font = new Font("Times New Roman", 13f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnRefresh.Click += (s, e) => { ClearForm(); UpdateBanner("", "", ""); };
            grp.Controls.Add(btnRefresh);

            grp.Controls.Add(MakeLabel("Tên:", 242, y1));
            txtTen = new UpperTextBox
            {
                Location = new Point(288, y1),
                Width = 330,
                Font = new Font("Times New Roman", 13.5f, FontStyle.Regular)
            };
            txtTen.CharacterCasing = CharacterCasing.Upper;
            txtTen.KeyPress += (s, e) =>
            {
                if (char.IsLower(e.KeyChar))
                    e.KeyChar = char.ToUpper(e.KeyChar);
            };
            txtTen.KeyDown += TxtTen_KeyDown;
            grp.Controls.Add(txtTen);

            grp.Controls.Add(MakeLabel("Năm sinh:", 632, y1));
            txtNamSinh = MakeInput(720, y1, 165);
            AttachEnterNext(txtNamSinh, () => cboGioiTinh.Focus());
            grp.Controls.Add(txtNamSinh);

            // Hàng 2: Giới tính | Căn cước | Đơn vị
            int y2 = 74;
            grp.Controls.Add(MakeLabel("Giới tính:", 12, y2));
            cboGioiTinh = new ComboBox
            {
                Location = new Point(95, y2),
                Width = 92,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Times New Roman", 13.5f, FontStyle.Regular)
            };
            cboGioiTinh.Items.AddRange(new object[] { "Nam", "Nữ" });
            cboGioiTinh.SelectedIndex = 0;
            if (dtNgayLam != null) dtNgayLam.Value = DateTime.Now.Date;
            AttachEnterNext(cboGioiTinh, () => txtCccd.Focus());
            grp.Controls.Add(cboGioiTinh);

            grp.Controls.Add(MakeLabel("Căn cước:", 200, y2));
            txtCccd = MakeInput(288, y2, 172);
            AttachEnterNext(txtCccd, () => txtDonVi.Focus());
            grp.Controls.Add(txtCccd);

            grp.Controls.Add(MakeLabel("Đơn vị:", 475, y2));
            txtDonVi = MakeInput(555, y2, 357);
            AttachEnterNext(txtDonVi, () => txtDiaChi.Focus());
            grp.Controls.Add(txtDonVi);

            // Hàng 2b: Địa chỉ | Ghi chú (mỗi ô dài rộng, dễ nhập & đọc)
            int yNote = 118;
            grp.Controls.Add(MakeLabel("Địa chỉ:", 12, yNote));
            txtDiaChi = MakeInput(95, yNote, 365);
            AttachEnterNext(txtDiaChi, () => txtGhiChu.Focus());
            grp.Controls.Add(txtDiaChi);

            grp.Controls.Add(MakeLabel("Ghi chú:", 475, yNote));
            txtGhiChu = MakeInput(555, yNote, 357);
            AttachEnterNext(txtGhiChu, () => btnThem.Focus());
            grp.Controls.Add(txtGhiChu);

            // Hàng 3: Các nút chức năng (Thêm, Sửa, Xóa, Xuất Excel, In danh sách)
            int y3 = 164;
            var btnFont = new Font("Times New Roman", 12f, FontStyle.Bold);
            btnThem = new Button { Text = "Thêm", Location = new Point(12, y3), Size = new Size(105, 36), Font = btnFont, UseVisualStyleBackColor = true };
            btnThem.Click += BtnThem_Click;

            btnSua = new Button { Text = "Sửa", Location = new Point(126, y3), Size = new Size(100, 36), Font = btnFont, Enabled = false, UseVisualStyleBackColor = true };
            btnSua.Click += BtnSua_Click;

            btnXoa = new Button { Text = "Xóa", Location = new Point(235, y3), Size = new Size(100, 36), Font = btnFont, Enabled = false, UseVisualStyleBackColor = true };
            btnXoa.Click += BtnXoa_Click;

            btnXuatExcel = new Button { Text = "Xuất Excel", Location = new Point(344, y3), Size = new Size(125, 36), Font = btnFont, UseVisualStyleBackColor = true };
            btnXuatExcel.Click += BtnXuatExcel_Click;

            btnInDanhSach = new Button
            {
                Text = "In danh sách",
                Location = new Point(478, y3),
                Size = new Size(135, 36),
                Font = btnFont,
                UseVisualStyleBackColor = true
            };
            btnInDanhSach.Click += (s, e) =>
            {
                try
                {
                    using (var dlg = new FormInDanhSach(dgvDanhSach))
                        dlg.ShowDialog(this);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi mở xem trước in danh sách: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };

            btnInBarcodeRow = new Button
            {
                Text = "In Barcode",
                Location = new Point(622, y3),
                Size = new Size(125, 36),
                Font = btnFont,
                Enabled = false,
                UseVisualStyleBackColor = true
            };
            btnInBarcodeRow.Click += BtnInBarcodeRow_Click;

            grp.Controls.Add(btnThem);
            grp.Controls.Add(btnSua);
            grp.Controls.Add(btnXoa);
            grp.Controls.Add(btnXuatExcel);
            grp.Controls.Add(btnInDanhSach);
            btnKhopHis = new Button
            {
                Text = "Khớp với HIS",
                Location = new Point(756, y3),
                Size = new Size(135, 36),
                Font = btnFont,
                UseVisualStyleBackColor = true
            };
            btnKhopHis.Click += BtnKhopHis_Click;

            grp.Controls.Add(btnInBarcodeRow);
            grp.Controls.Add(btnKhopHis);

            // Hàng 4: Checkbox Tạo ID tự động & mã ID bắt đầu cùng khung Thông tin
            int y4 = 216;
            chkAutoId = new CheckBox
            {
                Text = "Tạo ID tự động",
                Location = new Point(14, y4 + 4),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };
            chkAutoId.CheckedChanged += ChkAutoId_CheckedChanged;
            grp.Controls.Add(chkAutoId);

            grp.Controls.Add(MakeLabel("Mã ID bắt đầu:", 185, y4));
            txtAutoStartId = MakeInput(315, y4, 125);
            txtAutoStartId.MaxLength = 6;
            txtAutoStartId.Text = "100001";
            txtAutoStartId.TextChanged += (s, e) =>
            {
                string val = txtAutoStartId.Text.Trim();
                if (chkAutoId.Checked)
                    txtStt.Text = val;
                AutoFillUnitFromId(val);
            };
            grp.Controls.Add(txtAutoStartId);

            grp.Controls.Add(MakeLabel("Ngày làm:", 462, y4));
            dtNgayLam = new DateTimePicker
            {
                Location = new Point(555, y4),
                Width = 155,
                Format = DateTimePickerFormat.Short,
                Value = DateTime.Now.Date,
                Font = new Font("Times New Roman", 13f, FontStyle.Regular)
            };
            AttachEnterNext(dtNgayLam, () => btnThem.Focus());
            grp.Controls.Add(dtNgayLam);

            chkIn2Tem = new CheckBox
            {
                Text = "In 2 tem",
                Location = new Point(732, y4 + 4),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };
            grp.Controls.Add(chkIn2Tem);

            foreach (Control ctrl in grp.Controls)
            {
                if (ctrl is TextBox || ctrl is ComboBox || ctrl is DateTimePicker)
                {
                    ctrl.MouseDown += (s, e) => UpdateBanner("", "", "");
                }
            }
        }

        private void BuildSearchGroup(GroupBox grp)
        {
            var lblFont = new Font("Times New Roman", 12.5f, FontStyle.Regular);
            grp.Controls.Add(new Label { Text = "Từ ngày:", Location = new Point(14, 34), AutoSize = true, Font = lblFont });
            dtTuNgay = new DateTimePicker { Location = new Point(108, 30), Width = 205, Format = DateTimePickerFormat.Short, Font = lblFont };
            grp.Controls.Add(dtTuNgay);

            grp.Controls.Add(new Label { Text = "Đến ngày:", Location = new Point(14, 72), AutoSize = true, Font = lblFont });
            dtDenNgay = new DateTimePicker { Location = new Point(108, 68), Width = 205, Format = DateTimePickerFormat.Short, Font = lblFont };
            grp.Controls.Add(dtDenNgay);

            grp.Controls.Add(new Label { Text = "Từ khóa:", Location = new Point(14, 110), AutoSize = true, Font = lblFont });
            txtTimKiem = new TextBox { Location = new Point(108, 106), Width = 205, Font = lblFont };
            txtTimKiem.TextChanged += (s, e) => LoadTable();
            txtTimKiem.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    LoadTable();
                }
            };
            grp.Controls.Add(txtTimKiem);

            chkLocMaDonVi = new CheckBox
            {
                Text = "Lọc theo mã đơn vị",
                Location = new Point(108, 138),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Regular)
            };
            chkLocMaDonVi.CheckedChanged += (s, e) => LoadTable();
            grp.Controls.Add(chkLocMaDonVi);

            btnTimKiem = new Button
            {
                Text = "Tìm kiếm",
                Location = new Point(14, 178),
                Size = new Size(135, 36),
                Font = new Font("Times New Roman", 12f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnTimKiem.Click += (s, e) => LoadTable();
            grp.Controls.Add(btnTimKiem);

            lblTong = new Label
            {
                Text = "Tổng số: 0",
                Location = new Point(165, 186),
                AutoSize = true,
                Font = new Font("Times New Roman", 12.5f, FontStyle.Bold),
                ForeColor = Color.DarkRed
            };
            grp.Controls.Add(lblTong);
        }

        private void ChkAutoId_CheckedChanged(object sender, EventArgs e)
        {
            bool auto = chkAutoId.Checked;
            txtStt.ReadOnly = auto;
            txtStt.BackColor = auto ? SystemColors.Control : SystemColors.Window;
            if (auto)
            {
                txtStt.Text = txtAutoStartId.Text.Trim();
                AutoFillUnitFromId(txtStt.Text);
                txtTen.Focus();
            }
            else
            {
                txtStt.Focus();
            }
        }

        private void AutoFillUnitFromId(string id)
        {
            string trimmed = (id ?? "").Trim();
            if (trimmed.Length < 3) return;
            string prefix = trimmed.Substring(0, 3);
            string unitName = DatabaseHelper.GetUnitNameByCode(prefix);
            if (!string.IsNullOrEmpty(unitName))
                txtDonVi.Text = unitName;
        }

        private static void AttachEnterNext(Control ctrl, Action moveNext)
        {
            ctrl.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    moveNext();
                }
            };
        }

        private void TxtTen_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;
            string raw = txtTen.Text.Trim();
            if (raw.Contains("|"))
            {
                ParseCccdAndFill(raw);
            }
            else
            {
                txtNamSinh.Focus();
            }
        }

        private void ParseCccdAndFill(string raw)
        {
            string[] parts = raw.Split('|');
            if (parts.Length < 6) return;

            string cccd = parts[0].Trim();
            string hoTen = parts[2].Trim().ToUpper();
            string dobRaw = parts[3].Trim();
            string gioi = parts[4].Trim();
            string diaChi = parts[5].Trim();

            string dobFmt = dobRaw;
            if (dobRaw.Length == 8)
                dobFmt = dobRaw.Substring(0, 2) + "/" + dobRaw.Substring(2, 2) + "/" + dobRaw.Substring(4, 4);

            txtTen.Text = hoTen;
            txtNamSinh.Text = dobFmt;
            txtCccd.Text = cccd;
            txtDiaChi.Text = diaChi;
            cboGioiTinh.SelectedItem = (gioi.ToLower().Contains("nữ") || gioi == "2") ? "Nữ" : "Nam";

            if (chkAutoId.Checked)
            {
                if (string.IsNullOrWhiteSpace(txtStt.Text))
                    txtStt.Text = txtAutoStartId.Text.Trim();
                AutoFillUnitFromId(txtStt.Text);
                SaveCurrentPatientAndPrintIfAuto();
            }
            else
            {
                if (!string.IsNullOrWhiteSpace(txtStt.Text))
                {
                    AutoFillUnitFromId(txtStt.Text);
                    SaveCurrentPatientAndPrintIfAuto();
                }
                else
                {
                    MessageBox.Show("Vui lòng quét hoặc nhập Mã ID vào ô STT trước khi quét QR CCCD.",
                        "Thiếu Mã ID", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtStt.Focus();
                }
            }
        }

        private void BtnThem_Click(object sender, EventArgs e)
        {
            SaveCurrentPatientAndPrintIfAuto();
        }

        private void SaveCurrentPatientAndPrintIfAuto()
        {
            string stt = txtStt.Text.Trim();
            string ten = txtTen.Text.Trim();
            string cccd = txtCccd.Text.Trim();

            if (string.IsNullOrEmpty(stt) || string.IsNullOrEmpty(ten))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ STT (Mã ID) và Tên bệnh nhân.", "Thiếu thông tin",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string todayIso = dtNgayLam.Value.ToString("yyyy-MM-dd");
            string dobInput = txtNamSinh.Text.Trim();
            if (!string.IsNullOrEmpty(ten) && !string.IsNullOrEmpty(dobInput))
            {
                string dupStt = FindDuplicateNameAndDobInDisplayed(ten, dobInput, editingId);
                if (string.IsNullOrEmpty(dupStt))
                {
                    string dbDupStt;
                    if (DatabaseHelper.ExistsPatientNameAndDob(ten, dobInput, todayIso, editingId, out dbDupStt))
                        dupStt = dbDupStt;
                }
                if (!string.IsNullOrEmpty(dupStt))
                {
                    MessageBox.Show(
                        string.Format("Bệnh nhân '{0}' (Ngày/Năm sinh: {1}) đã tồn tại trong danh sách (Mã ID: {2})!\nKhông lưu ca này và không cấp ID.", ten, dobInput, dupStt),
                        "Trùng họ tên và ngày sinh", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtTen.SelectAll();
                    txtTen.Focus();
                    return;
                }
            }

            if (editingId == null && ExistsBarcodeInDisplayedList(stt))
            {
                if (chkAutoId.Checked)
                {
                    string nextFree = GetNextAvailableFromDisplayed(stt);
                    MessageBox.Show(
                        string.Format("Mã barcode '{0}' đã bị trùng trong danh sách đang hiển thị!\nHệ thống tự động tăng sang mã mới: {1}, lưu bệnh nhân và in barcode.", stt, nextFree),
                        "Trùng barcode", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    stt = nextFree;
                    txtAutoStartId.Text = nextFree;
                    txtStt.Text = nextFree;
                    AutoFillUnitFromId(nextFree);
                }
                else
                {
                    MessageBox.Show(
                        string.Format("Mã barcode '{0}' đã tồn tại trong danh sách đang hiển thị! Không thể lưu trùng.", stt),
                        "Trùng barcode", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtStt.SelectAll();
                    txtStt.Focus();
                    return;
                }
            }

            var model = new PatientModel
            {
                Id = editingId ?? 0,
                Stt = stt,
                FullName = ten,
                Dob = txtNamSinh.Text.Trim(),
                Gender = cboGioiTinh.SelectedItem?.ToString() ?? "Nam",
                IdCard = cccd,
                Address = txtDiaChi.Text.Trim(),
                UnitName = txtDonVi.Text.Trim(),
                WorkDate = todayIso,
                Note = txtGhiChu != null ? txtGhiChu.Text.Trim() : ""
            };

            if (editingId != null)
            {
                DatabaseHelper.UpdatePatient(model);
                editingId = null;
                LoadTable();
                UpdateBanner(model.Stt, model.FullName, model.Dob);
                ClearForm();
                return;
            }

            DatabaseHelper.InsertPatient(model);
            LoadTable();
            UpdateBanner(model.Stt, model.FullName, model.Dob);

            if (chkAutoId.Checked)
            {
                try
                {
                    int copies = (chkIn2Tem != null && chkIn2Tem.Checked) ? 2 : 4;
                    BarcodeHelper.PrintPatient4LabelsWindows(
                        model.Stt,
                        model.UnitName,
                        model.FullName,
                        model.Dob,
                        selectedPrinterName,
                        copies);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Đã lưu bệnh nhân nhưng lỗi in barcode: " + ex.Message,
                        "Lỗi in", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                string nextId = GetNextAvailableFromDisplayed(IncrementIdString(stt));
                txtAutoStartId.Text = nextId;
                ClearForm();
                txtStt.Text = nextId;
                txtTen.Focus();
            }
            else
            {
                ClearForm();
            }
        }

        private string FindDuplicateNameAndDobInDisplayed(string fullName, string dob, long? excludeId)
        {
            if (dgvDanhSach == null) return "";
            string n = (fullName ?? "").Trim();
            string d = (dob ?? "").Trim();
            if (string.IsNullOrEmpty(n) || string.IsNullOrEmpty(d)) return "";

            foreach (DataGridViewRow r in dgvDanhSach.Rows)
            {
                if (r.IsNewRow) continue;
                long rowId = 0;
                if (r.Cells["id"]?.Value != null) long.TryParse(r.Cells["id"].Value.ToString(), out rowId);
                if (excludeId.HasValue && rowId == excludeId.Value) continue;

                string rName = (r.Cells["full_name"]?.Value?.ToString() ?? "").Trim();
                string rDob = (r.Cells["dob"]?.Value?.ToString() ?? "").Trim();
                if (string.Equals(rName, n, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(rDob, d, StringComparison.OrdinalIgnoreCase))
                {
                    return r.Cells["stt"]?.Value?.ToString() ?? "";
                }
            }
            return "";
        }

        private HashSet<string> GetDisplayedBarcodes()
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (dgvDanhSach == null) return set;
            foreach (DataGridViewRow row in dgvDanhSach.Rows)
            {
                if (row.IsNewRow) continue;
                string v = row.Cells["stt"].Value?.ToString()?.Trim() ?? "";
                if (!string.IsNullOrEmpty(v)) set.Add(v);
            }
            return set;
        }

        private bool ExistsBarcodeInDisplayedList(string stt)
        {
            if (string.IsNullOrWhiteSpace(stt)) return false;
            return GetDisplayedBarcodes().Contains(stt.Trim());
        }

        private string GetNextAvailableFromDisplayed(string startId)
        {
            string candidate = (startId ?? "").Trim();
            if (string.IsNullOrEmpty(candidate)) return candidate;
            var used = GetDisplayedBarcodes();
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

        private void BtnInBarcodeRow_Click(object sender, EventArgs e)
        {
            if (dgvDanhSach.CurrentRow == null || dgvDanhSach.CurrentRow.IsNewRow) return;
            var r = dgvDanhSach.CurrentRow;
            string code = r.Cells["stt"].Value?.ToString()?.Trim() ?? "";
            if (string.IsNullOrEmpty(code))
            {
                MessageBox.Show("Dòng được chọn chưa có mã ID/STT.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string unitName = r.Cells["unit_name"].Value?.ToString()?.Trim() ?? "";
            string fullName = r.Cells["full_name"].Value?.ToString()?.Trim() ?? "";
            string dob = r.Cells["dob"].Value?.ToString()?.Trim() ?? "";
            try
            {
                int copies = (chkIn2Tem != null && chkIn2Tem.Checked) ? 2 : 4;
                BarcodeHelper.PrintPatient4LabelsWindows(code, unitName, fullName, dob, selectedPrinterName, copies);
                MessageBox.Show(string.Format("Đã gửi lệnh in {0} tem barcode cho mã: {1}", copies, code),
                    "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi in barcode: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static string IncrementIdString(string current)
        {
            long val;
            if (long.TryParse(current, out val))
                return (val + 1).ToString().PadLeft(current.Length, '0');
            return current;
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
            cboGioiTinh.SelectedItem = g == "Nữ" ? "Nữ" : "Nam";
            txtCccd.Text = r.Cells["id_card"].Value?.ToString() ?? "";
            txtDiaChi.Text = r.Cells["address"].Value?.ToString() ?? "";
            txtDonVi.Text = r.Cells["unit_name"].Value?.ToString() ?? "";
            if (txtGhiChu != null) txtGhiChu.Text = r.Cells["note"].Value?.ToString() ?? "";
            string wdateStr = r.Cells["work_date"].Value?.ToString() ?? "";
            DateTime wd;
            if (DateTime.TryParseExact(wdateStr.Trim(), new[] { "dd/MM/yyyy", "d/M/yyyy", "yyyy-MM-dd" },
                System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out wd))
                dtNgayLam.Value = wd;
            else
                dtNgayLam.Value = DateTime.Now.Date;

            btnThem.Text = "Lưu sửa";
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
            DataGridViewRow row = (e.RowIndex >= 0 && e.RowIndex < dgvDanhSach.Rows.Count)
                ? dgvDanhSach.Rows[e.RowIndex]
                : dgvDanhSach.CurrentRow;
            SyncRowSelectionState(true, row);
        }

        private void DgvDanhSach_SelectionChanged(object sender, EventArgs e)
        {
            SyncRowSelectionState(!suppressBannerSelectionUpdate, dgvDanhSach.CurrentRow);
        }

        private void SyncRowSelectionState(bool updateBanner, DataGridViewRow row)
        {
            bool hasRow = row != null && !row.IsNewRow;
            btnSua.Enabled = hasRow;
            btnXoa.Enabled = hasRow;
            btnInBarcodeRow.Enabled = hasRow;
            if (updateBanner)
            {
                if (hasRow)
                {
                    string stt = row.Cells["stt"].Value?.ToString() ?? "";
                    string fullName = row.Cells["full_name"].Value?.ToString() ?? "";
                    string dob = row.Cells["dob"].Value?.ToString() ?? "";
                    UpdateBanner(stt, fullName, dob);
                }
                else
                {
                    UpdateBanner("", "", "");
                }
            }
        }

        private void UpdateBanner(string stt, string fullName, string dob)
        {
            if (lblBanner == null) return;
            var parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(stt)) parts.Add(stt.Trim().ToUpperInvariant());
            if (!string.IsNullOrWhiteSpace(fullName)) parts.Add(fullName.Trim().ToUpperInvariant());
            if (!string.IsNullOrWhiteSpace(dob)) parts.Add(dob.Trim().ToUpperInvariant());
            lblBanner.Text = parts.Count > 0 ? string.Join(" - ", parts) : DefaultBannerText;
            FitBannerFont();
        }

        private void FitBannerFont()
        {
            if (lblBanner == null || !lblBanner.IsHandleCreated || lblBanner.Width <= 120) return;
            int availW = Math.Max(200, lblBanner.Width - 16);
            float size = 24f;
            while (size > 13f)
            {
                using (var f = new Font("Times New Roman", size, FontStyle.Bold))
                {
                    if (TextRenderer.MeasureText(lblBanner.Text ?? "", f).Width <= availW)
                        break;
                }
                size -= 1f;
            }
            if (Math.Abs(lblBanner.Font.Size - size) > 0.1f)
            {
                lblBanner.Font = new Font("Times New Roman", size, FontStyle.Bold);
            }
        }

        private void LoadTable()
        {
            bool unitPrefixOnly = chkLocMaDonVi != null && chkLocMaDonVi.Checked;
            DataTable dt = DatabaseHelper.SearchPatients(dtTuNgay.Value.Date, dtDenNgay.Value.Date, txtTimKiem.Text, unitPrefixOnly);
            suppressBannerSelectionUpdate = true;
            try
            {
                dgvDanhSach.DataSource = dt;
            }
            finally
            {
                suppressBannerSelectionUpdate = false;
            }
            if (dgvDanhSach.Columns.Contains("id")) dgvDanhSach.Columns["id"].Visible = false;
            if (dgvDanhSach.Columns.Contains("stt")) { dgvDanhSach.Columns["stt"].HeaderText = "STT"; dgvDanhSach.Columns["stt"].FillWeight = 55; }
            if (dgvDanhSach.Columns.Contains("full_name")) { dgvDanhSach.Columns["full_name"].HeaderText = "Họ và tên"; dgvDanhSach.Columns["full_name"].FillWeight = 210; }
            if (dgvDanhSach.Columns.Contains("dob")) { dgvDanhSach.Columns["dob"].HeaderText = "Ngày sinh"; dgvDanhSach.Columns["dob"].FillWeight = 85; }
            if (dgvDanhSach.Columns.Contains("gender")) { dgvDanhSach.Columns["gender"].HeaderText = "Giới tính"; dgvDanhSach.Columns["gender"].FillWeight = 55; }
            if (dgvDanhSach.Columns.Contains("id_card")) { dgvDanhSach.Columns["id_card"].HeaderText = "Số CCCD"; dgvDanhSach.Columns["id_card"].FillWeight = 115; }
            if (dgvDanhSach.Columns.Contains("address")) { dgvDanhSach.Columns["address"].HeaderText = "Địa chỉ"; dgvDanhSach.Columns["address"].FillWeight = 135; }
            if (dgvDanhSach.Columns.Contains("unit_name")) { dgvDanhSach.Columns["unit_name"].HeaderText = "Đơn vị"; dgvDanhSach.Columns["unit_name"].FillWeight = 115; }
            if (dgvDanhSach.Columns.Contains("work_date")) { dgvDanhSach.Columns["work_date"].HeaderText = "Ngày làm"; dgvDanhSach.Columns["work_date"].FillWeight = 85; }
            if (dgvDanhSach.Columns.Contains("note")) { dgvDanhSach.Columns["note"].HeaderText = "Ghi chú"; dgvDanhSach.Columns["note"].FillWeight = 90; }

            lblTong.Text = "Tổng số: " + dt.Rows.Count;
            if (dt.Rows.Count == 0)
                UpdateBanner("", "", "");
        }

        private void ClearForm()
        {
            editingId = null;
            btnThem.Text = "Thêm";
            bool auto = chkAutoId != null && chkAutoId.Checked;
            txtStt.Text = auto ? txtAutoStartId.Text.Trim() : "";
            txtTen.Text = "";
            txtNamSinh.Text = "";
            txtCccd.Text = "";
            txtDiaChi.Text = "";
            if (txtGhiChu != null) txtGhiChu.Text = "";
            cboGioiTinh.SelectedIndex = 0;
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            if (btnInBarcodeRow != null) btnInBarcodeRow.Enabled = false;
            if (auto)
            {
                AutoFillUnitFromId(txtStt.Text);
                txtTen.Focus();
            }
            else
            {
                txtStt.Focus();
            }
        }

        private void MLoadExcel_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xls;*.csv", Title = "Chọn file Excel danh sách bệnh nhân" })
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

        private void OpenKhamLePopup(object sender, EventArgs e)
        {
            string startId = (txtAutoStartId != null ? txtAutoStartId.Text.Trim() : "");
            if (string.IsNullOrEmpty(startId)) startId = "100001";
            FormWindowState prevState = this.WindowState;
            try
            {
                this.WindowState = FormWindowState.Minimized;
                using (var dlg = new FormKhamLe(startId, selectedPrinterName, () => LoadTable()))
                {
                    dlg.ShowDialog();
                    if (txtAutoStartId != null && !string.IsNullOrWhiteSpace(dlg.CurrentStartId))
                        txtAutoStartId.Text = dlg.CurrentStartId;
                }
            }
            finally
            {
                this.WindowState = (prevState == FormWindowState.Minimized) ? FormWindowState.Normal : prevState;
                this.Activate();
            }
        }

        private void MPickPrinter_Click(object sender, EventArgs e)
        {
            using (var dlg = new PrintDialog())
            {
                if (!string.IsNullOrEmpty(selectedPrinterName))
                {
                    try { dlg.PrinterSettings.PrinterName = selectedPrinterName; } catch { }
                }
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    selectedPrinterName = dlg.PrinterSettings.PrinterName;
                    BarcodeHelper.SavePrinterName(selectedPrinterName);
                    MessageBox.Show("Đã chọn máy in mặc định: " + selectedPrinterName,
                        "Chọn máy in", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void OpenMaDonViPopup(object sender, EventArgs e)
        {
            using (var dlg = new FormMaDonVi())
                dlg.ShowDialog(this);
            AutoFillUnitFromId(txtStt.Text);
        }

        private void BtnKhopHis_Click(object sender, EventArgs e)
        {
            if (dgvDanhSach.Rows.Count == 0)
            {
                MessageBox.Show("Danh sách đang trống, chưa có bệnh nhân để khớp với HIS.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try
            {
                this.WindowState = FormWindowState.Minimized;
                using (var dlg = new FormKhopHis(dgvDanhSach))
                    dlg.ShowDialog();
            }
            finally
            {
                this.WindowState = FormWindowState.Normal;
                this.Activate();
            }
        }

        private void OpenThongKePopup(object sender, EventArgs e)
        {
            try
            {
                using (var dlg = new FormThongKe(dtTuNgay.Value.Date, dtDenNgay.Value.Date))
                    dlg.ShowDialog(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi mở thống kê: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OpenAboutPopup(object sender, EventArgs e)
        {
            using (var dlg = new Form
            {
                Text = "Về phần mềm TubeCode",
                Size = new Size(460, 365),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                Font = new Font("Times New Roman", 11.5f)
            })
            {
                var pic = new PictureBox
                {
                    Location = new Point(18, 20),
                    Size = new Size(72, 72),
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Image = UIHelper.AppLogo
                };
                dlg.Controls.Add(pic);

                var lblTitle = new Label
                {
                    Text = "TubeCode - Quản lý KSK & In Barcode",
                    Location = new Point(104, 20),
                    Size = new Size(330, 26),
                    Font = new Font("Times New Roman", 13f, FontStyle.Bold),
                    ForeColor = Color.FromArgb(30, 64, 175)
                };
                dlg.Controls.Add(lblTitle);

                var lblInfo = new Label
                {
                    Text = string.Format(
                        "Phiên bản: v{0}\nTác giả: Bs Phê\nSĐT liên hệ: 0582580999",
                        Application.ProductVersion),
                    Location = new Point(104, 50),
                    Size = new Size(330, 66),
                    Font = new Font("Times New Roman", 11.5f, FontStyle.Regular)
                };
                dlg.Controls.Add(lblInfo);

                var grpFeatures = new GroupBox
                {
                    Text = "Tính năng chính",
                    Location = new Point(18, 126),
                    Size = new Size(410, 146),
                    Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                    ForeColor = Color.FromArgb(30, 64, 175)
                };
                var lblFeatures = new Label
                {
                    Text =
                        "• Tạo barcode hàng loạt\n" +
                        "• Khớp và cấp barcode trực tiếp\n" +
                        "• In danh sách kèm tùy chọn xét nghiệm\n" +
                        "• Thống kê đoàn khám\n" +
                        "• Danh sách mã đơn vị",
                    Location = new Point(16, 26),
                    Size = new Size(380, 110),
                    Font = new Font("Times New Roman", 11.5f, FontStyle.Regular),
                    ForeColor = Color.FromArgb(32, 33, 36)
                };
                grpFeatures.Controls.Add(lblFeatures);
                dlg.Controls.Add(grpFeatures);

                var btnOk = new Button
                {
                    Text = "Đóng",
                    Location = new Point(176, 286),
                    Size = new Size(96, 32),
                    DialogResult = DialogResult.OK,
                    UseVisualStyleBackColor = true
                };
                dlg.AcceptButton = btnOk;
                dlg.Controls.Add(btnOk);
                UIHelper.ApplyFormStyle(dlg);
                dlg.ShowDialog(this);
            }
        }

        private void BtnXuatExcel_Click(object sender, EventArgs e)
        {
            if (dgvDanhSach.Rows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để xuất.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = "DanhSach_KSK_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".xlsx"
            })
            {
                if (sfd.ShowDialog(this) == DialogResult.OK)
                {
                    try
                    {
                        ExcelExporter.ExportDataSheet(sfd.FileName, dgvDanhSach);
                        MessageBox.Show("Đã xuất file Excel (sheet DATA): " + sfd.FileName,
                            "Hoàn tất", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Lỗi xuất Excel: " + ex.Message,
                            "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }
    }
}
