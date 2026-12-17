using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class FormKhamLe : Form
    {
        private TextBox txtStartId;
        private Button btnPrintBarcode;
        private Button btnClose;

        private RadioButton rbMaKhamBenh;
        private RadioButton rbSoCccd;
        private CheckBox chkInTemNgay;

        private Label lblScanTitle;
        private TextBox txtScanInput;
        private Label lblStatus;
        private DataGridView dgvPatients;

        private readonly string selectedPrinter;
        private readonly Action onPatientAdded;
        private bool isListening = false;
        private bool isProcessingScan = false;
        private CancellationTokenSource cts;

        public string CurrentStartId => txtStartId != null ? txtStartId.Text.Trim() : "";

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        private const int SW_RESTORE = 9;
        private const int SW_SHOW = 5;
        private const uint GW_HWNDNEXT = 2;

        public FormKhamLe(string initialStartId, string printerName, Action onAddedCallback)
        {
            selectedPrinter = printerName ?? "";
            onPatientAdded = onAddedCallback;
            BuildUI(initialStartId);
        }

        private void BuildUI(string initialStartId)
        {
            this.Text = "Khám lẻ - Cấp Barcode nhanh";
            this.Size = new Size(465, 535);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.TopMost = true;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 11.5f, FontStyle.Regular);

            // Ghim mặc định ở góc trên bên phải màn hình
            this.StartPosition = FormStartPosition.Manual;
            var wa = Screen.PrimaryScreen.WorkingArea;
            this.Location = new Point(Math.Max(0, wa.Right - this.Width - 10), wa.Top + 10);

            // Hàng 1: ID bắt đầu (6 số) + In Barcode + Xóa + Đóng
            this.Controls.Add(new Label
            {
                Text = "ID bắt đầu:",
                Location = new Point(10, 15),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            });

            txtStartId = new TextBox
            {
                Location = new Point(98, 12),
                Width = 84,
                MaxLength = 6,
                Text = string.IsNullOrWhiteSpace(initialStartId) ? "100001" : initialStartId.Trim(),
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };
            this.Controls.Add(txtStartId);

            btnPrintBarcode = new Button
            {
                Text = "In Barcode",
                Location = new Point(196, 10),
                Size = new Size(134, 32),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Enabled = false
            };
            btnPrintBarcode.Click += BtnPrintBarcode_Click;
            this.Controls.Add(btnPrintBarcode);

            btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(342, 10),
                Size = new Size(94, 32),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnClose.Click += (s, e) => this.Close();
            this.Controls.Add(btnClose);

            // Hàng 2: Chọn loại trường nhập (Mã khám bệnh / Số căn cước) + In tem ngay
            rbMaKhamBenh = new RadioButton
            {
                Text = "Mã khám bệnh",
                Location = new Point(12, 52),
                AutoSize = true,
                Checked = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            rbSoCccd = new RadioButton
            {
                Text = "Số căn cước",
                Location = new Point(150, 52),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            chkInTemNgay = new CheckBox
            {
                Text = "In tem khi khớp",
                Location = new Point(284, 52),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            rbMaKhamBenh.CheckedChanged += (s, e) => UpdateScanModeUI();
            rbSoCccd.CheckedChanged += (s, e) => UpdateScanModeUI();
            this.Controls.Add(rbMaKhamBenh);
            this.Controls.Add(rbSoCccd);
            this.Controls.Add(chkInTemNgay);

            // Hàng 3: Ô nhập liệu quét mã KB / CCCD
            lblScanTitle = new Label
            {
                Text = "Quét mã KB:",
                Location = new Point(10, 88),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            this.Controls.Add(lblScanTitle);

            txtScanInput = new TextBox
            {
                Location = new Point(112, 84),
                Width = 324,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular)
            };
            txtScanInput.KeyDown += TxtScanInput_KeyDown;
            this.Controls.Add(txtScanInput);

            // Hàng 4: Trạng thái
            lblStatus = new Label
            {
                Text = "Sẵn sàng: Quét Mã khám bệnh vào ô trên.",
                Location = new Point(10, 118),
                Size = new Size(428, 38),
                ForeColor = Color.FromArgb(22, 163, 74),
                Font = new Font("Times New Roman", 11f, FontStyle.Bold)
            };
            this.Controls.Add(lblStatus);

            // Hàng 5: Bảng danh sách đã khớp (Barcode | Tên | Năm sinh)
            dgvPatients = new DataGridView
            {
                Location = new Point(10, 160),
                Size = new Size(428, 324),
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Regular),
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 34
            };
            dgvPatients.RowTemplate.Height = 28;
            dgvPatients.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11.5f, FontStyle.Bold);
            dgvPatients.Columns.Add("Barcode", "Barcode");
            dgvPatients.Columns.Add("Ten", "Tên");
            dgvPatients.Columns.Add("NamSinh", "Năm sinh");
            dgvPatients.Columns["Barcode"].FillWeight = 24;
            dgvPatients.Columns["Ten"].FillWeight = 54;
            dgvPatients.Columns["NamSinh"].FillWeight = 22;
            this.Controls.Add(dgvPatients);

            // Chỉ bật nút In Barcode khi có chọn dòng bệnh nhân ở bảng dưới
            dgvPatients.SelectionChanged += (s, e) => UpdatePrintButtonState();
            dgvPatients.RowsRemoved += (s, e) => UpdatePrintButtonState();
            dgvPatients.MouseDown += (s, e) =>
            {
                var hit = dgvPatients.HitTest(e.X, e.Y);
                if (hit.Type == DataGridViewHitTestType.None || hit.Type == DataGridViewHitTestType.Background)
                {
                    dgvPatients.ClearSelection();
                    UpdatePrintButtonState();
                }
            };
            this.MouseDown += (s, e) =>
            {
                dgvPatients.ClearSelection();
                UpdatePrintButtonState();
            };
            this.Deactivate += (s, e) =>
            {
                dgvPatients.ClearSelection();
                UpdatePrintButtonState();
            };

            // Mở popup là bắt đầu quét được luôn, đóng thì tắt
            this.Shown += (s, e) =>
            {
                dgvPatients.ClearSelection();
                UpdatePrintButtonState();
                isListening = true;
                lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
                UpdateScanModeUI();
                txtScanInput.Focus();
                txtScanInput.SelectAll();
            };

            this.FormClosing += (s, e) =>
            {
                isListening = false;
                if (cts != null) cts.Cancel();
            };

            UIHelper.ApplyFormStyle(this);
            UpdateScanModeUI();
        }

        private void UpdateScanModeUI()
        {
            if (rbMaKhamBenh.Checked)
            {
                lblScanTitle.Text = "Quét mã KB:";
                if (isListening)
                    lblStatus.Text = "Đang lắng nghe: Quét Mã khám bệnh vào ô trên.";
            }
            else
            {
                lblScanTitle.Text = "Quét CCCD:";
                if (isListening)
                    lblStatus.Text = "Đang lắng nghe: Đặt con trỏ vào ô trên để quét QR CCCD.";
            }
            if (isListening && txtScanInput != null)
                txtScanInput.Focus();
        }

        private void UpdatePrintButtonState()
        {
            if (btnPrintBarcode == null || dgvPatients == null) return;
            bool hasSelection = dgvPatients.Rows.Count > 0 && dgvPatients.SelectedRows.Count > 0;
            btnPrintBarcode.Enabled = hasSelection;
            btnPrintBarcode.BackColor = hasSelection
                ? Color.FromArgb(37, 99, 235)
                : Color.FromArgb(148, 163, 184);
        }

        private void BtnPrintBarcode_Click(object sender, EventArgs e)
        {
            if (dgvPatients.Rows.Count == 0 || dgvPatients.SelectedRows.Count == 0)
            {
                UpdatePrintButtonState();
                return;
            }

            var row = dgvPatients.SelectedRows[0];
            string codeToPrint = Convert.ToString(row.Cells["Barcode"].Value ?? "").Trim();
            string fullName = Convert.ToString(row.Cells["Ten"].Value ?? "").Trim();
            string dobFmt = Convert.ToString(row.Cells["NamSinh"].Value ?? "").Trim();

            if (!Regex.IsMatch(codeToPrint, @"^\d{6}$"))
            {
                MessageBox.Show(this, "Mã barcode của bệnh nhân phải gồm đúng 6 chữ số.",
                    "Mã không hợp lệ", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string unitName = codeToPrint.Length >= 3
                ? DatabaseHelper.GetUnitNameByCode(codeToPrint.Substring(0, 3))
                : "";

            try
            {
                BarcodeHelper.PrintPatient4LabelsWindows(codeToPrint, unitName, fullName, dobFmt, selectedPrinter, 4);
                lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
                lblStatus.Text = string.Format("Đã gửi lệnh in 4 tem barcode: {0} ({1})", codeToPrint, fullName);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Lỗi in tem: " + ex.Message, "Lỗi in", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                txtScanInput.Focus();
            }
        }

        private async void TxtScanInput_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;

            if (!isListening) return;
            if (isProcessingScan) return;

            string raw = txtScanInput.Text.Trim();
            if (string.IsNullOrEmpty(raw)) return;

            string startId = txtStartId.Text.Trim();
            if (!Regex.IsMatch(startId, @"^\d{6}$"))
            {
                MessageBox.Show(this, "ID bắt đầu phải gồm đúng 6 chữ số!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string todayIsoChk = DateTime.Now.ToString("yyyy-MM-dd");
            if (DatabaseHelper.ExistsBarcodeOnDate(startId, todayIsoChk))
            {
                startId = DatabaseHelper.GetNextAvailableBarcodeOnDate(startId, todayIsoChk);
                txtStartId.Text = startId;
            }

            isProcessingScan = true;
            cts = new CancellationTokenSource();
            var token = cts.Token;

            try
            {
                if (rbMaKhamBenh.Checked)
                    await ProcessScanMaKhamBenh(raw, startId, token);
                else
                    await ProcessScanCccd(raw, startId, token);
            }
            catch (OperationCanceledException)
            {
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = "Đã dừng thao tác.";
            }
            catch (Exception ex)
            {
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = "Lỗi: " + ex.Message;
                MessageBox.Show(this, "Lỗi xử lý: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                isProcessingScan = false;
            }
        }

        private async Task ProcessScanMaKhamBenh(string maKcb, string startId, CancellationToken token)
        {
            string todayIso = DateTime.Now.ToString("yyyy-MM-dd");
            string barcodeId = DatabaseHelper.GetNextAvailableBarcodeOnDate(startId, todayIso);
            string unitName = barcodeId.Length >= 3 ? DatabaseHelper.GetUnitNameByCode(barcodeId.Substring(0, 3)) : "";

            IntPtr hisHwnd = FindHisWindow();
            if (hisHwnd == IntPtr.Zero)
            {
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = "Không tìm thấy cửa sổ VIETTEL-HIS đang mở!";
                MessageBox.Show(this, "Không tìm thấy cửa sổ VIETTEL-HIS. Không thể cấp barcode.", "Lỗi HIS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            lblStatus.ForeColor = Color.FromArgb(30, 64, 175);
            lblStatus.Text = string.Format("Đang tìm Mã KB {0} trên HIS...", maKcb);

            FocusHisWindow(hisHwnd);
            await Task.Delay(180, token);
            SendKeys.SendWait("{F3}");
            await Task.Delay(180, token);

            try { Clipboard.SetText(maKcb); } catch { }
            SendKeys.SendWait("^v");
            await Task.Delay(500, token);

            try { Clipboard.Clear(); } catch { }
            SendKeys.SendWait("+{TAB}");
            await Task.Delay(100, token);
            SendKeys.SendWait("{TAB}");
            await Task.Delay(100, token);
            SendKeys.SendWait("^c");
            await Task.Delay(200, token);

            string tenTuHis = "";
            try { tenTuHis = Clipboard.GetText().Trim(); } catch { }

            if (string.IsNullOrWhiteSpace(tenTuHis))
            {
                Console.Beep(2000, 300);
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = string.Format("Không tìm thấy Mã KB '{0}' trên HIS!", maKcb);
                MessageBox.Show(this, string.Format("Không tìm thấy bệnh nhân có Mã KB '{0}' trên HIS. Không cấp barcode!", maKcb),
                    "Không tìm thấy", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtScanInput.SelectAll();
                txtScanInput.Focus();
                return;
            }

            // Copy Số CMND (cột 3) và Tuổi (cột 4) -> quy đổi Tuổi sang Năm sinh rồi quay lại cột Họ Tên
            string cccdTuHis = "";
            string tuoiTuHis = "";
            try
            {
                try { Clipboard.Clear(); } catch { }
                SendKeys.SendWait("{TAB}");
                await Task.Delay(80, token);
                SendKeys.SendWait("^c");
                await Task.Delay(120, token);
                try { cccdTuHis = Clipboard.GetText().Trim(); } catch { }

                try { Clipboard.Clear(); } catch { }
                SendKeys.SendWait("{TAB}");
                await Task.Delay(80, token);
                SendKeys.SendWait("^c");
                await Task.Delay(120, token);
                try { tuoiTuHis = Clipboard.GetText().Trim(); } catch { }

                SendKeys.SendWait("+{TAB}");
                await Task.Delay(60, token);
                SendKeys.SendWait("+{TAB}");
                await Task.Delay(80, token);
            }
            catch { }
            string namSinhTuHis = ConvertAgeToBirthYear(tuoiTuHis);

            // Enter mở cửa sổ Khớp barcode -> điền barcode -> để yên cho người dùng bấm Enter kết thúc
            SendKeys.SendWait("{ENTER}^a");
            await Task.Delay(300, token);

            bool opened = false;
            for (int c = 0; c < 12; c++)
            {
                token.ThrowIfCancellationRequested();
                await Task.Delay(100, token);
                if (FindWindow(null, "Khớp barcode") != IntPtr.Zero)
                {
                    opened = true;
                    break;
                }
            }

            if (!opened)
            {
                Console.Beep(2500, 300);
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = "Không mở được cửa sổ 'Khớp barcode' trên HIS!";
                MessageBox.Show(this, "Không mở được cửa sổ 'Khớp barcode' trên HIS. Không cấp barcode!",
                    "Lỗi khớp HIS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try { Clipboard.SetText(barcodeId); } catch { }
            SendKeys.SendWait("^v");
            await Task.Delay(120, token);

            string fullName = tenTuHis.Trim().ToUpper();
            SaveAndShowPatient(barcodeId, fullName, namSinhTuHis, "Nam", cccdTuHis, "", unitName, todayIso, "Mã KB: " + maKcb);
            txtScanInput.Clear();

            lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
            lblStatus.Text = string.Format("Đã nhập {0} ({1}) vào HIS! Bấm Enter trên HIS để xác nhận...", barcodeId, fullName);
            await WaitForKhopDialogClosedAndRefocusAsync(token);
        }

        private async Task ProcessScanCccd(string raw, string startId, CancellationToken token)
        {
            string cccd = "";
            string fullName = "";
            string dobFmt = "";
            string gender = "Nam";
            string address = "";

            string[] parts = raw.Split('|');
            if (parts.Length >= 6 && parts[0].Length >= 9)
            {
                cccd = parts[0].Trim();
                fullName = parts[2].Trim().ToUpper();
                string dobRaw = parts[3].Trim();
                dobFmt = dobRaw.Length == 8
                    ? string.Format("{0}/{1}/{2}", dobRaw.Substring(0, 2), dobRaw.Substring(2, 2), dobRaw.Substring(4, 4))
                    : dobRaw;
                string g = parts[4].Trim();
                gender = (g.ToLower().Contains("nữ") || g == "2") ? "Nữ" : "Nam";
                address = parts[5].Trim();
            }
            else
            {
                cccd = raw.Trim();
            }

            // Ô nhập liệu hiển thị tên người dùng (hoặc số CCCD nếu nhập tay không có QR)
            txtScanInput.Text = !string.IsNullOrEmpty(fullName) ? fullName : cccd;
            txtScanInput.SelectAll();

            string todayIso = DateTime.Now.ToString("yyyy-MM-dd");
            string barcodeId = DatabaseHelper.GetNextAvailableBarcodeOnDate(startId, todayIso);
            string unitName = barcodeId.Length >= 3 ? DatabaseHelper.GetUnitNameByCode(barcodeId.Substring(0, 3)) : "";

            IntPtr hisHwnd = FindHisWindow();
            if (hisHwnd == IntPtr.Zero)
            {
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = "Không tìm thấy cửa sổ VIETTEL-HIS đang mở!";
                MessageBox.Show(this, "Không tìm thấy cửa sổ VIETTEL-HIS. Không thể cấp barcode.", "Lỗi HIS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            lblStatus.ForeColor = Color.FromArgb(30, 64, 175);
            lblStatus.Text = string.Format("Đang khớp CCCD {0} trên HIS...", cccd);

            FocusHisWindow(hisHwnd);
            await Task.Delay(180, token);
            SendKeys.SendWait("{F3}");
            await Task.Delay(180, token);

            try { Clipboard.SetText(cccd); } catch { }
            SendKeys.SendWait("^v");
            await Task.Delay(500, token);

            try { Clipboard.Clear(); } catch { }
            SendKeys.SendWait("+{TAB}");
            await Task.Delay(100, token);
            SendKeys.SendWait("{TAB}");
            await Task.Delay(100, token);
            SendKeys.SendWait("^c");
            await Task.Delay(200, token);

            string tenTuHis = "";
            try { tenTuHis = Clipboard.GetText().Trim(); } catch { }

            if (string.IsNullOrWhiteSpace(tenTuHis))
            {
                Console.Beep(2000, 300);
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = string.Format("Không tìm thấy CCCD '{0}' trên HIS!", cccd);
                MessageBox.Show(this, string.Format("Không tìm thấy CCCD '{0}' trên HIS. Không cấp barcode!", cccd),
                    "Không tìm thấy", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string hisNorm = tenTuHis.ToLower().Replace(" ", "");
            string qrNorm = fullName.ToLower().Replace(" ", "");
            if (!string.IsNullOrEmpty(qrNorm) && !hisNorm.Contains(qrNorm))
            {
                Console.Beep(2500, 300);
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = string.Format("Sai tên trên HIS: {0}", tenTuHis);
                MessageBox.Show(this, string.Format("Tên trên HIS ({0}) không khớp với CCCD ({1}). Không cấp barcode!", tenTuHis, fullName),
                    "Sai thông tin", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SendKeys.SendWait("{ENTER}^a");
            await Task.Delay(300, token);

            bool opened = false;
            for (int c = 0; c < 12; c++)
            {
                token.ThrowIfCancellationRequested();
                await Task.Delay(100, token);
                if (FindWindow(null, "Khớp barcode") != IntPtr.Zero)
                {
                    opened = true;
                    break;
                }
            }

            if (!opened)
            {
                Console.Beep(2500, 300);
                lblStatus.ForeColor = Color.DarkRed;
                lblStatus.Text = "Không mở được cửa sổ 'Khớp barcode' trên HIS!";
                MessageBox.Show(this, "Không mở được cửa sổ 'Khớp barcode' trên HIS. Không cấp barcode!",
                    "Lỗi khớp HIS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try { Clipboard.SetText(barcodeId); } catch { }
            SendKeys.SendWait("^v");
            await Task.Delay(120, token);

            string finalName = !string.IsNullOrEmpty(fullName) ? fullName : tenTuHis.Trim().ToUpper();
            txtScanInput.Text = finalName;
            txtScanInput.SelectAll();

            SaveAndShowPatient(barcodeId, finalName, dobFmt, gender, cccd, address, unitName, todayIso, "");

            lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
            lblStatus.Text = string.Format("Đã khớp {0} ({1})! Bấm Enter trên HIS để xác nhận...", barcodeId, finalName);
            await WaitForKhopDialogClosedAndRefocusAsync(token);
        }

        private void SaveAndShowPatient(string barcodeId, string fullName, string dobFmt, string gender, string cccd, string address, string unitName, string todayIso, string note)
        {
            var model = new PatientModel
            {
                Stt = barcodeId,
                FullName = fullName,
                Dob = dobFmt,
                Gender = gender,
                IdCard = cccd,
                Address = address,
                UnitName = unitName,
                WorkDate = todayIso,
                Note = note
            };
            DatabaseHelper.InsertPatient(model);

            int idx = dgvPatients.Rows.Add(barcodeId, fullName, dobFmt);
            dgvPatients.FirstDisplayedScrollingRowIndex = idx;
            dgvPatients.ClearSelection();
            UpdatePrintButtonState();

            try { onPatientAdded?.Invoke(); } catch { }

            if (chkInTemNgay.Checked)
            {
                try
                {
                    BarcodeHelper.PrintPatient4LabelsWindows(barcodeId, unitName, fullName, dobFmt, selectedPrinter, 4);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Đã lưu bệnh nhân nhưng lỗi in tem: " + ex.Message, "Lỗi in", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }

            long curNum;
            if (long.TryParse(barcodeId, out curNum))
            {
                string nextCandidate = (curNum + 1).ToString().PadLeft(6, '0');
                txtStartId.Text = DatabaseHelper.GetNextAvailableBarcodeOnDate(nextCandidate, todayIso);
            }
        }

        private static string ConvertAgeToBirthYear(string ageText)
        {
            if (string.IsNullOrWhiteSpace(ageText)) return "";
            string low = ageText.Trim().ToLower();
            if (low.Contains("tháng") || low.Contains("ngày") || low.Contains("tuần"))
                return DateTime.Now.Year.ToString();
            var m = Regex.Match(low, @"\d+");
            if (m.Success)
            {
                int age;
                if (int.TryParse(m.Value, out age) && age >= 0 && age <= 150)
                    return (DateTime.Now.Year - age).ToString();
            }
            return "";
        }

        private async Task WaitForKhopDialogClosedAndRefocusAsync(CancellationToken token)
        {
            for (int i = 0; i < 1000; i++)
            {
                token.ThrowIfCancellationRequested();
                if (!isListening || this.IsDisposed) return;

                if (FindWindow(null, "Khớp barcode") == IntPtr.Zero)
                {
                    await Task.Delay(120, token);
                    if (!isListening || this.IsDisposed) return;
                    RefocusScanInput();
                    lblStatus.ForeColor = Color.FromArgb(22, 163, 74);
                    lblStatus.Text = rbMaKhamBenh.Checked
                        ? "Sẵn sàng: Quét Mã khám bệnh tiếp theo."
                        : "Sẵn sàng: Quét CCCD tiếp theo.";
                    return;
                }
                await Task.Delay(120, token);
            }
        }

        private void RefocusScanInput()
        {
            if (this.IsDisposed || txtScanInput == null) return;
            try
            {
                IntPtr fg = GetForegroundWindow();
                uint fgThread = fg != IntPtr.Zero ? GetWindowThreadProcessId(fg, out _) : 0;
                uint curThread = GetCurrentThreadId();
                bool attached = false;
                if (fgThread != 0 && fgThread != curThread)
                    attached = AttachThreadInput(curThread, fgThread, true);

                try
                {
                    if (IsIconic(this.Handle))
                        ShowWindow(this.Handle, SW_RESTORE);
                    SetForegroundWindow(this.Handle);
                    this.Activate();
                }
                finally
                {
                    if (attached)
                        AttachThreadInput(curThread, fgThread, false);
                }
            }
            catch { }

            txtScanInput.Focus();
            txtScanInput.SelectAll();
        }

        private IntPtr FindHisWindow()
        {
            try
            {
                foreach (Process proc in Process.GetProcesses())
                {
                    string t = proc.MainWindowTitle ?? "";
                    if (t.IndexOf("VIETTEL-HIS", StringComparison.OrdinalIgnoreCase) >= 0
                        || t.IndexOf("NHẬN BỆNH PHẨM", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        if (proc.MainWindowHandle != IntPtr.Zero)
                            return proc.MainWindowHandle;
                    }
                }
            }
            catch { }

            uint myPid = (uint)Process.GetCurrentProcess().Id;
            IntPtr h = GetWindow(this.Handle, GW_HWNDNEXT);
            while (h != IntPtr.Zero)
            {
                if (IsWindowVisible(h) && !IsIconic(h))
                {
                    uint pid;
                    GetWindowThreadProcessId(h, out pid);
                    if (pid != myPid)
                    {
                        var sb = new StringBuilder(512);
                        GetWindowText(h, sb, sb.Capacity);
                        string title = sb.ToString().Trim();
                        RECT rc;
                        GetWindowRect(h, out rc);
                        int w = rc.Right - rc.Left;
                        int hh = rc.Bottom - rc.Top;
                        if (!string.IsNullOrEmpty(title) && w >= 300 && hh >= 200
                            && !title.Equals("Program Manager", StringComparison.OrdinalIgnoreCase))
                        {
                            return h;
                        }
                    }
                }
                h = GetWindow(h, GW_HWNDNEXT);
            }
            return IntPtr.Zero;
        }

        private static void FocusHisWindow(IntPtr hisHwnd)
        {
            if (hisHwnd == IntPtr.Zero) return;
            if (IsIconic(hisHwnd))
                ShowWindow(hisHwnd, SW_RESTORE);
            else
                ShowWindow(hisHwnd, SW_SHOW);
            SetForegroundWindow(hisHwnd);
        }
    }
}
