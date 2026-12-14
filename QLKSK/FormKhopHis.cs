using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDataReader;

namespace QLKhamsuckhoe
{
    public class FormKhopHis : Form
    {
        private class HisPatientItem
        {
            public bool Selected { get; set; }
            public string Barcode { get; set; }
            public string FullName { get; set; }
            public string BirthYear { get; set; }
            public string Cccd { get; set; }
        }

        private readonly List<HisPatientItem> allItems = new List<HisPatientItem>();
        private TabControl tabMain;
        private Button btnStart;
        private Button btnStop;
        private Button btnLoadExcel;
        private Button btnClose;
        private Label lblStatus;
        private Label lblCurrentPatient;
        private Label lblProgressText;
        private ProgressBar prgProgress;
        private DataGridView dgvErrors;
        private Button btnClearErrors;

        private TextBox txtSearchList;
        private Label lblSelectedCount;
        private DataGridView dgvPatients;

        private CancellationTokenSource cts;
        private bool isRunning = false;

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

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

        public FormKhopHis(DataGridView sourceGrid)
        {
            LoadPatientsFromGrid(sourceGrid);
            BuildUI();
            LoadErrorsFromDisk();
            RefreshPatientListGrid();
        }

        private static string SafeCell(DataGridView dgv, DataGridViewRow r, string colName)
        {
            if (dgv == null || r == null || !dgv.Columns.Contains(colName)) return "";
            object val = r.Cells[colName].Value;
            return val == null || val == DBNull.Value ? "" : val.ToString().Trim();
        }

        private void LoadPatientsFromGrid(DataGridView dgv)
        {
            allItems.Clear();
            if (dgv == null) return;
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                string code = SafeCell(dgv, r, "stt");
                string name = SafeCell(dgv, r, "full_name");
                string dob = SafeCell(dgv, r, "dob");
                string cccd = SafeCell(dgv, r, "id_card");
                if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(name)) continue;

                var m = Regex.Match(dob, @"(\d{4})");
                string year = m.Success ? m.Groups[1].Value : dob;

                allItems.Add(new HisPatientItem
                {
                    Selected = !string.IsNullOrWhiteSpace(code) && !string.IsNullOrWhiteSpace(cccd),
                    Barcode = code,
                    FullName = name.ToUpper(),
                    BirthYear = year,
                    Cccd = cccd
                });
            }
        }

        private void BuildUI()
        {
            this.Text = "Khớp Barcode với HIS";
            this.Size = new Size(650, 565);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.TopMost = true;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 12f, FontStyle.Regular);

            tabMain = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular)
            };

            var tabMatch = new TabPage("Khớp barcode");
            var tabList = new TabPage("Danh sách");
            BuildMatchTab(tabMatch);
            BuildListTab(tabList);

            tabMain.TabPages.Add(tabMatch);
            tabMain.TabPages.Add(tabList);
            this.Controls.Add(tabMain);

            this.FormClosing += (s, e) =>
            {
                if (cts != null) cts.Cancel();
            };

            UIHelper.ApplyFormStyle(this);
        }

        private void BuildMatchTab(TabPage page)
        {
            page.BackColor = SystemColors.Control;

            var lblGuide = new Label
            {
                Text = "Mở sẵn VIETTEL-HIS [Nhận bệnh phẩm] (không tích ô bên cạnh kính lúp), rồi bấm Bắt đầu.",
                Location = new Point(12, 10),
                Size = new Size(605, 24),
                ForeColor = Color.DarkBlue,
                Font = new Font("Times New Roman", 11f, FontStyle.Italic)
            };
            page.Controls.Add(lblGuide);

            var btnFont = new Font("Times New Roman", 11.5f, FontStyle.Bold);
            btnStart = new Button
            {
                Text = "Bắt đầu khớp tự động",
                Location = new Point(12, 40),
                Size = new Size(195, 36),
                Font = btnFont,
                BackColor = Color.FromArgb(22, 163, 74),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnStart.Click += BtnStart_Click;

            btnStop = new Button
            {
                Text = "Dừng",
                Location = new Point(214, 40),
                Size = new Size(78, 36),
                Font = btnFont,
                Enabled = false,
                UseVisualStyleBackColor = true
            };
            btnStop.Click += (s, e) => { if (cts != null) cts.Cancel(); };

            btnLoadExcel = new Button
            {
                Text = "Load Excel...",
                Location = new Point(300, 40),
                Size = new Size(132, 36),
                Font = btnFont,
                UseVisualStyleBackColor = true
            };
            btnLoadExcel.Click += BtnLoadExcel_Click;

            btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(528, 40),
                Size = new Size(88, 36),
                Font = btnFont,
                UseVisualStyleBackColor = true
            };
            btnClose.Click += (s, e) => this.Close();

            page.Controls.Add(btnStart);
            page.Controls.Add(btnStop);
            page.Controls.Add(btnLoadExcel);
            page.Controls.Add(btnClose);

            lblStatus = new Label
            {
                Text = "Trạng thái: Sẵn sàng",
                Location = new Point(12, 84),
                Size = new Size(605, 22),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 64, 175)
            };
            page.Controls.Add(lblStatus);

            var grpCurrent = new GroupBox
            {
                Text = "Bệnh nhân đang khớp",
                Location = new Point(12, 112),
                Size = new Size(604, 86),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            lblCurrentPatient = new Label
            {
                Text = "Chưa bắt đầu...",
                Location = new Point(12, 26),
                Size = new Size(580, 50),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Regular)
            };
            grpCurrent.Controls.Add(lblCurrentPatient);
            page.Controls.Add(grpCurrent);

            lblProgressText = new Label
            {
                Text = "Tiến trình: 0 / 0",
                Location = new Point(12, 206),
                Size = new Size(300, 22),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            page.Controls.Add(lblProgressText);

            prgProgress = new ProgressBar
            {
                Location = new Point(12, 230),
                Size = new Size(604, 22),
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };
            page.Controls.Add(prgProgress);

            var grpErr = new GroupBox
            {
                Text = "Danh sách lỗi",
                Location = new Point(12, 260),
                Size = new Size(604, 228),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };

            dgvErrors = new DataGridView
            {
                Location = new Point(8, 24),
                Size = new Size(588, 156),
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 11f, FontStyle.Regular),
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 32
            };
            dgvErrors.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11f, FontStyle.Bold);
            dgvErrors.Columns.Add("Barcode", "Mã ID");
            dgvErrors.Columns.Add("Name", "Họ và tên");
            dgvErrors.Columns.Add("Cccd", "CCCD");
            dgvErrors.Columns.Add("Reason", "Lý do lỗi");
            dgvErrors.Columns["Barcode"].FillWeight = 16;
            dgvErrors.Columns["Name"].FillWeight = 28;
            dgvErrors.Columns["Cccd"].FillWeight = 22;
            dgvErrors.Columns["Reason"].FillWeight = 34;
            grpErr.Controls.Add(dgvErrors);

            btnClearErrors = new Button
            {
                Text = "Xóa danh sách lỗi",
                Location = new Point(438, 186),
                Size = new Size(158, 32),
                Font = new Font("Times New Roman", 11f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnClearErrors.Click += BtnClearErrors_Click;
            grpErr.Controls.Add(btnClearErrors);

            page.Controls.Add(grpErr);
        }

        private void BuildListTab(TabPage page)
        {
            page.BackColor = SystemColors.Control;

            var btnAll = new Button { Text = "Chọn tất cả", Location = new Point(10, 10), Size = new Size(100, 30), UseVisualStyleBackColor = true };
            btnAll.Click += (s, e) => { SetAllSelected(true); };
            var btnNone = new Button { Text = "Bỏ chọn", Location = new Point(116, 10), Size = new Size(82, 30), UseVisualStyleBackColor = true };
            btnNone.Click += (s, e) => { SetAllSelected(false); };
            var btnLoadTab = new Button { Text = "Load Excel", Location = new Point(204, 10), Size = new Size(98, 30), Font = new Font("Times New Roman", 11f, FontStyle.Bold), UseVisualStyleBackColor = true };
            btnLoadTab.Click += BtnLoadExcel_Click;

            page.Controls.Add(btnAll);
            page.Controls.Add(btnNone);
            page.Controls.Add(btnLoadTab);

            page.Controls.Add(new Label { Text = "Tìm:", Location = new Point(308, 15), AutoSize = true });
            txtSearchList = new TextBox { Location = new Point(348, 11), Width = 128 };
            txtSearchList.TextChanged += (s, e) => RefreshPatientListGrid();
            page.Controls.Add(txtSearchList);

            lblSelectedCount = new Label
            {
                Text = "Đã chọn: 0",
                Location = new Point(482, 15),
                Size = new Size(138, 24),
                Font = new Font("Times New Roman", 11f, FontStyle.Bold),
                ForeColor = Color.DarkRed
            };
            page.Controls.Add(lblSelectedCount);

            dgvPatients = new DataGridView
            {
                Location = new Point(10, 48),
                Size = new Size(606, 438),
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 11f, FontStyle.Regular),
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 34
            };
            dgvPatients.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11.5f, FontStyle.Bold);

            var colChk = new DataGridViewCheckBoxColumn { Name = "Selected", HeaderText = "Chọn", FillWeight = 12 };
            dgvPatients.Columns.Add(colChk);
            dgvPatients.Columns.Add("Barcode", "Barcode");
            dgvPatients.Columns.Add("FullName", "Họ và tên");
            dgvPatients.Columns.Add("BirthYear", "NS");
            dgvPatients.Columns.Add("Cccd", "CCCD");
            dgvPatients.Columns["Barcode"].ReadOnly = true;
            dgvPatients.Columns["FullName"].ReadOnly = true;
            dgvPatients.Columns["BirthYear"].ReadOnly = true;
            dgvPatients.Columns["Cccd"].ReadOnly = true;
            dgvPatients.Columns["Barcode"].FillWeight = 18;
            dgvPatients.Columns["FullName"].FillWeight = 36;
            dgvPatients.Columns["BirthYear"].FillWeight = 12;
            dgvPatients.Columns["Cccd"].FillWeight = 22;

            dgvPatients.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgvPatients.IsCurrentCellDirty)
                    dgvPatients.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            dgvPatients.CellValueChanged += (s, e) =>
            {
                if (e.RowIndex >= 0 && e.ColumnIndex == 0)
                {
                    var item = dgvPatients.Rows[e.RowIndex].Tag as HisPatientItem;
                    if (item != null)
                        item.Selected = Convert.ToBoolean(dgvPatients.Rows[e.RowIndex].Cells[0].Value ?? false);
                    UpdateSelectedCount();
                }
            };

            page.Controls.Add(dgvPatients);
        }

        private void BtnLoadExcel_Click(object sender, EventArgs e)
        {
            if (isRunning) return;
            using (var ofd = new OpenFileDialog
            {
                Filter = "Excel Files|*.xlsx;*.xls;*.xlsm;*.csv",
                Title = "Chọn file Excel danh sách cần khớp HIS"
            })
            {
                if (ofd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    var loaded = ReadPatientsFromExcel(ofd.FileName);
                    if (loaded.Count == 0)
                    {
                        MessageBox.Show(this, "Không tìm thấy dòng bệnh nhân hợp lệ trong file Excel.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    allItems.Clear();
                    allItems.AddRange(loaded);
                    if (txtSearchList != null) txtSearchList.Text = "";
                    RefreshPatientListGrid();
                    tabMain.SelectedIndex = 1;
                    lblStatus.Text = string.Format("Đã nạp {0} bệnh nhân từ Excel.", allItems.Count);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Lỗi đọc file Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private static string FormatCellVal(object val)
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

        private static List<HisPatientItem> ReadPatientsFromExcel(string filePath)
        {
            var list = new List<HisPatientItem>();
            using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                IExcelDataReader reader = string.Equals(Path.GetExtension(filePath), ".csv", StringComparison.OrdinalIgnoreCase)
                    ? ExcelReaderFactory.CreateCsvReader(stream)
                    : ExcelReaderFactory.CreateReader(stream);

                using (reader)
                {
                    var ds = reader.AsDataSet();
                    if (ds.Tables.Count == 0) return list;
                    DataTable dt = ds.Tables.Contains("DATA") ? ds.Tables["DATA"] : ds.Tables[0];
                    if (dt.Rows.Count <= 1) return list;

                    // Thử nhận diện cột theo dòng tiêu đề (dòng 0)
                    int colBarcode = -1, colName = -1, colDob = -1, colCccd = -1;
                    for (int c = 0; c < dt.Columns.Count; c++)
                    {
                        string h = FormatCellVal(dt.Rows[0][c]).ToUpperInvariant();
                        if (colBarcode < 0 && (h == "STT" || h.Contains("BARCODE") || h.Contains("MÃ ID") || h.Contains("MA ID")))
                            colBarcode = c;
                        else if (colName < 0 && (h.Contains("HỌ VÀ TÊN") || h.Contains("HO VA TEN") || h.Contains("HỌ TÊN") || h == "TÊN"))
                            colName = c;
                        else if (colDob < 0 && (h.Contains("NGÀY SINH") || h.Contains("NĂM SINH") || h == "NS"))
                            colDob = c;
                        else if (colCccd < 0 && (h.Contains("CCCD") || h.Contains("CMND")))
                            colCccd = c;
                    }

                    // Fallback giống phần mềm KhopHis cũ: Cột A(0)=Barcode, B(1)=Tên, F(5)=CCCD
                    if (colBarcode < 0) colBarcode = 0;
                    if (colName < 0) colName = dt.Columns.Count > 1 ? 1 : 0;
                    if (colCccd < 0) colCccd = dt.Columns.Count > 5 ? 5 : -1;

                    for (int r = 1; r < dt.Rows.Count; r++)
                    {
                        DataRow row = dt.Rows[r];
                        string code = colBarcode >= 0 && colBarcode < dt.Columns.Count ? FormatCellVal(row[colBarcode]) : "";
                        string name = colName >= 0 && colName < dt.Columns.Count ? FormatCellVal(row[colName]) : "";
                        string dob = colDob >= 0 && colDob < dt.Columns.Count ? FormatCellVal(row[colDob]) : "";
                        string cccd = colCccd >= 0 && colCccd < dt.Columns.Count ? FormatCellVal(row[colCccd]) : "";

                        if (string.IsNullOrWhiteSpace(code) && string.IsNullOrWhiteSpace(name)) continue;
                        var m = Regex.Match(dob, @"(\d{4})");
                        string year = m.Success ? m.Groups[1].Value : dob;

                        list.Add(new HisPatientItem
                        {
                            Selected = !string.IsNullOrWhiteSpace(code) && !string.IsNullOrWhiteSpace(cccd),
                            Barcode = code,
                            FullName = name.ToUpper(),
                            BirthYear = year,
                            Cccd = cccd
                        });
                    }
                }
            }
            return list;
        }

        private void RefreshPatientListGrid()
        {
            if (dgvPatients == null) return;
            dgvPatients.Rows.Clear();
            string q = (txtSearchList != null ? txtSearchList.Text : "").Trim().ToLower();
            foreach (var it in allItems)
            {
                if (!string.IsNullOrEmpty(q))
                {
                    bool match = (it.Barcode ?? "").ToLower().Contains(q)
                        || (it.FullName ?? "").ToLower().Contains(q)
                        || (it.Cccd ?? "").ToLower().Contains(q);
                    if (!match) continue;
                }
                int idx = dgvPatients.Rows.Add(it.Selected, it.Barcode, it.FullName, it.BirthYear, it.Cccd);
                dgvPatients.Rows[idx].Tag = it;
            }
            UpdateSelectedCount();
        }

        private void SetAllSelected(bool val)
        {
            foreach (DataGridViewRow row in dgvPatients.Rows)
            {
                row.Cells[0].Value = val;
                var item = row.Tag as HisPatientItem;
                if (item != null) item.Selected = val;
            }
            UpdateSelectedCount();
        }

        private void UpdateSelectedCount()
        {
            int cnt = 0;
            foreach (var it in allItems)
                if (it.Selected) cnt++;
            if (lblSelectedCount != null)
                lblSelectedCount.Text = string.Format("Đã chọn: {0} / {1}", cnt, allItems.Count);
        }

        private string ErrorLogPath()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "TubeCode");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "his_errors.tsv");
        }

        private void LoadErrorsFromDisk()
        {
            dgvErrors.Rows.Clear();
            string path = ErrorLogPath();
            if (!File.Exists(path)) return;
            foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
            {
                var parts = line.Split('\t');
                if (parts.Length >= 4)
                    dgvErrors.Rows.Add(parts[0], parts[1], parts[2], parts[3]);
            }
        }

        private void AppendError(HisPatientItem item, string reason)
        {
            dgvErrors.Rows.Add(item.Barcode, item.FullName, item.Cccd, reason);
            if (dgvErrors.Rows.Count > 0)
                dgvErrors.FirstDisplayedScrollingRowIndex = dgvErrors.Rows.Count - 1;
            string line = string.Format("{0}\t{1}\t{2}\t{3}",
                (item.Barcode ?? "").Replace("\t", " "),
                (item.FullName ?? "").Replace("\t", " "),
                (item.Cccd ?? "").Replace("\t", " "),
                (reason ?? "").Replace("\t", " "));
            File.AppendAllLines(ErrorLogPath(), new[] { line }, Encoding.UTF8);
        }

        private void BtnClearErrors_Click(object sender, EventArgs e)
        {
            dgvErrors.Rows.Clear();
            string path = ErrorLogPath();
            if (File.Exists(path)) File.Delete(path);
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
            // Cách 1: Tìm theo Process có tiêu đề VIETTEL-HIS giống phần mềm KhopHis cũ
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

            // Cách 2: Lấy cửa sổ ngay phía sau popup Khớp HIS (bỏ qua chính TubeCode)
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

        private void FocusVaHienThiCuaSoHis(IntPtr hisHwnd)
        {
            if (hisHwnd == IntPtr.Zero) return;
            if (IsIconic(hisHwnd))
                ShowWindow(hisHwnd, SW_RESTORE);
            else
                ShowWindow(hisHwnd, SW_SHOW);
            SetForegroundWindow(hisHwnd);
        }

        private async void BtnStart_Click(object sender, EventArgs e)
        {
            if (isRunning) return;
            var targets = new List<HisPatientItem>();
            foreach (var it in allItems)
                if (it.Selected) targets.Add(it);

            if (targets.Count == 0)
            {
                MessageBox.Show(this, "Vui lòng chọn ít nhất 1 bệnh nhân ở tab Danh sách.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tabMain.SelectedIndex = 1;
                return;
            }

            IntPtr hisHwnd = FindHisWindow();
            if (hisHwnd == IntPtr.Zero)
            {
                MessageBox.Show(this, "Không tìm thấy cửa sổ VIETTEL-HIS đang mở phía sau.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            isRunning = true;
            btnStart.Enabled = false;
            btnLoadExcel.Enabled = false;
            btnStop.Enabled = true;
            cts = new CancellationTokenSource();
            var token = cts.Token;

            prgProgress.Maximum = targets.Count;
            prgProgress.Value = 0;

            try
            {
                // Đưa cửa sổ VIETTEL-HIS lên trước và bấm F3 nhảy vào ô tìm kiếm CCCD
                lblStatus.Text = "Đang chuyển sang VIETTEL-HIS (F3)...";
                FocusVaHienThiCuaSoHis(hisHwnd);
                await Task.Delay(250, token);
                SendKeys.SendWait("{F3}");
                await Task.Delay(200, token);

                for (int i = 0; i < targets.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    var p = targets[i];
                    lblCurrentPatient.Text = string.Format("Họ tên: {0}  ({1})\nBarcode: {2}   |   CCCD: {3}",
                        p.FullName, p.BirthYear, p.Barcode, p.Cccd);
                    lblProgressText.Text = string.Format("Tiến trình: {0} / {1}", i + 1, targets.Count);
                    lblStatus.Text = "Đang tìm CCCD và đối chiếu tên trên HIS...";

                    FocusVaHienThiCuaSoHis(hisHwnd);
                    await Task.Delay(100, token);

                    // ==== BƯỚC 1: PASTE CCCD (CHƯA ENTER VỘI) ====
                    string kytu = string.IsNullOrWhiteSpace(p.Cccd) ? "Không có CCCD" : p.Cccd.Trim();
                    try { Clipboard.SetText(kytu); } catch { }
                    SendKeys.SendWait("^v");
                    await Task.Delay(500, token);

                    // ==== BƯỚC 2: DI CHUYỂN QUA Ô HỌ TÊN VÀ COPY (+{TAB} -> {TAB} -> ^c) ====
                    try { Clipboard.Clear(); } catch { }
                    SendKeys.SendWait("+{TAB}");
                    await Task.Delay(100, token);
                    SendKeys.SendWait("{TAB}");
                    await Task.Delay(100, token);
                    SendKeys.SendWait("^c");
                    await Task.Delay(200, token);

                    string tenTuHIS = "";
                    try { tenTuHIS = Clipboard.GetText().Trim(); } catch { }

                    // ==== BƯỚC 3: ĐỐI SOÁT TÊN ====
                    string tenHISChuan = tenTuHIS.ToLower().Replace(" ", "");
                    string tenExcelChuan = (p.FullName ?? "").ToLower().Replace(" ", "");

                    if (string.IsNullOrEmpty(tenHISChuan))
                    {
                        AppendError(p, "Không tìm thấy CCCD trên HIS");
                        Console.Beep(2000, 300);
                        await Task.Delay(300, token);
                        FocusVaHienThiCuaSoHis(hisHwnd);
                        SendKeys.SendWait("{F3}");
                        prgProgress.Value = i + 1;
                        continue;
                    }

                    if (!string.IsNullOrEmpty(tenExcelChuan) && !tenHISChuan.Contains(tenExcelChuan))
                    {
                        AppendError(p, string.Format("Sai tên (HIS: {0})", tenTuHIS));
                        Console.Beep(2500, 300);
                        await Task.Delay(300, token);
                        FocusVaHienThiCuaSoHis(hisHwnd);
                        SendKeys.SendWait("{F3}");
                        prgProgress.Value = i + 1;
                        continue;
                    }

                    // ==== BƯỚC 4: ĐÚNG TÊN -> ENTER MỞ CỬA SỔ "Khớp barcode" ====
                    SendKeys.SendWait("{ENTER}^a");
                    await Task.Delay(300, token);

                    bool xuatHienCuaSo = false;
                    for (int check = 0; check < 12; check++)
                    {
                        token.ThrowIfCancellationRequested();
                        await Task.Delay(100, token);
                        IntPtr dialogHandle = FindWindow(null, "Khớp barcode");
                        if (dialogHandle != IntPtr.Zero)
                        {
                            xuatHienCuaSo = true;
                            break;
                        }
                    }

                    if (xuatHienCuaSo)
                    {
                        string soid = string.IsNullOrWhiteSpace(p.Barcode) ? "Không có ID" : p.Barcode.Trim();
                        try { Clipboard.SetText(soid); } catch { }
                        SendKeys.SendWait("^v{ENTER}^a");
                        await Task.Delay(500, token);
                    }
                    else
                    {
                        AppendError(p, "Chưa khớp được");
                        Console.Beep(2500, 300);
                        await Task.Delay(300, token);
                    }

                    FocusVaHienThiCuaSoHis(hisHwnd);
                    SendKeys.SendWait("{F3}");
                    prgProgress.Value = i + 1;
                    await Task.Delay(150, token);
                }

                lblStatus.Text = string.Format("Hoàn tất khớp {0} bệnh nhân!", targets.Count);
            }
            catch (OperationCanceledException)
            {
                lblStatus.Text = "Đã dừng khớp tự động.";
            }
            catch (Exception ex)
            {
                lblStatus.Text = "Lỗi: " + ex.Message;
            }
            finally
            {
                isRunning = false;
                btnStart.Enabled = true;
                btnLoadExcel.Enabled = true;
                btnStop.Enabled = false;
            }
        }
    }
}
