using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Data;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Automation;
using System.Windows.Forms;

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

        private class HisGridRowInfo
        {
            public string MaKcb { get; set; }
            public string HoTen { get; set; }
            public string SoCmnd { get; set; }
            public string Tuoi { get; set; }
            public string RawText { get; set; }
        }

        private readonly List<HisPatientItem> allItems = new List<HisPatientItem>();
        private TabControl tabMain;
        private Button btnStart;
        private Button btnStop;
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
        private Point? savedCccdClickPoint = null;

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        private const uint GW_HWNDNEXT = 2;

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool SetCursorPos(int X, int Y);

        [DllImport("user32.dll")]
        private static extern bool GetCursorPos(out Point lpPoint);

        [DllImport("user32.dll")]
        private static extern void mouse_event(uint dwFlags, int dx, int dy, uint dwData, UIntPtr dwExtraInfo);

        private const int SW_RESTORE = 9;
        private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
        private const uint MOUSEEVENTF_LEFTUP = 0x0004;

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
            this.Size = new Size(640, 560);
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
                Text = "Mở sẵn VIETTEL-HIS [Nhận bệnh phẩm], bấm Bắt đầu để tự nhảy chuột vào ô CCCD và dò bảng.",
                Location = new Point(12, 10),
                Size = new Size(595, 24),
                ForeColor = Color.DarkBlue,
                Font = new Font("Times New Roman", 11f, FontStyle.Italic)
            };
            page.Controls.Add(lblGuide);

            var btnFont = new Font("Times New Roman", 11.5f, FontStyle.Bold);
            btnStart = new Button
            {
                Text = "Bắt đầu khớp tự động",
                Location = new Point(12, 40),
                Size = new Size(205, 36),
                Font = btnFont,
                BackColor = Color.FromArgb(22, 163, 74),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnStart.Click += BtnStart_Click;

            btnStop = new Button
            {
                Text = "Dừng",
                Location = new Point(225, 40),
                Size = new Size(85, 36),
                Font = btnFont,
                Enabled = false,
                UseVisualStyleBackColor = true
            };
            btnStop.Click += (s, e) => { if (cts != null) cts.Cancel(); };

            btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(518, 40),
                Size = new Size(88, 36),
                Font = btnFont,
                UseVisualStyleBackColor = true
            };
            btnClose.Click += (s, e) => this.Close();

            page.Controls.Add(btnStart);
            page.Controls.Add(btnStop);
            page.Controls.Add(btnClose);

            lblStatus = new Label
            {
                Text = "Trạng thái: Sẵn sàng",
                Location = new Point(12, 84),
                Size = new Size(595, 22),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(30, 64, 175)
            };
            page.Controls.Add(lblStatus);

            var grpCurrent = new GroupBox
            {
                Text = "Bệnh nhân đang khớp",
                Location = new Point(12, 112),
                Size = new Size(594, 86),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };
            lblCurrentPatient = new Label
            {
                Text = "Chưa bắt đầu...",
                Location = new Point(12, 26),
                Size = new Size(570, 50),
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
                Size = new Size(594, 22),
                Minimum = 0,
                Maximum = 100,
                Value = 0
            };
            page.Controls.Add(prgProgress);

            var grpErr = new GroupBox
            {
                Text = "Danh sách lỗi",
                Location = new Point(12, 260),
                Size = new Size(594, 225),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold)
            };

            dgvErrors = new DataGridView
            {
                Location = new Point(8, 24),
                Size = new Size(578, 154),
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
                Location = new Point(428, 184),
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

            var btnAll = new Button { Text = "Chọn tất cả", Location = new Point(10, 10), Size = new Size(105, 30), UseVisualStyleBackColor = true };
            btnAll.Click += (s, e) => { SetAllSelected(true); };
            var btnNone = new Button { Text = "Bỏ chọn", Location = new Point(122, 10), Size = new Size(88, 30), UseVisualStyleBackColor = true };
            btnNone.Click += (s, e) => { SetAllSelected(false); };

            page.Controls.Add(btnAll);
            page.Controls.Add(btnNone);

            page.Controls.Add(new Label { Text = "Tìm:", Location = new Point(220, 15), AutoSize = true });
            txtSearchList = new TextBox { Location = new Point(262, 11), Width = 175 };
            txtSearchList.TextChanged += (s, e) => RefreshPatientListGrid();
            page.Controls.Add(txtSearchList);

            lblSelectedCount = new Label
            {
                Text = "Đã chọn: 0",
                Location = new Point(448, 15),
                Size = new Size(158, 24),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                ForeColor = Color.DarkRed
            };
            page.Controls.Add(lblSelectedCount);

            dgvPatients = new DataGridView
            {
                Location = new Point(10, 48),
                Size = new Size(596, 434),
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 11f, FontStyle.Regular),
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 34
            };
            dgvPatients.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11f, FontStyle.Bold);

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

        private IntPtr FindHisWindow()
        {
            uint myPid = (uint)Process.GetCurrentProcess().Id;
            IntPtr firstOther = IntPtr.Zero;

            // Duyệt theo thứ tự Z-order ngay phía sau cửa sổ Khớp HIS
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
                            if (firstOther == IntPtr.Zero)
                                firstOther = h;

                            string upper = title.ToUpperInvariant();
                            if (upper.Contains("VIETTEL") || upper.Contains("HIS") || upper.Contains("NHẬN BỆNH PHẨM"))
                                return h;
                        }
                    }
                }
                h = GetWindow(h, GW_HWNDNEXT);
            }

            return firstOther;
        }

        private static void ClickAtPoint(Point pt)
        {
            SetCursorPos(pt.X, pt.Y);
            Thread.Sleep(60);
            mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(30);
            mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, UIntPtr.Zero);
            Thread.Sleep(60);
        }

        private Point? DetectCccdSearchBoxPoint(IntPtr hisHwnd)
        {
            try
            {
                var root = AutomationElement.FromHandle(hisHwnd);
                if (root == null) return null;

                RECT winRect;
                GetWindowRect(hisHwnd, out winRect);
                double winH = Math.Max(1, winRect.Bottom - winRect.Top);
                double winW = Math.Max(1, winRect.Right - winRect.Left);

                // 1. Tìm ô ComboBox/Text có chữ "CCCD" hoặc "CMND" ở thanh tìm kiếm phía dưới
                System.Windows.Rect? cccdLabelRect = null;
                var allCond = new OrCondition(
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.ComboBox),
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Text));
                var labels = root.FindAll(TreeScope.Descendants, allCond);
                foreach (AutomationElement el in labels)
                {
                    try
                    {
                        string nm = (el.Current.Name ?? "").Trim().ToUpperInvariant();
                        object valObj;
                        string val = "";
                        if (el.TryGetCurrentPattern(ValuePattern.Pattern, out valObj))
                            val = (((ValuePattern)valObj).Current.Value ?? "").Trim().ToUpperInvariant();
                        if (nm == "CCCD" || val == "CCCD" || nm.Contains("CCCD") || val.Contains("CCCD"))
                        {
                            var r = el.Current.BoundingRectangle;
                            if (!r.IsEmpty && r.Top > winRect.Top + winH * 0.55)
                            {
                                cccdLabelRect = r;
                                break;
                            }
                        }
                    }
                    catch { }
                }

                // 2. Tìm các ô Edit trong cửa sổ HIS
                var edits = root.FindAll(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit));

                if (cccdLabelRect.HasValue)
                {
                    var lr = cccdLabelRect.Value;
                    AutomationElement bestEdit = null;
                    double bestDist = double.MaxValue;
                    foreach (AutomationElement ed in edits)
                    {
                        try
                        {
                            var r = ed.Current.BoundingRectangle;
                            if (r.IsEmpty || r.Width < 80 || r.Height < 12) continue;
                            if (Math.Abs(r.Top - lr.Top) <= 35 && r.Left >= lr.Right - 15)
                            {
                                double dist = r.Left - lr.Right;
                                if (dist < bestDist)
                                {
                                    bestDist = dist;
                                    bestEdit = ed;
                                }
                            }
                        }
                        catch { }
                    }
                    if (bestEdit != null)
                    {
                        var br = bestEdit.Current.BoundingRectangle;
                        return new Point((int)(br.Left + Math.Min(br.Width * 0.35, 80)), (int)(br.Top + br.Height / 2));
                    }
                }

                // 3. Fallback: tìm ô Edit dài nằm ở góc dưới bên trái (thanh tìm kiếm CCCD)
                AutomationElement bottomLeftEdit = null;
                double maxTop = -1;
                foreach (AutomationElement ed in edits)
                {
                    try
                    {
                        var r = ed.Current.BoundingRectangle;
                        if (r.IsEmpty || r.Width < 110 || r.Height < 12 || r.Height > 45) continue;
                        if (r.Top > winRect.Top + winH * 0.72 && r.Left < winRect.Left + winW * 0.55)
                        {
                            if (r.Top > maxTop)
                            {
                                maxTop = r.Top;
                                bottomLeftEdit = ed;
                            }
                        }
                    }
                    catch { }
                }
                if (bottomLeftEdit != null)
                {
                    var br = bottomLeftEdit.Current.BoundingRectangle;
                    return new Point((int)(br.Left + Math.Min(br.Width * 0.35, 80)), (int)(br.Top + br.Height / 2));
                }
            }
            catch { }
            return null;
        }

        private async void BtnStart_Click(object sender, EventArgs e)
        {
            if (isRunning) return;
            var targets = new List<HisPatientItem>();
            foreach (var it in allItems)
                if (it.Selected) targets.Add(it);

            if (targets.Count == 0)
            {
                MessageBox.Show("Vui lòng chọn ít nhất 1 bệnh nhân ở tab Danh sách.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                tabMain.SelectedIndex = 1;
                return;
            }

            isRunning = true;
            btnStart.Enabled = false;
            btnStop.Enabled = true;
            cts = new CancellationTokenSource();
            var token = cts.Token;

            prgProgress.Maximum = targets.Count;
            prgProgress.Value = 0;

            try
            {
                lblStatus.Text = "Đang tìm cửa sổ VIETTEL-HIS và ô nhập CCCD...";
                IntPtr hisHwnd = FindHisWindow();
                if (hisHwnd == IntPtr.Zero)
                {
                    lblStatus.Text = "Không tìm thấy cửa sổ VIETTEL-HIS!";
                    MessageBox.Show("Không tìm thấy cửa sổ phần mềm VIETTEL-HIS đang mở.\nVui lòng mở màn hình [Nhận bệnh phẩm] rồi thử lại.",
                        "Không thấy HIS", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (IsIconic(hisHwnd))
                    ShowWindow(hisHwnd, SW_RESTORE);
                SetForegroundWindow(hisHwnd);
                await Task.Delay(200, token);

                Point? cccdPt = DetectCccdSearchBoxPoint(hisHwnd);
                if (cccdPt.HasValue)
                {
                    savedCccdClickPoint = cccdPt.Value;
                    ClickAtPoint(savedCccdClickPoint.Value);
                }
                else if (savedCccdClickPoint.HasValue)
                {
                    ClickAtPoint(savedCccdClickPoint.Value);
                }

                for (int i = 0; i < targets.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    var p = targets[i];
                    lblCurrentPatient.Text = string.Format("Họ tên: {0}  ({1})\nBarcode: {2}   |   CCCD: {3}",
                        p.FullName, p.BirthYear, p.Barcode, p.Cccd);
                    lblProgressText.Text = string.Format("Tiến trình: {0} / {1}", i + 1, targets.Count);
                    lblStatus.Text = "Đang điền CCCD và dò bảng thông tin trên HIS...";

                    string errReason = await Task.Run(() => ProcessOneOnHis(hisHwnd, savedCccdClickPoint, p), token);
                    if (!string.IsNullOrEmpty(errReason))
                        AppendError(p, errReason);

                    prgProgress.Value = i + 1;
                    await Task.Delay(250, token);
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
                btnStop.Enabled = false;
            }
        }

        private string ProcessOneOnHis(IntPtr hisHwnd, Point? cccdClickPt, HisPatientItem p)
        {
            if (string.IsNullOrWhiteSpace(p.Cccd))
                return "Thiếu số CCCD";
            if (string.IsNullOrWhiteSpace(p.Barcode))
                return "Thiếu mã Barcode";

            try
            {
                SetForegroundWindow(hisHwnd);
                Thread.Sleep(100);
                if (cccdClickPt.HasValue)
                    ClickAtPoint(cccdClickPt.Value);

                // Xóa ô CCCD hiện tại và dán CCCD mới
                InvokeStaClipboardSet(p.Cccd);
                SendKeys.SendWait("^a");
                Thread.Sleep(40);
                SendKeys.SendWait("{BACKSPACE}");
                Thread.Sleep(40);
                SendKeys.SendWait("^v");
                Thread.Sleep(550);

                // Dò từng cột trong bảng bệnh nhân trên HIS (Mã KCB | Ho Tên | Số CMND | Tuổi)
                var root = AutomationElement.FromHandle(hisHwnd);
                if (root == null)
                    return "Không đọc được cửa sổ HIS";

                var rows = ReadHisPatientGridRows(root);
                if (rows == null)
                    return "Không đọc được bảng danh sách bệnh nhân trên HIS";
                if (rows.Count == 0)
                    return "Không tìm thấy bệnh nhân trên HIS với CCCD này";

                HisGridRowInfo matched = null;
                foreach (var r in rows)
                {
                    if (!string.IsNullOrEmpty(r.SoCmnd) && NormalizeDigits(r.SoCmnd) == NormalizeDigits(p.Cccd))
                    {
                        matched = r;
                        break;
                    }
                }
                if (matched == null)
                    matched = rows[0];

                string hisCmnd = NormalizeDigits(matched.SoCmnd);
                string myCccd = NormalizeDigits(p.Cccd);
                if (!string.IsNullOrEmpty(hisCmnd) && hisCmnd != myCccd)
                    return string.Format("Sai số CCCD/CMND (HIS: {0})", matched.SoCmnd);

                string hisName = NormalizeText(matched.HoTen);
                string myName = NormalizeText(p.FullName);
                if (!string.IsNullOrEmpty(myName))
                {
                    if (string.IsNullOrEmpty(hisName))
                        return "Không đọc được cột Họ Tên trên HIS";
                    if (hisName != myName && !hisName.Contains(myName) && !myName.Contains(hisName))
                        return string.Format("Không đúng tên (HIS: {0})", matched.HoTen);
                }

                if (!string.IsNullOrEmpty(p.BirthYear) && !string.IsNullOrEmpty(matched.Tuoi))
                {
                    int myYear;
                    var mAge = Regex.Match(matched.Tuoi, @"\d+");
                    if (int.TryParse(p.BirthYear, out myYear) && mAge.Success)
                    {
                        int hisNum;
                        if (int.TryParse(mAge.Value, out hisNum))
                        {
                            if (hisNum > 1900)
                            {
                                if (hisNum != myYear)
                                    return string.Format("Sai năm sinh (HIS: {0})", matched.Tuoi);
                            }
                            else
                            {
                                int expectedAge = DateTime.Now.Year - myYear;
                                if (Math.Abs(hisNum - expectedAge) > 1)
                                    return string.Format("Sai tuổi/năm sinh (HIS: {0}, NS: {1})", matched.Tuoi, p.BirthYear);
                            }
                        }
                    }
                }

                // Khớp thành công -> Enter mở cửa sổ nhập barcode -> điền Barcode -> Enter
                SendKeys.SendWait("{ENTER}");
                Thread.Sleep(400);
                InvokeStaClipboardSet(p.Barcode);
                SendKeys.SendWait("^v");
                Thread.Sleep(120);
                SendKeys.SendWait("{ENTER}");
                Thread.Sleep(300);
                return "";
            }
            catch (Exception ex)
            {
                return "Lỗi thao tác HIS: " + ex.Message;
            }
        }

        private static List<HisGridRowInfo> ReadHisPatientGridRows(AutomationElement root)
        {
            var gridCond = new OrCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.DataGrid),
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Table));
            var grids = root.FindAll(TreeScope.Descendants, gridCond);

            AutomationElement patientGrid = null;
            List<string> headers = null;

            foreach (AutomationElement g in grids)
            {
                try
                {
                    var h = ExtractColumnHeaders(g);
                    string joined = string.Join("|", h).ToUpperInvariant();
                    if (joined.Contains("HO TÊN") || joined.Contains("HỌ TÊN") || joined.Contains("CMND") || joined.Contains("MÃ KCB"))
                    {
                        patientGrid = g;
                        headers = h;
                        break;
                    }
                }
                catch { }
            }

            if (patientGrid == null && grids.Count > 0)
            {
                // Fallback: lấy bảng nằm ở nửa trên bên trái (danh sách bệnh nhân)
                double minLeft = double.MaxValue;
                foreach (AutomationElement g in grids)
                {
                    try
                    {
                        var r = g.Current.BoundingRectangle;
                        if (r.IsEmpty || r.Width < 200 || r.Height < 80) continue;
                        if (r.Left < minLeft)
                        {
                            minLeft = r.Left;
                            patientGrid = g;
                        }
                    }
                    catch { }
                }
                if (patientGrid != null)
                    headers = ExtractColumnHeaders(patientGrid);
            }

            if (patientGrid == null) return null;

            var result = new List<HisGridRowInfo>();
            int idxMa = FindHeaderIndex(headers, "MÃ KCB");
            int idxTen = FindHeaderIndex(headers, "HO TÊN", "HỌ TÊN", "HỌ VÀ TÊN");
            int idxCmnd = FindHeaderIndex(headers, "CMND", "CCCD");
            int idxTuoi = FindHeaderIndex(headers, "TUỔI", "NĂM SINH");

            // Cách 1: Dùng GridPattern nếu hỗ trợ
            object gridPatObj;
            if (patientGrid.TryGetCurrentPattern(GridPattern.Pattern, out gridPatObj))
            {
                var gp = (GridPattern)gridPatObj;
                int rowCount = gp.Current.RowCount;
                int colCount = gp.Current.ColumnCount;
                for (int r = 0; r < rowCount; r++)
                {
                    var vals = new List<string>();
                    for (int c = 0; c < colCount; c++)
                    {
                        try
                        {
                            var cell = gp.GetItem(r, c);
                            vals.Add(ReadElementText(cell));
                        }
                        catch { vals.Add(""); }
                    }
                    var rowInfo = BuildRowInfo(vals, idxMa, idxTen, idxCmnd, idxTuoi);
                    if (!string.IsNullOrWhiteSpace(rowInfo.RawText))
                        result.Add(rowInfo);
                }
                return result;
            }

            // Cách 2: Duyệt DataItem / Custom row con trong bảng
            var walker = TreeWalker.ControlViewWalker;
            var child = walker.GetFirstChild(patientGrid);
            while (child != null)
            {
                try
                {
                    var ct = child.Current.ControlType;
                    if (ct == ControlType.DataItem || ct == ControlType.ListItem || ct == ControlType.Custom)
                    {
                        string rowName = (child.Current.Name ?? "").Trim();
                        if (!rowName.Equals("Header", StringComparison.OrdinalIgnoreCase)
                            && !rowName.Equals("Top Row", StringComparison.OrdinalIgnoreCase))
                        {
                            var vals = new List<string>();
                            var cell = walker.GetFirstChild(child);
                            while (cell != null)
                            {
                                vals.Add(ReadElementText(cell));
                                cell = walker.GetNextSibling(cell);
                            }
                            if (vals.Count > 0)
                            {
                                var rowInfo = BuildRowInfo(vals, idxMa, idxTen, idxCmnd, idxTuoi);
                                if (!string.IsNullOrWhiteSpace(rowInfo.RawText))
                                    result.Add(rowInfo);
                            }
                        }
                    }
                }
                catch { }
                child = walker.GetNextSibling(child);
            }

            return result;
        }

        private static List<string> ExtractColumnHeaders(AutomationElement grid)
        {
            var headers = new List<string>();
            try
            {
                object tblObj;
                if (grid.TryGetCurrentPattern(TablePattern.Pattern, out tblObj))
                {
                    var tp = (TablePattern)tblObj;
                    foreach (var h in tp.Current.GetColumnHeaders())
                        headers.Add((h.Current.Name ?? "").Trim());
                    if (headers.Count > 0) return headers;
                }

                var headerItems = grid.FindAll(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.HeaderItem));
                foreach (AutomationElement hi in headerItems)
                    headers.Add((hi.Current.Name ?? "").Trim());
            }
            catch { }
            return headers;
        }

        private static int FindHeaderIndex(List<string> headers, params string[] keys)
        {
            if (headers == null) return -1;
            for (int i = 0; i < headers.Count; i++)
            {
                string h = (headers[i] ?? "").ToUpperInvariant();
                foreach (var k in keys)
                {
                    if (h.Contains(k)) return i;
                }
            }
            return -1;
        }

        private static HisGridRowInfo BuildRowInfo(List<string> vals, int idxMa, int idxTen, int idxCmnd, int idxTuoi)
        {
            var info = new HisGridRowInfo
            {
                MaKcb = (idxMa >= 0 && idxMa < vals.Count) ? vals[idxMa] : (vals.Count > 0 ? vals[0] : ""),
                HoTen = (idxTen >= 0 && idxTen < vals.Count) ? vals[idxTen] : (vals.Count > 1 ? vals[1] : ""),
                SoCmnd = (idxCmnd >= 0 && idxCmnd < vals.Count) ? vals[idxCmnd] : (vals.Count > 2 ? vals[2] : ""),
                Tuoi = (idxTuoi >= 0 && idxTuoi < vals.Count) ? vals[idxTuoi] : (vals.Count > 3 ? vals[3] : ""),
                RawText = string.Join(" | ", vals).Trim()
            };
            return info;
        }

        private static string ReadElementText(AutomationElement el)
        {
            if (el == null) return "";
            try
            {
                object valObj;
                if (el.TryGetCurrentPattern(ValuePattern.Pattern, out valObj))
                {
                    string v = ((ValuePattern)valObj).Current.Value;
                    if (!string.IsNullOrWhiteSpace(v)) return v.Trim();
                }
                string n = el.Current.Name;
                return string.IsNullOrWhiteSpace(n) ? "" : n.Trim();
            }
            catch { return ""; }
        }

        private static void InvokeStaClipboardSet(string text)
        {
            var t = new Thread(() => { try { Clipboard.SetText(text ?? ""); } catch { } });
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            t.Join(500);
        }

        private static string NormalizeDigits(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            return Regex.Replace(s, @"\D", "");
        }

        private static string NormalizeText(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            return Regex.Replace(s.Trim().ToUpper(), @"\s+", " ");
        }
    }
}
