using System;
using System.Collections.Generic;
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

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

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
                Text = "Đặt con trỏ vào ô tìm kiếm CCCD trên phần mềm HIS, rồi bấm Bắt đầu khớp tự động.",
                Location = new Point(12, 10),
                Size = new Size(595, 24),
                ForeColor = Color.DarkBlue,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Italic)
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
                Font = new Font("Times New Roman", 11.5f, FontStyle.Regular),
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
                for (int sec = 3; sec >= 1; sec--)
                {
                    token.ThrowIfCancellationRequested();
                    lblStatus.Text = string.Format("Hãy click vào ô CCCD trên phần mềm HIS ({0}s)...", sec);
                    await Task.Delay(1000, token);
                }

                IntPtr hisHwnd = GetForegroundWindow();
                if (hisHwnd == IntPtr.Zero || hisHwnd == this.Handle)
                {
                    lblStatus.Text = "Chưa trỏ vào cửa sổ phần mềm HIS!";
                    MessageBox.Show("Bạn chưa chuyển con trỏ sang cửa sổ phần mềm HIS trong lúc đếm ngược.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                for (int i = 0; i < targets.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    var p = targets[i];
                    lblCurrentPatient.Text = string.Format("Họ tên: {0}  ({1})\nBarcode: {2}   |   CCCD: {3}",
                        p.FullName, p.BirthYear, p.Barcode, p.Cccd);
                    lblProgressText.Text = string.Format("Tiến trình: {0} / {1}", i + 1, targets.Count);
                    lblStatus.Text = "Đang gửi CCCD và kiểm tra trên HIS...";

                    string errReason = await Task.Run(() => ProcessOneOnHis(hisHwnd, p), token);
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

        private string ProcessOneOnHis(IntPtr hisHwnd, HisPatientItem p)
        {
            if (string.IsNullOrWhiteSpace(p.Cccd))
                return "Thiếu số CCCD";
            if (string.IsNullOrWhiteSpace(p.Barcode))
                return "Thiếu mã Barcode";

            try
            {
                SetForegroundWindow(hisHwnd);
                Thread.Sleep(120);

                // Xóa ô hiện tại và điền CCCD
                InvokeStaClipboardSet(p.Cccd);
                SendKeys.SendWait("^a");
                Thread.Sleep(40);
                SendKeys.SendWait("^v");
                Thread.Sleep(450);

                // Đọc text từ cửa sổ HIS qua UI Automation để kiểm tra khớp
                var root = AutomationElement.FromHandle(hisHwnd);
                if (root == null)
                    return "Không đọc được cửa sổ HIS";

                string screenText = CollectVisibleText(root, 400);
                if (string.IsNullOrWhiteSpace(screenText))
                    return "Chưa đọc được dữ liệu hiển thị trên HIS (cần cấu hình vùng đọc theo ảnh HIS)";

                string normScreen = NormalizeText(screenText);
                string normName = NormalizeText(p.FullName);

                if (!normScreen.Contains(p.Cccd.Trim()))
                    return "Không tìm thấy CCCD trên màn hình HIS";
                if (!string.IsNullOrEmpty(normName) && !normScreen.Contains(normName))
                    return "Không đúng tên bệnh nhân trên HIS";
                if (!string.IsNullOrEmpty(p.BirthYear) && !normScreen.Contains(p.BirthYear))
                    return "Sai năm sinh trên HIS";

                // Khớp thành công -> Enter mở cửa sổ nhập barcode -> điền Barcode -> Enter
                SendKeys.SendWait("{ENTER}");
                Thread.Sleep(350);
                InvokeStaClipboardSet(p.Barcode);
                SendKeys.SendWait("^v");
                Thread.Sleep(100);
                SendKeys.SendWait("{ENTER}");
                Thread.Sleep(250);
                return "";
            }
            catch (Exception ex)
            {
                return "Lỗi thao tác HIS: " + ex.Message;
            }
        }

        private static void InvokeStaClipboardSet(string text)
        {
            var t = new Thread(() => { try { Clipboard.SetText(text ?? ""); } catch { } });
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            t.Join(500);
        }

        private static string CollectVisibleText(AutomationElement root, int maxNodes)
        {
            var sb = new StringBuilder();
            var walker = TreeWalker.ControlViewWalker;
            var queue = new Queue<AutomationElement>();
            queue.Enqueue(root);
            int visited = 0;

            while (queue.Count > 0 && visited < maxNodes)
            {
                var el = queue.Dequeue();
                visited++;
                try
                {
                    string name = el.Current.Name;
                    if (!string.IsNullOrWhiteSpace(name))
                        sb.Append(name).Append(' ');
                    object valObj;
                    if (el.TryGetCurrentPattern(ValuePattern.Pattern, out valObj))
                    {
                        string v = ((ValuePattern)valObj).Current.Value;
                        if (!string.IsNullOrWhiteSpace(v))
                            sb.Append(v).Append(' ');
                    }
                    var child = walker.GetFirstChild(el);
                    while (child != null && visited + queue.Count < maxNodes)
                    {
                        queue.Enqueue(child);
                        child = walker.GetNextSibling(child);
                    }
                }
                catch { }
            }
            return sb.ToString();
        }

        private static string NormalizeText(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            return Regex.Replace(s.Trim().ToUpper(), @"\s+", " ");
        }
    }
}
