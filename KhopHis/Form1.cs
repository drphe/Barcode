using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDataReader;

namespace WindowsFormsApplication1
{
    public partial class Form1 : Form
    {
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        private const int SW_RESTORE = 9;
        private const int SW_SHOW = 5;

        private readonly Dictionary<string, DonViInfo> _dicDonVi =
            new Dictionary<string, DonViInfo>(StringComparer.OrdinalIgnoreCase);

        private readonly SemaphoreSlim _ghiFileSemaphore = new SemaphoreSlim(1, 1);
        private int _dangGhiFile = 0;

        // THAY ĐỔI: Hàm lấy đường dẫn file Log động theo ngày hiện tại (Định dạng: log_loi_YYYY_MM_DD.txt)
        private string GetLogFilePathTheoNgay()
        {
            string tenFile = "log_loi_" + DateTime.Now.ToString("yyyy_MM_dd") + ".txt";
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, tenFile);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
                return cp;
            }
        }

        public class Person
        {
            public int STT { get; set; }
            public string Ten { get; set; }
            public string KyTu { get; set; }    // CCCD
            public string SoID { get; set; }    // Mã Barcode
            public string TrangThai { get; set; }
        }

        public class ErrorPerson
        {
            public int STT { get; set; }
            public string Ten { get; set; }
            public string CCCD { get; set; }
            public string Barcode { get; set; }
            public string ThoiGian { get; set; }
            public string Loi { get; set; }
        }

        List<Person> danhSachData = new List<Person>();
        List<ErrorPerson> danhSachLoi = new List<ErrorPerson>();
        int indexHienTai = 0;
        DataTable dtSource;
        bool dangChay = false;

        public Form1()
        {
            InitializeComponent();
        }

        private void NapMaDonViLenRAM()
        {
            _dicDonVi.Clear();
            string path = HeThongHelper.GetFileMaDonVi();
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return;

            string namHienTai = DateTime.Now.Year.ToString();

            try
            {
                string[] lines;
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var sr = new StreamReader(fs, Encoding.UTF8))
                {
                    lines = sr.ReadToEnd().Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
                }

                foreach (string line in lines)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    string[] p = line.Split(new[] { '|' }, 4);
                    if (p.Length < 2) continue;

                    string ma = p[0].Trim();
                    if (string.IsNullOrEmpty(ma)) continue;

                    string ten = p[1].Trim();
                    string nam = p.Length >= 3 ? p[2].Trim() : namHienTai;
                    string idGanNhat = p.Length >= 4 ? p[3].Trim() : string.Empty;

                    if (string.IsNullOrWhiteSpace(nam)) nam = namHienTai;

                    // Sang năm mới -> reset IDGanNhat về Ma + "001"
                    if (!string.IsNullOrEmpty(idGanNhat) && !string.Equals(nam, namHienTai, StringComparison.Ordinal))
                    {
                        nam = namHienTai;
                        idGanNhat = ma + "001";
                    }

                    _dicDonVi[ma] = new DonViInfo
                    {
                        Ma = ma,
                        Ten = ten,
                        Nam = nam,
                        IDGanNhat = idGanNhat
                    };
                }
            }
            catch { }
        }

        // Luôn cập nhật ID vào IDGanNhat theo năm hiện tại (bất kể tìm thấy trên HIS hay khớp lỗi)
        private void CapNhatIDGanNhatBatKeKetQua(string barcodeID)
        {
            string idMoi = (barcodeID ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(idMoi) || idMoi.Length < 3) return;

            string ma3So = idMoi.Substring(0, 3);
            string namHienTai = DateTime.Now.Year.ToString();

            lock (_dicDonVi)
            {
                if (!_dicDonVi.TryGetValue(ma3So, out DonViInfo info))
                {
                    info = new DonViInfo
                    {
                        Ma = ma3So,
                        Ten = string.Empty,
                        Nam = namHienTai,
                        IDGanNhat = idMoi
                    };
                    _dicDonVi[ma3So] = info;
                }
                else
                {
                    info.Nam = namHienTai;
                    if (LaIDLonHon(idMoi, info.IDGanNhat, ma3So))
                    {
                        info.IDGanNhat = idMoi;
                    }
                }
            }

            _ = Task.Run(() => GhiMaDonViTuRAMKhongChan());
        }

        private bool LaIDLonHon(string idUngVien, string idHienTai, string ma3So)
        {
            if (string.IsNullOrWhiteSpace(idHienTai)) return true;

            string u = idUngVien.Trim();
            string h = idHienTai.Trim();

            if (u.StartsWith(ma3So, StringComparison.OrdinalIgnoreCase) &&
                h.StartsWith(ma3So, StringComparison.OrdinalIgnoreCase) &&
                u.Length > ma3So.Length && h.Length > ma3So.Length &&
                long.TryParse(u.Substring(ma3So.Length), out long soU) &&
                long.TryParse(h.Substring(ma3So.Length), out long soH))
            {
                return soU > soH;
            }

            if (long.TryParse(u, out long numU) && long.TryParse(h, out long numH))
            {
                return numU > numH;
            }

            return string.Compare(u, h, StringComparison.OrdinalIgnoreCase) > 0;
        }

        private void GhiMaDonViTuRAMKhongChan()
        {
            Interlocked.Exchange(ref _dangGhiFile, 1);

            _ghiFileSemaphore.Wait();
            try
            {
                while (Interlocked.Exchange(ref _dangGhiFile, 0) == 1)
                {
                    string path = HeThongHelper.GetFileMaDonVi();
                    if (string.IsNullOrWhiteSpace(path)) continue;

                    List<string> lines;
                    lock (_dicDonVi)
                    {
                        lines = _dicDonVi.Values
                            .OrderBy(x => x.Ma)
                            .Select(x => $"{x.Ma}|{x.Ten}|{x.Nam}|{x.IDGanNhat}")
                            .ToList();
                    }

                    for (int attempt = 0; attempt < 3; attempt++)
                    {
                        try
                        {
                            using (var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.Read))
                            using (var sw = new StreamWriter(fs, Encoding.UTF8))
                            {
                                foreach (var l in lines) sw.WriteLine(l);
                            }
                            break;
                        }
                        catch (IOException)
                        {
                            Thread.Sleep(25);
                        }
                        catch { break; }
                    }
                }
            }
            finally
            {
                _ghiFileSemaphore.Release();
            }
        }

        private async void Form1_Load(object sender, EventArgs e)
        {
            NapMaDonViLenRAM();

            // TỰ ĐỘNG KHÔI PHỤC: Đọc lại file log theo ngày hiện tại khi bật app (nếu có)
            DocLogLoiCuVaoGrid();

            FocusVaHienThiCuaSo("VIETTEL-HIS");
            await Task.Delay(500);

            SendKeys.SendWait("{F5}");
            await Task.Delay(1000);

            SendKeys.SendWait("{F3}");
            btnstop.Visible = false;
            btnauto.Visible = false;
            this.TopMost = true;
            txtStartRow.Text = "2";
            txtColKyTu.Text = "6"; // Cột B
            txtColSo.Text = "1";   // Cột A
            btnSo.Visible = false;
            txtStartRow.ReadOnly = true;
            txtColKyTu.ReadOnly = true;
            txtColSo.ReadOnly = true;
            txtFilePath.ReadOnly = true;
            MessageBox.Show("KHÔNG ĐƯỢC TÍCH ô bên cạnh kính lúp");

            FocusVaHienThiCuaSo("VIETTEL-HIS");
            await Task.Delay(500);

            SendKeys.SendWait("{F5}");
            await Task.Delay(1000);

            SendKeys.SendWait("{F3}");
        }

        private void FocusVaHienThiCuaSo(string windowTitle)
        {
            Process[] processes = Process.GetProcesses();
            foreach (Process p in processes)
            {
                if (p.MainWindowTitle.ToLower().Contains(windowTitle.ToLower()))
                {
                    IntPtr handle = p.MainWindowHandle;
                    if (IsIconic(handle)) { ShowWindow(handle, SW_RESTORE); }
                    else { ShowWindow(handle, SW_SHOW); }
                    SetForegroundWindow(handle);
                    return;
                }
            }
        }

        private void LoadTableFromExcel(string path)
        {
            try
            {
                using (var stream = File.Open(path, FileMode.Open, FileAccess.Read))
                {
                    using (var reader = ExcelReaderFactory.CreateReader(stream))
                    {
                        var result = reader.AsDataSet();
                        dtSource = result.Tables[0];
                        MappingData();
                    }
                }
            }
            catch (Exception ex) { MessageBox.Show(this, "Lỗi đọc file: " + ex.Message); }
        }

        private void MappingData()
        {
            if (dtSource == null) return;
            try
            {
                int colK = int.Parse(txtColKyTu.Text) - 1;
                int colS = int.Parse(txtColSo.Text) - 1;
                danhSachData.Clear();

                for (int i = 1; i < dtSource.Rows.Count; i++)
                {
                    danhSachData.Add(new Person
                    {
                        STT = i + 1,
                        KyTu = dtSource.Rows[i][colK].ToString(),
                        SoID = dtSource.Rows[i][colS].ToString(),
                        Ten = dtSource.Rows[i][1].ToString(),
                        TrangThai = "Chưa chạy"
                    });
                }
                indexHienTai = 0;
                UpdateUI();
                MessageBox.Show(this, "Đã nạp xong dữ liệu gốc từ Excel!");
                FocusVaHienThiCuaSo("VIETTEL-HIS");
                SendKeys.SendWait("{F3}");
            }
            catch { MessageBox.Show(this, "Kiểm tra lại số cột!"); }
        }

        private void UpdateUI()
        {
            if (indexHienTai < danhSachData.Count)
            {
                var cur = danhSachData[indexHienTai];
                btnKyTu.Text = "Tìm: " + cur.KyTu;
                btnSo.Text = "Khớp Barcode: " + cur.SoID;
                lblStatus.Text = string.Format("{0}: {1} - {2} [{3}]", cur.STT, cur.SoID, cur.Ten, cur.TrangThai);
            }
            else { lblStatus.Text = "HẾT DỮ LIỆU!"; }
        }

        // --- CƠ CHẾ GHI LOG THEO NGÀY ---
        private void GhiLogVaDayVaoGridLoi(Person caLoi)
        {
            string thoiGian = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

            danhSachLoi.Add(new ErrorPerson
            {
                STT = caLoi.STT,
                Ten = caLoi.Ten,
                CCCD = caLoi.KyTu,
                Barcode = caLoi.SoID,
                ThoiGian = thoiGian,
                Loi = caLoi.TrangThai
            });

            dgvLoi.DataSource = null;
            dgvLoi.DataSource = danhSachLoi;
            if (dgvLoi.Rows.Count > 0) dgvLoi.FirstDisplayedScrollingRowIndex = dgvLoi.Rows.Count - 1;

            try
            {
                string path = GetLogFilePathTheoNgay();
                string line = $"{caLoi.STT}|{caLoi.Ten}|{caLoi.KyTu}|{caLoi.SoID}|{thoiGian}|{caLoi.TrangThai}";
                using (StreamWriter sw = File.AppendText(path))
                {
                    sw.WriteLine(line);
                }
            }
            catch { }
        }

        private void DocLogLoiCuVaoGrid()
        {
            string path = GetLogFilePathTheoNgay();
            if (File.Exists(path))
            {
                try
                {
                    string[] lines = File.ReadAllLines(path);
                    danhSachLoi.Clear();
                    foreach (string line in lines)
                    {
                        if (string.IsNullOrEmpty(line)) continue;

                        string[] parts = line.Split('|');
                        if (parts.Length >= 6)
                        {
                            danhSachLoi.Add(new ErrorPerson
                            {
                                STT = int.Parse(parts[0]),
                                Ten = parts[1],
                                CCCD = parts[2],
                                Barcode = parts[3],
                                ThoiGian = parts[4],
                                Loi = parts[5]
                            });
                        }
                    }
                    dgvLoi.DataSource = null;
                    dgvLoi.DataSource = danhSachLoi;
                }
                catch { }
            }
        }

        private void btnXoaLoi_Click(object sender, EventArgs e)
        {
            this.TopMost = false;
            DialogResult result = MessageBox.Show(this,
                "Bạn có chắc chắn muốn XOÁ TOÀN BỘ danh sách lỗi hiện tại (xóa cả trên bảng lẫn file Log trong ổ cứng)?",
                "Xác nhận xóa sạch log lỗi",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question);
            this.TopMost = true;

            if (result == DialogResult.Yes)
            {
                danhSachLoi.Clear();
                dgvLoi.DataSource = null;

                try
                {
                    string path = GetLogFilePathTheoNgay();
                    if (File.Exists(path))
                    {
                        File.Delete(path);
                    }
                    MessageBox.Show(this, "Đã xóa sạch bộ nhớ log lỗi của ngày hôm nay!");
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Không thể xóa file log, có thể file đang bị chương trình khác mở: " + ex.Message);
                }
            }
        }

        private void btnBrowse_Click_1(object sender, EventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Filter = "Excel Files|*.xls;*.xlsx;*.xlsm";
            if (ofd.ShowDialog() == DialogResult.OK)
            {
                txtFilePath.Text = ofd.FileName;
                LoadTableFromExcel(ofd.FileName);
            }
        }

        // --- XỬ LÝ THỦ CÔNG (BẰNG TAY) ---
        private async void btnKyTu_Click_1(object sender, EventArgs e)
        {
            if (indexHienTai < danhSachData.Count)
            {
                var caHienTai = danhSachData[indexHienTai];

                // ==== BƯỚC 1: PASTE CCCD (CHƯA ENTER VỘI) ====
                string text = caHienTai.KyTu;
                if (text == "") text = "Không có CCCD";

                caHienTai.TrangThai = "Đang check...";
                Clipboard.SetText(text);
                SendKeys.SendWait("^v");

                await Task.Delay(500);

                // ==== BƯỚC 2: DI CHUYỂN QUA Ô HỌ TÊN VÀ COPY ====
                Clipboard.Clear();
                SendKeys.SendWait("+{TAB}");
                await Task.Delay(100);
                SendKeys.SendWait("{TAB}");
                await Task.Delay(100);
                SendKeys.SendWait("^c");
                await Task.Delay(200);

                string tenTuHIS = Clipboard.GetText().Trim();

                // ==== BƯỚC 3: ĐỐI SOÁT TÊN THÔNG MINH ====
                string tenExcelChuan = caHienTai.Ten.ToLower().Replace(" ", "");
                string tenHISChuan = tenTuHIS.ToLower().Replace(" ", "");

                if (string.IsNullOrEmpty(tenHISChuan))
                {
                    CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);
                    caHienTai.TrangThai = "Không tìm thấy CCCD trên HIS";
                    GhiLogVaDayVaoGridLoi(caHienTai);
                    Console.Beep(2000, 300);

                    await Task.Delay(200);
                    FocusVaHienThiCuaSo("VIETTEL-HIS");
                    SendKeys.SendWait("{F3}");

                    indexHienTai++;
                    UpdateUI();
                    return;
                }

                if (!tenHISChuan.Contains(tenExcelChuan))
                {
                    CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);
                    caHienTai.TrangThai = $"Sai tên (HIS: {tenTuHIS})";
                    GhiLogVaDayVaoGridLoi(caHienTai);
                    Console.Beep(1500, 800);

                    await Task.Delay(200);
                    FocusVaHienThiCuaSo("VIETTEL-HIS");
                    SendKeys.SendWait("{F3}");

                    indexHienTai++;
                    UpdateUI();
                    return;
                }

                // ==== ĐÚNG TÊN -> TIẾN HÀNH ENTER ĐỂ HIỆN Ô KHỚP BARCODE ====
                SendKeys.SendWait("{ENTER}^a");

                btnSo.Visible = true;
                btnKyTu.Visible = false;
            }
        }

        private async void btnSo_Click_1(object sender, EventArgs e)
        {
            if (indexHienTai < danhSachData.Count)
            {
                var caHienTai = danhSachData[indexHienTai];

                IntPtr dialogHandle = FindWindow(null, "Khớp barcode");

                if (dialogHandle != IntPtr.Zero)
                {
                    string id = caHienTai.SoID;
                    if (id == "") id = "Không có ID";
                    Clipboard.SetText(id);
                    SendKeys.SendWait("^v{ENTER}^a");

                    CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);

                    await Task.Delay(300);

                    FocusVaHienThiCuaSo("VIETTEL-HIS");
                    SendKeys.SendWait("{F3}");

                    btnSo.Visible = false;
                    btnKyTu.Visible = true;
                    indexHienTai++;
                    UpdateUI();
                }
                else
                {
                    CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);
                    caHienTai.TrangThai = "Chưa khớp được";
                    GhiLogVaDayVaoGridLoi(caHienTai);
                    Console.Beep(2500, 400);

                    await Task.Delay(200);
                    FocusVaHienThiCuaSo("VIETTEL-HIS");
                    SendKeys.SendWait("{F3}");

                    btnSo.Visible = false;
                    btnKyTu.Visible = true;
                    indexHienTai++;
                    UpdateUI();
                }
            }
        }

        // --- XỬ LÝ TỰ ĐỘNG CHẠY HÀNG LOẠT ---
        private async void btnauto_Click(object sender, EventArgs e)
        {
            if (checkBox1.Checked == true)
            {
                if (indexHienTai >= danhSachData.Count) return;

                dangChay = true;
                btnauto.Visible = false;
                btnstop.Visible = true;

                while (indexHienTai < danhSachData.Count && dangChay == true)
                {
                    if (!dangChay) break;

                    var caHienTai = danhSachData[indexHienTai];

                    // ==== BƯỚC 1: PASTE CCCD (CHƯA ENTER VỘI) ====
                    string kytu = caHienTai.KyTu;
                    if (kytu == "") kytu = "Không có CCCD";
                    Clipboard.SetText(kytu);
                    SendKeys.SendWait("^v");

                    await Task.Delay(500);

                    // ==== BƯỚC 2: DI CHUYỂN QUA Ô HỌ TÊN VÀ COPY ====
                    Clipboard.Clear();

                    SendKeys.SendWait("+{TAB}");
                    await Task.Delay(100);
                    SendKeys.SendWait("{TAB}");
                    await Task.Delay(100);
                    SendKeys.SendWait("^c");
                    await Task.Delay(200);

                    string tenTuHIS = Clipboard.GetText().Trim();

                    // ==== BƯỚC 3: ĐỐI SOÁT TÊN THÔNG MINH ====
                    string tenExcel = caHienTai.Ten;

                    string tenHISChuan = tenTuHIS.ToLower().Replace(" ", "");
                    string tenExcelChuan = tenExcel.ToLower().Replace(" ", "");
                    if (string.IsNullOrEmpty(tenHISChuan))
                    {
                        CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);
                        caHienTai.TrangThai = "Không tìm thấy CCCD trên HIS";
                        GhiLogVaDayVaoGridLoi(caHienTai);
                        Console.Beep(2000, 300);

                        await Task.Delay(300);

                        FocusVaHienThiCuaSo("VIETTEL-HIS");
                        SendKeys.SendWait("{F3}");
                        indexHienTai++;
                        UpdateUI();
                        continue;
                    }

                    if (!tenHISChuan.Contains(tenExcelChuan))
                    {
                        CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);
                        caHienTai.TrangThai = $"Sai tên (HIS: {tenTuHIS})";
                        GhiLogVaDayVaoGridLoi(caHienTai);
                        Console.Beep(2500, 300);

                        await Task.Delay(300);

                        FocusVaHienThiCuaSo("VIETTEL-HIS");
                        SendKeys.SendWait("{F3}");
                        indexHienTai++;
                        UpdateUI();
                        continue;
                    }

                    // ==== BƯỚC 4: ĐÚNG TÊN -> TIẾN HÀNH ENTER ĐỂ HIỆN Ô KHỚP BARCODE ====
                    SendKeys.SendWait("{ENTER}^a");
                    await Task.Delay(300);

                    bool xuatHienCuaSo = false;
                    int thoiGianChoToiDa = 12;

                    for (int check = 0; check < thoiGianChoToiDa; check++)
                    {
                        await Task.Delay(100);
                        IntPtr dialogHandle = FindWindow(null, "Khớp barcode");
                        if (dialogHandle != IntPtr.Zero)
                        {
                            xuatHienCuaSo = true;
                            break;
                        }
                    }

                    if (xuatHienCuaSo)
                    {
                        string soid = caHienTai.SoID;
                        if (soid == "") soid = "Không có ID";
                        Clipboard.SetText(soid);
                        SendKeys.SendWait("^v{ENTER}^a");

                        CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);

                        await Task.Delay(500);
                    }
                    else
                    {
                        CapNhatIDGanNhatBatKeKetQua(caHienTai.SoID);
                        caHienTai.TrangThai = "Chưa khớp được";
                        GhiLogVaDayVaoGridLoi(caHienTai);
                        Console.Beep(2500, 300);
                        await Task.Delay(300);
                    }

                    FocusVaHienThiCuaSo("VIETTEL-HIS");
                    SendKeys.SendWait("{F3}");

                    indexHienTai++;
                    UpdateUI();
                }

                if (indexHienTai >= danhSachData.Count)
                {
                    lblStatus.Text = "HẾT DỮ LIỆU!";
                    this.TopMost = false;
                    MessageBox.Show(this, "Đã chạy xong toàn bộ danh sách Excel. Kiểm tra các ca sót lại ngay trên bảng dgvLoi hoặc file log ngày hôm nay!");
                    this.TopMost = true;
                }

                btnauto.Visible = true;
                btnstop.Visible = false;
                dangChay = false;
            }
            else
            {
                MessageBox.Show("Tích chọn ô Chạy tự động");
            }
        }

        private void btnstop_Click(object sender, EventArgs e)
        {
            dangChay = false;
            btnauto.Visible = true;
            btnstop.Visible = false;
            MessageBox.Show(this, "Đã dừng!");
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked == true) btnauto.Visible = true;
            if (checkBox1.Checked == false) btnauto.Visible = false;
        }

        private void btnSetRow_Click_1(object sender, EventArgs e)
        {
            if (btnSetRow.Text == "Cài đặt") { btnSetRow.Text = "Lưu"; txtStartRow.ReadOnly = false; txtColKyTu.ReadOnly = false; txtColSo.ReadOnly = false; this.Activate(); txtStartRow.Focus(); }
            else
            {
                btnSetRow.Text = "Cài đặt"; txtStartRow.ReadOnly = true; txtColKyTu.ReadOnly = true; txtColSo.ReadOnly = true;
                try
                {
                    int rowGoal = int.Parse(txtStartRow.Text);
                    int foundIndex = danhSachData.FindIndex(p => p.STT == rowGoal);
                    if (foundIndex != -1)
                    {
                        indexHienTai = foundIndex;
                        UpdateUI();
                        FocusVaHienThiCuaSo("VIETTEL-HIS");
                        SendKeys.SendWait("{F3}");
                    }
                    else { MessageBox.Show(this, "Không thấy hàng này!"); }
                }
                catch { MessageBox.Show(this, "Số hàng không hợp lệ!"); }
            }
        }
    }
}