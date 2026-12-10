using System;
using System.Data;
using System.Data.OleDb;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public partial class Form1 : Form
    {
        OleDbConnection conn;
        OleDbCommand cmd;
        OleDbDataAdapter adapter = new OleDbDataAdapter();
        System.Data.DataTable Table = new System.Data.DataTable();
        DataSet ds = new DataSet();
        string user = "";

        private Panel pnlAutoBarcode;
        private CheckBox chkAutoIdPrint;
        private TextBox txtAutoStartId;
        private ComboBox cboPrintMode;
        private Button btnPickPrinter;
        private string selectedPrinterName = "";

        private static string BuildConnectionString()
        {
            string dPath = @"D:\DATA\XNKSK.mdb";
            string localPath = Path.Combine(System.Windows.Forms.Application.StartupPath, "XNKSK.mdb");
            string dbFile = File.Exists(dPath) ? dPath : localPath;
            return @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + dbFile + ";Persist Security Info=True";
        }

        public Form1()
        {
            InitializeComponent();
            HideLoginMenus();
            InitAutoBarcodeBar();

            txthoten.ReadOnly = true;
            txtnamsinh.ReadOnly = true;
            txtgioi.ReadOnly = true;
            txtghichu.ReadOnly = true;
            txtsothe.ReadOnly = true;
        }

        public Form1(string user, string password, string quyen) : this()
        {
            this.user = user ?? "";
        }

        private void HideLoginMenus()
        {
            logoutToolStripMenuItem.Visible = false;
            doipassToolStripMenuItem.Visible = false;
            toolStripMenuItem1.Visible = false;
        }

        private void InitAutoBarcodeBar()
        {
            int shift = 30;
            this.ClientSize = new Size(this.ClientSize.Width, this.ClientSize.Height + shift);
            groupBox1.Top += shift;
            groupBox2.Top += shift;
            groupBox3.Top += shift;

            selectedPrinterName = BarcodeHelper.LoadSavedPrinterName();

            pnlAutoBarcode = new Panel
            {
                Location = new Point(0, 56),
                Size = new Size(1344, 28),
                BackColor = Color.FromArgb(220, 224, 250)
            };

            chkAutoIdPrint = new CheckBox
            {
                Text = "Tự động tăng ID && in 4 tem khi quét QR",
                AutoSize = true,
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                ForeColor = Color.DarkBlue,
                Location = new Point(12, 4)
            };
            chkAutoIdPrint.CheckedChanged += ChkAutoIdPrint_CheckedChanged;

            var lblStart = new Label
            {
                Text = "ID bắt đầu:",
                AutoSize = true,
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                Location = new Point(295, 5)
            };

            txtAutoStartId = new TextBox
            {
                Location = new Point(378, 2),
                Size = new Size(110, 24),
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                Text = "100001"
            };
            txtAutoStartId.TextChanged += (s, e) =>
            {
                if (chkAutoIdPrint.Checked)
                    txtstt.Text = txtAutoStartId.Text.Trim();
            };

            var lblMode = new Label
            {
                Text = "Kiểu in:",
                AutoSize = true,
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                Location = new Point(505, 5)
            };

            cboPrintMode = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Location = new Point(565, 2),
                Size = new Size(210, 24),
                Font = new Font("Times New Roman", 10f, FontStyle.Regular)
            };
            cboPrintMode.Items.Add("Máy in phổ thông (4 tem)");
            cboPrintMode.Items.Add("BarTender (.btw - 4 tem)");
            cboPrintMode.SelectedIndex = 0;

            btnPickPrinter = new Button
            {
                Text = string.IsNullOrEmpty(selectedPrinterName) ? "Chọn máy in..." : "Máy in: " + selectedPrinterName,
                Location = new Point(785, 1),
                Size = new Size(230, 25),
                Font = new Font("Times New Roman", 9.5f, FontStyle.Regular)
            };
            btnPickPrinter.Click += BtnPickPrinter_Click;

            pnlAutoBarcode.Controls.Add(chkAutoIdPrint);
            pnlAutoBarcode.Controls.Add(lblStart);
            pnlAutoBarcode.Controls.Add(txtAutoStartId);
            pnlAutoBarcode.Controls.Add(lblMode);
            pnlAutoBarcode.Controls.Add(cboPrintMode);
            var btnInDS = new Button
            {
                Text = "🖨 In danh sách",
                Location = new Point(1025, 1),
                Size = new Size(140, 25),
                Font = new Font("Times New Roman", 9.5f, FontStyle.Bold),
                BackColor = Color.FromArgb(40, 120, 200),
                ForeColor = Color.White
            };
            btnInDS.Click += (s, e) =>
            {
                using (var dlg = new FormInDanhSach(dgvQLThe))
                {
                    dlg.ShowDialog(this);
                }
            };

            pnlAutoBarcode.Controls.Add(btnPickPrinter);
            pnlAutoBarcode.Controls.Add(btnInDS);
            this.Controls.Add(pnlAutoBarcode);
            pnlAutoBarcode.BringToFront();
        }

        private void ChkAutoIdPrint_CheckedChanged(object sender, EventArgs e)
        {
            if (chkAutoIdPrint.Checked)
            {
                txtstt.Text = txtAutoStartId.Text.Trim();
                txtstt.ReadOnly = true;
                txtqr.ReadOnly = false;
                txtqr.BackColor = Color.Yellow;
                txtqr.Focus();
            }
            else
            {
                txtstt.ReadOnly = false;
                txtstt.Focus();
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

        void loaddata()
        {
            cmd = conn.CreateCommand();
            cmd.CommandText = "Select * from QLThe";
            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvQLThe.DataSource = Table;
        }

        public static byte[] Hextotext(String hex)
        {
            int NumberChars = hex.Length / 2;
            byte[] bytes = new byte[NumberChars];
            using (var sr = new StringReader(hex))
            {
                for (int i = 0; i < NumberChars; i++)
                    bytes[i] = Convert.ToByte(new string(new char[2] { (char)sr.Read(), (char)sr.Read() }), 16);
            }
            return bytes;
        }

        private static bool IsHexString(string s)
        {
            if (string.IsNullOrEmpty(s) || s.Length % 2 != 0) return false;
            foreach (char c in s)
            {
                bool isHex = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
                if (!isHex) return false;
            }
            return true;
        }

        private void txtqr_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter) return;
            e.SuppressKeyPress = true;

            string raw = txtqr.Text.Trim();
            string[] strcut = raw.Split(new char[] { '|' }, StringSplitOptions.None);
            if (string.IsNullOrEmpty(raw) || strcut.Length < 4)
            {
                MessageBox.Show("Mã QR không hợp lệ", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtqr.Text = "";
                txtqr.Focus();
                return;
            }

            try
            {
                if (strcut.Length >= 5 && !IsHexString(strcut[1]) && !string.IsNullOrWhiteSpace(strcut[2]))
                {
                    txtsothe.Text = strcut[0].Trim();
                    txthoten.Text = strcut[2].Trim();
                    string dobRaw = strcut[3].Trim();
                    if (dobRaw.Length == 8)
                        txtnamsinh.Text = dobRaw.Substring(4, 4);
                    else if (dobRaw.Contains("/"))
                    {
                        var ns = dobRaw.Split('/');
                        txtnamsinh.Text = ns.Length >= 3 ? ns[2] : dobRaw;
                    }
                    else
                        txtnamsinh.Text = dobRaw;

                    string g = strcut[4].Trim().ToLower();
                    txtgioi.Text = (g == "nam" || g == "1" || g == "m") ? "M" : "F";
                    if (strcut.Length > 5 && !ckgiu.Checked && !string.IsNullOrWhiteSpace(strcut[5]))
                        txtdiachi.Text = strcut[5].Trim();
                }
                else
                {
                    byte[] dBytes = Hextotext(strcut[1].Trim());
                    txthoten.Text = Encoding.UTF8.GetString(dBytes);
                    string[] ns = strcut[2].Split(new char[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
                    txtnamsinh.Text = ns.Length >= 3 ? ns[2] : strcut[2];
                    txtsothe.Text = strcut[0].Trim();
                    string g = strcut[3].Trim().Replace("1", "M").Replace("2", "F");
                    txtgioi.Text = g;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Không đọc được dữ liệu QR: " + ex.Message, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                txtqr.Text = "";
                txtqr.Focus();
                return;
            }

            if (chkAutoIdPrint.Checked)
                txtstt.Text = txtAutoStartId.Text.Trim();

            txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);

            string currentId = txtstt.Text.Trim();
            string currentName = txthoten.Text.Trim();

            btnthem_Click(sender, e);

            if (chkAutoIdPrint.Checked && !string.IsNullOrEmpty(currentId))
            {
                try
                {
                    if (cboPrintMode.SelectedIndex == 1)
                        BarcodeHelper.Print4LabelsBarTender(currentId, currentName);
                    else
                        BarcodeHelper.Print4LabelsWindows(currentId, currentName, selectedPrinterName);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Đã lưu bệnh nhân nhưng lỗi in barcode: " + ex.Message, "Cảnh báo in", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                long nextNum;
                if (long.TryParse(currentId, out nextNum))
                {
                    string nextStr = (nextNum + 1).ToString().PadLeft(currentId.Length, '0');
                    txtAutoStartId.Text = nextStr;
                    txtstt.Text = nextStr;
                }
                txtstt.ReadOnly = true;
                txtqr.BackColor = Color.Yellow;
                txtqr.Focus();
            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            try
            {
                conn = new OleDbConnection(BuildConnectionString());
                conn.Open();
            }
            catch
            {
                string dPath = @"D:\DATA\XNKSK.mdb";
                string localPath = Path.Combine(System.Windows.Forms.Application.StartupPath, "XNKSK.mdb");
                string dbFile = File.Exists(dPath) ? dPath : localPath;
                conn = new OleDbConnection(@"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + dbFile + ";Persist Security Info=True");
                conn.Open();
            }
            loadtimkiemngaythang();
        }

        private void btnthem_Click(object sender, EventArgs e)
        {
            OleDbCommand cmd = new OleDbCommand();
            cmd.Connection = conn;
            cmd.CommandType = CommandType.Text;
            if (txthoten.Text == "")
            {
                MessageBox.Show("Chưa nhập Họ tên", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txthoten.Focus(); return;
            }
            if (txtnamsinh.Text == "")
            {
                MessageBox.Show("Chưa nhập năm sinh", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txtnamsinh.Focus(); return;
            }
            if (txtgioi.Text == "")
            {
                MessageBox.Show("Chưa nhập giới tính", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txtgioi.Focus(); return;
            }
            if (txtstt.Text == "")
            {
                MessageBox.Show("Chưa nhập ID", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txtstt.Focus(); return;
            }
            try
            {
                for (int i = 0; i < dgvQLThe.Rows.Count; i++)
                {
                    var val = dgvQLThe.Rows[i].Cells[5].Value;
                    if (val != null && val.ToString() == txtsothe.Text && txtsothe.Text != "")
                    {
                        MessageBox.Show("Thẻ / CCCD đã nhập trước đó", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtqr.Text = "";
                        txthoten.Text = "";
                        txtnamsinh.Text = "";
                        txtsothe.Text = "";
                        txtgioi.Text = "";
                        txtqr.Focus();
                        return;
                    }
                }
            }
            catch (Exception) { }

            cmd.CommandText = "Insert into QLThe values(?,?,?,?,?,?,?,?,?,?)";
            cmd.Parameters.Add("@STT", OleDbType.Integer).Value = txtstt.Text;
            cmd.Parameters.Add("@Hoten", OleDbType.VarChar).Value = txthoten.Text;
            cmd.Parameters.Add("@Namsinh", OleDbType.VarChar).Value = txtnamsinh.Text;
            cmd.Parameters.Add("@Diachi", OleDbType.VarChar).Value = txtdiachi.Text;
            cmd.Parameters.Add("@Gioitinh", OleDbType.VarChar).Value = txtgioi.Text;
            cmd.Parameters.Add("@Sothe", OleDbType.VarChar).Value = txtsothe.Text;
            cmd.Parameters.Add("@Ghichu", OleDbType.VarChar).Value = txtghichu.Text;
            cmd.Parameters.Add("@Ngaylam", OleDbType.VarChar).Value = DateTime.Now.ToString("dd/MM/yyyy");
            cmd.Parameters.Add("@Usename", OleDbType.VarChar).Value = user;
            cmd.Parameters.Add("@Timkiem", OleDbType.VarChar).Value = txtghep.Text;

            cmd.ExecuteNonQuery();
            loadtimkiemngaythang();

            txtstt.Text = "";
            txtqr.Text = "";
            txthoten.Text = "";
            txtnamsinh.Text = "";
            txtsothe.Text = "";
            txtgioi.Text = "";
            txtghichu.Text = "";
            txtghep.Text = "";

            if (!chkAutoIdPrint.Checked)
            {
                txtstt.Focus();
                txtstt.ReadOnly = false;
                txtstt.BackColor = Color.Yellow;
                txtqr.BackColor = Color.White;
            }
        }

        private void txtstt_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                for (int i = 0; i < dgvQLThe.Rows.Count; i++)
                {
                    var val = dgvQLThe.Rows[i].Cells[0].Value;
                    if ((val != null && val.ToString() == txtstt.Text) || txtstt.Text == "")
                    {
                        MessageBox.Show("ID không đúng hoặc đã sử dụng. Vui lòng nhập ID khác!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtstt.Text = "";
                        return;
                    }
                }
                if (!ckkhongthe.Checked)
                {
                    txtqr.Focus();
                    txtqr.BackColor = Color.Yellow;
                }
                else
                {
                    txthoten.Focus();
                    txtqr.BackColor = Color.WhiteSmoke;
                }
                txtstt.ReadOnly = true;
                ckghichu.Checked = false;
            }
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            if (conn != null && conn.State == ConnectionState.Open) conn.Close();
            Dispose();
            System.Windows.Forms.Application.Exit();
        }

        private void ckghichu_CheckedChanged(object sender, EventArgs e)
        {
            txtghichu.ReadOnly = !ckghichu.Checked;
            txtqr.ReadOnly = ckghichu.Checked;
        }

        private void ckgiu_CheckedChanged(object sender, EventArgs e)
        {
            txtdiachi.ReadOnly = ckgiu.Checked;
        }

        private void xuatExcel(DataGridView g, string duongdan, string tentap)
        {
            Directory.CreateDirectory(duongdan);
            Microsoft.Office.Interop.Excel.Application obj = new Microsoft.Office.Interop.Excel.Application();
            obj.Application.Workbooks.Add(Type.Missing);
            obj.Columns.ColumnWidth = 20;
            for (int i = 1; i < g.Columns.Count + 1; i++)
                obj.Cells[1, i] = g.Columns[i - 1].HeaderText;
            for (int i = 0; i < g.Rows.Count; i++)
            {
                for (int j = 0; j < g.Columns.Count; j++)
                {
                    if (g.Rows[i].Cells[j].Value != null)
                        obj.Cells[i + 2, j + 1] = g.Rows[i].Cells[j].Value.ToString();
                }
            }
            obj.ActiveWorkbook.SaveCopyAs(duongdan + tentap + ".xls");
            obj.ActiveWorkbook.Saved = true;
            obj.Quit();
        }

        private void btnexcel_Click(object sender, EventArgs e)
        {
            saveFileDialog1.InitialDirectory = @"D:\Khám sức khỏe";
            saveFileDialog1.Title = "Lưu File Excel";
            saveFileDialog1.FileName = "";
            saveFileDialog1.Filter = "Excel Files(2003)|*.xls|Excel Files(2007)|*.xlsx";
            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {
                Microsoft.Office.Interop.Excel.Application Excelapp = new Microsoft.Office.Interop.Excel.Application();
                Excelapp.Application.Workbooks.Add(Type.Missing);
                for (int i = 1; i < dgvQLThe.Columns.Count + 1; i++)
                {
                    Excelapp.Cells[1, i] = dgvQLThe.Columns[i - 1].HeaderText;
                    Excelapp.Cells[1, i].HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                    Excelapp.Cells[1, i].Font.Bold = true;
                }
                for (int i = 0; i < dgvQLThe.Rows.Count; i++)
                {
                    for (int j = 0; j < dgvQLThe.Columns.Count; j++)
                    {
                        if (dgvQLThe.Rows[i].Cells[j].Value != null)
                            Excelapp.Cells[i + 2, j + 1] = dgvQLThe.Rows[i].Cells[j].Value.ToString();
                    }
                }
                Excelapp.ActiveWorkbook.SaveCopyAs(saveFileDialog1.FileName.ToString());
                Excelapp.ActiveWorkbook.Saved = true;
                MessageBox.Show("Bạn đã lưu thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Excelapp.Quit();
            }
            else
            {
                MessageBox.Show("File chưa được lưu", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (ckkhongthe.Checked)
            {
                txtstt.ReadOnly = false;
                txtqr.ReadOnly = true;
                txthoten.ReadOnly = false;
                txtnamsinh.ReadOnly = false;
                txtgioi.ReadOnly = false;
                txtsothe.ReadOnly = false;
                txthoten.Focus();
                txtqr.BackColor = Color.WhiteSmoke;
            }
            else
            {
                txtqr.ReadOnly = false;
                txthoten.ReadOnly = true;
                txtnamsinh.ReadOnly = true;
                txtgioi.ReadOnly = true;
                txtsothe.ReadOnly = true;
                txtqr.BackColor = Color.White;
            }
        }

        private void txthoten_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                txtnamsinh.Focus();
                txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
            }
        }

        private void txtnamsinh_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                txtgioi.Focus();
                txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
            }
        }

        private void txtgioi_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                txtsothe.Focus();
                txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
            }
        }

        private void tltaomoi_Click(object sender, EventArgs e)
        {
            string[] date = DateTime.Now.ToString("dd/MM/yyyy").Split(new char[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            string[] date2 = date[2].Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            xuatExcel(dgvQLThe, System.Windows.Forms.Application.StartupPath + @"\Backup\", date[0] + date[1] + date2[0]);
            int dem = 0;
            for (int i = dgvQLThe.Rows.Count - 1; i >= 0; i--)
            {
                if (dgvQLThe.Rows[i].Cells[0].Value != null) dem++;
            }
            if (dem == 0)
            {
                MessageBox.Show("Dữ liệu trống !", "Thông Báo !", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else if (MessageBox.Show("Bạn có muốn xóa tất cả thông tin ?", "Thông Báo !", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) == DialogResult.OK)
            {
                for (int i = dgvQLThe.Rows.Count - 1; i >= 0; i--)
                {
                    if (dgvQLThe.Rows[i].Cells[0].Value != null)
                    {
                        dgvQLThe.Rows.RemoveAt(i);
                        OleDbDataAdapter da = new OleDbDataAdapter("select * from QLThe", conn);
                        System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
                        OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
                        da.Update(dt);
                    }
                }
            }
        }

        private void txtghichu_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && dgvQLThe.CurrentRow != null)
            {
                int i = dgvQLThe.CurrentRow.Index;
                Table.Rows[i]["Ghichu"] = txtghichu.Text;
                OleDbDataAdapter da = new OleDbDataAdapter("select * from QLThe", conn);
                System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
                OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
                da.Update(dt);
                txtghichu.Text = "";
            }
        }

        private void mntrip_ItemClicked(object sender, ToolStripItemClickedEventArgs e) { }

        private void button1_Click(object sender, EventArgs e)
        {
            if (!chkAutoIdPrint.Checked)
            {
                txtstt.ReadOnly = false;
                txtstt.Text = "";
            }
            txtghichu.Text = "";
        }

        private void txtstt_Enter(object sender, EventArgs e)
        {
            txtstt.BackColor = Color.Yellow;
        }

        private void btnghichu_Click(object sender, EventArgs e)
        {
            if (dgvQLThe.CurrentRow == null) return;
            int i = dgvQLThe.CurrentRow.Index;
            Table.Rows[i]["Ghichu"] = txtghichu.Text;
            OleDbDataAdapter da = new OleDbDataAdapter("select * from QLThe", conn);
            System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
            OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
            da.Update(dt);
        }

        void loadtimkiemten()
        {
            cmd = conn.CreateCommand();
            cmd.CommandText = "Select * from QLThe where Timkiem like '%" + txttimkiem.Text + "%' and Ngaylam Between '" + datetu.Value.ToString("dd/MM/yyyy") + "' and '" + dateden.Value.ToString("dd/MM/yyyy") + "'";
            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvQLThe.DataSource = Table;
        }

        void loadtimkiemngaythang()
        {
            cmd = conn.CreateCommand();
            cmd.CommandText = "Select * from QLThe where Ngaylam Between '" + datetu.Value.ToString("dd/MM/yyyy") + "' and '" + dateden.Value.ToString("dd/MM/yyyy") + "'";
            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvQLThe.DataSource = Table;
        }

        private void btntimkiem_Click(object sender, EventArgs e) { loadtimkiemten(); }
        private void txttimkiem_TextChanged(object sender, EventArgs e) { loadtimkiemten(); }
        private void txttimkiem_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter) btntimkiem_Click(sender, e);
        }

        private void txtsothe_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                btnthem_Click(sender, e);
                latong.Text = dgvQLThe.Rows.Count.ToString();
            }
        }

        private void txtdiachi_TextChanged(object sender, EventArgs e)
        {
            txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
        }

        private void dgvQLThe_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            txtstt.ReadOnly = true;
            if (dgvQLThe.CurrentRow != null)
                txtghichu.Text = dgvQLThe.CurrentRow.Cells[6].Value?.ToString() ?? "";
        }

        // Menu BarCode -> In Barcode: mở popup IN BARCODE (không mở file Excel / .btw trực tiếp nữa)
        private void iToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (var dlg = new FormInBarcode(selectedPrinterName))
            {
                dlg.ShowDialog(this);
            }
        }

        // Menu BarCode -> Tạo Barcode: mở popup IN BARCODE
        private void taocodeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            using (var dlg = new FormInBarcode(selectedPrinterName))
            {
                dlg.ShowDialog(this);
            }
        }

        private void btnxoa_Click(object sender, EventArgs e)
        {
            if (dgvQLThe.CurrentCell == null) return;
            var res = MessageBox.Show(
                "Bạn có chắc muốn xóa: " + dgvQLThe.Rows[dgvQLThe.CurrentCell.RowIndex].Cells[1].Value + " có STT: " + dgvQLThe.Rows[dgvQLThe.CurrentCell.RowIndex].Cells[0].Value + "!",
                "Thông báo", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning);
            if (res == DialogResult.OK)
            {
                int i = dgvQLThe.CurrentRow.Index;
                dgvQLThe.Rows.RemoveAt(i);
                OleDbDataAdapter da = new OleDbDataAdapter("select * from QLThe", conn);
                System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
                OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
                da.Update(dt);
            }
        }

        private void logoutToolStripMenuItem_Click_1(object sender, EventArgs e) { }

        private void thoatToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (conn != null && conn.State == ConnectionState.Open) conn.Close();
            Dispose();
            System.Windows.Forms.Application.Exit();
        }

        private void doipassToolStripMenuItem_Click(object sender, EventArgs e) { }

        private void txtqr_Enter(object sender, EventArgs e) { txtqr.BackColor = Color.Yellow; }
        private void txtstt_Leave(object sender, EventArgs e) { txtstt.BackColor = Color.WhiteSmoke; }
        private void txtqr_Leave(object sender, EventArgs e) { txtqr.BackColor = Color.WhiteSmoke; }

        private void loadDSToolStripMenuItem_Click(object sender, EventArgs e)
        {
            FormExcel Form2 = new FormExcel(user);
            Form2.Show();
        }

        private void txtstt_TextChanged(object sender, EventArgs e)
        {
            txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
        }

        private void txthoten_TextChanged(object sender, EventArgs e)
        {
            txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
        }

        private void txtsothe_TextChanged(object sender, EventArgs e)
        {
            txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
        }

        private void label1_Click(object sender, EventArgs e)
        {
            latong.Text = dgvQLThe.Rows.Count.ToString();
        }

        private void dgvQLThe_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            latong.Text = dgvQLThe.Rows.Count.ToString();
        }

        private void nhậpDSToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string xls = Path.Combine(System.Windows.Forms.Application.StartupPath, "DSKSKLoad.xls");
            if (File.Exists(xls)) Process.Start(xls);
        }

        private void toolStripMenuItem1_Click(object sender, EventArgs e) { }
    }
}
