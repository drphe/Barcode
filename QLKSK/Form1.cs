using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using Microsoft.Office.Interop.Excel;
using System.Text.RegularExpressions;
using System.Data.OleDb;
using System.Diagnostics;

namespace QLKhamsuckhoe
{
    public partial class Form1 : Form
    {
        OleDbConnection conn;
        OleDbCommand cmd;
        OleDbDataAdapter adapter = new OleDbDataAdapter();
        string str = @"Provider=Microsoft.ACE.OLEDB.12.0;Data Source=D:\DATA\XNKSK.mdb;Persist Security Info=True";
       // string str = @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source="+System.Windows.Forms.Application.StartupPath+"\\XNKSK.mdb";
        System.Data.DataTable Table = new System.Data.DataTable();
        DataSet ds = new DataSet();
        void loaddata()
        {
            cmd = conn.CreateCommand();
            cmd.CommandText = "Select * from QLThe";
            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvQLThe.DataSource = Table;
            //cmd.ExecuteNonQuery();//Thuc thi cau truy van
        }
        public Form1()
        {
            InitializeComponent();
            //chỉ đọc không sửa
            txthoten.ReadOnly = true;
            txtnamsinh.ReadOnly = true;
            txtgioi.ReadOnly = true;
            txtghichu.ReadOnly = true;
            txtsothe.ReadOnly = true;
            string ghep = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
            
           


        }
        

        //max khacs
        public static byte[] Hextotext(String hex)
        {
            int NumberChars = hex.Length / 2;
            byte[] bytes = new byte[NumberChars];
            using (var sr = new StringReader(hex))
            {
                for (int i = 0; i < NumberChars; i++)
                    bytes[i] =
                      Convert.ToByte(new string(new char[2] { (char)sr.Read(), (char)sr.Read() }), 16);
            }
            return bytes;
        }

        private void txtqr_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                string[] strcut = txtqr.Text.Split(new char[] { '|' }, StringSplitOptions.RemoveEmptyEntries);

                {
                    try
                    {
                        int l = strcut.Length;

                        if (txtqr.Text == "" || l < 4)
                        {
                            MessageBox.Show("Mã thẻ không hợp lệ", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txtqr.Focus();
                            txtqr.Text = "";
                            return;
                        }
                    }
                    catch (Exception)
                    {
                        txtgioi.Focus();
                    }
                }

                //Cắt văn bản ở "|" chia vào các ô textbox

                string hex = strcut[1];
                byte[] dBytes = Hextotext(hex);
                string hoten = System.Text.Encoding.UTF8.GetString(dBytes);
                txthoten.Text = hoten;

                string[] ns = strcut[2].Split(new char[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
                txtnamsinh.Text = ns[2];
                txtsothe.Text = strcut[0];
                strcut[3] = strcut[3].Replace("1", "M");//thay số 1 bằng M
                strcut[3] = strcut[3].Replace("2", "F");//thay số 2 bằng F
                txtgioi.Text = strcut[3];
                txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);
                btnthem_Click(sender, e);

            }
        }

        private void Form1_Load(object sender, EventArgs e)
        {

            conn = new OleDbConnection(str);
            conn.Open();
            loadtimkiemngaythang();
            //loaddata();
           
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
                for (int i = 0; i <= dgvQLThe.Rows.Count; i++)
                {
                    if (dgvQLThe.Rows[i].Cells[5].Value.ToString() == txtsothe.Text & txtsothe.Text != "")
                    {
                        MessageBox.Show("Thẻ Bảo hiểm y tế đã nhập", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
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
            catch (Exception)
            {
                
                txtstt.Focus();//sự kiện nhấn enter chuyển sang ô QR
                txtstt.ReadOnly = false;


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
                //loaddata();
            }
            txtstt.Text = "";//xóa sau khi thêm
            txtqr.Text = "";
            txthoten.Text = "";
            txtnamsinh.Text = "";
            txtsothe.Text = "";
            txtgioi.Text = "";
            txtghichu.Text = "";
            txtstt.Focus();//dấu nháy về lại ô STT
            txtstt.ReadOnly = false;
            txtstt.BackColor = Color.Yellow;
            txtqr.BackColor = Color.White;
            txtghep.Text = "";
            
        }

        private object Day(DateTime dateTime)
        {
            throw new NotImplementedException();
        }


        private void txtstt_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                try
                {
                    for (int i = 0; i <= dgvQLThe.Rows.Count; i++)
                    {
                        if (dgvQLThe.Rows[i].Cells[0].Value.ToString() == txtstt.Text || txtstt.Text == "")
                        {
                            MessageBox.Show("ID không đúng hoặc đã sử dụng.Vui lòng nhậ ID khác!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            txtstt.Text = "";
                            return;
                        }
                    }
                }
                catch (Exception)
                {
                    if (ckkhongthe.Checked==false)
                    txtqr.Focus();//sự kiện nhấn enter chuyển sang ô QR
                    txtstt.ReadOnly = true;
                    
                    if (ckkhongthe.Checked == false) txtqr.BackColor = Color.Yellow;
                    if (ckkhongthe.Checked == true) txthoten.Focus(); if (ckkhongthe.Checked == true) txtqr.BackColor = Color.WhiteSmoke;
                }
                ckghichu.Checked = false;
            }
        }

        private void Form1_FormClosing(object sender, FormClosingEventArgs e)
        {
            conn.Close();
          Dispose();
            System.Windows.Forms.Application.Exit();
        }

        private void ckghichu_CheckedChanged(object sender, EventArgs e)//chheck o ghi chú
        {
            if (ckghichu.Checked == true) txtghichu.ReadOnly = false; //neu da check thi o mo
            if (ckghichu.Checked == true) txtqr.ReadOnly = true;
            if (ckghichu.Checked == false) txtghichu.ReadOnly = true;//khong check o khoa
            if (ckghichu.Checked == false) txtqr.ReadOnly = false;
        }

        private void ckgiu_CheckedChanged(object sender, EventArgs e)//o check địa chỉ
        {
            if (ckgiu.Checked == true) txtdiachi.ReadOnly = true;
            if (ckgiu.Checked == false) txtdiachi.ReadOnly = false;
        }

        private void xuatExcel(DataGridView g, string duongdan, string tentap)
        {
            Microsoft.Office.Interop.Excel.Application obj = new Microsoft.Office.Interop.Excel.Application();
            obj.Application.Workbooks.Add(Type.Missing);
            obj.Columns.ColumnWidth = 20;
            for (int i = 1; i < g.Columns.Count + 1; i++)
            {
                obj.Cells[1, i] = g.Columns[i - 1].HeaderText;
            }
            for (int i = 0; i < g.Rows.Count; i++)
            {
                for (int j = 0; j < g.Columns.Count; j++)
                {
                    if (g.Rows[i].Cells[j].Value != null)
                    {
                        obj.Cells[i + 2, j + 1] = g.Rows[i].Cells[j].Value.ToString();
                    }
                }
            }
            obj.ActiveWorkbook.SaveCopyAs(duongdan + tentap + ".xls");
            obj.ActiveWorkbook.Saved = true;

        }
        private void btnexcel_Click(object sender, EventArgs e)
        {
            saveFileDialog1.InitialDirectory = "D:\\Khám sức khỏe";
            saveFileDialog1.Title = "Lưu File Excel-By Nguyễn Quý Quỳnh";
            saveFileDialog1.FileName = "";
            saveFileDialog1.Filter = "Excel Files(2003)|*.xls|Excel Files(2007)|*.xlsx";
            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {
                Microsoft.Office.Interop.Excel.Application Excelapp = new Microsoft.Office.Interop.Excel.Application();
                Excelapp.Application.Workbooks.Add(Type.Missing);
               // Excelapp.Columns.ColumnWidth = 20;
               
              //  try
                //{

                    for (int i = 1; i < dgvQLThe.Columns.Count + 1; i++)
                    {
                        Excelapp.Cells[1, i] = dgvQLThe.Columns[i - 1].HeaderText;
                      //  Excelapp.Cells[1, 10] = null;

                        Excelapp.Cells[1, i].HorizontalAlignment = Microsoft.Office.Interop.Excel.XlHAlign.xlHAlignCenter;
                        Excelapp.Cells[1, i].Font.Bold = true;
                       // Excelapp.Cells[1, i].Font.Size = 14;
                        //Excelapp.Cells[1, i].Font.Name = "Times New Roman";
                       // Excelapp.Cells[1, i + 1].Columns.ColumnWidth = 18;
                       // Excelapp.Cells[1, i + 2].Columns.ColumnWidth = 40;
                       // Excelapp.Cells[1, i + 3].Columns.ColumnWidth = 18;
                       // Excelapp.Cells[1, i + 4].Columns.ColumnWidth = 40;
                       // Excelapp.Cells[1, i + 5].Columns.ColumnWidth = 12;
                        //Excelapp.Cells[1, i + 6].Columns.ColumnWidth = 25;
                       // Excelapp.Cells[1, i + 7].Columns.ColumnWidth = 30;
                       // Excelapp.Cells[1, i + 8].Columns.ColumnWidth = 20;
                       // Excelapp.Cells[1, i + 9].Columns.ColumnWidth = 15;

                        // Excelapp.Cells[1, i].Columns.ColumnWidth = 30;
                        // Excelapp.Cells[1, i].Borders.Weight = Microsoft.Office.Interop.Excel.XlBorderWeight.xlThin;
                        //Excelapp.Cells[1, 10].Borders.Weight = Microsoft.Office.Interop.Excel.XlBorderWeight.xlMedium;
                    }
                    for (int i = 0; i < dgvQLThe.Rows.Count; i++)
                    {

                        for (int j = 0; j < dgvQLThe.Columns.Count; j++)
                        {
                            
                            
                                Excelapp.Cells[i + 2, j + 1] = dgvQLThe.Rows[i].Cells[j].Value.ToString();
                               // Excelapp.Cells[i+2, j+1].Font.Size = 14;
                               // Excelapp.Cells[i+2, j+1].Font.Name = "Times New Roman";
                            
                        }
                    }

                    Excelapp.ActiveWorkbook.SaveCopyAs(saveFileDialog1.FileName.ToString());
                    Excelapp.ActiveWorkbook.Saved = true;
                    MessageBox.Show("Bạn đã lưu thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    Excelapp.Quit();

             //   }

                //catch (Exception ex)
               // {
                   // MessageBox.Show(ex.Message, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
              //  }
               // finally
              //  {
                //    Excelapp.Quit();

               // }
            }
            else
            {
                MessageBox.Show("File chưa được lưu", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (ckkhongthe.Checked == true) { txtstt.ReadOnly = false; txtqr.ReadOnly = true; txthoten.ReadOnly = false; txtnamsinh.ReadOnly = false; txtgioi.ReadOnly = false; txthoten.Focus(); txtqr.BackColor = Color.WhiteSmoke; txtsothe.ReadOnly = false; }
            if (ckkhongthe.Checked == false) txtqr.ReadOnly = false;
            if (ckkhongthe.Checked == false) txthoten.ReadOnly = true;
            if (ckkhongthe.Checked == false) txtnamsinh.ReadOnly = true;
            if (ckkhongthe.Checked == false) txtgioi.ReadOnly = true;
            if (ckkhongthe.Checked == false) txtsothe.ReadOnly = true;
            if (ckkhongthe.Checked == false) txtqr.BackColor = Color.White;

        }

        private void txthoten_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                txtnamsinh.Focus();//sự kiện nhấn enter chuyển sang ô nam sinh
                txtghep.Text = String.Concat(txtstt.Text, txthoten.Text, txtsothe.Text, txtdiachi.Text);

            }
        }

        private void txtnamsinh_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                txtgioi.Focus();//sự kiện nhấn enter chuyển sang ô gioi tinh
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
            xuatExcel(dgvQLThe, @""+System.Windows.Forms.Application.StartupPath+"\\Backup\\", date[0] + date[1] + date2[0]);
            int dem = 0;
            int kq = 0;
            for (int i = dgvQLThe.Rows.Count - 1; i >= 0; i--)
            {
                if (dgvQLThe.Rows[i].Cells[0].Value != null)
                {
                    dem = dem + 1;
                }
            }
            kq = dem;
            if (kq == 0)
            {
                MessageBox.Show("Dữ liệu trống !", "Thông Báo !", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            else
            {
                if (MessageBox.Show("Bạn có muốn xóa tất cả thông tin ?", "Thông Báo !", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) == DialogResult.OK)
                {
                    for (int i = dgvQLThe.Rows.Count - 1; i >= 0; i--)
                    {
                        if (dgvQLThe.Rows[i].Cells[0].Value != null)
                        {
                            dgvQLThe.Rows.RemoveAt(i);
                            string load = "select * from QLThe";
                            OleDbDataAdapter da = new OleDbDataAdapter(load, conn);
                            System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
                            OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
                            da.Update(dt);

                        }
                    }
                }

            }

        }

        private void txtghichu_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                int i;
                i = dgvQLThe.CurrentRow.Index;
                Table.Rows[i]["Ghichu"] = txtghichu.Text;
                string load = "select * from QLThe";
                OleDbDataAdapter da = new OleDbDataAdapter(load, conn);
                System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
                OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
                da.Update(dt);
                txtghichu.Text = "";
               
            }
        }

        private void mntrip_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            txtstt.ReadOnly = false;
            txtstt.Text = "";
            txtghichu.Text = "";

        }

        private void txtstt_Enter(object sender, EventArgs e)
        {
            txtstt.BackColor = Color.Yellow;
        }


        private void btnghichu_Click(object sender, EventArgs e)
        {
            int i;
            i = dgvQLThe.CurrentRow.Index;
            Table.Rows[i]["Ghichu"] = txtghichu.Text;
            string load = "select * from QLThe";
            OleDbDataAdapter da = new OleDbDataAdapter(load, conn);
            System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
            OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
            da.Update(dt);

        }
        //  void loadtimkiemSTT()
        // {
        //   
        //          cmd = conn.CreateCommand();
        //       cmd.CommandText = "Select * from QLThe where STT like '%" + txttimkiem.Text + "%'";
        //      adapter.SelectCommand = cmd;
        //      Table.Clear();
        //     adapter.Fill(Table);
        //     dgvQLThe.DataSource = Table;
        //  }
        // }
        void loadtimkiemten()
        {
            cmd = conn.CreateCommand();

            cmd.CommandText = "Select * from QLThe where Timkiem  like '%" + txttimkiem.Text + "%' and Ngaylam Between '" + datetu.Value.ToString("dd/MM/yyyy") + "'and '" + dateden.Value.ToString("dd/MM/yyyy") + "'";

            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvQLThe.DataSource = Table;
        }

       // void loadtimkiemsothe()
       // {

          //  cmd = conn.CreateCommand();
            //cmd.CommandText = "Select * from QLThe where Sothe like '%" + txttimkiem.Text + "%'and Ngaylam Between '" + datetu.Value.ToString("dd/MM/yyyy") + "'And '" + dateden.Value.ToString("dd/MM/yyyy") + "'";
            //adapter.SelectCommand = cmd;
            //Table.Clear();
            //adapter.Fill(Table);
            //dgvQLThe.DataSource = Table;
       // }
        void loadtimkiemngaythang()
        {
            cmd = conn.CreateCommand();
            cmd.CommandText = "Select * from QLThe where Ngaylam Between '" + datetu.Value.ToString("dd/MM/yyyy") + "'And '" + dateden.Value.ToString("dd/MM/yyyy") + "'";
            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvQLThe.DataSource = Table;
        }
        private void btntimkiem_Click(object sender, EventArgs e)
        {
            loadtimkiemten();
       }
        private void txttimkiem_TextChanged(object sender, EventArgs e)
        {

            loadtimkiemten();
        }
       private void txttimkiem_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                btntimkiem_Click(sender, e);
            }
        }

       private void txtsothe_KeyDown(object sender, KeyEventArgs e)
       {
           if(e.KeyCode==Keys.Enter)
           {
               btnthem_Click(sender, e);
                int d;
                d = dgvQLThe.Rows.Count;
                latong.Text = d.ToString();
            }
       }

       private void txtdiachi_TextChanged(object sender, EventArgs e)
       {
           txtghep.Text = String.Concat(txtstt.Text,txthoten.Text,txtsothe.Text,txtdiachi.Text);
       }

      

       

       private void dgvQLThe_CellContentClick(object sender, DataGridViewCellEventArgs e)
       {
           txtstt.ReadOnly = true;
           int i;
           i = dgvQLThe.CurrentRow.Index;
           txtghichu.Text = dgvQLThe.Rows[i].Cells[6].Value.ToString();

       }


       private void iToolStripMenuItem_Click(object sender, EventArgs e)
       {
           Process print = new Process();
           print.StartInfo.FileName = "" + System.Windows.Forms.Application.StartupPath + "\\MÃ KSK.btw";
           print.StartInfo.Arguments = "";
           print.Start();
       }
       string user="", password="", quyen="";
       public Form1(string user,string password,string quyen)
       {
           InitializeComponent();
           this.user = user;
           this.password = password;
           this.quyen = quyen;
          
           if (quyen == "use") btnxoa.Visible = false;
           if (quyen == "use") tltaomoi.Visible = false;
           if (quyen == "use") toolStripMenuItem1.Visible = false;
           if (quyen == "quanly") toolStripMenuItem1.Visible = false;
           txthoten.ReadOnly = true;
           txtnamsinh.ReadOnly = true;
           txtgioi.ReadOnly = true;
           txtghichu.ReadOnly = true;
           txtsothe.ReadOnly = true;
           this.user = user;
           
           
           

       }

       private void btnxoa_Click(object sender, EventArgs e)
       {
           DialogResult = MessageBox.Show("Bạn có chắc muốn xóa:" + dgvQLThe.Rows[dgvQLThe.CurrentCell.RowIndex].Cells[1].Value.ToString() + " có STT là :" + dgvQLThe.Rows[dgvQLThe.CurrentCell.RowIndex].Cells[0].Value.ToString() + "!", "Thông báo", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning);
            if (DialogResult == DialogResult.OK)
            {
                            int i = dgvQLThe.CurrentRow.Index;
                      
                            dgvQLThe.Rows.RemoveAt(i);
                            string load = "select * from QLThe";
                            OleDbDataAdapter da = new OleDbDataAdapter(load, conn);
                            System.Data.DataTable dt = (System.Data.DataTable)dgvQLThe.DataSource;
                            OleDbCommandBuilder cmb = new OleDbCommandBuilder(da);
                            da.Update(dt);
            }
       }




       private void logoutToolStripMenuItem_Click_1(object sender, EventArgs e)
       {
           conn.Close();
           Dispose();
           this.Hide();
           Login frlg = new Login();
           frlg.Show();
       }

       private void thoatToolStripMenuItem_Click(object sender, EventArgs e)
       {
           conn.Close();
           Dispose();
           System.Windows.Forms.Application.Exit();
       
       }

       private void doipassToolStripMenuItem_Click(object sender, EventArgs e)
       {
           doimk doimk = new doimk(user);
           
           doimk.ShowDialog();
       }

       private void taocodeToolStripMenuItem_Click(object sender, EventArgs e)
       {
      
           Process tao = new Process();
           tao.StartInfo.FileName = "" + System.Windows.Forms.Application.StartupPath + "\\Inbarcode.xls";
           tao.StartInfo.Arguments = "";
           tao.Start();
       

       }

       private void txtqr_Enter(object sender, EventArgs e)
       {
           txtqr.BackColor = Color.Yellow;
       }

       private void txtstt_Leave(object sender, EventArgs e)
       {
           txtstt.BackColor = Color.WhiteSmoke;
       }

       private void txtqr_Leave(object sender, EventArgs e)
       {
           txtqr.BackColor = Color.WhiteSmoke;
       }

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
            int d;
            d = dgvQLThe.Rows.Count;
            latong.Text = d.ToString();
        }

        private void dgvQLThe_CellContentClick_1(object sender, DataGridViewCellEventArgs e)
        {
            int d;
            d = dgvQLThe.Rows.Count;
            latong.Text = d.ToString();
        }

        private void nhậpDSToolStripMenuItem_Click(object sender, EventArgs e)
       {
           Process tao = new Process();
           tao.StartInfo.FileName = "" + System.Windows.Forms.Application.StartupPath + "\\DSKSKLoad.xls";
           tao.StartInfo.Arguments = "";
           tao.Start();
       }

       private void toolStripMenuItem1_Click(object sender, EventArgs e)
       {
           TAOTK TK = new TAOTK();
           TK.Show();
       }
       }

       
    }


      
    


     
     
         

       

      
        
    

        

        


    
        

      
       
        
        

        

        
        

        

        

        
    
