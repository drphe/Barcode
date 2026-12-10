using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;
using Excel= Microsoft.Office.Interop.Excel;
using System.Diagnostics;

namespace QLKhamsuckhoe
{
    public partial class FormExcel : Form
    {
        OleDbConnection conn;
        OleDbCommand cmd;
        OleDbDataAdapter adapter = new OleDbDataAdapter();
        string str = @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=D:\DATA\XNKSK.mdb;Persist Security Info=True";
        // string str = @"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + System.Windows.Forms.Application.StartupPath + "\\XNKSK.mdb";
        System.Data.DataTable Table = new System.Data.DataTable();
        DataSet ds = new DataSet();

        void loaddata()
        {
            cmd = conn.CreateCommand();
            cmd.CommandText = "Select * from QLThe where Ngaylam='" + DateTime.Now.ToString("dd/MM/yyyy")+ "'";
            adapter.SelectCommand = cmd;
            Table.Clear();
            adapter.Fill(Table);
            dgvluu.DataSource = Table;
            //cmd.ExecuteNonQuery();//Thuc thi cau truy van
        }
        string user = "";
        public FormExcel(string user)
        {
            InitializeComponent();
            this.user = user;
        }
       

        private void dgvExcel_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            int i;
            i = dgvExcel.CurrentRow.Index;
            txtten2.Text = dgvExcel.Rows[i].Cells["Họ và tên"].Value.ToString();
            txttuoi2.Text = dgvExcel.Rows[i].Cells["Năm sinh"].Value.ToString();
            txtgioi2.Text = dgvExcel.Rows[i].Cells["Giới tính"].Value.ToString();
            txtdiachi2.Text = dgvExcel.Rows[i].Cells["Địa chỉ"].Value.ToString();
            txtlayid.Text = dgvExcel.Rows[i].Cells["STT"].Value.ToString();
            txtlayid.Focus();
            txtlayid.Text = "";
            if (txtlayid.Focus()) txtlayid.BackColor = Color.Yellow;
        }
        
        


        private void btnlayid_Click_1(object sender, EventArgs e)
        {
            OleDbCommand cmd = new OleDbCommand();
            cmd.Connection = conn;
            cmd.CommandType = CommandType.Text;
            if (txtten2.Text == "")
            {
                MessageBox.Show("Chưa nhập Họ tên", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); return;
            }
            if (txttuoi2.Text == "")
            {
                MessageBox.Show("Chưa nhập năm sinh", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);return;
            }
            if (txtgioi2.Text == "")
            {
                MessageBox.Show("Chưa nhập giới tính", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);return;
            }
            if (txtlayid.Text == "")
            {
                MessageBox.Show("Chưa nhập ID", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);  return;
            }
            try
            {
                for (int i = 0; i <= dgvluu.Rows.Count; i++)
                {
                    if (dgvluu.Rows[i].Cells[0].Value.ToString() == txtlayid.Text || txtlayid.Text == "")
                    {
                        MessageBox.Show("ID không đúng hoặc đã sử dụng.Vui lòng nhậ ID khác!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        txtlayid.Text = "";
                        return;
                    }
                }
            }
            catch (Exception)
            {

                cmd.CommandText = "Insert into QLThe values(?,?,?,?,?,?,?,?,?,?)";
                cmd.Parameters.Add("@STT", OleDbType.Integer).Value = txtlayid.Text;
                cmd.Parameters.Add("@Hoten", OleDbType.VarChar).Value = txtten2.Text;
                cmd.Parameters.Add("@Namsinh", OleDbType.VarChar).Value = txttuoi2.Text;
                cmd.Parameters.Add("@Diachi", OleDbType.VarChar).Value = txtdiachi2.Text;
                cmd.Parameters.Add("@Gioitinh", OleDbType.VarChar).Value = txtgioi2.Text;
                cmd.Parameters.Add("@Sothe", OleDbType.VarChar).Value = "";
                cmd.Parameters.Add("@Ghichu", OleDbType.VarChar).Value = "";
                cmd.Parameters.Add("@Ngaylam", OleDbType.VarChar).Value = DateTime.Now.ToString("dd/MM/yyyy");
                cmd.Parameters.Add("@Usename", OleDbType.VarChar).Value = user;
                cmd.Parameters.Add("@Timkiem", OleDbType.VarChar).Value = txtghep.Text;
                
                cmd.ExecuteNonQuery();
                loaddata();
                txttim.Focus();
                txttim.Text = "";
                txtten2.Text = "";
                txtlayid.Text = "";
                txtgioi2.Text = "";
                txttuoi2.Text = "";
             
                txtlayid.BackColor = Color.White;

              int i = dgvExcel.CurrentRow.Index;
                      
               dgvExcel.Rows.RemoveAt(i);
                           
                            
               
                
                
            }
        }
        private void btnxoads_Click(object sender, EventArgs e)
        {
           
        }

        private void FormExcel_Load(object sender, EventArgs e)
        {
            conn = new OleDbConnection(str);
            conn.Open();
            //loadtimkiemngaythang();
            loaddata();
            string chuoi = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + System.Windows.Forms.Application.StartupPath + "\\DSKSKLoad.xls ; Extended Properties=\"Excel 8.0;HDR=Yes;\";";

            OleDbConnection con = new OleDbConnection(chuoi);
            OleDbDataAdapter adapter = new OleDbDataAdapter("Select*from [Sheet1$]", con);
            System.Data.DataTable table = new System.Data.DataTable();
            table.Clear();
            adapter.Fill(table);
            dgvExcel.DataSource = table;

        }

        private void txtten2_TextChanged(object sender, EventArgs e)
        {
            txtghep.Text = String.Concat(txtlayid.Text, txtten2.Text , txtdiachi2.Text);
        }

        private void txtlayid_TextChanged(object sender, EventArgs e)
        {
            txtghep.Text = String.Concat(txtlayid.Text, txtten2.Text,  txtdiachi2.Text);
        }

         void loadtimkiemSTT()
         {
             string chuoi = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + System.Windows.Forms.Application.StartupPath + "\\DSKSKLoad.xls ; Extended Properties=\"Excel 8.0;HDR=Yes;\";";

             OleDbConnection con = new OleDbConnection(chuoi);
             OleDbDataAdapter ada = new OleDbDataAdapter("Select*from [Sheet1$]", con);
             System.Data.DataTable table = new System.Data.DataTable();

            
           
                  cmd = con.CreateCommand();
                  cmd.CommandText = "Select * from [Sheet1$] where [Họ và tên] like '%" + txttim.Text + "%'";
              ada.SelectCommand = cmd;
              table.Clear();
             ada.Fill(table);
            dgvExcel.DataSource = table;
         }

         private void txttim_TextChanged(object sender, EventArgs e)
         {
             loadtimkiemSTT();

         }

         private void txtlayid_KeyDown(object sender, KeyEventArgs e)
         {
             if (e.KeyCode == Keys.Enter)
             {
                 try
                 {
                     for (int i = 0; i <= dgvluu.Rows.Count; i++)
                     {
                         if (dgvluu.Rows[i].Cells[0].Value.ToString() == txtlayid.Text || txtlayid.Text == "")
                         {
                             MessageBox.Show("ID không đúng hoặc đã sử dụng.Vui lòng nhậ ID khác!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error);
                             txtlayid.Text = "";
                             return;
                         }
                     }
                 }
                 catch (Exception)
                 {
                     btnlayid_Click_1(sender, e);
                 }
             }
         }

         private void checkBox1_CheckedChanged(object sender, EventArgs e)
         {
             if (checkBox1.Checked == true) txtdiachi2.ReadOnly = true;
             if (checkBox1.Checked == false) txtdiachi2.ReadOnly = false;
         }


         private void FormExcel_FormClosing(object sender, FormClosingEventArgs e)
         {
             conn.Close();
            Dispose();
             
         }

         }

    }

 