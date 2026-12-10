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

namespace QLKhamsuckhoe
{
    public partial class Login : Form
    {
        public Login()
        {
            InitializeComponent();
        }

        private void btndangnhap_Click(object sender, EventArgs e)
        {
            OleDbConnection connect = new OleDbConnection(@"Provider=Microsoft.Jet.OLEDB.4.0;Data Source="+System.Windows.Forms.Application.StartupPath+"\\dangnhap.mdb");
            try
            {
                connect.Open();
                string ketnoi = "select * from Login where User='" + txttendangnhap.Text + "'and Password='" + txtmatkhau.Text + "'";
                OleDbCommand cmd = new OleDbCommand(ketnoi, connect);
                OleDbDataAdapter ada = new OleDbDataAdapter();
                DataTable table = new DataTable();
                ada.SelectCommand=cmd;
                table.Clear();
                ada.Fill(table);
                if (txttendangnhap.Text == "") { MessageBox.Show("Bạn chưa nhập tài khoản", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txttendangnhap.Focus(); return; }
                if (txtmatkhau.Text == "") { MessageBox.Show("Bạn chưa nhập mật khẩu", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txtmatkhau.Focus(); return; }
                
                if(table.Rows.Count>0)
                {
                    MessageBox.Show("Đăng nhập thành công","Thông báo",MessageBoxButtons.OK,MessageBoxIcon.Information);
                    Form1 fr1=new Form1(table.Rows[0][0].ToString(),table.Rows[0][1].ToString(),table.Rows[0][2].ToString());
                    fr1.Show();
                    this.Hide();
                    txtmatkhau.Text = "";
                    txttendangnhap.Text = "";
                    connect.Close();
                    connect.Dispose();
                }
                else
                {
                    MessageBox.Show("Đăng nhập thất bại","Thông báo",MessageBoxButtons.OK,MessageBoxIcon.Error);
                }
                connect.Close();
                connect.Dispose();
            }
            catch(Exception )
            {

            }
        }

        private void btnthoat_Click(object sender, EventArgs e)
        {
            DialogResult tb = MessageBox.Show("Bạn muốn thoát hay không", "Thông báo", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (tb == DialogResult.OK)
                Dispose();
            Application.Exit();
        }

        private void txttendangnhap_KeyDown(object sender, KeyEventArgs e)
        {
             if (e.KeyCode == Keys.Enter)
             {
                 txtmatkhau.Focus();
                
             }
        }

        private void txtmatkhau_KeyDown(object sender, KeyEventArgs e)
        {
             if (e.KeyCode == Keys.Enter)
             {
                 btndangnhap_Click(sender, e);
                 
             }
        }

        private void txttendangnhap_Enter(object sender, EventArgs e)
        {
            txttendangnhap.BackColor = Color.Yellow;
        }

        private void txtmatkhau_Enter(object sender, EventArgs e)
        {
            txtmatkhau.BackColor = Color.Yellow;
        }

        private void txttendangnhap_Leave(object sender, EventArgs e)
        {
            txttendangnhap.BackColor = Color.WhiteSmoke;
        }

        private void txtmatkhau_Leave(object sender, EventArgs e)
        {
            txtmatkhau.BackColor = Color.WhiteSmoke;
        }

        private void Login_FormClosing(object sender, FormClosingEventArgs e)
        {
            
        }

    }
}
