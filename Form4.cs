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
    public partial class doimk : Form
    {
        string user = "";
        public doimk(string user)
        {
            InitializeComponent();
            this.user = user;
            txttendangnhap.Text = user;
            txttendangnhap.ReadOnly = true;
        }
        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }
        OleDbConnection connect = new OleDbConnection(@"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + System.Windows.Forms.Application.StartupPath + "\\dangnhap.mdb");

        
        private void btndoi_Click(object sender, EventArgs e)
        {

            OleDbDataAdapter adapter = new OleDbDataAdapter("select count(*) from Login Where User= '" + txttendangnhap.Text + "'and Password='" + txtmkcu.Text + "'", connect);
            DataTable dt = new DataTable();
            adapter.Fill(dt);
           


            if (txtmkcu.Text == "")
            { MessageBox.Show("Bạn chưa nhập mật khẩu", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (txtmkmoi.Text == "")
            { MessageBox.Show("Bạn chưa nhập mật khẩu mới", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            if (txtnhaplai.Text == "")
            { MessageBox.Show("Bạn chưa nhập lại mật khẩu mới", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
             if (dt.Rows[0][0].ToString()=="0")
             { MessageBox.Show("Mật khẩu không đúng", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

            if (dt.Rows[0][0].ToString() == "1")
            {
                if (txtnhaplai.Text != txtmkmoi.Text) { MessageBox.Show("Mật khẩu nhập lại không chính xác", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
                if (txtmkmoi.Text == txtnhaplai.Text)
                {

                    OleDbDataAdapter da = new OleDbDataAdapter("update [Login] set [User]='" + txttendangnhap.Text + "', [Password]='" + txtmkmoi.Text + "' where [User]='" + txttendangnhap.Text + "' and [Password]='" + txtmkcu.Text + "'", connect);
                    DataTable dt1 = new DataTable();
                    da.Fill(dt1);

                    MessageBox.Show("Bạn thay đổi mật khẩu thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    txtmkcu.Clear();
                    txtmkmoi.Clear();
                    txtnhaplai.Clear();

                }

            }
        }

        private void txttendangnhap_KeyDown(object sender, KeyEventArgs e)
        {
            if(e.KeyCode==Keys.Enter)
            {
                txtmkcu.Focus();
            }
        }

        private void txtmkcu_KeyDown(object sender, KeyEventArgs e)
        {
             if(e.KeyCode==Keys.Enter)
             {
                 txtmkmoi.Focus();
             }
        }

        private void txtmkmoi_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                txtnhaplai.Focus();
            }
        }

        private void txtnhaplai_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                btndoi_Click(sender, e);
            }
        }

    }
}