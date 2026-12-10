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
    public partial class TAOTK : Form
    {
        OleDbConnection connect = new OleDbConnection(@"Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + System.Windows.Forms.Application.StartupPath + "\\dangnhap.mdb");
        OleDbCommand cmd;
        OleDbDataAdapter adapter = new OleDbDataAdapter();
        DataTable dt = new DataTable();
        //DataSet ds = new DataSet();
        public TAOTK()
        {
            InitializeComponent();
        }
        void load()
        {
            cmd = connect.CreateCommand();
            cmd.CommandText = "Select * from Login";
            adapter.SelectCommand=cmd;
            dt.Clear();
            adapter.Fill(dt);

        }

        private void TAOTK_Load(object sender, EventArgs e)
        {
            txtten.Clear();
            txtten.Focus();
            txtpass.Clear();
            txtrepass.Clear();
            connect.Open();
            load();
        }

        private void btnthoat_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void btnluu_Click(object sender, EventArgs e)
        {
            if (txtten.Text == "") { MessageBox.Show("Chưa nhập tên tài khoản", "Thông báo"); txtten.Focus(); return; }
            if (txtpass.Text == "") { MessageBox.Show("Chưa nhập mật khẩu", "Thông báo"); txtpass.Focus(); return; }
            if (txtrepass.Text == "") { MessageBox.Show("Chưa nhập lại mật khẩu", "Thông báo"); txtrepass.Focus(); return; }
            OleDbCommand cmd1 = new OleDbCommand();
            cmd1.Connection = connect;
            cmd1.CommandType = CommandType.Text;
            try
            {

                for (int i = 0; i <= dt.Rows.Count; i++)
                {
                    if (dt.Rows[i][0].ToString() == txtten.Text)
                    { MessageBox.Show("Tài khoản đã tồn tại", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Stop); txtten.Focus(); return; }

                }
            }
                catch(Exception)
               {
                   if (txtpass.Text != txtrepass.Text) { MessageBox.Show("Mật khẩu nhập lại không chính xác", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Error); txtrepass.Focus(); return; }
                   if (txtpass.Text == txtrepass.Text&txtpass.Text!="")
                   {
                       cmd1.CommandText = "Insert into Login values(?,?,?)";
                       cmd1.Parameters.Add("@User", OleDbType.VarChar).Value = txtten.Text;
                       cmd1.Parameters.Add("@Password", OleDbType.VarChar).Value = txtpass.Text;
                       cmd1.Parameters.Add("@Quyen", OleDbType.VarChar).Value = cbquyen.Text;
                       cmd1.ExecuteNonQuery();
                      
                       txtten.Clear();
                       txtten.Focus();
                       txtpass.Clear();
                       txtrepass.Clear();
                       cbquyen.Text = "";
                       connect.Close();
                   }
               }
            }

        private void cbquyen_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void txtten_KeyDown(object sender, KeyEventArgs e)
        {
            if(e.KeyCode==Keys.Enter)
            {
                txtpass.Focus();
            }
        }

        private void txtpass_KeyDown(object sender, KeyEventArgs e)
        {
            if(e.KeyCode==Keys.Enter)
            {
                txtrepass.Focus();
            }
        }

        private void txtrepass_KeyDown(object sender, KeyEventArgs e)
        {
            if(e.KeyCode==Keys.Enter)
            {
                btnluu_Click(sender, e);
            }
        }
        }
    }


