using System;
using System.ComponentModel;
using System.Data.Common;
using System.Drawing;
using System.Windows.Forms;
using MySql.Data.MySqlClient;

namespace SERIALPORT;

public class Login : Form
{
	private string str = "Server=192.168.1.181;Port=3306;Database=kqxn;Uid=admin;Pwd=180986;SslMode=None;Protocol=tcp;Pooling=false;";

	private IContainer components = null;

	private Label label1;

	private Label label2;

	private TextBox txttk;

	private TextBox txtmk;

	private Button btndangnhap;

	private Button btnthoat;

	private Label label3;

	private Label label4;

	public Login()
	{
		InitializeComponent();
	}

	private void txttk_Enter(object sender, EventArgs e)
	{
		txttk.BackColor = Color.Yellow;
	}

	private void txttk_Leave(object sender, EventArgs e)
	{
		txttk.BackColor = Color.White;
	}

	private void txttk_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			txtmk.Focus();
		}
	}

	private void txtmk_Enter(object sender, EventArgs e)
	{
		txtmk.BackColor = Color.Yellow;
	}

	private void txtmk_Leave(object sender, EventArgs e)
	{
		txtmk.BackColor = Color.White;
	}

	private void txtmk_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			btndangnhap_Click(sender, e);
		}
	}

	private void btndangnhap_Click(object sender, EventArgs e)
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT HoTen, QUYEN FROM `dangnhap` WHERE `user` = @u AND `password` = @p";
			MySqlCommand val2 = new MySqlCommand(text, val);
			val2.Parameters.AddWithValue("@u", (object)txttk.Text.Trim());
			val2.Parameters.AddWithValue("@p", (object)txtmk.Text.Trim());
			MySqlDataReader val3 = val2.ExecuteReader();
			try
			{
				if (((DbDataReader)(object)val3).Read())
				{
					string hoTen = ((DbDataReader)(object)val3)["HoTen"].ToString();
					string phanquyen = ((DbDataReader)(object)val3)["QUYEN"].ToString();
					string user = txttk.Text.Trim();
					KSKTS kSKTS = new KSKTS(hoTen, user, phanquyen);
					Hide();
					kSKTS.ShowDialog();
					Close();
				}
				else
				{
					MessageBox.Show("Sai tài khoản hoặc mật khẩu!", "Thông báo");
				}
			}
			finally
			{
				((IDisposable)val3)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi kết nối: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void btnthoat_Click(object sender, EventArgs e)
	{
		Close();
	}

	protected override void Dispose(bool disposing)
	{
		if (disposing && components != null)
		{
			components.Dispose();
		}
		base.Dispose(disposing);
	}

	private void InitializeComponent()
	{
		System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SERIALPORT.Login));
		this.label1 = new System.Windows.Forms.Label();
		this.label2 = new System.Windows.Forms.Label();
		this.txttk = new System.Windows.Forms.TextBox();
		this.txtmk = new System.Windows.Forms.TextBox();
		this.btndangnhap = new System.Windows.Forms.Button();
		this.btnthoat = new System.Windows.Forms.Button();
		this.label3 = new System.Windows.Forms.Label();
		this.label4 = new System.Windows.Forms.Label();
		base.SuspendLayout();
		this.label1.AutoSize = true;
		this.label1.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label1.ForeColor = System.Drawing.SystemColors.ControlLight;
		this.label1.Location = new System.Drawing.Point(53, 58);
		this.label1.Name = "label1";
		this.label1.Size = new System.Drawing.Size(76, 19);
		this.label1.TabIndex = 0;
		this.label1.Text = "Tài khoản";
		this.label2.AutoSize = true;
		this.label2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label2.ForeColor = System.Drawing.SystemColors.ControlLight;
		this.label2.Location = new System.Drawing.Point(53, 99);
		this.label2.Name = "label2";
		this.label2.Size = new System.Drawing.Size(75, 19);
		this.label2.TabIndex = 1;
		this.label2.Text = "Mật khẩu";
		this.txttk.Location = new System.Drawing.Point(135, 58);
		this.txttk.Name = "txttk";
		this.txttk.Size = new System.Drawing.Size(239, 26);
		this.txttk.TabIndex = 2;
		this.txttk.Enter += new System.EventHandler(this.txttk_Enter);
		this.txttk.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txttk_KeyDown);
		this.txttk.Leave += new System.EventHandler(this.txttk_Leave);
		this.txtmk.Location = new System.Drawing.Point(135, 99);
		this.txtmk.Name = "txtmk";
		this.txtmk.PasswordChar = '♥';
		this.txtmk.Size = new System.Drawing.Size(239, 26);
		this.txtmk.TabIndex = 3;
		this.txtmk.Enter += new System.EventHandler(this.txtmk_Enter);
		this.txtmk.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtmk_KeyDown);
		this.txtmk.Leave += new System.EventHandler(this.txtmk_Leave);
		this.btndangnhap.BackColor = System.Drawing.Color.Navy;
		this.btndangnhap.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btndangnhap.ForeColor = System.Drawing.SystemColors.ControlLight;
		this.btndangnhap.Location = new System.Drawing.Point(135, 149);
		this.btndangnhap.Name = "btndangnhap";
		this.btndangnhap.Size = new System.Drawing.Size(97, 31);
		this.btndangnhap.TabIndex = 4;
		this.btndangnhap.Text = "Đăng nhập";
		this.btndangnhap.UseVisualStyleBackColor = false;
		this.btndangnhap.Click += new System.EventHandler(this.btndangnhap_Click);
		this.btnthoat.BackColor = System.Drawing.Color.Red;
		this.btnthoat.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btnthoat.ForeColor = System.Drawing.SystemColors.ControlLight;
		this.btnthoat.Location = new System.Drawing.Point(270, 149);
		this.btnthoat.Name = "btnthoat";
		this.btnthoat.Size = new System.Drawing.Size(104, 31);
		this.btnthoat.TabIndex = 5;
		this.btnthoat.Text = "Thoát";
		this.btnthoat.UseVisualStyleBackColor = false;
		this.btnthoat.Click += new System.EventHandler(this.btnthoat_Click);
		this.label3.AutoSize = true;
		this.label3.Font = new System.Drawing.Font("Times New Roman", 20.25f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label3.ForeColor = System.Drawing.Color.Yellow;
		this.label3.Location = new System.Drawing.Point(60, 190);
		this.label3.Name = "label3";
		this.label3.Size = new System.Drawing.Size(371, 31);
		this.label3.TabIndex = 6;
		this.label3.Text = "Chúc một ngày làm việc vui vẻ";
		this.label4.AutoSize = true;
		this.label4.Font = new System.Drawing.Font("Times New Roman", 15.75f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label4.ForeColor = System.Drawing.Color.MediumSpringGreen;
		this.label4.Location = new System.Drawing.Point(120, 18);
		this.label4.Name = "label4";
		this.label4.Size = new System.Drawing.Size(263, 24);
		this.label4.TabIndex = 7;
		this.label4.Text = "Vui lòng đăng nhập hệ thống";
		base.AutoScaleDimensions = new System.Drawing.SizeF(9f, 19f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
		this.BackColor = System.Drawing.Color.Teal;
		base.ClientSize = new System.Drawing.Size(484, 230);
		base.Controls.Add(this.label4);
		base.Controls.Add(this.label3);
		base.Controls.Add(this.btnthoat);
		base.Controls.Add(this.btndangnhap);
		base.Controls.Add(this.txtmk);
		base.Controls.Add(this.txttk);
		base.Controls.Add(this.label2);
		base.Controls.Add(this.label1);
		this.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		base.Icon = (System.Drawing.Icon)resources.GetObject("$this.Icon");
		base.Margin = new System.Windows.Forms.Padding(4);
		base.Name = "Login";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
		this.Text = "Login";
		base.ResumeLayout(false);
		base.PerformLayout();
	}
}
