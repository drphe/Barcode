using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.Common;
using System.Data.OleDb;
using System.Drawing;
using System.Windows.Forms;
using MySql.Data.MySqlClient;

namespace SERIALPORT;

public class Importexcel : Form
{
	private MySqlConnection conn;

	private MySqlCommand cmd;

	private MySqlDataAdapter adapter = new MySqlDataAdapter();

	private string str => QLKhamsuckhoe.AppConfig.MySqlConnectionString;

	private DataTable dtDanhMucGoc = new DataTable();

	private bool dangXuLy = false;

	private IContainer components = null;

	private Button button1;

	private TextBox txtpath;

	private DataGridView dgvimport;

	private OpenFileDialog openFileDialog1;

	private Button btnload;

	private ComboBox cbmaxn;

	private Label label7;

	private DataGridView dgvchidinh;

	private DataGridViewTextBoxColumn STT;

	private DataGridViewTextBoxColumn Maxn;

	private DataGridViewTextBoxColumn tenxn;

	private DataGridViewTextBoxColumn gia;

	private ComboBox cbnhomxn;

	private Label label1;

	public Importexcel()
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_000b: Expected Obj, but got Unknown
		//IL_0045: Unknown result type (might be due to invalid IL or missing references)
		//IL_004f: Expected Obj, but got Unknown
		InitializeComponent();
		conn = new MySqlConnection(str);
	}

	private void button1_Click(object sender, EventArgs e)
	{
		OpenFileDialog openFileDialog = new OpenFileDialog();
		if (openFileDialog.ShowDialog() != DialogResult.OK)
		{
			return;
		}
		txtpath.Text = openFileDialog.FileName;
		string connectionString = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + txtpath.Text + " ; Extended Properties=\"Excel 8.0;HDR=Yes;\";";
		OleDbConnection selectConnection = new OleDbConnection(connectionString);
		try
		{
			OleDbDataAdapter oleDbDataAdapter = new OleDbDataAdapter("SELECT * FROM [Sheet1$]", selectConnection);
			DataTable dataTable = new DataTable();
			dataTable.Clear();
			oleDbDataAdapter.Fill(dataTable);
			dgvimport.DataSource = dataTable;
		}
		catch
		{
			try
			{
				OleDbDataAdapter oleDbDataAdapter2 = new OleDbDataAdapter("SELECT * FROM [DATA$]", selectConnection);
				DataTable dataTable2 = new DataTable();
				dataTable2.Clear();
				oleDbDataAdapter2.Fill(dataTable2);
				dgvimport.DataSource = dataTable2;
			}
			catch (Exception ex)
			{
				MessageBox.Show(ex.Message);
			}
		}
	}

	private void btnload_Click(object sender, EventArgs e)
	{
		//IL_0125: Unknown result type (might be due to invalid IL or missing references)
		//IL_012c: Expected Obj, but got Unknown
		if (dgvimport.Rows.Count == 0 || dtDanhMucGoc == null)
		{
			return;
		}
		try
		{
			if (((DbConnection)(object)conn).State == ConnectionState.Closed)
			{
				((DbConnection)(object)conn).Open();
			}
			string text = DateTime.Now.ToString("ddMMyy");
			string ngay = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
			int num = 0;
			for (int i = 0; i < dgvimport.Rows.Count; i++)
			{
				DataGridViewRow dataGridViewRow = dgvimport.Rows[i];
				if (dataGridViewRow.IsNewRow || dataGridViewRow.Cells.Count < 7)
				{
					continue;
				}
				string text2 = (dataGridViewRow.Cells[0].Value ?? "").ToString().Trim();
				if (string.IsNullOrEmpty(text2))
				{
					continue;
				}
				string text3 = text + "-" + text2;
				MySqlTransaction val = conn.BeginTransaction();
				try
				{
					string text4 = "SELECT COUNT(*) FROM `dangky` WHERE `STT` = @stt";
					MySqlCommand val2 = new MySqlCommand(text4, conn, val);
					try
					{
						val2.Parameters.AddWithValue("@stt", (object)text3);
						if (Convert.ToInt32(((DbCommand)(object)val2).ExecuteScalar()) > 0)
						{
							((DbTransaction)(object)val).Rollback();
							continue;
						}
					}
					finally
					{
						((IDisposable)val2)?.Dispose();
					}
					LuuHanhChinh_CaiTien(dataGridViewRow, text3, ngay, val);
					HashSet<string> hashSet = new HashSet<string>();
					foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
					{
						if (item.Cells[1].Value != null)
						{
							string text5 = item.Cells[1].Value.ToString().Trim();
							hashSet.Add(text5);
							DataRow[] array = dtDanhMucGoc.Select("PROFILE = '" + text5 + "' AND MaXN <> '" + text5 + "'");
							DataRow[] array2 = array;
							foreach (DataRow dataRow in array2)
							{
								hashSet.Add(dataRow["MaXN"].ToString().Trim());
							}
						}
					}
					foreach (string item2 in hashSet)
					{
						LuuDongKetQua_CaiTien(text3, item2, val);
					}
					((DbTransaction)(object)val).Commit();
					num++;
				}
				catch
				{
					((DbTransaction)(object)val).Rollback();
				}
				finally
				{
					((IDisposable)val)?.Dispose();
				}
			}
			MessageBox.Show("Đã nạp thành công " + num + " bệnh nhân!", "Thành công");
			Close();
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi hệ thống: " + ex.Message);
		}
		finally
		{
			if (((DbConnection)(object)conn).State == ConnectionState.Open)
			{
				((DbConnection)(object)conn).Close();
			}
		}
	}

	private void LuuHanhChinh_CaiTien(DataGridViewRow rExcel, string id, string ngay, MySqlTransaction tr)
	{
		//IL_0010: Unknown result type (might be due to invalid IL or missing references)
		//IL_0016: Expected Obj, but got Unknown
		string text = "INSERT INTO `dangky` (`STT`, `hoten`, `namsinh`, `diachi`, `CCCD`, `Donvi`, `gioitinh`, `Ngaylam`) \r\n                   VALUES (@stt, @ten, @ns, @dc, @cccd, @dv, @gioi, @ngay)";
		MySqlCommand val = new MySqlCommand(text, conn, tr);
		try
		{
			string text2 = (rExcel.Cells[4].Value ?? "").ToString().Trim();
			string text3;
			if (text2 == "1")
			{
				text3 = "Nam";
			}
			else
			{
				text3 = ((text2 == "2") ? "Nữ" : text2);
			}
			val.Parameters.AddWithValue("@stt", (object)id);
			val.Parameters.AddWithValue("@ten", (object)(rExcel.Cells[1].Value ?? "").ToString().Trim());
			val.Parameters.AddWithValue("@ns", (object)(rExcel.Cells[2].Value ?? "").ToString().Trim());
			val.Parameters.AddWithValue("@dc", (object)(rExcel.Cells[3].Value ?? "").ToString().Trim());
			val.Parameters.AddWithValue("@cccd", (object)(rExcel.Cells[5].Value ?? "").ToString().Trim());
			val.Parameters.AddWithValue("@dv", (object)(rExcel.Cells[6].Value ?? "").ToString().Trim());
			val.Parameters.AddWithValue("@gioi", (object)text3);
			val.Parameters.AddWithValue("@ngay", (object)ngay);
			((DbCommand)(object)val).ExecuteNonQuery();
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void LuuDongKetQua_CaiTien(string id, string ma, MySqlTransaction tr)
	{
		//IL_000f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0015: Expected Obj, but got Unknown
		string text = "INSERT IGNORE INTO `KETQUA` (`STT`, `MAXN`, `GIATRI`, `Thoigian`) VALUES (@stt, @maxn, '', @ngay)";
		MySqlCommand val = new MySqlCommand(text, conn, tr);
		try
		{
			val.Parameters.AddWithValue("@stt", (object)id);
			val.Parameters.AddWithValue("@maxn", (object)ma);
			val.Parameters.AddWithValue("@ngay", (object)DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
			((DbCommand)(object)val).ExecuteNonQuery();
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void AddParamToSql(ref string fields, ref string values, List<object> pars, string colName)
	{
		if (!string.IsNullOrEmpty(colName) && !fields.Contains("[" + colName + "]"))
		{
			fields = fields + ", [" + colName + "]";
			values += ", ?";
			pars.Add("-");
		}
	}

	private void Importexcel_Load(object sender, EventArgs e)
	{
		LoadComboBoxDanhMuc();
		Loadnhomxn();
		cbmaxn.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
		cbmaxn.AutoCompleteSource = AutoCompleteSource.ListItems;
		if (!dgvchidinh.Columns.Contains("btnXoa"))
		{
			DataGridViewButtonColumn dataGridViewButtonColumn = new DataGridViewButtonColumn();
			dataGridViewButtonColumn.Name = "btnXoa";
			dataGridViewButtonColumn.HeaderText = "Xóa";
			dataGridViewButtonColumn.Text = "✘";
			dataGridViewButtonColumn.UseColumnTextForButtonValue = true;
			dataGridViewButtonColumn.Width = 40;
			dgvchidinh.Columns.Add(dataGridViewButtonColumn);
		}
	}

	private void Loadnhomxn()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT * FROM `nhomxn` ORDER BY `STT` + 0 ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dataTable);
			cbnhomxn.DataSource = dataTable;
			cbnhomxn.DisplayMember = "TENNHOM";
			cbnhomxn.ValueMember = "TENNHOM";
			cbnhomxn.SelectedIndex = -1;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi Load Danh Mục: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void LoadComboBoxDanhMuc()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_0038: Unknown result type (might be due to invalid IL or missing references)
		//IL_003e: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT * FROM `DANHMUC` Where `Nhom` like'%" + cbnhomxn.Text.Trim() + "%' ORDER BY CAST(`STT` AS UNSIGNED) ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			dtDanhMucGoc = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dtDanhMucGoc);
			if (!dtDanhMucGoc.Columns.Contains("HienThiGộp"))
			{
				dtDanhMucGoc.Columns.Add("HienThiGộp", typeof(string), "MaXN + ': -> ' + TenHienThi");
			}
			DataView dataView = new DataView(dtDanhMucGoc);
			dataView.RowFilter = "ISNULL(PROFILE, '') = '' OR PROFILE = MaXN";
			cbmaxn.SelectedIndexChanged -= cbmaxn_SelectedIndexChanged;
			cbmaxn.DataSource = dataView;
			cbmaxn.DisplayMember = "HienThiGộp";
			cbmaxn.ValueMember = "MaXN";
			cbmaxn.SelectedIndex = -1;
			cbmaxn.SelectedIndexChanged += cbmaxn_SelectedIndexChanged;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi Load Danh Mục: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void Importexcel_FormClosed(object sender, FormClosedEventArgs e)
	{
		conn.Dispose();
		((DbConnection)(object)conn).Close();
	}

	private void ThucHienThemXetNghiem()
	{
		if (dangXuLy || cbmaxn.SelectedValue == null || string.IsNullOrEmpty(cbmaxn.SelectedValue.ToString()))
		{
			return;
		}
		try
		{
			dangXuLy = true;
			string text = cbmaxn.SelectedValue.ToString();
			DataRow[] array = dtDanhMucGoc.Select("MaXN = '" + text + "'");
			if (array.Length == 0)
			{
				return;
			}
			bool flag = false;
			foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
			{
				if (item.Cells[1].Value != null && item.Cells[1].Value.ToString() == text)
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				DataRow dataRow = array[0];
				int num = dgvchidinh.Rows.Count + 1;
				dgvchidinh.Rows.Add(num, text, dataRow["TenHienThi"].ToString(), dataRow["Gia"].ToString());
				BeginInvoke((MethodInvoker)(() =>
				{
					cbmaxn.SelectAll();
					cbmaxn.Focus();
				}));
			}
			else
			{
				MessageBox.Show("Mã xét nghiệm này đã được chọn!");
			}
		}
		catch (Exception)
		{
		}
		finally
		{
			Timer t = new Timer();
			t.Interval = 300;
			t.Tick += (object s, EventArgs e) =>
			{
				dangXuLy = false;
				t.Stop();
			};
			t.Start();
		}
	}

	private void cbmaxn_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			e.SuppressKeyPress = true;
			ThucHienThemXetNghiem();
			cbmaxn.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
			cbmaxn.AutoCompleteSource = AutoCompleteSource.ListItems;
		}
	}

	private void cbmaxn_SelectedIndexChanged(object sender, EventArgs e)
	{
		if (cbmaxn.Focused && cbmaxn.SelectedIndex != -1 && cbmaxn.Focused)
		{
			ThucHienThemXetNghiem();
		}
	}

	private void cbnhomxn_SelectedIndexChanged(object sender, EventArgs e)
	{
		LoadComboBoxDanhMuc();
	}

	private void dgvchidinh_CellContentClick(object sender, DataGridViewCellEventArgs e)
	{
		if (e.RowIndex >= 0 && dgvchidinh.Columns[e.ColumnIndex].Name == "btnXoa")
		{
			dgvchidinh.Rows.RemoveAt(e.RowIndex);
			CapNhatLaiSTT();
		}
	}

	private void CapNhatLaiSTT()
	{
		for (int i = 0; i < dgvchidinh.Rows.Count; i++)
		{
			dgvchidinh.Rows[i].Cells[0].Value = i + 1;
		}
	}

	private void dgvchidinh_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Delete && dgvchidinh.CurrentRow != null)
		{
			dgvchidinh.Rows.RemoveAt(dgvchidinh.CurrentRow.Index);
			CapNhatLaiSTT();
		}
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
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
		this.button1 = new System.Windows.Forms.Button();
		this.txtpath = new System.Windows.Forms.TextBox();
		this.dgvimport = new System.Windows.Forms.DataGridView();
		this.openFileDialog1 = new System.Windows.Forms.OpenFileDialog();
		this.btnload = new System.Windows.Forms.Button();
		this.cbmaxn = new System.Windows.Forms.ComboBox();
		this.label7 = new System.Windows.Forms.Label();
		this.dgvchidinh = new System.Windows.Forms.DataGridView();
		this.STT = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Maxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tenxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.gia = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.cbnhomxn = new System.Windows.Forms.ComboBox();
		this.label1 = new System.Windows.Forms.Label();
		((System.ComponentModel.ISupportInitialize)this.dgvimport).BeginInit();
		((System.ComponentModel.ISupportInitialize)this.dgvchidinh).BeginInit();
		base.SuspendLayout();
		this.button1.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.button1.Location = new System.Drawing.Point(274, 26);
		this.button1.Name = "button1";
		this.button1.Size = new System.Drawing.Size(72, 33);
		this.button1.TabIndex = 0;
		this.button1.Text = "Chọn File";
		this.button1.UseVisualStyleBackColor = true;
		this.button1.Click += new System.EventHandler(this.button1_Click);
		this.txtpath.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtpath.Location = new System.Drawing.Point(23, 30);
		this.txtpath.Name = "txtpath";
		this.txtpath.Size = new System.Drawing.Size(245, 25);
		this.txtpath.TabIndex = 1;
		this.dgvimport.AllowUserToAddRows = false;
		this.dgvimport.AllowUserToDeleteRows = false;
		dataGridViewCellStyle.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvimport.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle;
		this.dgvimport.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Window;
		dataGridViewCellStyle2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.ControlText;
		dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
		this.dgvimport.DefaultCellStyle = dataGridViewCellStyle2;
		this.dgvimport.Location = new System.Drawing.Point(23, 65);
		this.dgvimport.Name = "dgvimport";
		this.dgvimport.RowHeadersVisible = false;
		this.dgvimport.Size = new System.Drawing.Size(323, 458);
		this.dgvimport.TabIndex = 2;
		this.openFileDialog1.FileName = "openFileDialog1";
		this.btnload.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btnload.Location = new System.Drawing.Point(288, 529);
		this.btnload.Name = "btnload";
		this.btnload.Size = new System.Drawing.Size(149, 32);
		this.btnload.TabIndex = 3;
		this.btnload.Text = "Lưu DS và chỉ định";
		this.btnload.UseVisualStyleBackColor = true;
		this.btnload.Click += new System.EventHandler(this.btnload_Click);
		this.cbmaxn.AutoCompleteMode = System.Windows.Forms.AutoCompleteMode.SuggestAppend;
		this.cbmaxn.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.ListItems;
		this.cbmaxn.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.cbmaxn.FormattingEnabled = true;
		this.cbmaxn.Location = new System.Drawing.Point(433, 50);
		this.cbmaxn.Name = "cbmaxn";
		this.cbmaxn.Size = new System.Drawing.Size(406, 27);
		this.cbmaxn.TabIndex = 14;
		this.cbmaxn.SelectedIndexChanged += new System.EventHandler(this.cbmaxn_SelectedIndexChanged);
		this.cbmaxn.KeyDown += new System.Windows.Forms.KeyEventHandler(this.cbmaxn_KeyDown);
		this.label7.AutoSize = true;
		this.label7.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label7.Location = new System.Drawing.Point(358, 53);
		this.label7.Name = "label7";
		this.label7.Size = new System.Drawing.Size(69, 19);
		this.label7.TabIndex = 15;
		this.label7.Text = "Chọn XN";
		this.dgvchidinh.AllowUserToAddRows = false;
		dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle3.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle3.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle3.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle3.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle3.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle3.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvchidinh.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle3;
		this.dgvchidinh.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvchidinh.Columns.AddRange(this.STT, this.Maxn, this.tenxn, this.gia);
		dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Window;
		dataGridViewCellStyle4.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.ControlText;
		dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
		this.dgvchidinh.DefaultCellStyle = dataGridViewCellStyle4;
		this.dgvchidinh.Location = new System.Drawing.Point(352, 85);
		this.dgvchidinh.Name = "dgvchidinh";
		this.dgvchidinh.RowHeadersVisible = false;
		this.dgvchidinh.Size = new System.Drawing.Size(487, 438);
		this.dgvchidinh.TabIndex = 16;
		this.dgvchidinh.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvchidinh_CellContentClick);
		this.dgvchidinh.KeyDown += new System.Windows.Forms.KeyEventHandler(this.dgvchidinh_KeyDown);
		this.STT.HeaderText = "STT";
		this.STT.Name = "STT";
		this.STT.Width = 40;
		dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		this.Maxn.DefaultCellStyle = dataGridViewCellStyle5;
		this.Maxn.HeaderText = "Mã XN";
		this.Maxn.Name = "Maxn";
		this.Maxn.Width = 80;
		this.tenxn.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
		dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		this.tenxn.DefaultCellStyle = dataGridViewCellStyle6;
		this.tenxn.HeaderText = "Tên Xét nghiệm";
		this.tenxn.Name = "tenxn";
		dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
		this.gia.DefaultCellStyle = dataGridViewCellStyle7;
		this.gia.HeaderText = "Giá tiền";
		this.gia.Name = "gia";
		this.gia.Visible = false;
		this.cbnhomxn.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.cbnhomxn.FormattingEnabled = true;
		this.cbnhomxn.Location = new System.Drawing.Point(433, 12);
		this.cbnhomxn.Name = "cbnhomxn";
		this.cbnhomxn.Size = new System.Drawing.Size(155, 27);
		this.cbnhomxn.TabIndex = 17;
		this.cbnhomxn.SelectedIndexChanged += new System.EventHandler(this.cbnhomxn_SelectedIndexChanged);
		this.label1.AutoSize = true;
		this.label1.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label1.Location = new System.Drawing.Point(373, 19);
		this.label1.Name = "label1";
		this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
		this.label1.Size = new System.Drawing.Size(47, 19);
		this.label1.TabIndex = 18;
		this.label1.Text = "Nhóm";
		base.AutoScaleDimensions = new System.Drawing.SizeF(6f, 13f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
		base.ClientSize = new System.Drawing.Size(851, 563);
		base.Controls.Add(this.label1);
		base.Controls.Add(this.cbnhomxn);
		base.Controls.Add(this.dgvchidinh);
		base.Controls.Add(this.cbmaxn);
		base.Controls.Add(this.label7);
		base.Controls.Add(this.btnload);
		base.Controls.Add(this.dgvimport);
		base.Controls.Add(this.txtpath);
		base.Controls.Add(this.button1);
		base.Name = "Importexcel";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
		this.Text = "Importexcel";
		base.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.Importexcel_FormClosed);
		base.Load += new System.EventHandler(this.Importexcel_Load);
		((System.ComponentModel.ISupportInitialize)this.dgvimport).EndInit();
		((System.ComponentModel.ISupportInitialize)this.dgvchidinh).EndInit();
		base.ResumeLayout(false);
		base.PerformLayout();
	}
}
