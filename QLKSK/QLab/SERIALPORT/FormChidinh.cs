#define DEBUG
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.Common;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Drawing.Text;
using System.Windows.Forms;
using MySql.Data.MySqlClient;
using ZXing;
using ZXing.Common;

namespace SERIALPORT;

public class FormChidinh : Form
{
	private MySqlConnection conn = new MySqlConnection();

	private MySqlDataAdapter adapter = new MySqlDataAdapter();

	private string str => QLKhamsuckhoe.AppConfig.MySqlConnectionString;

	private DataTable dtDanhMucGoc;

	private string hoTenNguoiDung;

	private IContainer components = null;

	private TextBox txtid;

	private TextBox txtnamsinh;

	private TextBox txtname;

	private TextBox txtdiachi;

	private TextBox txtbacsi;

	private Label label1;

	private Label label2;

	private Label label3;

	private Label label4;

	private Label label5;

	private Label label6;

	private ComboBox cbgioi;

	private ComboBox cbmaxn;

	private Label label7;

	private DataGridView dgvchidinh;

	private GroupBox groupBox1;

	private Label label8;

	private TextBox txttongtien;

	private Button btnluu;

	private Button btnxoa;

	private Button btnthemexcel;

	private GroupBox groupBox2;

	private DateTimePicker dttu;

	private Label label10;

	private Label label9;

	private TextBox txtTimKiem;

	private Label label12;

	private TextBox txtchandoan;

	private GroupBox groupBox3;

	private TextBox txtPhone;

	private Label label11;

	private TextBox txtcccd;

	private Label label13;

	private ComboBox cbnhomxn;

	private Label label14;

	private PictureBox picBarcode;

	private PrintDocument printDocument1;

	private Button btnPrint;

	private DataGridViewTextBoxColumn STT;

	private DataGridViewTextBoxColumn Maxn;

	private DataGridViewTextBoxColumn tenxn;

	private DataGridViewTextBoxColumn gia;

	public FormChidinh(string nguoidung)
	{
		//IL_0001: Unknown result type (might be due to invalid IL or missing references)
		//IL_000b: Expected Obj, but got Unknown
		//IL_000c: Unknown result type (might be due to invalid IL or missing references)
		//IL_0016: Expected Obj, but got Unknown
		//IL_003e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0048: Expected Obj, but got Unknown
		InitializeComponent();
		conn = new MySqlConnection(str);
		hoTenNguoiDung = nguoidung;
	}

	private void FormChidinh_Load(object sender, EventArgs e)
	{
		DataGridViewButtonColumn dataGridViewButtonColumn = new DataGridViewButtonColumn();
		dataGridViewButtonColumn.Name = "btnXoa";
		dataGridViewButtonColumn.HeaderText = "Xóa";
		dataGridViewButtonColumn.Text = "Xoá";
		dataGridViewButtonColumn.DefaultCellStyle.ForeColor = Color.Red;
		dataGridViewButtonColumn.UseColumnTextForButtonValue = true;
		dataGridViewButtonColumn.Width = 70;
		dgvchidinh.Columns.Add(dataGridViewButtonColumn);
		dgvchidinh.DefaultCellStyle.Font = new Font("Times New Roman", 12f, FontStyle.Regular);
		LoadComboBoxDanhMuc();
		Loadnhomxn();
		cbmaxn.KeyDown += cb_KeyDown;
		txtid.ReadOnly = true;
	}

	public Bitmap CreateLabel(string sideText, string header, string subHeader, string content)
	{
		//IL_0010: Unknown result type (might be due to invalid IL or missing references)
		//IL_0015: Unknown result type (might be due to invalid IL or missing references)
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_001f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Unknown result type (might be due to invalid IL or missing references)
		//IL_002d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0039: Unknown result type (might be due to invalid IL or missing references)
		//IL_0042: Unknown result type (might be due to invalid IL or missing references)
		//IL_004f: Expected Obj, but got Unknown
		//IL_0051: Expected Obj, but got Unknown
		int num = 400;
		int num2 = 200;
		int num3 = 50;
		BarcodeWriter val = new BarcodeWriter
		{
			Format = (BarcodeFormat)16,
			Options = new EncodingOptions
			{
				Height = 80,
				Width = 200,
				Margin = 15,
				PureBarcode = true
			}
		};
		Bitmap bitmap = ((BarcodeWriter<Bitmap>)(object)val).Write(content);
		Bitmap bitmap2 = new Bitmap(num, num2);
		bitmap2.SetResolution(203f, 203f);
		using (Graphics graphics = Graphics.FromImage(bitmap2))
		{
			graphics.Clear(Color.White);
			graphics.InterpolationMode = InterpolationMode.NearestNeighbor;
			graphics.SmoothingMode = SmoothingMode.HighQuality;
			graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
			graphics.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
			GraphicsState gstate = graphics.Save();
			graphics.TranslateTransform(10f, 160f);
			graphics.RotateTransform(-90f);
			using (Font font = new Font("Times New Roman", 20f, FontStyle.Bold))
			{
				graphics.DrawString(sideText, font, Brushes.Black, 0f, 0f);
			}
			graphics.Restore(gstate);
			int num4 = num3 + 5;
			int num5 = num;
			Font font2 = new Font("Times New Roman", 8f, FontStyle.Bold);
			graphics.DrawString(header, font2, Brushes.Black, new RectangleF(10f, 10f, num5, 35f));
			Font font3 = new Font("Times New Roman", 9f, FontStyle.Regular);
			graphics.DrawString(subHeader, font3, Brushes.Black, new RectangleF(240f, 35f, num5, 30f));
			int num6 = num - num3;
			int num7 = 35 + (num6 - bitmap.Width) / 2;
			int num8 = 70;
			graphics.DrawImage(bitmap, num7, num8, bitmap.Width, bitmap.Height);
			Font font4 = new Font("Times New Roman", 12f, FontStyle.Bold);
			StringFormat format = new StringFormat
			{
				Alignment = StringAlignment.Center
			};
			graphics.DrawString(content, font4, Brushes.Black, new RectangleF(num4 - 50, 150f, num5, 40f), format);
		}
		return bitmap2;
	}

	private void pd_PrintPage(object sender, PrintPageEventArgs e)
	{
		if (picBarcode.Image != null)
		{
			e.Graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
			e.Graphics.SmoothingMode = SmoothingMode.HighQuality;
			e.Graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
			Image image = picBarcode.Image;
			int num = 200;
			e.Graphics.DrawImage(image, 0, 0, num, 100);
			int num2 = 5;
			e.Graphics.DrawImage(image, num + num2, 0, num, 100);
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
			string text = "SELECT * FROM `DANHMUC`Where `Nhom` like'%" + cbnhomxn.Text.Trim() + "%' ORDER BY CAST(`STT` AS UNSIGNED) ASC";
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
			cbmaxn.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
			cbmaxn.AutoCompleteSource = AutoCompleteSource.ListItems;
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

	private void cbmaxn_SelectedIndexChanged(object sender, EventArgs e)
	{
		//IL_018a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0191: Expected Obj, but got Unknown
		btnluu.Enabled = true;
		if (!cbmaxn.Focused || cbmaxn.SelectedIndex == -1)
		{
			return;
		}
		if (string.IsNullOrEmpty(txtid.Text))
		{
			MessageBox.Show("Vui lòng chọn bệnh nhân trước khi chỉ định!", "Thông báo");
			cbmaxn.SelectedIndex = -1;
			return;
		}
		string text = cbmaxn.SelectedValue.ToString();
		string sttBN = txtid.Text.Trim();
		try
		{
			foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
			{
				if (item.Cells[1].Value != null && item.Cells[1].Value.ToString() == text)
				{
					string text2 = $"Mã xét nghiệm {text} đã được chỉ định rồi!";
					MessageBox.Show(text2, "Thông báo trùng", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
					cbmaxn.SelectedIndex = -1;
					cbmaxn.Focus();
					return;
				}
			}
			DataRow[] array = dtDanhMucGoc.Select("MaXN = '" + text + "'");
			if (array.Length == 0)
			{
				return;
			}
			DataRow dataRow = array[0];
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				LuuDongKetQua(sttBN, text, val);
				DataRow[] array2 = dtDanhMucGoc.Select("PROFILE = '" + text + "' AND MaXN <> '" + text + "'");
				DataRow[] array3 = array2;
				foreach (DataRow dataRow2 in array3)
				{
					LuuDongKetQua(sttBN, dataRow2["MaXN"].ToString(), val);
				}
				int num = dgvchidinh.Rows.Count + 1;
				dgvchidinh.Rows.Add(num.ToString(), text, dataRow["TenHienThi"].ToString(), dataRow["Gia"].ToString());
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
			TinhTongTien();
			BeginInvoke((Action)(() =>
			{
				cbmaxn.SelectedIndex = -1;
			}));
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi khi chọn xét nghiệm: " + ex.Message);
		}
	}

	private void cb_KeyDown(object sender, KeyEventArgs e)
	{
		//IL_0158: Unknown result type (might be due to invalid IL or missing references)
		//IL_015f: Expected Obj, but got Unknown
		btnluu.Enabled = true;
		if (e.KeyCode != Keys.Return)
		{
			return;
		}
		if (string.IsNullOrEmpty(txtid.Text))
		{
			MessageBox.Show("Vui lòng chọn bệnh nhân trước khi chỉ định!", "Thông báo");
		}
		else
		{
			if (cbmaxn.SelectedValue == null)
			{
				return;
			}
			string text = cbmaxn.SelectedValue.ToString();
			string sttBN = txtid.Text.Trim();
			try
			{
				foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
				{
					if (item.Cells[1].Value != null && item.Cells[1].Value.ToString() == text)
					{
						cbmaxn.SelectedIndex = -1;
						cbmaxn.Focus();
						return;
					}
				}
				DataRow[] array = dtDanhMucGoc.Select("MaXN = '" + text + "'");
				if (array.Length != 0)
				{
					MySqlConnection val = new MySqlConnection(str);
					try
					{
						((DbConnection)(object)val).Open();
						DataRow dataRow = array[0];
						int num = dgvchidinh.Rows.Count + 1;
						dgvchidinh.Rows.Add(num.ToString(), text, dataRow["TenHienThi"].ToString(), dataRow["Gia"].ToString());
						LuuDongKetQua(sttBN, text, val);
						DataRow[] array2 = dtDanhMucGoc.Select("PROFILE = '" + text + "' AND MaXN <> '" + text + "'");
						DataRow[] array3 = array2;
						foreach (DataRow dataRow2 in array3)
						{
							string maXN = dataRow2["MaXN"].ToString();
							LuuDongKetQua(sttBN, maXN, val);
						}
					}
					finally
					{
						((IDisposable)val)?.Dispose();
					}
					TinhTongTien();
					cbmaxn.SelectedIndex = -1;
					cbmaxn.Focus();
				}
			}
			catch (Exception ex)
			{
				MessageBox.Show("Lỗi cập nhật chỉ định MariaDB: " + ex.Message);
			}
			e.SuppressKeyPress = true;
		}
	}

	private void LuuDongKetQua(string sttBN, string maXN, MySqlConnection conn)
	{
		//IL_0009: Unknown result type (might be due to invalid IL or missing references)
		//IL_000f: Expected Obj, but got Unknown
		string text = "INSERT INTO `KETQUA` (`STT`, `MAXN`, `GIATRI`, `Thoigian`) \r\n                   VALUES (@stt, @maxn, @gt, @ngay) \r\n                   ON DUPLICATE KEY UPDATE `MAXN` = `MAXN` ";
		MySqlCommand val = new MySqlCommand(text, conn);
		try
		{
			val.Parameters.AddWithValue("@stt", (object)sttBN);
			val.Parameters.AddWithValue("@maxn", (object)maXN);
			val.Parameters.AddWithValue("@gt", (object)"");
			val.Parameters.AddWithValue("@ngay", (object)DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
			((DbCommand)(object)val).ExecuteNonQuery();
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private string TaoIDMoi()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_0050: Unknown result type (might be due to invalid IL or missing references)
		//IL_0057: Expected Obj, but got Unknown
		//IL_00e6: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ed: Expected Obj, but got Unknown
		//IL_0091: Unknown result type (might be due to invalid IL or missing references)
		//IL_0098: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			MySqlTransaction val2 = val.BeginTransaction();
			try
			{
				string text = DateTime.Now.ToString("MMyy");
				string text2 = DateTime.Now.ToString("ddMMyy");
				string text3 = "SELECT SoHienTai\r\nFROM stt_id\r\nWHERE ThangNam=@ThangNam\r\nFOR UPDATE";
				MySqlCommand val3 = new MySqlCommand(text3, val, val2);
				val3.Parameters.AddWithValue("@ThangNam", (object)text);
				object obj = ((DbCommand)(object)val3).ExecuteScalar();
				int num;
				if (obj == null)
				{
					num = 900001;
					text3 = "INSERT INTO stt_id(ThangNam,SoHienTai)\r\nVALUES(@ThangNam,@So)";
					val3 = new MySqlCommand(text3, val, val2);
					val3.Parameters.AddWithValue("@ThangNam", (object)text);
					val3.Parameters.AddWithValue("@So", (object)num);
					((DbCommand)(object)val3).ExecuteNonQuery();
				}
				else
				{
					num = Convert.ToInt32(obj) + 1;
					text3 = "UPDATE stt_id\r\nSET SoHienTai=@So\r\nWHERE ThangNam=@ThangNam";
					val3 = new MySqlCommand(text3, val, val2);
					val3.Parameters.AddWithValue("@So", (object)num);
					val3.Parameters.AddWithValue("@ThangNam", (object)text);
					((DbCommand)(object)val3).ExecuteNonQuery();
				}
				((DbTransaction)(object)val2).Commit();
				return text2 + "-" + num.ToString("D6");
			}
			catch
			{
				((DbTransaction)(object)val2).Rollback();
				throw;
			}
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void btnluu_Click(object sender, EventArgs e)
	{
		btnluu.Enabled = false;
		SttService sttService = new SttService(str);
		txtid.Text = sttService.TaoSTTMoi();
		txtid.ReadOnly = true;
		txtname.Clear();
		txtnamsinh.Clear();
		txtdiachi.Clear();
		txtPhone.Clear();
		txtchandoan.Clear();
		txtbacsi.Clear();
		txttongtien.Clear();
		dgvchidinh.Rows.Clear();
		txtname.Focus();
		LuuID();
	}

	private void txtTimKiem_KeyDown(object sender, KeyEventArgs e)
	{
		//IL_005f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0066: Expected Obj, but got Unknown
		//IL_0082: Unknown result type (might be due to invalid IL or missing references)
		//IL_0089: Expected Obj, but got Unknown
		//IL_01f3: Unknown result type (might be due to invalid IL or missing references)
		//IL_01fa: Expected Obj, but got Unknown
		if (e.KeyCode != Keys.Return)
		{
			return;
		}
		string text = txtTimKiem.Text.Trim();
		string text2 = dttu.Value.ToString("ddMMyy") + "-" + text;
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			DataTable dataTable = new DataTable();
			string text3 = "SELECT * FROM dangky WHERE STT = @stt";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text3, val);
			try
			{
				val2.SelectCommand.Parameters.AddWithValue("@stt", (object)text2);
				((DbDataAdapter)(object)val2).Fill(dataTable);
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
			if (dataTable.Rows.Count > 0)
			{
				DataRow dataRow = dataTable.Rows[0];
				string text4 = dataRow["STT"].ToString();
				txtid.Text = text4;
				txtname.Text = dataRow["hoten"].ToString();
				txtnamsinh.Text = dataRow["namsinh"].ToString();
				cbgioi.Text = dataRow["gioitinh"].ToString();
				txtdiachi.Text = dataRow["diachi"].ToString();
				txtPhone.Text = dataRow["Phone"].ToString();
				txtbacsi.Text = dataRow["Bacsi"].ToString();
				txtchandoan.Text = dataRow["Chandoan"].ToString();
				dgvchidinh.Rows.Clear();
				DataTable dataTable2 = new DataTable();
				string text5 = "SELECT * FROM KETQUA \r\n                   WHERE STT = @stt \r\n                   AND (TrangThai <> 'DEL' OR TrangThai IS NULL)";
				MySqlDataAdapter val3 = new MySqlDataAdapter(text5, val);
				try
				{
					val3.SelectCommand.Parameters.AddWithValue("@stt", (object)text2);
					((DbDataAdapter)(object)val3).Fill(dataTable2);
				}
				finally
				{
					((IDisposable)val3)?.Dispose();
				}
				HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
				foreach (DataRow row in dataTable2.Rows)
				{
					hashSet.Add(row["MAXN"].ToString().Trim());
				}
				foreach (DataRow row2 in dtDanhMucGoc.Rows)
				{
					string text6 = row2["MaXN"].ToString().Trim();
					string text7 = row2["PROFILE"].ToString().Trim();
					if (string.IsNullOrEmpty(text7) || text6.Equals(text7, StringComparison.OrdinalIgnoreCase))
					{
						if (hashSet.Contains(text6))
						{
							AddRowToGrid(row2);
						}
						continue;
					}
					DataRow[] array = dtDanhMucGoc.Select("MaXN = '" + text7 + "'");
					if (array.Length != 0 && hashSet.Contains(text6) && !KiemTraMaTonTaiTrenGrid(text7))
					{
						AddRowToGrid(array[0]);
					}
				}
				TinhTongTien();
			}
			else
			{
				MessageBox.Show("Không tìm thấy bệnh nhân có ID: " + text2, "Thông báo");
				XoaTrangGiaoDien();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi tìm kiếm: " + ex.Message, "Lỗi");
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
		e.SuppressKeyPress = true;
	}

	private void AddRowToGrid(DataRow rDM)
	{
		int num = dgvchidinh.Rows.Count + 1;
		dgvchidinh.Rows.Add(num.ToString(), rDM["MaXN"].ToString(), rDM["TenHienThi"].ToString(), rDM["Gia"].ToString());
	}

	private bool KiemTraMaTonTaiTrenGrid(string maXN)
	{
		foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
		{
			if (item.Cells[1].Value != null && item.Cells[1].Value.ToString().Equals(maXN, StringComparison.OrdinalIgnoreCase))
			{
				return true;
			}
		}
		return false;
	}

	private void XoaTrangGiaoDien()
	{
		txtid.Clear();
		txtname.Clear();
		txtnamsinh.Clear();
		txtdiachi.Clear();
		txtchandoan.Clear();
		dgvchidinh.Rows.Clear();
	}

	private void dgvchidinh_CellContentClick(object sender, DataGridViewCellEventArgs e)
	{
		if (dgvchidinh.Columns[e.ColumnIndex].Name == "btnXoa" && e.RowIndex >= 0)
		{
			XoaChiDinhVaCon(hoTenNguoiDung);
		}
	}

	private void btnxoa_Click(object sender, EventArgs e)
	{
		if (!string.IsNullOrEmpty(txtid.Text) && MessageBox.Show("Bạn có chắc chắn muốn XÓA TOÀN BỘ hồ sơ bệnh nhân này không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation) == DialogResult.Yes)
		{
			XoaToanBo(hoTenNguoiDung);
			MessageBox.Show("Đã xóa !");
			XoaTrangCacTextBox();
			btnluu.Enabled = true;
		}
	}

	private void XoaTrangCacTextBox()
	{
		txtid.Clear();
		txtname.Clear();
		txtnamsinh.Clear();
		txtchandoan.Clear();
		txtbacsi.Clear();
		cbgioi.Text = "";
		txtdiachi.Clear();
		if (dgvchidinh != null)
		{
			dgvchidinh.Rows.Clear();
		}
	}

	private void XoaToanBo(string nguoiXoa)
	{
		//IL_0018: Unknown result type (might be due to invalid IL or missing references)
		//IL_001e: Expected Obj, but got Unknown
		//IL_0036: Unknown result type (might be due to invalid IL or missing references)
		//IL_003d: Expected Obj, but got Unknown
		//IL_0093: Unknown result type (might be due to invalid IL or missing references)
		//IL_009a: Expected Obj, but got Unknown
		//IL_00c0: Unknown result type (might be due to invalid IL or missing references)
		//IL_00c7: Expected Obj, but got Unknown
		string text = txtid.Text.Trim();
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			MySqlTransaction val2 = val.BeginTransaction();
			string text2 = "INSERT INTO BANGLUUVET(STT, HoTen, HanhDong, ChiTiet, NguoiXoa, NgayXoa) VALUES(@stt, @ten, 'XOA_CA_BN', 'Xóa toàn bộ hồ sơ', @user, NOW())";
			MySqlCommand val3 = new MySqlCommand(text2, val, val2);
			val3.Parameters.AddWithValue("@stt", (object)text);
			val3.Parameters.AddWithValue("@ten", (object)txtname.Text);
			val3.Parameters.AddWithValue("@user", (object)nguoiXoa);
			((DbCommand)(object)val3).ExecuteNonQuery();
			string text3 = "UPDATE KETQUA SET TrangThai='DEL' WHERE STT=@stt";
			MySqlCommand val4 = new MySqlCommand(text3, val, val2);
			val4.Parameters.AddWithValue("@stt", (object)text);
			((DbCommand)(object)val4).ExecuteNonQuery();
			string text4 = "DELETE FROM DANGKY WHERE STT=@stt";
			MySqlCommand val5 = new MySqlCommand(text4, val, val2);
			val5.Parameters.AddWithValue("@stt", (object)text);
			((DbCommand)(object)val5).ExecuteNonQuery();
			((DbTransaction)(object)val2).Commit();
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void txtid_Enter(object sender, EventArgs e)
	{
		txtid.BackColor = Color.Yellow;
	}

	private void LuuID()
	{
		//IL_0061: Unknown result type (might be due to invalid IL or missing references)
		//IL_0067: Expected Obj, but got Unknown
		//IL_007a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0081: Expected Obj, but got Unknown
		//IL_0385: Unknown result type (might be due to invalid IL or missing references)
		//IL_038c: Expected Obj, but got Unknown
		if (string.IsNullOrWhiteSpace(txtid.Text))
		{
			MessageBox.Show("Chưa nhập ID", "Thông báo");
			txtid.Focus();
			return;
		}
		txtid.BackColor = Color.White;
		string text = txtid.Text.Trim();
		string text2 = text;
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text3 = "SELECT COUNT(*) FROM `dangky` WHERE `STT` = @stt";
			MySqlCommand val2 = new MySqlCommand(text3, val);
			try
			{
				val2.Parameters.AddWithValue("@stt", (object)text2);
				int num = Convert.ToInt32(((DbCommand)(object)val2).ExecuteScalar());
				if (num > 0)
				{
					MessageBox.Show("ID [" + text2 + "] đã tồn tại!", "Trùng ID");
					txtid.Focus();
					return;
				}
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
			List<string> list = new List<string> { "`STT`", "`hoten`", "`namsinh`", "`diachi`", "`Phone`", "`gioitinh`", "`Chandoan`", "`Bacsi`", "`Ngaylam`" };
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("@stt", text2);
			dictionary.Add("@hoten", txtname.Text.Trim());
			dictionary.Add("@namsinh", txtnamsinh.Text.Trim());
			dictionary.Add("@diachi", txtdiachi.Text.Trim());
			dictionary.Add("@Phone", txtPhone.Text.Trim());
			dictionary.Add("@gioi", cbgioi.Text);
			dictionary.Add("@chandoan", txtchandoan.Text.Trim());
			dictionary.Add("@bacsi", txtbacsi.Text.Trim());
			dictionary.Add("@ngay", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
			int num2 = 0;
			foreach (DataGridViewRow item2 in (IEnumerable)dgvchidinh.Rows)
			{
				if (item2.Cells["MaXN"].Value == null)
				{
					continue;
				}
				string text4 = item2.Cells["MaXN"].Value.ToString().Trim();
				if (!string.IsNullOrEmpty(text4))
				{
					string item = "`" + text4 + "`";
					if (!list.Contains(item))
					{
						list.Add(item);
						string key = "@col" + num2;
						dictionary.Add(key, " ");
						num2++;
					}
				}
			}
			string text5 = string.Format("INSERT INTO `dangky` ({0}) VALUES ({1})", string.Join(", ", list), string.Join(", ", dictionary.Keys));
			MySqlCommand val3 = new MySqlCommand(text5, val);
			try
			{
				foreach (KeyValuePair<string, object> item3 in dictionary)
				{
					val3.Parameters.AddWithValue(item3.Key, item3.Value);
				}
				((DbCommand)(object)val3).ExecuteNonQuery();
			}
			finally
			{
				((IDisposable)val3)?.Dispose();
			}
			txtid.ReadOnly = true;
			txtname.Focus();
			txtid.BackColor = Color.White;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi lưu MariaDB: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void txtid_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			LuuID();
		}
	}

	private void txtHanhChinh_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			LuuHanhChinhTuDong(sender);
			SendKeys.Send("{TAB}");
			e.SuppressKeyPress = true;
		}
	}

	private void txtHanhChinh_Leave(object sender, EventArgs e)
	{
		TinhNamSinh();
		LuuHanhChinhTuDong(sender);
	}

	private void TinhNamSinh()
	{
		string text = txtnamsinh.Text.Trim();
		if (!string.IsNullOrEmpty(text) && text.Length < 4 && !text.Contains("/") && int.TryParse(text, out var result))
		{
			int year = DateTime.Now.Year;
			int num = year - result;
			txtnamsinh.Text = num.ToString();
		}
	}

	private void LuuHanhChinhTuDong(object sender)
	{
		if (!string.IsNullOrEmpty(txtid.Text))
		{
			Control control = (Control)sender;
			string text = "";
			if (control.Name == "txtname")
			{
				text = "Hoten";
			}
			else if (control.Name == "txtnamsinh")
			{
				text = "Namsinh";
			}
			else if (control.Name == "txtdiachi")
			{
				text = "Diachi";
			}
			else if (control.Name == "txtPhone")
			{
				text = "Phone";
			}
			else if (control.Name == "cbgioi")
			{
				text = "Gioitinh";
			}
			else if (control.Name == "txtchandoan")
			{
				text = "Chandoan";
			}
			else if (control.Name == "txtbacsi")
			{
				text = "Bacsi";
			}
			else if (control.Name == "txtcccd")
			{
				text = "CCCD";
			}
			if (!string.IsNullOrEmpty(text))
			{
				CapNhatTrucTiep(text, control.Text);
				control.BackColor = Color.White;
			}
		}
	}

	private void CapNhatTrucTiep(string field, string value)
	{
		//IL_0032: Unknown result type (might be due to invalid IL or missing references)
		//IL_0038: Expected Obj, but got Unknown
		//IL_004e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0055: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtid.Text))
		{
			return;
		}
		string text = txtid.Text.Trim();
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text2 = $"UPDATE `dangky` SET `{field}` = @val WHERE `STT` = @id";
				MySqlCommand val2 = new MySqlCommand(text2, val);
				try
				{
					val2.Parameters.AddWithValue("@val", (object)value);
					val2.Parameters.AddWithValue("@id", (object)text);
					((DbCommand)(object)val2).ExecuteNonQuery();
				}
				finally
				{
					((IDisposable)val2)?.Dispose();
				}
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			Debug.WriteLine("Lỗi lưu trực tiếp: " + ex.Message);
		}
	}

	private void ThemVaoKetQua(string maXN, MySqlConnection conn)
	{
		//IL_001c: Unknown result type (might be due to invalid IL or missing references)
		//IL_0023: Expected Obj, but got Unknown
		//IL_007c: Unknown result type (might be due to invalid IL or missing references)
		//IL_0083: Expected Obj, but got Unknown
		string text = txtid.Text.Trim();
		string text2 = text;
		string text3 = "SELECT COUNT(*) FROM `KETQUA` WHERE `STT` = @stt AND `MAXN` = @maxn";
		MySqlCommand val = new MySqlCommand(text3, conn);
		try
		{
			val.Parameters.AddWithValue("@stt", (object)text2);
			val.Parameters.AddWithValue("@maxn", (object)maXN);
			if (Convert.ToInt32(((DbCommand)(object)val).ExecuteScalar()) > 0)
			{
				return;
			}
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
		string text4 = "INSERT INTO `KETQUA` (`STT`, `MAXN`, `GIATRI`, `TRANGTHAI`, `THOIGIAN`) VALUES (@stt, @maxn, ' ', 'CHỜ KQ', @thoigian)";
		MySqlCommand val2 = new MySqlCommand(text4, conn);
		try
		{
			val2.Parameters.AddWithValue("@stt", (object)text2);
			val2.Parameters.AddWithValue("@maxn", (object)maXN);
			val2.Parameters.AddWithValue("@thoigian", (object)DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
			((DbCommand)(object)val2).ExecuteNonQuery();
		}
		finally
		{
			((IDisposable)val2)?.Dispose();
		}
	}

	private void cbgioi_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return && !string.IsNullOrEmpty(txtid.Text))
		{
			string value = cbgioi.Text.Trim();
			CapNhatTrucTiep("gioitinh", value);
			SendKeys.Send("{TAB}");
			e.SuppressKeyPress = true;
		}
	}

	private void txtname_Enter(object sender, EventArgs e)
	{
		txtname.BackColor = Color.Yellow;
	}

	private void ControlHanhChinh_Leave(object sender, EventArgs e)
	{
		if (!string.IsNullOrEmpty(txtid.Text))
		{
			Control control = (Control)sender;
			string text = ((control.Tag != null) ? control.Tag.ToString() : "");
			if (!string.IsNullOrEmpty(text))
			{
				CapNhatTrucTiep(text, control.Text);
				control.BackColor = Color.White;
			}
		}
	}

	private void txtnamsinh_Enter(object sender, EventArgs e)
	{
		txtnamsinh.BackColor = Color.Yellow;
	}

	private void txtdiachi_Enter(object sender, EventArgs e)
	{
		txtdiachi.BackColor = Color.Yellow;
	}

	private void txtbacsi_Enter(object sender, EventArgs e)
	{
		txtbacsi.BackColor = Color.Yellow;
	}

	private void TinhTongTien()
	{
		double num = 0.0;
		foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
		{
			if (item.Cells[3].Value != null && item.Cells[3].Value.ToString() != "")
			{
				num += Convert.ToDouble(item.Cells[3].Value);
			}
		}
		txttongtien.Text = num.ToString("N0") + ".000 VNĐ";
	}

	private void txtchandoan_Enter(object sender, EventArgs e)
	{
		txtchandoan.BackColor = Color.Yellow;
	}

	private void XoaChiDinhVaCon(string nguoiXoa)
	{
		//IL_009a: Unknown result type (might be due to invalid IL or missing references)
		//IL_00a1: Expected Obj, but got Unknown
		//IL_011a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0121: Expected Obj, but got Unknown
		//IL_018d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0194: Expected Obj, but got Unknown
		if (dgvchidinh.CurrentRow == null || string.IsNullOrEmpty(txtid.Text))
		{
			return;
		}
		string text = dgvchidinh.CurrentRow.Cells[1].Value.ToString();
		string text2 = txtid.Text.Trim();
		string text3 = txtname.Text;
		string text4 = $"Hủy chỉ định [{text}] và các xét nghiệm liên quan?";
		if (MessageBox.Show(text4, "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.No)
		{
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				MySqlTransaction val2 = val.BeginTransaction();
				try
				{
					string text5 = text;
					DataRow[] array = dtDanhMucGoc.Select(string.Format("PROFILE = '{0}' AND MaXN <> '{0}'", text));
					DataRow[] array2 = array;
					foreach (DataRow dataRow in array2)
					{
						text5 = text5 + ", " + dataRow["MaXN"].ToString();
					}
					string text6 = "INSERT INTO BANGLUUVET(STT, HoTen, HanhDong, ChiTiet, NguoiXoa, NgayXoa) VALUES(@stt, @ten, 'XOA_LE', @ct, @user, NOW())";
					MySqlCommand val3 = new MySqlCommand(text6, val, val2);
					val3.Parameters.AddWithValue("@stt", (object)text2);
					val3.Parameters.AddWithValue("@ten", (object)text3);
					val3.Parameters.AddWithValue("@ct", (object)("Hủy cụm: " + text5));
					val3.Parameters.AddWithValue("@user", (object)nguoiXoa);
					((DbCommand)(object)val3).ExecuteNonQuery();
					string text7 = "UPDATE KETQUA SET TrangThai='DEL' WHERE STT=@stt AND (MAXN=@mCha OR MAXN IN (SELECT MaXN FROM DANHMUC WHERE PROFILE=@mCha))";
					MySqlCommand val4 = new MySqlCommand(text7, val, val2);
					val4.Parameters.AddWithValue("@stt", (object)text2);
					val4.Parameters.AddWithValue("@mCha", (object)text);
					int num = ((DbCommand)(object)val4).ExecuteNonQuery();
					if (num > 0)
					{
						((DbTransaction)(object)val2).Commit();
						dgvchidinh.Rows.RemoveAt(dgvchidinh.CurrentRow.Index);
						TinhTongTien();
						MessageBox.Show("Đã xoá chỉ định thành công ");
					}
					else
					{
						((DbTransaction)(object)val2).Rollback();
						MessageBox.Show("Không tìm thấy dữ liệu dưới Database để xóa (Sai ngày hoặc sai ID).");
					}
				}
				finally
				{
					((IDisposable)val2)?.Dispose();
				}
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi thực thi: " + ex.Message);
		}
	}

	private void dgvchidinh_UserDeletingRow(object sender, DataGridViewRowCancelEventArgs e)
	{
		//IL_008b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0092: Expected Obj, but got Unknown
		//IL_00b7: Unknown result type (might be due to invalid IL or missing references)
		//IL_00be: Expected Obj, but got Unknown
		//IL_0136: Unknown result type (might be due to invalid IL or missing references)
		//IL_013d: Expected Obj, but got Unknown
		if (e.Row.Cells[1].Value == null || string.IsNullOrEmpty(txtid.Text))
		{
			return;
		}
		string text = e.Row.Cells[1].Value.ToString();
		DialogResult dialogResult = MessageBox.Show("Bạn có chắc chắn muốn hủy chỉ định [" + text + "] và các xét nghiệm liên quan?", "Xác nhận", MessageBoxButtons.YesNo);
		if (dialogResult == DialogResult.No)
		{
			e.Cancel = true;
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text2 = $"UPDATE dangky SET [{text}] = NULL WHERE STT = {txtid.Text}";
				MySqlCommand val2 = new MySqlCommand(text2, val);
				try
				{
					((DbCommand)(object)val2).ExecuteNonQuery();
				}
				finally
				{
					((IDisposable)val2)?.Dispose();
				}
				DataRow[] array = dtDanhMucGoc.Select("PROFILE = '" + text + "'");
				DataRow[] array2 = array;
				foreach (DataRow dataRow in array2)
				{
					string arg = dataRow["MaXN"].ToString();
					string text3 = $"UPDATE dangky SET [{arg}] = NULL WHERE STT = {txtid.Text}";
					MySqlCommand val3 = new MySqlCommand(text3, val);
					try
					{
						((DbCommand)(object)val3).ExecuteNonQuery();
					}
					finally
					{
						((IDisposable)val3)?.Dispose();
					}
				}
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
			BeginInvoke((MethodInvoker)(() =>
			{
				TinhTongTien();
			}));
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi khi xóa chỉ định: " + ex.Message);
		}
	}

	private void btncapnhat_Click(object sender, EventArgs e)
	{
		Importexcel importexcel = new Importexcel();
		importexcel.ShowDialog();
	}

	private void txtPhone_Enter(object sender, EventArgs e)
	{
		txtPhone.BackColor = Color.Yellow;
	}

	private void txtcccd_Enter(object sender, EventArgs e)
	{
		txtcccd.BackColor = Color.Yellow;
	}

	private void cbgioi_Enter(object sender, EventArgs e)
	{
		cbgioi.BackColor = Color.Yellow;
	}

	private void cbgioi_Leave(object sender, EventArgs e)
	{
		cbgioi.BackColor = Color.White;
		if (!string.IsNullOrEmpty(txtid.Text))
		{
			string value = cbgioi.Text.Trim();
			CapNhatTrucTiep("gioitinh", value);
		}
	}

	private void txtid_Leave(object sender, EventArgs e)
	{
		txtid.BackColor = Color.White;
		if (txtid.Text != "")
		{
			LuuID();
		}
	}

	private void cbmaxn_KeyDown(object sender, KeyEventArgs e)
	{
		//IL_00c7: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ce: Expected Obj, but got Unknown
		//IL_020e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0215: Expected Obj, but got Unknown
		if (e.KeyCode != Keys.Return)
		{
			return;
		}
		if (string.IsNullOrEmpty(txtid.Text))
		{
			MessageBox.Show("Vui lòng chọn hoặc nhập ID bệnh nhân trước khi chỉ định!", "Thông báo");
		}
		else
		{
			if (cbmaxn.SelectedValue == null)
			{
				return;
			}
			string text = cbmaxn.SelectedValue.ToString();
			string text2 = txtid.Text.Trim();
			try
			{
				DataRow[] array = dtDanhMucGoc.Select("MaXN = '" + text + "' OR PROFILE = '" + text + "'");
				if (array.Length != 0)
				{
					MySqlConnection val = new MySqlConnection(str);
					try
					{
						((DbConnection)(object)val).Open();
						DataRow[] array2 = array;
						foreach (DataRow dataRow in array2)
						{
							string text3 = dataRow["MaXN"].ToString();
							string text4 = dataRow["TenHienThi"].ToString();
							string text5 = dataRow["Gia"].ToString();
							bool flag = false;
							foreach (DataGridViewRow item in (IEnumerable)dgvchidinh.Rows)
							{
								if (item.Cells[1].Value != null && item.Cells[1].Value.ToString().Equals(text3, StringComparison.OrdinalIgnoreCase))
								{
									flag = true;
									break;
								}
							}
							if (!flag)
							{
								int num = dgvchidinh.Rows.Count + 1;
								dgvchidinh.Rows.Add(num.ToString(), text3, text4, text5);
								string text6 = "INSERT INTO `KETQUA` (`STT`, `MAXN`, `GIATRI`, `Ngaylam`) VALUES (@stt, @maxn, @gt, @ngay)";
								MySqlCommand val2 = new MySqlCommand(text6, val);
								try
								{
									val2.Parameters.AddWithValue("@stt", (object)text2);
									val2.Parameters.AddWithValue("@maxn", (object)text3);
									val2.Parameters.AddWithValue("@gt", (object)"");
									val2.Parameters.AddWithValue("@ngay", (object)DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
									((DbCommand)(object)val2).ExecuteNonQuery();
								}
								finally
								{
									((IDisposable)val2)?.Dispose();
								}
							}
						}
					}
					finally
					{
						((IDisposable)val)?.Dispose();
					}
					TinhTongTien();
					cbmaxn.SelectedIndex = -1;
					cbmaxn.Focus();
				}
				else
				{
					MessageBox.Show("Mã xét nghiệm này không tồn tại trong danh mục!", "Lỗi");
				}
			}
			catch (Exception ex)
			{
				MessageBox.Show("Lỗi thực thi MariaDB: " + ex.Message);
			}
			e.SuppressKeyPress = true;
		}
	}

	private void txtid_KeyPress(object sender, KeyPressEventArgs e)
	{
		if (!char.IsDigit(e.KeyChar) && !char.IsControl(e.KeyChar) && e.KeyChar != '/')
		{
			e.Handled = true;
		}
	}

	private void FormChidinh_Enter(object sender, EventArgs e)
	{
		LoadComboBoxDanhMuc();
	}

	private void FormChidinh_VisibleChanged(object sender, EventArgs e)
	{
		if (Visible)
		{
			dttu.Text = DateTime.Now.ToString();
		}
	}

	private void txtnamsinh_KeyPress(object sender, KeyPressEventArgs e)
	{
		if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != '/')
		{
			e.Handled = true;
		}
	}

	private void cbgioi_TextChanged(object sender, EventArgs e)
	{
		string text = cbgioi.Text.Trim().ToUpper();
		if (text == "M")
		{
			cbgioi.Text = "Nam";
			cbgioi.SelectionStart = cbgioi.Text.Length;
		}
		else if (text == "F")
		{
			cbgioi.Text = "Nữ";
			cbgioi.SelectionStart = cbgioi.Text.Length;
		}
	}

	private void cbnhomxn_SelectedIndexChanged(object sender, EventArgs e)
	{
		LoadComboBoxDanhMuc();
	}

	private void btnPrint_Click(object sender, EventArgs e)
	{
		if (string.IsNullOrWhiteSpace(txtid.Text))
		{
			MessageBox.Show("Vui lòng nhập ID trước khi in!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			txtid.Focus();
			return;
		}
		string header = txtname.Text.ToString() + "   (" + txtnamsinh.Text.ToString() + ")";
		string text = txtid.Text.Substring(txtid.Text.Length - 6);
		string text2 = "";
		string subHeader = dttu.Text;
		text2 = ((text.Length >= 3) ? text.Substring(text.Length - 3) : text);
		picBarcode.Image = CreateLabel(text2, header, subHeader, text);
		if (picBarcode.Image == null)
		{
			return;
		}
		PrintDocument printDocument = new PrintDocument();
		printDocument.DefaultPageSettings.PaperSize = new PaperSize("Custom", 400, 100);
		printDocument.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
		printDocument.PrintPage += (object s, PrintPageEventArgs ev) =>
		{
			Image image = picBarcode.Image;
			int num = 200;
			int num2 = 5;
			ev.Graphics.DrawImage(image, 0, 0, num, 100);
			ev.Graphics.DrawImage(image, num + num2, 0, num, 100);
		};
		try
		{
			printDocument.Print();
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi in: " + ex.Message);
		}
	}

	private void txtTimKiem_Leave(object sender, EventArgs e)
	{
		txtTimKiem.BackColor = Color.White;
	}

	private void txtTimKiem_Enter(object sender, EventArgs e)
	{
		txtTimKiem.BackColor = Color.Yellow;
	}

	private void txtchandoan_TextChanged(object sender, EventArgs e)
	{
	}

	private void txtid_DoubleClick(object sender, EventArgs e)
	{
		txtid.ReadOnly = false;
	}

	private void cbmaxn_Enter(object sender, EventArgs e)
	{
		if (txtid.Text == "")
		{
			SttService sttService = new SttService(str);
			txtid.Text = sttService.TaoSTTMoi();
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
		this.txtid = new System.Windows.Forms.TextBox();
		this.txtnamsinh = new System.Windows.Forms.TextBox();
		this.txtname = new System.Windows.Forms.TextBox();
		this.txtdiachi = new System.Windows.Forms.TextBox();
		this.txtbacsi = new System.Windows.Forms.TextBox();
		this.label1 = new System.Windows.Forms.Label();
		this.label2 = new System.Windows.Forms.Label();
		this.label3 = new System.Windows.Forms.Label();
		this.label4 = new System.Windows.Forms.Label();
		this.label5 = new System.Windows.Forms.Label();
		this.label6 = new System.Windows.Forms.Label();
		this.cbgioi = new System.Windows.Forms.ComboBox();
		this.cbmaxn = new System.Windows.Forms.ComboBox();
		this.label7 = new System.Windows.Forms.Label();
		this.dgvchidinh = new System.Windows.Forms.DataGridView();
		this.STT = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Maxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tenxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.gia = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.groupBox1 = new System.Windows.Forms.GroupBox();
		this.label14 = new System.Windows.Forms.Label();
		this.cbnhomxn = new System.Windows.Forms.ComboBox();
		this.txttongtien = new System.Windows.Forms.TextBox();
		this.label8 = new System.Windows.Forms.Label();
		this.btnluu = new System.Windows.Forms.Button();
		this.btnxoa = new System.Windows.Forms.Button();
		this.btnthemexcel = new System.Windows.Forms.Button();
		this.groupBox2 = new System.Windows.Forms.GroupBox();
		this.dttu = new System.Windows.Forms.DateTimePicker();
		this.label10 = new System.Windows.Forms.Label();
		this.label9 = new System.Windows.Forms.Label();
		this.txtTimKiem = new System.Windows.Forms.TextBox();
		this.label12 = new System.Windows.Forms.Label();
		this.txtchandoan = new System.Windows.Forms.TextBox();
		this.groupBox3 = new System.Windows.Forms.GroupBox();
		this.txtcccd = new System.Windows.Forms.TextBox();
		this.label13 = new System.Windows.Forms.Label();
		this.txtPhone = new System.Windows.Forms.TextBox();
		this.label11 = new System.Windows.Forms.Label();
		this.picBarcode = new System.Windows.Forms.PictureBox();
		this.printDocument1 = new System.Drawing.Printing.PrintDocument();
		this.btnPrint = new System.Windows.Forms.Button();
		((System.ComponentModel.ISupportInitialize)this.dgvchidinh).BeginInit();
		this.groupBox1.SuspendLayout();
		this.groupBox2.SuspendLayout();
		this.groupBox3.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.picBarcode).BeginInit();
		base.SuspendLayout();
		this.txtid.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtid.Location = new System.Drawing.Point(46, 19);
		this.txtid.Name = "txtid";
		this.txtid.Size = new System.Drawing.Size(109, 26);
		this.txtid.TabIndex = 0;
		this.txtid.DoubleClick += new System.EventHandler(this.txtid_DoubleClick);
		this.txtid.Enter += new System.EventHandler(this.txtid_Enter);
		this.txtid.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtid_KeyDown);
		this.txtid.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtid_KeyPress);
		this.txtid.Leave += new System.EventHandler(this.txtid_Leave);
		this.txtnamsinh.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtnamsinh.Location = new System.Drawing.Point(541, 18);
		this.txtnamsinh.Name = "txtnamsinh";
		this.txtnamsinh.Size = new System.Drawing.Size(108, 26);
		this.txtnamsinh.TabIndex = 2;
		this.txtnamsinh.Enter += new System.EventHandler(this.txtnamsinh_Enter);
		this.txtnamsinh.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtnamsinh.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtnamsinh_KeyPress);
		this.txtnamsinh.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.txtname.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtname.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtname.Location = new System.Drawing.Point(223, 18);
		this.txtname.Name = "txtname";
		this.txtname.Size = new System.Drawing.Size(240, 26);
		this.txtname.TabIndex = 1;
		this.txtname.Enter += new System.EventHandler(this.txtname_Enter);
		this.txtname.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtname.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.txtdiachi.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtdiachi.Location = new System.Drawing.Point(59, 60);
		this.txtdiachi.Multiline = true;
		this.txtdiachi.Name = "txtdiachi";
		this.txtdiachi.Size = new System.Drawing.Size(223, 28);
		this.txtdiachi.TabIndex = 4;
		this.txtdiachi.Enter += new System.EventHandler(this.txtdiachi_Enter);
		this.txtdiachi.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtdiachi.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.txtbacsi.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtbacsi.Location = new System.Drawing.Point(584, 108);
		this.txtbacsi.Name = "txtbacsi";
		this.txtbacsi.Size = new System.Drawing.Size(206, 26);
		this.txtbacsi.TabIndex = 8;
		this.txtbacsi.Enter += new System.EventHandler(this.txtbacsi_Enter);
		this.txtbacsi.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtbacsi.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.label1.AutoSize = true;
		this.label1.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label1.Location = new System.Drawing.Point(14, 22);
		this.label1.Name = "label1";
		this.label1.Size = new System.Drawing.Size(25, 19);
		this.label1.TabIndex = 5;
		this.label1.Text = "ID";
		this.label2.AutoSize = true;
		this.label2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label2.Location = new System.Drawing.Point(154, 22);
		this.label2.Name = "label2";
		this.label2.Size = new System.Drawing.Size(50, 19);
		this.label2.TabIndex = 6;
		this.label2.Text = "Họ tên";
		this.label3.AutoSize = true;
		this.label3.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label3.Location = new System.Drawing.Point(469, 21);
		this.label3.Name = "label3";
		this.label3.Size = new System.Drawing.Size(66, 19);
		this.label3.TabIndex = 7;
		this.label3.Text = "Năm sinh";
		this.label4.AutoSize = true;
		this.label4.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label4.Location = new System.Drawing.Point(6, 63);
		this.label4.Name = "label4";
		this.label4.Size = new System.Drawing.Size(51, 19);
		this.label4.TabIndex = 8;
		this.label4.Text = "Địa chỉ";
		this.label5.AutoSize = true;
		this.label5.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label5.Location = new System.Drawing.Point(661, 22);
		this.label5.Name = "label5";
		this.label5.Size = new System.Drawing.Size(34, 19);
		this.label5.TabIndex = 9;
		this.label5.Text = "Giới";
		this.label6.AutoSize = true;
		this.label6.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label6.Location = new System.Drawing.Point(528, 110);
		this.label6.Name = "label6";
		this.label6.Size = new System.Drawing.Size(50, 19);
		this.label6.TabIndex = 10;
		this.label6.Text = "Bác sĩ ";
		this.cbgioi.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.cbgioi.FormattingEnabled = true;
		this.cbgioi.Items.AddRange(new object[2] { "Nam", "Nữ" });
		this.cbgioi.Location = new System.Drawing.Point(701, 19);
		this.cbgioi.Name = "cbgioi";
		this.cbgioi.Size = new System.Drawing.Size(88, 27);
		this.cbgioi.TabIndex = 3;
		this.cbgioi.TextChanged += new System.EventHandler(this.cbgioi_TextChanged);
		this.cbgioi.Enter += new System.EventHandler(this.cbgioi_Enter);
		this.cbgioi.KeyDown += new System.Windows.Forms.KeyEventHandler(this.cbgioi_KeyDown);
		this.cbgioi.Leave += new System.EventHandler(this.cbgioi_Leave);
		this.cbmaxn.AutoCompleteMode = System.Windows.Forms.AutoCompleteMode.SuggestAppend;
		this.cbmaxn.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.ListItems;
		this.cbmaxn.FlatStyle = System.Windows.Forms.FlatStyle.System;
		this.cbmaxn.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.cbmaxn.FormattingEnabled = true;
		this.cbmaxn.ItemHeight = 19;
		this.cbmaxn.Location = new System.Drawing.Point(256, 33);
		this.cbmaxn.Name = "cbmaxn";
		this.cbmaxn.Size = new System.Drawing.Size(533, 27);
		this.cbmaxn.TabIndex = 9;
		this.cbmaxn.SelectedIndexChanged += new System.EventHandler(this.cbmaxn_SelectedIndexChanged);
		this.cbmaxn.Enter += new System.EventHandler(this.cbmaxn_Enter);
		this.cbmaxn.KeyDown += new System.Windows.Forms.KeyEventHandler(this.cb_KeyDown);
		this.label7.AutoSize = true;
		this.label7.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label7.Location = new System.Drawing.Point(181, 37);
		this.label7.Name = "label7";
		this.label7.Size = new System.Drawing.Size(69, 19);
		this.label7.TabIndex = 13;
		this.label7.Text = "Chọn XN";
		this.dgvchidinh.AllowUserToAddRows = false;
		dataGridViewCellStyle.BackColor = System.Drawing.Color.FromArgb(192, 255, 255);
		this.dgvchidinh.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle;
		dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvchidinh.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle2;
		this.dgvchidinh.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvchidinh.Columns.AddRange(this.STT, this.Maxn, this.tenxn, this.gia);
		this.dgvchidinh.Location = new System.Drawing.Point(6, 69);
		this.dgvchidinh.Name = "dgvchidinh";
		this.dgvchidinh.RowHeadersVisible = false;
		this.dgvchidinh.RowTemplate.Height = 25;
		this.dgvchidinh.Size = new System.Drawing.Size(789, 285);
		this.dgvchidinh.TabIndex = 15;
		this.dgvchidinh.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvchidinh_CellContentClick);
		this.dgvchidinh.UserDeletingRow += new System.Windows.Forms.DataGridViewRowCancelEventHandler(this.dgvchidinh_UserDeletingRow);
		this.STT.HeaderText = "STT";
		this.STT.Name = "STT";
		this.STT.Width = 50;
		dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		this.Maxn.DefaultCellStyle = dataGridViewCellStyle3;
		this.Maxn.HeaderText = "Mã XN";
		this.Maxn.Name = "Maxn";
		this.tenxn.AutoSizeMode = System.Windows.Forms.DataGridViewAutoSizeColumnMode.Fill;
		dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		this.tenxn.DefaultCellStyle = dataGridViewCellStyle4;
		this.tenxn.HeaderText = "Tên Xét nghiệm";
		this.tenxn.Name = "tenxn";
		dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
		this.gia.DefaultCellStyle = dataGridViewCellStyle5;
		this.gia.HeaderText = "Giá tiền";
		this.gia.Name = "gia";
		this.groupBox1.Controls.Add(this.label14);
		this.groupBox1.Controls.Add(this.cbnhomxn);
		this.groupBox1.Controls.Add(this.dgvchidinh);
		this.groupBox1.Controls.Add(this.cbmaxn);
		this.groupBox1.Controls.Add(this.label7);
		this.groupBox1.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox1.Location = new System.Drawing.Point(14, 224);
		this.groupBox1.Name = "groupBox1";
		this.groupBox1.Size = new System.Drawing.Size(803, 360);
		this.groupBox1.TabIndex = 16;
		this.groupBox1.TabStop = false;
		this.groupBox1.Text = "Chỉ định xét nghiệm";
		this.label14.AutoSize = true;
		this.label14.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label14.Location = new System.Drawing.Point(6, 37);
		this.label14.Name = "label14";
		this.label14.Size = new System.Drawing.Size(47, 19);
		this.label14.TabIndex = 20;
		this.label14.Text = "Nhóm";
		this.cbnhomxn.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.cbnhomxn.FormattingEnabled = true;
		this.cbnhomxn.Location = new System.Drawing.Point(55, 32);
		this.cbnhomxn.Name = "cbnhomxn";
		this.cbnhomxn.Size = new System.Drawing.Size(121, 27);
		this.cbnhomxn.TabIndex = 19;
		this.cbnhomxn.SelectedIndexChanged += new System.EventHandler(this.cbnhomxn_SelectedIndexChanged);
		this.txttongtien.BackColor = System.Drawing.Color.Aquamarine;
		this.txttongtien.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.txttongtien.ForeColor = System.Drawing.Color.Black;
		this.txttongtien.Location = new System.Drawing.Point(679, 590);
		this.txttongtien.Multiline = true;
		this.txttongtien.Name = "txttongtien";
		this.txttongtien.ReadOnly = true;
		this.txttongtien.Size = new System.Drawing.Size(129, 28);
		this.txttongtien.TabIndex = 18;
		this.txttongtien.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
		this.label8.AutoSize = true;
		this.label8.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label8.Location = new System.Drawing.Point(593, 595);
		this.label8.Name = "label8";
		this.label8.Size = new System.Drawing.Size(93, 19);
		this.label8.TabIndex = 17;
		this.label8.Text = "Tổng tiền \ud83d\udcb0";
		this.btnluu.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnluu.Location = new System.Drawing.Point(14, 590);
		this.btnluu.Name = "btnluu";
		this.btnluu.Size = new System.Drawing.Size(111, 37);
		this.btnluu.TabIndex = 17;
		this.btnluu.Text = "Thêm mới";
		this.btnluu.UseVisualStyleBackColor = true;
		this.btnluu.Click += new System.EventHandler(this.btnluu_Click);
		this.btnxoa.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnxoa.Location = new System.Drawing.Point(132, 590);
		this.btnxoa.Name = "btnxoa";
		this.btnxoa.Size = new System.Drawing.Size(108, 37);
		this.btnxoa.TabIndex = 18;
		this.btnxoa.Text = "Xoá bệnh nhân";
		this.btnxoa.UseVisualStyleBackColor = true;
		this.btnxoa.Click += new System.EventHandler(this.btnxoa_Click);
		this.btnthemexcel.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnthemexcel.Location = new System.Drawing.Point(460, 589);
		this.btnthemexcel.Name = "btnthemexcel";
		this.btnthemexcel.Size = new System.Drawing.Size(123, 37);
		this.btnthemexcel.TabIndex = 19;
		this.btnthemexcel.Text = "Thêm từ Excel ";
		this.btnthemexcel.UseVisualStyleBackColor = true;
		this.btnthemexcel.Click += new System.EventHandler(this.btncapnhat_Click);
		this.groupBox2.Controls.Add(this.dttu);
		this.groupBox2.Controls.Add(this.label10);
		this.groupBox2.Controls.Add(this.label9);
		this.groupBox2.Controls.Add(this.txtTimKiem);
		this.groupBox2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox2.Location = new System.Drawing.Point(14, 13);
		this.groupBox2.Name = "groupBox2";
		this.groupBox2.Size = new System.Drawing.Size(803, 60);
		this.groupBox2.TabIndex = 20;
		this.groupBox2.TabStop = false;
		this.groupBox2.Text = "Tìm kiếm";
		this.dttu.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.dttu.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dttu.Location = new System.Drawing.Point(498, 22);
		this.dttu.Name = "dttu";
		this.dttu.RightToLeft = System.Windows.Forms.RightToLeft.No;
		this.dttu.RightToLeftLayout = true;
		this.dttu.Size = new System.Drawing.Size(172, 26);
		this.dttu.TabIndex = 24;
		this.label10.AutoSize = true;
		this.label10.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label10.Location = new System.Drawing.Point(408, 25);
		this.label10.Name = "label10";
		this.label10.Size = new System.Drawing.Size(71, 19);
		this.label10.TabIndex = 21;
		this.label10.Text = "Ngày làm ";
		this.label9.AutoSize = true;
		this.label9.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label9.Location = new System.Drawing.Point(87, 24);
		this.label9.Name = "label9";
		this.label9.Size = new System.Drawing.Size(115, 19);
		this.label9.TabIndex = 22;
		this.label9.Text = "Tìm kiếm theo ID";
		this.txtTimKiem.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtTimKiem.Location = new System.Drawing.Point(208, 20);
		this.txtTimKiem.Name = "txtTimKiem";
		this.txtTimKiem.Size = new System.Drawing.Size(100, 26);
		this.txtTimKiem.TabIndex = 21;
		this.txtTimKiem.Enter += new System.EventHandler(this.txtTimKiem_Enter);
		this.txtTimKiem.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtTimKiem_KeyDown);
		this.txtTimKiem.Leave += new System.EventHandler(this.txtTimKiem_Leave);
		this.label12.AutoSize = true;
		this.label12.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label12.Location = new System.Drawing.Point(6, 108);
		this.label12.Name = "label12";
		this.label12.Size = new System.Drawing.Size(75, 19);
		this.label12.TabIndex = 22;
		this.label12.Text = "Chẩn đoán";
		this.txtchandoan.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtchandoan.Location = new System.Drawing.Point(91, 105);
		this.txtchandoan.Multiline = true;
		this.txtchandoan.Name = "txtchandoan";
		this.txtchandoan.Size = new System.Drawing.Size(433, 28);
		this.txtchandoan.TabIndex = 7;
		this.txtchandoan.TextChanged += new System.EventHandler(this.txtchandoan_TextChanged);
		this.txtchandoan.Enter += new System.EventHandler(this.txtchandoan_Enter);
		this.txtchandoan.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtchandoan.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.groupBox3.Controls.Add(this.txtcccd);
		this.groupBox3.Controls.Add(this.label13);
		this.groupBox3.Controls.Add(this.txtPhone);
		this.groupBox3.Controls.Add(this.label11);
		this.groupBox3.Controls.Add(this.txtchandoan);
		this.groupBox3.Controls.Add(this.label12);
		this.groupBox3.Controls.Add(this.txtid);
		this.groupBox3.Controls.Add(this.txtnamsinh);
		this.groupBox3.Controls.Add(this.txtname);
		this.groupBox3.Controls.Add(this.txtdiachi);
		this.groupBox3.Controls.Add(this.txtbacsi);
		this.groupBox3.Controls.Add(this.label1);
		this.groupBox3.Controls.Add(this.label2);
		this.groupBox3.Controls.Add(this.cbgioi);
		this.groupBox3.Controls.Add(this.label3);
		this.groupBox3.Controls.Add(this.label6);
		this.groupBox3.Controls.Add(this.label4);
		this.groupBox3.Controls.Add(this.label5);
		this.groupBox3.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox3.Location = new System.Drawing.Point(14, 79);
		this.groupBox3.Name = "groupBox3";
		this.groupBox3.Size = new System.Drawing.Size(803, 147);
		this.groupBox3.TabIndex = 23;
		this.groupBox3.TabStop = false;
		this.groupBox3.Text = "Đăng ký thông tin";
		this.txtcccd.BackColor = System.Drawing.Color.White;
		this.txtcccd.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtcccd.ForeColor = System.Drawing.Color.Black;
		this.txtcccd.Location = new System.Drawing.Point(605, 62);
		this.txtcccd.Name = "txtcccd";
		this.txtcccd.Size = new System.Drawing.Size(184, 25);
		this.txtcccd.TabIndex = 6;
		this.txtcccd.Enter += new System.EventHandler(this.txtcccd_Enter);
		this.txtcccd.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtcccd.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.label13.AutoSize = true;
		this.label13.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label13.Location = new System.Drawing.Point(525, 64);
		this.label13.Name = "label13";
		this.label13.Size = new System.Drawing.Size(74, 19);
		this.label13.TabIndex = 25;
		this.label13.Text = "Số CCCD";
		this.txtPhone.BackColor = System.Drawing.Color.White;
		this.txtPhone.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtPhone.ForeColor = System.Drawing.Color.Black;
		this.txtPhone.Location = new System.Drawing.Point(353, 62);
		this.txtPhone.Name = "txtPhone";
		this.txtPhone.Size = new System.Drawing.Size(169, 25);
		this.txtPhone.TabIndex = 5;
		this.txtPhone.Enter += new System.EventHandler(this.txtPhone_Enter);
		this.txtPhone.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtHanhChinh_KeyDown);
		this.txtPhone.Leave += new System.EventHandler(this.txtHanhChinh_Leave);
		this.label11.AutoSize = true;
		this.label11.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label11.Location = new System.Drawing.Point(294, 63);
		this.label11.Name = "label11";
		this.label11.Size = new System.Drawing.Size(38, 19);
		this.label11.TabIndex = 23;
		this.label11.Text = "SĐT";
		this.picBarcode.BackColor = System.Drawing.Color.White;
		this.picBarcode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
		this.picBarcode.Location = new System.Drawing.Point(840, 97);
		this.picBarcode.Name = "picBarcode";
		this.picBarcode.Size = new System.Drawing.Size(200, 100);
		this.picBarcode.SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom;
		this.picBarcode.TabIndex = 24;
		this.picBarcode.TabStop = false;
		this.picBarcode.Visible = false;
		this.btnPrint.AutoSize = true;
		this.btnPrint.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnPrint.Location = new System.Drawing.Point(250, 590);
		this.btnPrint.Name = "btnPrint";
		this.btnPrint.Size = new System.Drawing.Size(108, 37);
		this.btnPrint.TabIndex = 25;
		this.btnPrint.Text = "In Tem";
		this.btnPrint.UseVisualStyleBackColor = true;
		this.btnPrint.Click += new System.EventHandler(this.btnPrint_Click);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
		base.ClientSize = new System.Drawing.Size(1105, 639);
		base.Controls.Add(this.btnPrint);
		base.Controls.Add(this.picBarcode);
		base.Controls.Add(this.groupBox3);
		base.Controls.Add(this.txttongtien);
		base.Controls.Add(this.label8);
		base.Controls.Add(this.groupBox2);
		base.Controls.Add(this.btnthemexcel);
		base.Controls.Add(this.btnxoa);
		base.Controls.Add(this.btnluu);
		base.Controls.Add(this.groupBox1);
		base.Name = "FormChidinh";
		this.Text = "FormChidinh";
		base.Load += new System.EventHandler(this.FormChidinh_Load);
		base.VisibleChanged += new System.EventHandler(this.FormChidinh_VisibleChanged);
		base.Enter += new System.EventHandler(this.FormChidinh_Enter);
		((System.ComponentModel.ISupportInitialize)this.dgvchidinh).EndInit();
		this.groupBox1.ResumeLayout(false);
		this.groupBox1.PerformLayout();
		this.groupBox2.ResumeLayout(false);
		this.groupBox2.PerformLayout();
		this.groupBox3.ResumeLayout(false);
		this.groupBox3.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.picBarcode).EndInit();
		base.ResumeLayout(false);
		base.PerformLayout();
	}
}
