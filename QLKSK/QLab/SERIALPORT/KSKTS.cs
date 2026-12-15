#define DEBUG
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.Common;
using System.Deployment.Application;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;
using MySql.Data.MySqlClient;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using SERIALPORT.AI;

namespace SERIALPORT;

public class KSKTS : Form
{
	private List<DataRow> danhSachBenhNhan = new List<DataRow>();

	private MySqlConnection conn;

	private MySqlCommand cmd;

	private MySqlDataAdapter adapter = new MySqlDataAdapter();

	private string str => QLKhamsuckhoe.AppConfig.MySqlConnectionString;

	private DataTable db = new DataTable();

	private DataTable dtDUYET = new DataTable();

	private DataSet ds = new DataSet();

	private string hoTenNguoiDung;

	private string userNguoiDung;

	private string QUYEN;

	private string _noiDungCu = "";

	private bool dangSinhAI = false;

	private HashSet<string> _aiDangXuLy = new HashSet<string>();

	private IContainer components = null;

	private GroupBox groupBox1;

	private DateTimePicker dttu;

	private Label label1;

	private DataGridView dgvdk;

	private GroupBox groupBox2;

	private DataGridView dgvKQ;

	private TextBox txtgioikq;

	private Label label9;

	private TextBox txtidkq;

	private Label label8;

	private TextBox txttuoikq;

	private Label label6;

	private TextBox txthotenkq;

	private Label label7;

	private Button btnin;

	private TextBox txtdiachikq;

	private Label label10;

	private DateTimePicker dtden;

	private Label label12;

	private Button btntim;

	private Label label11;

	private TextBox txttim;

	private PrintPreviewDialog printPreviewDialog1;

	private Button button1;

	private SaveFileDialog saveFileDialog1;

	private Button btnxuatkq;

	private Label label14;

	private Label lbtong;

	private PrintDocument printDoc;

	private Button btnInDaChon;

	private TabControl tabControl;

	private TabPage tabthongtin;

	private TabPage tabKQ;

	private Label label15;

	private TextBox txtchandoankq;

	private Label label16;

	private TextBox txtbacsikq;

	private TabPage tabmamay;

	private Button btncapnhatKQ;

	private ComboBox cbduyet;

	private TextBox txtDonvikq;

	private Label label3;

	private Label lbtrangthai;

	private Button btnsuaKQ;

	private TextBox txtcccdkq;

	private Label label4;

	private TabPage tabtk;

	private PictureBox picChuky;

	private DataGridView dgvtaikhoan;

	private Label labelmk;

	public TextBox txtpass;

	private Label labelten;

	private TextBox txttendaydu;

	private Label labeltk;

	private TextBox txtuser;

	private Button btnsuatk;

	private Button btnthemtk;

	private DataGridViewTextBoxColumn User;

	private DataGridViewTextBoxColumn Hotendu;

	private Button button2;

	private Button btnchonanh;

	public TextBox txtPath;

	private DataGridView dgvDM;

	private Label label21;

	private DataGridViewTextBoxColumn STTDM;

	private DataGridViewTextBoxColumn Maxn;

	private DataGridViewTextBoxColumn Tenxn;

	private DataGridViewTextBoxColumn Donvi;

	private DataGridViewTextBoxColumn Min;

	private DataGridViewTextBoxColumn Max;

	private DataGridViewTextBoxColumn gtbt;

	private DataGridViewTextBoxColumn Nhomxn;

	private DataGridViewTextBoxColumn Profile;

	private DataGridViewTextBoxColumn gia;

	private TabPage tabkqmay;

	private Button btntimkqmay;

	private TextBox txtidkqmay;

	private Label label22;

	private Label label20;

	private Label label19;

	private ComboBox cbmaykq;

	private DateTimePicker dtngaykqmay;

	private DataGridView dgvkqmay;

	private TabPage tabmenu;
	private TabPage tabKhamSucKhoe;
	private TabPage tabCaiDat;
	private QLKhamsuckhoe.TubeCodeControl tubeCodeControl;
	private Button btnMainKsk;

	private DataGridViewTextBoxColumn IDkqmay;

	private DataGridViewTextBoxColumn Maxnkqmay;

	private DataGridViewTextBoxColumn Tenmay;

	private DataGridViewTextBoxColumn Giatri;

	private DataGridViewTextBoxColumn Trangthai;

	private DataGridViewTextBoxColumn Thoigian;

	private Button btnupdateID;

	private Label labelnhapid;

	private TextBox txtIDmoi;

	private Button btndoiID;

	private GroupBox groupBox3;

	private Button btntabkqbn;

	private Button btnthongtinbn;

	private Button button5;

	private Button button4;

	private Button button3;

	private Button btndoimk;

	private Button btnthemtkmoi;

	private Button btnxoabn;

	private TabPage tabxoa;

	private DataGridView dgvthongtinxoa;

	private Button btntimxoa;

	private Label label13;

	private Label label5;

	private DateTimePicker dtdenxoa;

	private DateTimePicker dttuxoa;

	private Label label17;

	private TextBox txtidxoa;

	private DataGridViewTextBoxColumn mabn;

	private DataGridViewTextBoxColumn Hotenxoa;

	private DataGridViewTextBoxColumn tenxnxoa;

	private DataGridViewTextBoxColumn ketquaxoa;

	private DataGridViewTextBoxColumn Nguoixoa;

	private DataGridViewTextBoxColumn Ngayxoa;

	private DataGridViewTextBoxColumn Hanhdong;

	private DataGridViewTextBoxColumn tenmayx;

	private Label label18;

	private ComboBox cbnhomdanhmuc;

	private Label label23;

	private DataGridViewTextBoxColumn STT;

	private DataGridViewTextBoxColumn hoten;

	private DataGridViewTextBoxColumn Namsinh;

	private DataGridViewTextBoxColumn gioitinh;

	private DataGridViewTextBoxColumn diachi;

	private DataGridViewTextBoxColumn Nguoiduyet;

	private Button btncapnhatUPL;

	private Label label25;

	private Label label24;

	private ComboBox cbmaxnnhapAmtinh;

	private Button btnCapnhatAmtinh;

	private Label label26;

	private TextBox txtmadonvikham;

	private CheckBox ckthanhtoan;

	private Label lbvaoso;

	private Button btnloguot;

	private Label label27;

	private TextBox txtkq;

	private Label label28;

	private ComboBox cbmaxnkqmay;

	private ComboBox cbnhommayamtinh;

	private Label label29;

	private TabPage tabNhatky;

	private TabPage tabPhancong;

	private GroupBox groupBox4;

	private DataGridView dgvnhatkymay;

	private TextBox txtTenmayNk;

	private DateTimePicker dtnhatkyden;

	private Label label30;

	private DateTimePicker dtnhatkytu;

	private Label label31;

	private TextBox txtHangSX;

	private TextBox txtVitri;

	private TextBox txtMathiebiNK;

	private Button btnxemnk;

	private Button btnxuatexcelnk;

	private GroupBox groupBox5;

	private DataGridView dgvdanhsachmay;

	private DataGridViewTextBoxColumn STTnk;

	private DataGridViewTextBoxColumn TenmayNK;

	private DataGridViewTextBoxColumn MaThietbi;

	private DataGridViewTextBoxColumn HangSX;

	private DataGridViewTextBoxColumn Vitrimay;

	private Button btnLuuSuCo;

	private TextBox txtKhacPhuc;

	private Label label34;

	private Label label33;

	private TextBox txtSuCo;

	private DateTimePicker dtdenphancong;

	private Label label36;

	private DateTimePicker dttuphancong;

	private Label label37;

	private TextBox txthuyethoc;

	private Label label35;

	private GroupBox groupBox6;

	private Label label44;

	private TextBox txtsinhhoa;

	private TextBox txtngoaivien;

	private Label label43;

	private TextBox txtksk;

	private Label label42;

	private TextBox txttnbp;

	private Label label41;

	private TextBox txtpcr;

	private Label label40;

	private TextBox txtnuoctieu;

	private Label label39;

	private TextBox txtvisinh;

	private Label label38;

	private DataGridView dgvPhanCong;

	private Button btnxoaphancong;

	private Button btnluuphancong;

	private Button btnxemphancong;

	private DataGridViewTextBoxColumn Ngay;

	private DataGridViewTextBoxColumn Huyethoc;

	private DataGridViewTextBoxColumn Sinhhoa;

	private DataGridViewTextBoxColumn nuoctieu;

	private DataGridViewTextBoxColumn visinh;

	private DataGridViewTextBoxColumn tnbp;

	private DataGridViewTextBoxColumn pcr;

	private DataGridViewTextBoxColumn ksk;

	private DataGridViewTextBoxColumn ngoaivien;

	private TextBox txtthoigiannhan;

	private Label label45;

	private GroupBox groupBox7;

	private DateTimePicker dttimesuco;

	private DateTimePicker dttimekhacphuc;

	private Label label46;

	private Label label32;

	private DataGridViewTextBoxColumn Ngaythang;

	private DataGridViewTextBoxColumn TrangthaiNK;

	private DataGridViewTextBoxColumn tenmaychitiet;

	private DataGridViewTextBoxColumn Giobatdau;

	private DataGridViewTextBoxColumn Gioketthuc;

	private DataGridViewTextBoxColumn Soca;

	private DataGridViewTextBoxColumn QC;

	private DataGridViewTextBoxColumn Baoduong;

	private DataGridViewTextBoxColumn Suco;

	private DataGridViewTextBoxColumn Khacphuc;

	private DataGridViewTextBoxColumn nguoithuchien;

	private Label label47;

	private TextBox txtPhoneKQ;

	private Label label2;

	private Button btnDocKQ;

	private RichTextBox txtTuVanKQ;

	private Label lblTrangThaiAI;

	private void loaddata()
	{
		//IL_0066: Unknown result type (might be due to invalid IL or missing references)
		//IL_006d: Expected Obj, but got Unknown
		//IL_01a0: Unknown result type (might be due to invalid IL or missing references)
		//IL_01a7: Expected Obj, but got Unknown
		//IL_01bc: Unknown result type (might be due to invalid IL or missing references)
		//IL_01c3: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtidkq.Text))
		{
			return;
		}
		string text = txtidkq.Text.Trim();
		string text2 = (text.Contains("-") ? text : (dttu.Value.ToString("ddMMyy") + "-" + text));
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				DataTable dataTable = new DataTable();
				dataTable.Columns.Add("STT_HienThi", typeof(string));
				dataTable.Columns.Add("MaXN", typeof(string));
				dataTable.Columns.Add("Tên Xét Nghiệm", typeof(string));
				dataTable.Columns.Add("Kết Quả", typeof(string));
				dataTable.Columns.Add("Bình Thường", typeof(string));
				dataTable.Columns.Add("Đơn vị", typeof(string));
				dataTable.Columns.Add("Máy XN", typeof(string));
				dataTable.Columns.Add("MinVal", typeof(double));
				dataTable.Columns.Add("MaxVal", typeof(double));
				dataTable.Columns.Add("Nhóm", typeof(string));
				string text3 = "SELECT DM.STT, DM.MaXN, DM.TenHienThi, DM.GTBT, DM.DonVi, DM.MIN, DM.MAX, DM.Nhom, DM.PROFILE, \r\n                       KQ.GIATRI, KQ.Tenmay \r\n                FROM `DANHMUC` DM \r\n                INNER JOIN `KETQUA` KQ ON DM.MaXN = KQ.MAXN \r\n                WHERE KQ.STT = @stt AND (KQ.TrangThai IS NULL OR KQ.TrangThai <> 'DEL') \r\n                ORDER BY DM.STT + 0 ASC";
				MySqlCommand val2 = new MySqlCommand(text3, val);
				val2.Parameters.AddWithValue("@stt", (object)text2);
				MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
				DataTable dataTable2 = new DataTable();
				((DbDataAdapter)(object)val3).Fill(dataTable2);
				string text4 = "";
				int num = 1;
				foreach (DataRow row in dataTable2.Rows)
				{
					string text5 = row["Nhom"].ToString();
					if (text5 != text4)
					{
						text4 = text5;
						DataRow dataRow2 = dataTable.NewRow();
						dataRow2["Tên Xét Nghiệm"] = text4.ToUpper() ?? "";
						dataRow2["Nhóm"] = "HEADER";
						dataTable.Rows.Add(dataRow2);
					}
					DataRow dataRow3 = dataTable.NewRow();
					string text6 = row["MaXN"].ToString().Trim();
					string value = row["PROFILE"].ToString().Trim();
					string text7 = row["GIATRI"].ToString().Trim();
					string value2 = row["Tenmay"].ToString();
					if (!string.IsNullOrEmpty(value) && !text6.Equals(value, StringComparison.OrdinalIgnoreCase))
					{
						dataRow3["STT_HienThi"] = "";
						dataRow3["Tên Xét Nghiệm"] = "      - " + row["TenHienThi"].ToString();
					}
					else
					{
						dataRow3["STT_HienThi"] = num.ToString();
						dataRow3["Tên Xét Nghiệm"] = "   " + row["TenHienThi"].ToString();
						num++;
					}
					dataRow3["MaXN"] = text6;
					dataRow3["Kết Quả"] = ((text7 == "-" || text7 == "") ? "" : text7);
					dataRow3["Bình Thường"] = row["GTBT"].ToString();
					dataRow3["Đơn vị"] = row["DonVi"].ToString();
					dataRow3["Máy XN"] = value2;
					dataRow3["MinVal"] = (double.TryParse(row["MIN"].ToString(), out var result) ? result : (-999999.0));
					dataRow3["MaxVal"] = (double.TryParse(row["MAX"].ToString(), out var result2) ? result2 : 999999.0);
					dataRow3["Nhóm"] = "DATA";
					dataTable.Rows.Add(dataRow3);
				}
				dgvKQ.DataSource = null;
				dgvKQ.DataSource = dataTable;
				FormatGridView();
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi hiển thị dữ liệu MariaDB: " + ex.Message);
		}
	}

	private void FormatGridView()
	{
		if (dgvKQ.Columns["MaXN"] != null)
		{
			dgvKQ.Columns["MaXN"].Visible = false;
		}
		if (dgvKQ.Columns["MinVal"] != null)
		{
			dgvKQ.Columns["MinVal"].Visible = false;
		}
		if (dgvKQ.Columns["MaxVal"] != null)
		{
			dgvKQ.Columns["MaxVal"].Visible = false;
		}
		if (dgvKQ.Columns["Nhóm"] != null)
		{
			dgvKQ.Columns["Nhóm"].Visible = false;
		}
		dgvKQ.Columns["STT_HienThi"].HeaderText = "STT";
		dgvKQ.Columns["STT_HienThi"].Width = 40;
		dgvKQ.Columns["STT_HienThi"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
		dgvKQ.Columns["STT_HienThi"].DefaultCellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, FontStyle.Bold);
		dgvKQ.Columns["Kết Quả"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
		dgvKQ.Columns["Đơn vị"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
		dgvKQ.Columns["Bình thường"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
		dgvKQ.Columns["Bình thường"].Width = 120;
		dgvKQ.Columns["Kết Quả"].DefaultCellStyle.ForeColor = Color.Black;
		dgvKQ.Columns["Tên Xét Nghiệm"].Width = 400;
		dgvKQ.Columns["Tên Xét Nghiệm"].DefaultCellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, FontStyle.Regular);
		dgvKQ.AllowUserToAddRows = false;
	}

	private void loadAI(string stt)
	{
		//IL_000e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0014: Expected Obj, but got Unknown
		//IL_00a4: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ab: Expected Obj, but got Unknown
		try
		{
			DataTable dataTable = new DataTable();
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				MySqlCommand val2 = val.CreateCommand();
				try
				{
					((DbCommand)(object)val2).CommandText = "SELECT *\r\n                                   FROM `dangky` \r\n                                   WHERE (`Hoten` LIKE @tim OR `Donvi` LIKE @tim OR `STT` LIKE @tim) \r\n                                     AND DATE(`Ngaylam`) BETWEEN @tungay AND @denngay";
					val2.Parameters.AddWithValue("@tim", (object)("%" + stt + "%"));
					val2.Parameters.AddWithValue("@tungay", (object)dttu.Value.ToString("yyyy-MM-dd"));
					val2.Parameters.AddWithValue("@denngay", (object)dtden.Value.ToString("yyyy-MM-dd"));
					MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
					try
					{
						((DbDataAdapter)(object)val3).Fill(dataTable);
					}
					finally
					{
						((IDisposable)val3)?.Dispose();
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
			dgvdk.DataSource = dataTable;
			if (dgvdk.Columns.Count > 0)
			{
				if (dgvdk.Columns.Contains("STT"))
				{
					dgvdk.Columns["STT"].HeaderText = "STT";
				}
				if (dgvdk.Columns.Contains("Hoten"))
				{
					dgvdk.Columns["Hoten"].HeaderText = "Họ Tên";
				}
				if (dgvdk.Columns.Contains("Namsinh"))
				{
					dgvdk.Columns["Namsinh"].HeaderText = "Tuổi";
				}
				if (dgvdk.Columns.Contains("Gioitinh"))
				{
					dgvdk.Columns["Gioitinh"].HeaderText = "Giới";
				}
				if (dgvdk.Columns.Contains("Diachi"))
				{
					dgvdk.Columns["Diachi"].HeaderText = "Địa Chỉ";
				}
				if (dgvdk.Columns.Contains("Donvi"))
				{
					dgvdk.Columns["Donvi"].HeaderText = "Đơn Vị";
				}
				if (dgvdk.Columns.Contains("CCCD"))
				{
					dgvdk.Columns["CCCD"].HeaderText = "Số CCCD";
				}
				if (dgvdk.Columns.Contains("Bacsi"))
				{
					dgvdk.Columns["Bacsi"].HeaderText = "Bác Sĩ";
				}
				if (dgvdk.Columns.Contains("Nguoiduyet"))
				{
					dgvdk.Columns["Nguoiduyet"].HeaderText = "Người Duyệt";
				}
				if (dgvdk.Columns.Contains("Nguoiduyet"))
				{
					dgvdk.Columns["Nguoiduyet"].HeaderText = "Người Duyệt";
					dgvdk.Columns["Nguoiduyet"].Width = 120;
				}
			}
			lbtong.Text = dgvdk.Rows.Count.ToString();
			if (dgvdk.Rows.Count <= 0)
			{
				return;
			}
			dgvdk.Sort(dgvdk.Columns[0], ListSortDirection.Descending);
			foreach (DataGridViewRow item in (IEnumerable)dgvdk.Rows)
			{
				if (item.Cells["IN"].Value != null && item.Cells["IN"].Value.ToString().Trim().ToUpper() == "ĐÃ IN")
				{
					item.DefaultCellStyle.ForeColor = Color.Red;
				}
				else
				{
					item.DefaultCellStyle.ForeColor = Color.Black;
				}
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi hiển thị danh sách: " + ex.Message);
		}
	}

	private void loaddataten()
	{
		//IL_000e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0014: Expected Obj, but got Unknown
		//IL_00b3: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ba: Expected Obj, but got Unknown
		try
		{
			DataTable dataTable = new DataTable();
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				MySqlCommand val2 = val.CreateCommand();
				try
				{
					((DbCommand)(object)val2).CommandText = "SELECT *\r\n                                   FROM `dangky` \r\n                                   WHERE (`Hoten` LIKE @tim OR `Donvi` LIKE @tim OR `STT` LIKE @tim) \r\n                                     AND DATE(`Ngaylam`) BETWEEN @tungay AND @denngay";
					val2.Parameters.AddWithValue("@tim", (object)("%" + txttim.Text.Trim() + "%"));
					val2.Parameters.AddWithValue("@tungay", (object)dttu.Value.ToString("yyyy-MM-dd"));
					val2.Parameters.AddWithValue("@denngay", (object)dtden.Value.ToString("yyyy-MM-dd"));
					MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
					try
					{
						((DbDataAdapter)(object)val3).Fill(dataTable);
					}
					finally
					{
						((IDisposable)val3)?.Dispose();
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
			dgvdk.DataSource = dataTable;
			if (dgvdk.Columns.Count > 0)
			{
				if (dgvdk.Columns.Contains("STT"))
				{
					dgvdk.Columns["STT"].HeaderText = "STT";
				}
				if (dgvdk.Columns.Contains("Hoten"))
				{
					dgvdk.Columns["Hoten"].HeaderText = "Họ Tên";
				}
				if (dgvdk.Columns.Contains("Namsinh"))
				{
					dgvdk.Columns["Namsinh"].HeaderText = "Tuổi";
				}
				if (dgvdk.Columns.Contains("Gioitinh"))
				{
					dgvdk.Columns["Gioitinh"].HeaderText = "Giới";
				}
				if (dgvdk.Columns.Contains("Diachi"))
				{
					dgvdk.Columns["Diachi"].HeaderText = "Địa Chỉ";
				}
				if (dgvdk.Columns.Contains("Donvi"))
				{
					dgvdk.Columns["Donvi"].HeaderText = "Đơn Vị";
				}
				if (dgvdk.Columns.Contains("CCCD"))
				{
					dgvdk.Columns["CCCD"].HeaderText = "Số CCCD";
				}
				if (dgvdk.Columns.Contains("Bacsi"))
				{
					dgvdk.Columns["Bacsi"].HeaderText = "Bác Sĩ";
				}
				if (dgvdk.Columns.Contains("Nguoiduyet"))
				{
					dgvdk.Columns["Nguoiduyet"].HeaderText = "Người Duyệt";
				}
				if (dgvdk.Columns.Contains("Nguoiduyet"))
				{
					dgvdk.Columns["Nguoiduyet"].HeaderText = "Người Duyệt";
					dgvdk.Columns["Nguoiduyet"].Width = 120;
				}
			}
			lbtong.Text = dgvdk.Rows.Count.ToString();
			if (dgvdk.Rows.Count <= 0)
			{
				return;
			}
			dgvdk.Sort(dgvdk.Columns[0], ListSortDirection.Descending);
			foreach (DataGridViewRow item in (IEnumerable)dgvdk.Rows)
			{
				if (item.Cells["IN"].Value != null && item.Cells["IN"].Value.ToString().Trim().ToUpper() == "ĐÃ IN")
				{
					item.DefaultCellStyle.ForeColor = Color.Red;
				}
				else
				{
					item.DefaultCellStyle.ForeColor = Color.Black;
				}
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi hiển thị danh sách: " + ex.Message);
		}
	}

	public KSKTS(string hoTen, string user, string phanquyen)
	{
		//IL_000c: Unknown result type (might be due to invalid IL or missing references)
		//IL_0016: Expected Obj, but got Unknown
		InitializeComponent();
		hoTenNguoiDung = hoTen;
		userNguoiDung = user;
		QUYEN = phanquyen;
		DoubleBuffered = true;
		if (SystemInformation.TerminalServerSession)
		{
			return;
		}
		typeof(TabControl).InvokeMember("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.SetProperty, null, tabControl, new object[1] { true });
		foreach (TabPage tabPage in tabControl.TabPages)
		{
			typeof(Panel).InvokeMember("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.SetProperty, null, tabPage, new object[1] { true });
		}
	}

	public async Task NapHangLoatTuBangTamAsync()
	{
		int maxRetries = 3;
		int delayBetweenRetries = 500;
		try
		{
			await Task.Run(() =>
			{
				//IL_0070: Expected Obj, but got Unknown
				//IL_0014: Unknown result type (might be due to invalid IL or missing references)
				//IL_001a: Expected Obj, but got Unknown
				//IL_0035: Unknown result type (might be due to invalid IL or missing references)
				//IL_003c: Expected Obj, but got Unknown
				for (int i = 0; i < maxRetries; i++)
				{
					MySqlConnection val = new MySqlConnection(str);
					try
					{
						((DbConnection)(object)val).Open();
						MySqlTransaction val2 = val.BeginTransaction();
						try
						{
							string text = "\r\n                                    -- 1. Cập nhật kết quả từ bảng tạm vào bảng chính\r\n                                    UPDATE `KETQUA` K\r\n                                    INNER JOIN `KetQuaTam` T ON K.`STT` = T.`STT` AND K.`MAXN` = T.`MaXN`\r\n                                    SET K.`GIATRI` = T.`GiaTri`, K.`Tenmay` = T.`Tenmay`, K.`TrangThai` = 'UPL'\r\n                                    WHERE T.`GiaTri` IS NOT NULL AND T.`GiaTri` <> '' AND T.`GiaTri` <> '*'\r\n                                      AND (K.`GIATRI` IS NULL OR K.`GIATRI` = '')\r\n                                      AND K.`TrangThai` <> 'DEL';\r\n\r\n                                    -- 2. Đánh dấu bảng tạm đã xử lý xong (cho các dòng vừa nạp)\r\n                                    UPDATE `KetQuaTam` T\r\n                                    INNER JOIN `KETQUA` K ON T.`STT` = K.`STT` AND T.`MaXN` = K.`MAXN`\r\n                                    SET T.`TrangThai` = 'UPL'\r\n                                    WHERE K.`TrangThai` = 'UPL' AND K.`GIATRI` = T.`GiaTri`\r\n                                      AND (T.`TrangThai` IS NULL OR T.`TrangThai` <> 'UPL');\r\n\r\n                                    -- 3. Dọn dẹp bảng tạm (Đánh dấu 'UPL' cho những dòng mà bảng chính đã bị xóa - DEL)\r\n                                    UPDATE `KetQuaTam` T\r\n                                    INNER JOIN `KETQUA` K ON T.`STT` = K.`STT` AND T.`MaXN` = K.`MAXN`\r\n                                    SET T.`TrangThai` = 'UPL'\r\n                                    WHERE K.`TrangThai` = 'DEL'\r\n                                      AND (T.`TrangThai` IS NULL OR T.`TrangThai` <> 'UPL');";
							MySqlCommand val3 = new MySqlCommand(text, val, val2);
							try
							{
								((DbCommand)(object)val3).CommandTimeout = 300;
								((DbCommand)(object)val3).ExecuteNonQuery();
							}
							finally
							{
								((IDisposable)val3)?.Dispose();
							}
							((DbTransaction)(object)val2).Commit();
							break;
						}
						catch (MySqlException ex3)
						{
							MySqlException ex4 = ex3;
							((DbTransaction)(object)val2).Rollback();
							if (ex4.Number != 1213 || i >= maxRetries - 1)
							{
								throw;
							}
							Thread.Sleep(delayBetweenRetries);
						}
						finally
						{
							((IDisposable)val2)?.Dispose();
						}
					}
					catch (Exception)
					{
						if (i == maxRetries - 1)
						{
							throw;
						}
					}
					finally
					{
						((IDisposable)val)?.Dispose();
					}
				}
			});
			MessageBox.Show("Đã cập nhật dữ liệu máy xét nghiệm thành công!", "Thành công");
		}
		catch (Exception ex)
		{
			Exception ex2 = ex;
			WriteLog("Lỗi nạp hàng loạt: " + ex2.Message);
			MessageBox.Show("Có lỗi xảy ra: " + ex2.Message, "Lỗi");
		}
	}

	public async Task CapnhatUPL()
	{
		int maxRetries = 3;
		int delayBetweenRetries = 500;
		try
		{
			await Task.Run(() =>
			{
				//IL_0097: Expected Obj, but got Unknown
				//IL_0014: Unknown result type (might be due to invalid IL or missing references)
				//IL_001a: Expected Obj, but got Unknown
				//IL_0035: Unknown result type (might be due to invalid IL or missing references)
				//IL_003c: Expected Obj, but got Unknown
				for (int i = 0; i < maxRetries; i++)
				{
					MySqlConnection val = new MySqlConnection(str);
					try
					{
						((DbConnection)(object)val).Open();
						MySqlTransaction val2 = val.BeginTransaction();
						try
						{
							string text = "\r\n                                    -- 1. Cập nhật kết quả từ bảng tạm vào bảng chính\r\n                                    UPDATE `KETQUA` K\r\n                                    INNER JOIN `KetQuaTam` T ON K.`STT` = T.`STT` AND K.`MAXN` = T.`MaXN`\r\n                                    SET K.`GIATRI` = T.`GiaTri`, K.`Tenmay` = T.`Tenmay`, K.`TrangThai` = 'UPL'\r\n                                    WHERE T.`GiaTri` IS NOT NULL AND T.`GiaTri` <> '' AND T.`GiaTri` <> '*'\r\n                                      AND K.`TrangThai` <> 'DEL' AND T.`Trangthai`<> 'UPL'  AND T.`STT`=@stt;\r\n\r\n                                    -- 2. Đánh dấu bảng tạm đã xử lý xong (cho các dòng vừa nạp)\r\n                                    UPDATE `KetQuaTam` T\r\n                                    INNER JOIN `KETQUA` K ON T.`STT` = K.`STT` AND T.`MaXN` = K.`MAXN`\r\n                                    SET T.`TrangThai` = 'UPL'\r\n                                    WHERE K.`TrangThai` = 'UPL' AND K.`GIATRI` = T.`GiaTri`\r\n                                      AND (T.`TrangThai` IS NULL OR T.`TrangThai` <> 'UPL');\r\n\r\n                                    -- 3. Dọn dẹp bảng tạm (Đánh dấu 'UPL' cho những dòng mà bảng chính đã bị xóa - DEL)\r\n                                    UPDATE `KetQuaTam` T\r\n                                    INNER JOIN `KETQUA` K ON T.`STT` = K.`STT` AND T.`MaXN` = K.`MAXN`\r\n                                    SET T.`TrangThai` = 'UPL'\r\n                                    WHERE K.`TrangThai` = 'DEL'\r\n                                      AND (T.`TrangThai` IS NULL OR T.`TrangThai` <> 'UPL');";
							MySqlCommand val3 = new MySqlCommand(text, val, val2);
							try
							{
								val3.Parameters.AddWithValue("@stt", (object)txtidkqmay.Text.Trim());
								((DbCommand)(object)val3).CommandTimeout = 300;
								((DbCommand)(object)val3).ExecuteNonQuery();
							}
							finally
							{
								((IDisposable)val3)?.Dispose();
							}
							((DbTransaction)(object)val2).Commit();
							break;
						}
						catch (MySqlException ex3)
						{
							MySqlException ex4 = ex3;
							((DbTransaction)(object)val2).Rollback();
							if (ex4.Number != 1213 || i >= maxRetries - 1)
							{
								throw;
							}
							Thread.Sleep(delayBetweenRetries);
						}
						finally
						{
							((IDisposable)val2)?.Dispose();
						}
					}
					catch (Exception)
					{
						if (i == maxRetries - 1)
						{
							throw;
						}
					}
					finally
					{
						((IDisposable)val)?.Dispose();
					}
				}
			});
			MessageBox.Show("Đã cập nhật dữ liệu máy xét nghiệm thành công!", "Thành công");
		}
		catch (Exception ex)
		{
			Exception ex2 = ex;
			WriteLog("Lỗi nạp hàng loạt: " + ex2.Message);
			MessageBox.Show("Có lỗi xảy ra: " + ex2.Message, "Lỗi");
		}
	}

	private void WriteLog(string message)
	{
		try
		{
			string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "service_log.txt");
			string contents = string.Format("{0}: {1}{2}", DateTime.Now.ToString("dd/MM HH:mm:ss"), message, Environment.NewLine);
			File.AppendAllText(path, contents);
		}
		catch
		{
		}
	}

	private void KSKTS_Load(object sender, EventArgs e)
	{
		if (QUYEN == "ADMIN")
		{
			txtTuVanKQ.ReadOnly = false;
			btnDocKQ.Enabled = true;
		}
		dgvnhatkymay.Columns["Suco"].ReadOnly = false;
		dgvnhatkymay.Columns["Khacphuc"].ReadOnly = false;
		string text = "";
		if (ApplicationDeployment.IsNetworkDeployed)
		{
			Version currentVersion = ApplicationDeployment.CurrentDeployment.CurrentVersion;
			text = $"V{currentVersion.Major}.{currentVersion.Minor}.{currentVersion.Build}.{currentVersion.Revision}";
		}
		else
		{
			text = "Debug Mode " + Assembly.GetExecutingAssembly().GetName().Version.ToString();
		}
		string arg = File.GetLastWriteTime(Assembly.GetExecutingAssembly().Location).ToString("dd/MM/yyyy HH:mm");
		Text += $" - [{text}] - [Build: {arg}]";
		if (QUYEN == "NV")
		{
			tabControl.TabPages.Remove(tabxoa);
			label25.Visible = false;
			label24.Visible = false;
			label27.Visible = false;
			label29.Visible = false;
			txtkq.Visible = false;
			cbnhommayamtinh.Visible = false;
			cbmaxnnhapAmtinh.Visible = false;
			btnCapnhatAmtinh.Visible = false;
			label26.Visible = false;
			txtmadonvikham.Visible = false;
			ckthanhtoan.Visible = false;
		}
		if (QUYEN == "KETOAN")
		{
			tabControl.TabPages.Remove(tabxoa);
			label25.Visible = false;
			label24.Visible = false;
			cbmaxnnhapAmtinh.Visible = false;
			btnCapnhatAmtinh.Visible = false;
			label26.Visible = false;
			txtmadonvikham.Visible = false;
		}
		if (QUYEN == "ADMIN")
		{
			ckthanhtoan.Visible = false;
		}
		this.Icon = QLKhamsuckhoe.UIHelper.AppIcon;
		this.Text = "QLab Pro v" + Application.ProductVersion + " - Khoa Xét nghiệm - Giải phẫu bệnh lý - Viện Y học Hải quân";
		TryLoadInitialMySqlData();
		Loadmay();
		txttendaydu.Visible = false;
		txtuser.Visible = false;
		txtpass.Visible = false;
		btnsuatk.Visible = false;
		btnthemtk.Visible = false;
		labelten.Visible = false;
		labeltk.Visible = false;
		labelmk.Visible = false;
		labelnhapid.Visible = false;
		txtIDmoi.Visible = false;
		btnupdateID.Visible = false;
		dgvdk.DefaultCellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, FontStyle.Regular);
		dgvKQ.DefaultCellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, FontStyle.Regular);
		dgvdk.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
		dgvdk.MultiSelect = true;
		loaddataten();
		FormChidinh formChidinh = new FormChidinh(hoTenNguoiDung);
		formChidinh.TopLevel = false;
		formChidinh.FormBorderStyle = FormBorderStyle.None;
		formChidinh.Dock = DockStyle.Fill;
		tabControl.SuspendLayout();
		formChidinh.TopLevel = false;
		formChidinh.FormBorderStyle = FormBorderStyle.None;
		formChidinh.Dock = DockStyle.Fill;
		tabthongtin.Controls.Clear();
		cbduyet.Text = hoTenNguoiDung;
		tabthongtin.Controls.Add(formChidinh);
		formChidinh.Show();
		tabControl.ResumeLayout(performLayout: true);
	}

	public void XuLyVaLuuEgfrTuDong(string sttBenhNhan, double giaTriCrea)
	{
		//IL_001f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0025: Expected Obj, but got Unknown
		//IL_0036: Unknown result type (might be due to invalid IL or missing references)
		//IL_003c: Expected Obj, but got Unknown
		//IL_02f7: Unknown result type (might be due to invalid IL or missing references)
		//IL_02fe: Expected Obj, but got Unknown
		//IL_03c3: Unknown result type (might be due to invalid IL or missing references)
		//IL_03ca: Expected Obj, but got Unknown
		//IL_035a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0361: Expected Obj, but got Unknown
		if (giaTriCrea <= 0.0)
		{
			return;
		}
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "\r\n                SELECT D.`Gioitinh`, D.`Namsinh`, K.`ThoiGian` as ThoiGianCrea\r\n                FROM `dangky` D\r\n                LEFT JOIN `KETQUA` K ON D.`STT` = K.`STT` AND K.`MAXN` = 'CRE' AND K.`TrangThai` <> 'DEL'\r\n                WHERE D.`STT` = @stt \r\n                ORDER BY K.`ThoiGian` DESC LIMIT 1";
			MySqlCommand val2 = new MySqlCommand(text, val);
			val2.Parameters.AddWithValue("@stt", (object)sttBenhNhan);
			string text2 = "";
			string text3 = "";
			DateTime dateTime = DateTime.Now;
			MySqlDataReader val3 = val2.ExecuteReader();
			try
			{
				if (!((DbDataReader)(object)val3).Read())
				{
					return;
				}
				text2 = ((DbDataReader)(object)val3)["Gioitinh"].ToString().Trim();
				text3 = ((DbDataReader)(object)val3)["Namsinh"].ToString().Trim();
				if (((DbDataReader)(object)val3)["ThoiGianCrea"] != DBNull.Value)
				{
					dateTime = Convert.ToDateTime(((DbDataReader)(object)val3)["ThoiGianCrea"]);
				}
			}
			finally
			{
				((IDisposable)val3)?.Dispose();
			}
			int result = 0;
			if (text3.Length >= 4)
			{
				string s = text3.Substring(text3.Length - 4);
				int.TryParse(s, out result);
			}
			if (result == 0)
			{
				return;
			}
			int num = dateTime.Year - result;
			if (num <= 0)
			{
				num = 1;
			}
			bool flag = text2.Equals("Nam", StringComparison.OrdinalIgnoreCase);
			double num2 = 0.0;
			if (flag)
			{
				num2 = ((!(giaTriCrea <= 79.56)) ? (142.0 * Math.Pow(giaTriCrea / 88.4 / 0.9, -1.2) * Math.Pow(0.9938, num)) : (142.0 * Math.Pow(giaTriCrea / 88.4 / 0.9, -0.301) * Math.Pow(0.9938, num)));
			}
			else
			{
				num2 = ((!(giaTriCrea <= 61.88)) ? (142.0 * Math.Pow(giaTriCrea / 88.4 / 0.7, -1.2) * Math.Pow(0.9938, num) * 1.012) : (142.0 * Math.Pow(giaTriCrea / 88.4 / 0.7, -0.241) * Math.Pow(0.9938, num) * 1.012));
			}
			string text4 = Math.Round(num2, 1).ToString();
			string text5 = dateTime.ToString("yyyy-MM-dd HH:mm:ss");
			string text6 = "SELECT COUNT(*) FROM `KETQUA` WHERE `STT` = @stt AND `MAXN` = 'EGFR' AND `ThoiGian` = @thoigian AND `TrangThai` <> 'DEL'";
			int num3 = 0;
			MySqlCommand val4 = new MySqlCommand(text6, val);
			try
			{
				val4.Parameters.AddWithValue("@stt", (object)sttBenhNhan);
				val4.Parameters.AddWithValue("@thoigian", (object)text5);
				num3 = Convert.ToInt32(((DbCommand)(object)val4).ExecuteScalar());
			}
			finally
			{
				((IDisposable)val4)?.Dispose();
			}
			if (num3 > 0)
			{
				string text7 = "\r\n                    UPDATE `KETQUA` \r\n                    SET `GIATRI` = @giatri, `TrangThai` = 'AUTO' \r\n                    WHERE `STT` = @stt AND `MAXN` = 'EGFR' AND `ThoiGian` = @thoigian AND `TrangThai` <> 'DEL'";
				MySqlCommand val5 = new MySqlCommand(text7, val);
				try
				{
					val5.Parameters.AddWithValue("@giatri", (object)text4);
					val5.Parameters.AddWithValue("@stt", (object)sttBenhNhan);
					val5.Parameters.AddWithValue("@thoigian", (object)text5);
					((DbCommand)(object)val5).ExecuteNonQuery();
					return;
				}
				finally
				{
					((IDisposable)val5)?.Dispose();
				}
			}
			string text8 = "\r\n                    INSERT INTO `KETQUA` (`STT`, `MAXN`, `GIATRI`, `ThoiGian`, `TrangThai`) \r\n                    VALUES (@stt, 'EGFR', @giatri, @thoigian, 'AUTO')";
			MySqlCommand val6 = new MySqlCommand(text8, val);
			try
			{
				val6.Parameters.AddWithValue("@stt", (object)sttBenhNhan);
				val6.Parameters.AddWithValue("@giatri", (object)text4);
				val6.Parameters.AddWithValue("@thoigian", (object)text5);
				((DbCommand)(object)val6).ExecuteNonQuery();
			}
			finally
			{
				((IDisposable)val6)?.Dispose();
			}
		}
		catch
		{
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void LoadmayNK()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT `STT`, `TenMay`, `MaThietbi`, `HangSX`, `Vitrimay` FROM `danhsachmay` ORDER BY `STT` + 0 ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dataTable);
			dgvdanhsachmay.DataSource = dataTable;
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

	public void HienThiNhatKy(string tenMay, DateTime tuNgay, DateTime denNgay)
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_003d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0043: Expected Obj, but got Unknown
		//IL_00a1: Unknown result type (might be due to invalid IL or missing references)
		//IL_00a7: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "\r\n                SELECT \r\n                    t.Ngay, \r\n                    t.Tenmay, \r\n                    TIME(IF(t.Soca = 0, v.ThoiGianBatDau, t.ThoiGianBatDau)) as BatDau,\r\n                    TIME(IF(t.Soca = 0, v.ThoiGianKetThuc, t.ThoiGianKetThuc)) as KetThuc,\r\n                    IF(t.Soca = 0, v.SoXetNghiem, t.Soca) as SoCa,\r\n                    IF(t.Soca = 0, \r\n                        (CASE WHEN v.CoQC = 1 THEN 'Có' ELSE 'Không' END), \r\n                        (CASE WHEN t.CoQC = 1 THEN 'Có' ELSE 'Không' END)\r\n                    ) as QC,\r\n                    t.baoduong as 'Bảo dưỡng', \r\n                    t.Suco as 'Suco',\r\n                    t.Khacphuc as 'Khacphuc',\r\n                    t.nguoithuchien as 'Người trực',\r\n                    t.TrangThai as 'Trangthai'\r\n                FROM nhatkymay t \r\n                LEFT JOIN vw_CalculateMachineData v ON t.Ngay = v.Ngay AND t.Tenmay = v.Tenmay\r\n                WHERE t.Ngay BETWEEN @tuNgay AND @denNgay";
			if (tenMay != "Tất cả")
			{
				text += " AND t.Tenmay = @tenMay";
			}
			MySqlCommand val2 = new MySqlCommand(text, val);
			val2.Parameters.AddWithValue("@tuNgay", (object)tuNgay.ToString("yyyy-MM-dd"));
			val2.Parameters.AddWithValue("@denNgay", (object)denNgay.ToString("yyyy-MM-dd"));
			if (tenMay != "Tất cả")
			{
				val2.Parameters.AddWithValue("@tenMay", (object)tenMay);
			}
			MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val3).Fill(dataTable);
			dgvnhatkymay.DataSource = dataTable;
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

	private void DinhDangLuoi()
	{
		dgvnhatkymay.Columns["SoCa"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
		dgvnhatkymay.Columns["QC"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
		dgvnhatkymay.Columns["QC"].DefaultCellStyle.ForeColor = Color.Red;
		dgvnhatkymay.Columns["QC"].DefaultCellStyle.Font = new System.Drawing.Font(dgvnhatkymay.Font, FontStyle.Bold);
		dgvnhatkymay.Columns["Ngay"].DefaultCellStyle.Format = "dd/MM/yyyy";
		dgvnhatkymay.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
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
			cbnhomdanhmuc.DataSource = dataTable;
			cbnhomdanhmuc.DisplayMember = "TENNHOM";
			cbnhomdanhmuc.ValueMember = "TENNHOM";
			cbnhomdanhmuc.SelectedIndex = -1;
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

	public void LoadDgvXoa()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_0038: Unknown result type (might be due to invalid IL or missing references)
		//IL_003e: Expected Obj, but got Unknown
		//IL_00b7: Unknown result type (might be due to invalid IL or missing references)
		//IL_00bd: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT v.NgayXoa, v.NguoiXoa, v.STT, v.HoTen, v.HanhDong, \r\n                                  IFNULL(k.MaXN, 'Chưa có chỉ định') as TENXN, \r\n                                  IFNULL(k.Giatri, 'Chưa có KQ') as KETQUA, \r\n                                  k.Tenmay\r\n                           FROM BANGLUUVET v\r\n                           LEFT JOIN KETQUA k ON v.STT = k.STT\r\n                           WHERE v.NgayXoa BETWEEN @tuNgay AND @denNgay AND v.STT like'%" + txtidxoa.Text.Trim() + "%' AND (k.TrangThai = 'DEL' OR k.TrangThai IS NULL) ORDER BY v.NgayXoa DESC";
			MySqlCommand val2 = new MySqlCommand(text, val);
			val2.Parameters.AddWithValue("@tuNgay", (object)dttuxoa.Value.Date);
			val2.Parameters.AddWithValue("@denNgay", (object)dtdenxoa.Value.Date.AddDays(1.0).AddSeconds(-1.0));
			MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val3).Fill(dataTable);
			dgvthongtinxoa.DataSource = dataTable;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi hiển thị dữ liệu xóa: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void Loadmay()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT `Tenmay` FROM `DANHSACHMAY`";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dataTable);
			cbmaykq.DataSource = dataTable;
			cbmaykq.DisplayMember = "Tenmay";
			cbmaykq.ValueMember = "Tenmay";
			cbmaykq.SelectedIndex = -1;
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

	private void taikhoan()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_002e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0034: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT `User`,`Hoten`,`CHUKY` FROM `DANGNHAP` Where USER='" + userNguoiDung + "' ";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			dtDUYET = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dtDUYET);
			dgvtaikhoan.DataSource = null;
			dgvtaikhoan.DataSource = dtDUYET;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi nạp danh sách người duyệt: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void LoadCombomaxnAmtinh()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT * FROM `DANHMUC` ORDER BY `STT` + 0 ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dataTable);
			cbmaxnnhapAmtinh.DataSource = dataTable;
			cbmaxnnhapAmtinh.DisplayMember = "MaXN";
			cbmaxnnhapAmtinh.ValueMember = "MaXN";
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi nạp mã xét nghiệm: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void LoadComboduyet()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT * FROM `DANGNHAP` ORDER BY `STT` + 0 ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			dtDUYET = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dtDUYET);
			cbduyet.DataSource = dtDUYET;
			cbduyet.DisplayMember = "HOTEN";
			cbduyet.ValueMember = "HOTEN";
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi nạp danh sách người duyệt: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void LoadDanhMuc()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_0033: Unknown result type (might be due to invalid IL or missing references)
		//IL_0039: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT `STT`,`MAXN`,`TENHIENTHI`,`DONVI`,`MIN`,`MAX`,`GTBT`,`NHOM`,`PROFILE`,`GIA` FROM `DANHMUC` Where `NHOM`like '%" + cbnhomdanhmuc.Text + "%' ORDER BY `STT` + 0 ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dataTable);
			dgvDM.DataSource = dataTable;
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

	private void txtnamsinh_KeyPress(object sender, KeyPressEventArgs e)
	{
		if (!char.IsDigit(e.KeyChar) && !char.IsControl(e.KeyChar))
		{
			e.Handled = true;
		}
	}

	private void dgvdk_CellContentClick(object sender, DataGridViewCellEventArgs e)
	{
	}

	private void KSKTS_FormClosed(object sender, FormClosedEventArgs e)
	{
		System.Windows.Forms.Application.Exit();
		if (conn != null)
		{
			if (((DbConnection)(object)conn).State == ConnectionState.Open)
			{
				((DbConnection)(object)conn).Close();
			}
			conn.Dispose();
		}
		GC.Collect();
		GC.WaitForPendingFinalizers();
	}

	private void btntim_Click(object sender, EventArgs e)
	{
		loaddataten();
	}

	private void txttim_TextChanged(object sender, EventArgs e)
	{
	}

	private void LoadCombomaxnkqmay()
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "SELECT * FROM `DANHMUC` ORDER BY CAST(`STT` AS UNSIGNED) ASC";
			MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
			DataTable dataTable = new DataTable();
			((DbDataAdapter)(object)val2).Fill(dataTable);
			cbmaxnkqmay.DataSource = dataTable;
			cbmaxnkqmay.DisplayMember = "MaXN";
			cbmaxnkqmay.ValueMember = "MaXN";
			cbmaxnkqmay.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
			cbmaxnkqmay.AutoCompleteSource = AutoCompleteSource.ListItems;
			cbmaxnkqmay.SelectedIndex = -1;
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

	private void dgvKQ_CellValueChanged(object sender, DataGridViewCellEventArgs e)
	{
		//IL_0191: Unknown result type (might be due to invalid IL or missing references)
		//IL_0198: Expected Obj, but got Unknown
		//IL_01ad: Unknown result type (might be due to invalid IL or missing references)
		//IL_01b4: Expected Obj, but got Unknown
		if (dgvKQ.DataSource == null || e.RowIndex < 0 || !(dgvKQ.Columns[e.ColumnIndex].Name == "Kết Quả"))
		{
			return;
		}
		if (lbtrangthai.Text == "ĐÃ IN")
		{
			MessageBox.Show("Phiếu đã in kết quả, không thể thay đổi dữ liệu!", "Cảnh báo");
			return;
		}
		string text = "";
		if (dgvKQ.Rows[e.RowIndex].Cells["MaXN"].Value != null)
		{
			text = dgvKQ.Rows[e.RowIndex].Cells["MaXN"].Value.ToString();
		}
		string text2 = "";
		if (dgvKQ.Rows[e.RowIndex].Cells["Kết Quả"].Value != null)
		{
			text2 = dgvKQ.Rows[e.RowIndex].Cells["Kết Quả"].Value.ToString().Trim();
		}
		string text3 = txtidkq.Text.Trim();
		if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(text3))
		{
			return;
		}
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text4 = "UPDATE `KETQUA` SET `GIATRI` = @giatri, `TrangThai` = 'SỬA' WHERE `STT` = @stt AND `MAXN` = @maxn AND (`TrangThai` IS NULL OR `TrangThai` <> 'DEL')";
			MySqlCommand val2 = new MySqlCommand(text4, val);
			try
			{
				val2.Parameters.AddWithValue("@giatri", (object)text2);
				val2.Parameters.AddWithValue("@stt", (object)text3);
				val2.Parameters.AddWithValue("@maxn", (object)text);
				((DbCommand)(object)val2).ExecuteNonQuery();
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
			dgvKQ.Rows[e.RowIndex].Cells["Kết Quả"].Style.BackColor = Color.Aqua;
		}
		catch (Exception ex)
		{
			Debug.WriteLine("Lỗi lưu MariaDB: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void dgvKQ_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			int index = dgvdk.CurrentRow.Index;
			dgvKQ.CurrentCell = dgvKQ[2, index + 1];
		}
	}

	private void ThucThiIn(DataRow rPatient, DataTable dtDM, MySqlConnection conn)
	{
		DataTable dataTable = new DataTable();
		dataTable.Columns.Add("STT", typeof(string));
		dataTable.Columns.Add("maxn");
		dataTable.Columns.Add("kq");
		dataTable.Columns.Add("gtbt");
		dataTable.Columns.Add("dvt");
		dataTable.Columns.Add("nhom");
		dataTable.Columns.Add("btmin", typeof(double));
		dataTable.Columns.Add("btmax", typeof(double));
		int num = 1;
		foreach (DataRow row in dtDM.Rows)
		{
			string text = row["MaXN"].ToString().Trim();
			if (!rPatient.Table.Columns.Contains(text))
			{
				continue;
			}
			string value = rPatient[text].ToString().Trim();
			if (!string.IsNullOrEmpty(value))
			{
				DataRow dataRow2 = dataTable.NewRow();
				string text2 = row["PROFILE"].ToString();
				if ((text2.Contains("CTM") && text != "CTM") || (text2.Contains("TPTNT") && text != "TPTNT") || (text2.Contains("PT") && text != "PT") || (text2.Contains("APTT") && text != "APTT") || (text2.Contains("FIB") && text != "FIB") || (text2.Contains("DGD") && text != "DGD"))
				{
					dataRow2["STT"] = "";
					dataRow2["maxn"] = "   -" + row["TenHienThi"].ToString();
				}
				else
				{
					dataRow2["STT"] = num.ToString();
					dataRow2["maxn"] = row["TenHienThi"].ToString().ToUpper();
					num++;
				}
				dataRow2["kq"] = value;
				dataRow2["gtbt"] = row["GTBT"].ToString();
				dataRow2["dvt"] = row["DonVi"].ToString();
				dataRow2["nhom"] = row["Nhom"].ToString();
				dataRow2["btmin"] = ((row["MIN"] != DBNull.Value && row["MIN"].ToString() != "") ? Convert.ToDouble(row["MIN"]) : (-999999.0));
				dataRow2["btmax"] = ((row["MAX"] != DBNull.Value && row["MAX"].ToString() != "") ? Convert.ToDouble(row["MAX"]) : 999999.0);
				dataTable.Rows.Add(dataRow2);
			}
		}
		inkq inkq2 = new inkq();
		((ReportDocument)inkq2).SetDataSource(dataTable);
		((ReportDocument)inkq2).SetParameterValue("pHoTen", (object)rPatient["hoten"].ToString());
		((ReportDocument)inkq2).SetParameterValue("pID", (object)rPatient["STT"].ToString());
		((ReportDocument)inkq2).SetParameterValue("pTuoi", (object)rPatient["namsinh"].ToString());
		((ReportDocument)inkq2).SetParameterValue("pGioiTinh", (object)rPatient["gioitinh"].ToString());
		((ReportDocument)inkq2).SetParameterValue("pChanDoan", (object)rPatient["Chandoan"].ToString());
		((ReportDocument)inkq2).SetParameterValue("pBacsi", (object)rPatient["Bacsi"].ToString());
		((ReportDocument)inkq2).PrintToPrinter(1, false, 0, 0);
		((ReportDocument)inkq2).Close();
		((Component)(object)inkq2).Dispose();
	}

	private void btnin_Click(object sender, EventArgs e)
	{
		//IL_0022: Unknown result type (might be due to invalid IL or missing references)
		//IL_0028: Expected Obj, but got Unknown
		//IL_0038: Unknown result type (might be due to invalid IL or missing references)
		//IL_003e: Expected Obj, but got Unknown
		//IL_0067: Unknown result type (might be due to invalid IL or missing references)
		//IL_006e: Expected Obj, but got Unknown
		//IL_00ab: Unknown result type (might be due to invalid IL or missing references)
		//IL_00b2: Expected Obj, but got Unknown
		//IL_00dd: Unknown result type (might be due to invalid IL or missing references)
		//IL_00e4: Expected Obj, but got Unknown
		//IL_020d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0214: Expected Obj, but got Unknown
		//IL_0583: Unknown result type (might be due to invalid IL or missing references)
		//IL_058a: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtidkq.Text))
		{
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "SELECT * FROM `dangky` WHERE `STT` = @stt";
				MySqlCommand val2 = new MySqlCommand(text, val);
				val2.Parameters.AddWithValue("@stt", (object)txtidkq.Text.Trim());
				DataTable dataTable = new DataTable();
				MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
				try
				{
					((DbDataAdapter)(object)val3).Fill(dataTable);
				}
				finally
				{
					((IDisposable)val3)?.Dispose();
				}
				if (dataTable.Rows.Count == 0)
				{
					return;
				}
				string text2 = "SELECT DM.STT, DM.MaXN, DM.TenHienThi, DM.GTBT, DM.DonVi, DM.MIN, DM.MAX, \r\n                           DM.Nhom, DM.PROFILE, KQ.GIATRI \r\n                    FROM `DANHMUC` DM \r\n                    INNER JOIN `KETQUA` KQ ON DM.MaXN = KQ.MAXN \r\n                    WHERE KQ.STT = @stt \r\n                    AND (KQ.TrangThai IS NULL OR KQ.TrangThai <> 'DEL') \r\n                    ORDER BY DM.STT + 0 ASC";
				MySqlCommand val4 = new MySqlCommand(text2, val);
				val4.Parameters.AddWithValue("@stt", (object)txtidkq.Text.Trim());
				DataTable dataTable2 = new DataTable();
				MySqlDataAdapter val5 = new MySqlDataAdapter(val4);
				try
				{
					((DbDataAdapter)(object)val5).Fill(dataTable2);
				}
				finally
				{
					((IDisposable)val5)?.Dispose();
				}
				DataTable dataTable3 = new DataTable();
				dataTable3.Columns.Add("STT", typeof(string));
				dataTable3.Columns.Add("maxn", typeof(string));
				dataTable3.Columns.Add("kq", typeof(string));
				dataTable3.Columns.Add("gtbt", typeof(string));
				dataTable3.Columns.Add("dvt", typeof(string));
				dataTable3.Columns.Add("nhom", typeof(string));
				dataTable3.Columns.Add("btmin", typeof(double));
				dataTable3.Columns.Add("btmax", typeof(double));
				dataTable3.Columns.Add("AnhChuKy", typeof(byte[]));
				byte[] value = null;
				string text3 = "SELECT ChuKy FROM `dangnhap` WHERE `HOTEN` = @ten";
				MySqlCommand val6 = new MySqlCommand(text3, val);
				try
				{
					val6.Parameters.AddWithValue("@ten", (object)cbduyet.Text.Trim());
					object obj = ((DbCommand)(object)val6).ExecuteScalar();
					if (obj != null && obj != DBNull.Value)
					{
						value = (byte[])obj;
					}
				}
				finally
				{
					((IDisposable)val6)?.Dispose();
				}
				int num = 1;
				foreach (DataRow row in dataTable2.Rows)
				{
					string value2 = row["GIATRI"].ToString().Trim();
					DataRow dataRow2 = dataTable3.NewRow();
					string text4 = row["MaXN"].ToString().Trim();
					string value3 = row["PROFILE"].ToString().Trim();
					if (!string.IsNullOrEmpty(value3) && !text4.Equals(value3, StringComparison.OrdinalIgnoreCase))
					{
						dataRow2["STT"] = "";
						dataRow2["maxn"] = "   - " + row["TenHienThi"].ToString();
					}
					else
					{
						dataRow2["STT"] = num.ToString();
						dataRow2["maxn"] = row["TenHienThi"].ToString();
						num++;
					}
					dataRow2["kq"] = value2;
					dataRow2["gtbt"] = row["GTBT"].ToString();
					dataRow2["dvt"] = row["DonVi"].ToString();
					dataRow2["nhom"] = row["Nhom"].ToString();
					dataRow2["btmin"] = (double.TryParse(row["MIN"].ToString(), out var result) ? result : (-999999.0));
					dataRow2["btmax"] = (double.TryParse(row["MAX"].ToString(), out var result2) ? result2 : 999999.0);
					dataRow2["AnhChuKy"] = value;
					dataTable3.Rows.Add(dataRow2);
				}
				Forminkq forminkq = new Forminkq();
				forminkq.hoten = txthotenkq.Text;
				forminkq.id = txtidkq.Text;
				forminkq.ns = txttuoikq.Text;
				forminkq.gioi = txtgioikq.Text;
				forminkq.dc = txtdiachikq.Text;
				forminkq.dv = txtDonvikq.Text;
				forminkq.cccd = txtcccdkq.Text;
				forminkq.duyet = cbduyet.Text;
				forminkq.chandoan = txtchandoankq.Text;
				forminkq.bacsi = txtbacsikq.Text;
				forminkq.dtinkq = dataTable3;
				forminkq.tbthongtin = dataTable;
				forminkq.Show();
				string text5 = "UPDATE `dangky` SET `IN` = 'ĐÃ IN', `Nguoiduyet` = @nguoi WHERE `STT` = @stt AND (`Nguoiduyet` is NULL or `Nguoiduyet` ='') ";
				MySqlCommand val7 = new MySqlCommand(text5, val);
				try
				{
					val7.Parameters.AddWithValue("@nguoi", (object)cbduyet.Text);
					val7.Parameters.AddWithValue("@stt", (object)txtidkq.Text.Trim());
					((DbCommand)(object)val7).ExecuteNonQuery();
				}
				finally
				{
					((IDisposable)val7)?.Dispose();
				}
				lbtrangthai.Text = "ĐÃ IN";
				dgvKQ.ReadOnly = true;
				if (dgvdk.CurrentRow != null)
				{
					dgvdk.CurrentRow.Cells["IN"].Value = "ĐÃ IN";
					dgvdk.CurrentRow.DefaultCellStyle.ForeColor = Color.Red;
				}
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi khi chuẩn bị bản in MariaDB: " + ex.Message);
		}
	}

	private void printDocument1_PrintPage(object sender, PrintPageEventArgs e)
	{
	}

	private void label2_Click(object sender, EventArgs e)
	{
	}

	private void button1_Click(object sender, EventArgs e)
	{
		saveFileDialog1.InitialDirectory = "D:\\Tổng hợp";
		saveFileDialog1.Title = "Lưu File Excel-By Nguyễn Quý Quỳnh";
		saveFileDialog1.FileName = "";
		saveFileDialog1.Filter = "Excel Files(2007)|*.xlsx";
		if (saveFileDialog1.ShowDialog() == DialogResult.OK)
		{
			Microsoft.Office.Interop.Excel.Application application = (Microsoft.Office.Interop.Excel.Application)Activator.CreateInstance(Marshal.GetTypeFromCLSID(new Guid("00024500-0000-0000-C000-000000000046")));
			application.Application.Workbooks.Add(Type.Missing);
			for (int i = 1; i < dgvdk.Columns.Count + 1; i++)
			{
				application.Cells[1, i] = dgvdk.Columns[i - 1].HeaderText;
			}
			for (int j = 0; j < dgvdk.Rows.Count; j++)
			{
				for (int k = 0; k < dgvdk.Columns.Count; k++)
				{
					application.Cells[j + 2, k + 1] = dgvdk.Rows[j].Cells[k].Value.ToString();
				}
			}
			application.ActiveWorkbook.SaveCopyAs(saveFileDialog1.FileName.ToString());
			application.ActiveWorkbook.Saved = true;
			MessageBox.Show("Bạn đã lưu thành công", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
			application.Quit();
		}
		else
		{
			MessageBox.Show("File chưa được lưu", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
		}
	}

	private void btnxuatkq_Click(object sender, EventArgs e)
	{
		//IL_0013: Unknown result type (might be due to invalid IL or missing references)
		//IL_0019: Expected Obj, but got Unknown
		//IL_0082: Unknown result type (might be due to invalid IL or missing references)
		//IL_0089: Expected Obj, but got Unknown
		//IL_00e8: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ef: Expected Obj, but got Unknown
		//IL_0127: Unknown result type (might be due to invalid IL or missing references)
		//IL_012e: Expected Obj, but got Unknown
		//IL_0157: Unknown result type (might be due to invalid IL or missing references)
		//IL_015e: Expected Obj, but got Unknown
		DataTable dataTable = new DataTable();
		DataTable dataTable2 = new DataTable();
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = dttu.Value.ToString("yyyy-MM-dd 00:00:00");
			string text2 = dtden.Value.ToString("yyyy-MM-dd 23:59:59");
			string text3 = "%" + txttim.Text.Trim() + "%";
			string text4 = "SELECT `STT`, `Hoten`, `Gioitinh`, `Namsinh`, `Diachi`,`Donvi`,`Ngaylam`\r\n                              FROM `dangky` \r\n                              WHERE (`Donvi` LIKE @tim OR @timHienTai = '') \r\n                              AND (`Ngaylam` BETWEEN @tu AND @den) \r\n                              ORDER BY `STT` + 0 ASC";
			MySqlCommand val2 = new MySqlCommand(text4, val);
			val2.Parameters.AddWithValue("@tim", (object)text3);
			val2.Parameters.AddWithValue("@timHienTai", (object)txttim.Text.Trim());
			val2.Parameters.AddWithValue("@tu", (object)text);
			val2.Parameters.AddWithValue("@den", (object)text2);
			MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
			((DbDataAdapter)(object)val3).Fill(dataTable);
			if (dataTable.Rows.Count == 0)
			{
				MessageBox.Show("Không tìm thấy bệnh nhân nào trong khoảng thời gian này!");
				return;
			}
			string text5 = "SELECT KQ.STT, DM.TenHienThi, KQ.Giatri \r\n                             FROM `KETQUA` KQ \r\n                             INNER JOIN `DANHMUC` DM ON KQ.MaXN = DM.MaXN \r\n                             INNER JOIN `dangky` D ON KQ.STT = D.STT\r\n                             WHERE D.Ngaylam BETWEEN @tu AND @den";
			MySqlCommand val4 = new MySqlCommand(text5, val);
			val4.Parameters.AddWithValue("@tu", (object)text);
			val4.Parameters.AddWithValue("@den", (object)text2);
			MySqlDataAdapter val5 = new MySqlDataAdapter(val4);
			((DbDataAdapter)(object)val5).Fill(dataTable2);
			List<string> list = (from r in dataTable2.AsEnumerable()
				select r.Field<string>("TenHienThi") into name
				where !string.IsNullOrEmpty(name)
				select name).Distinct().ToList();
			foreach (string item in list)
			{
				if (!dataTable.Columns.Contains(item))
				{
					dataTable.Columns.Add(item, typeof(string));
				}
			}
			foreach (DataRow row in dataTable.Rows)
			{
				string stt = row["STT"].ToString();
				EnumerableRowCollection<DataRow> enumerableRowCollection = from r in dataTable2.AsEnumerable()
					where r.Field<string>("STT") == stt
					select r;
				foreach (DataRow item2 in enumerableRowCollection)
				{
					string columnName = item2.Field<string>("TenHienThi");
					row[columnName] = item2.Field<string>("Giatri");
				}
			}
			ThucHienXuatExcel(dataTable);
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi kết nối MariaDB: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void ThucHienXuatExcel(DataTable dt)
	{
		saveFileDialog1.FileName = "BaoCao_TongHop_" + DateTime.Now.ToString("ddMMyy_HHmm");
		if (saveFileDialog1.ShowDialog() != DialogResult.OK)
		{
			return;
		}
		Microsoft.Office.Interop.Excel.Application application = (Microsoft.Office.Interop.Excel.Application)Activator.CreateInstance(Marshal.GetTypeFromCLSID(new Guid("00024500-0000-0000-C000-000000000046")));
		application.Workbooks.Add(Type.Missing);
		_Worksheet worksheet = (_Worksheet)(dynamic)application.ActiveSheet;
		for (int i = 0; i < dt.Columns.Count; i++)
		{
			Range range = (Range)(dynamic)worksheet.Cells[1, i + 1];
			range.set_Value(Type.Missing, (object)dt.Columns[i].ColumnName);
			range.Font.Bold = true;
			range.Interior.Color = ColorTranslator.ToOle(Color.LightGray);
		}
		int count = dt.Rows.Count;
		int count2 = dt.Columns.Count;
		object[,] array = new object[count, count2];
		for (int j = 0; j < count; j++)
		{
			for (int k = 0; k < count2; k++)
			{
				array[j, k] = dt.Rows[j][k].ToString();
			}
		}
		if (count > 0)
		{
			Range cell = (Range)(dynamic)worksheet.Cells[2, 1];
			Range cell2 = (Range)(dynamic)worksheet.Cells[count + 1, count2];
			Range range2 = worksheet.get_Range((object)cell, (object)cell2);
			range2.set_Value(Type.Missing, (object)array);
			range2.Borders.Weight = XlBorderWeight.xlThin;
		}
		worksheet.Columns.AutoFit();
		application.ActiveWorkbook.SaveAs(saveFileDialog1.FileName, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, XlSaveAsAccessMode.xlNoChange, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
		application.Quit();
		Marshal.ReleaseComObject(worksheet);
		Marshal.ReleaseComObject(application);
		MessageBox.Show("Đã xuất dữ liệu ra file Excel thành công!", "Thông báo");
	}

	private string GetValue(DataRow row, string columnName)
	{
		if (!row.Table.Columns.Contains(columnName) || row[columnName] == DBNull.Value)
		{
			return "";
		}
		return row[columnName].ToString().Trim();
	}

	private bool ThucThiInTrucTiep(DataRow rPatient, DataTable dtKQ_BenhNhan, DataTable dtDM, byte[] chuKy)
	{
		inkq inkq2 = new inkq();
		try
		{
			DataTable dataTable = new DataTable();
			dataTable.Columns.Add("STT", typeof(string));
			dataTable.Columns.Add("maxn", typeof(string));
			dataTable.Columns.Add("kq", typeof(string));
			dataTable.Columns.Add("gtbt", typeof(string));
			dataTable.Columns.Add("dvt", typeof(string));
			dataTable.Columns.Add("nhom", typeof(string));
			dataTable.Columns.Add("btmin", typeof(double));
			dataTable.Columns.Add("btmax", typeof(double));
			dataTable.Columns.Add("AnhChuKy", typeof(byte[]));
			int num = 1;
			foreach (DataRow row in dtDM.Rows)
			{
				string text = row["MaXN"].ToString().Trim();
				DataRow[] array = dtKQ_BenhNhan.Select("MaXN = '" + text + "'");
				if (array.Length != 0)
				{
					string value = array[0]["Giatri"].ToString().Trim();
					DataRow dataRow2 = dataTable.NewRow();
					string text2 = ((row["PROFILE"] != DBNull.Value) ? row["PROFILE"].ToString() : "");
					if (!string.IsNullOrEmpty(text2) && text != text2)
					{
						dataRow2["STT"] = "";
						dataRow2["maxn"] = "    -" + row["TenHienThi"].ToString();
					}
					else
					{
						dataRow2["STT"] = num++.ToString();
						dataRow2["maxn"] = row["TenHienThi"].ToString();
					}
					dataRow2["kq"] = value;
					dataRow2["gtbt"] = row["GTBT"].ToString();
					dataRow2["dvt"] = row["DonVi"].ToString();
					dataRow2["nhom"] = row["Nhom"].ToString();
					dataRow2["btmin"] = ((row["MIN"] != DBNull.Value && row["MIN"].ToString() != "") ? Convert.ToDouble(row["MIN"]) : (-9999.0));
					dataRow2["btmax"] = ((row["MAX"] != DBNull.Value && row["MAX"].ToString() != "") ? Convert.ToDouble(row["MAX"]) : 9999.0);
					dataRow2["AnhChuKy"] = chuKy;
					dataTable.Rows.Add(dataRow2);
				}
			}
			((ReportDocument)inkq2).SetDataSource(dataTable);
			SetTextReport(inkq2, "hoten", rPatient["Hoten"].ToString());
			SetTextReport(inkq2, "id", rPatient["STT"].ToString());
			SetTextReport(inkq2, "diachi", rPatient["Diachi"].ToString());
			SetTextReport(inkq2, "gioitinh", rPatient["Gioitinh"].ToString());
			SetTextReport(inkq2, "chandoan", rPatient["Chandoan"].ToString());
			SetTextReport(inkq2, "cccd", rPatient["CCCD"].ToString());
			SetTextReport(inkq2, "dv", rPatient["Donvi"].ToString());
			SetTextReport(inkq2, "bacsi", rPatient["Bacsi"].ToString());
			SetTextReport(inkq2, "namsinh", rPatient["Namsinh"].ToString());
			SetTextReport(inkq2, "duyet", cbduyet.Text);
			try
			{
				((ReportDocument)inkq2).PrintOptions.CustomPaperSource = null;
				((ReportDocument)inkq2).PrintOptions.PaperSource = (PaperSource)7;
				((ReportDocument)inkq2).PrintOptions.PrinterDuplex = (PrinterDuplex)2;
			}
			catch
			{
			}
			((ReportDocument)inkq2).PrintToPrinter(1, false, 0, 0);
			return true;
		}
		catch
		{
			return false;
		}
		finally
		{
			((ReportDocument)inkq2).Close();
			((Component)(object)inkq2).Dispose();
		}
	}

	private void SetTextReport(inkq rpt, string objectName, string value)
	{
		//IL_002b: Unknown result type (might be due to invalid IL or missing references)
		if (((ReportDocument)rpt).ReportDefinition.ReportObjects[objectName] != null)
		{
			((TextObject)((ReportDocument)rpt).ReportDefinition.ReportObjects[objectName]).Text = value;
		}
	}

	private void btnInDaChon_Click(object sender, EventArgs e)
	{
		//IL_0068: Unknown result type (might be due to invalid IL or missing references)
		//IL_006f: Expected Obj, but got Unknown
		//IL_007f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0086: Expected Obj, but got Unknown
		//IL_009d: Unknown result type (might be due to invalid IL or missing references)
		//IL_00a4: Expected Obj, but got Unknown
		//IL_0162: Unknown result type (might be due to invalid IL or missing references)
		//IL_0169: Expected Obj, but got Unknown
		//IL_018d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0194: Expected Obj, but got Unknown
		//IL_01e4: Unknown result type (might be due to invalid IL or missing references)
		//IL_01eb: Expected Obj, but got Unknown
		if (dgvdk.SelectedRows.Count == 0 || MessageBox.Show("Bạn muốn in: " + dgvdk.SelectedRows.Count + " bệnh nhân đã chọn?", "Xác nhận", MessageBoxButtons.YesNo) == DialogResult.No)
		{
			return;
		}
		DataTable dataTable = new DataTable();
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				MySqlDataAdapter val2 = new MySqlDataAdapter("SELECT * FROM DANHMUC ORDER BY CAST(STT AS UNSIGNED) ASC", val);
				((DbDataAdapter)(object)val2).Fill(dataTable);
				byte[] chuKy = null;
				string text = "SELECT ChuKy FROM dangnhap WHERE HOTEN = @ten";
				MySqlCommand val3 = new MySqlCommand(text, val);
				try
				{
					val3.Parameters.AddWithValue("@ten", (object)cbduyet.Text);
					object obj = ((DbCommand)(object)val3).ExecuteScalar();
					if (obj != null && obj != DBNull.Value)
					{
						chuKy = (byte[])obj;
					}
				}
				finally
				{
					((IDisposable)val3)?.Dispose();
				}
				for (int num = dgvdk.SelectedRows.Count - 1; num >= 0; num--)
				{
					DataGridViewRow dataGridViewRow = dgvdk.SelectedRows[num];
					string text2 = dataGridViewRow.Cells["STT"].Value.ToString();
					DataTable dataTable2 = new DataTable();
					MySqlDataAdapter val4 = new MySqlDataAdapter("SELECT * FROM dangky WHERE STT ='" + text2 + "'", val);
					((DbDataAdapter)(object)val4).Fill(dataTable2);
					DataTable dataTable3 = new DataTable();
					MySqlDataAdapter val5 = new MySqlDataAdapter("SELECT MaXN, Giatri FROM KETQUA WHERE STT ='" + text2 + "'AND (TrangThai IS NULL OR TrangThai <> 'DEL')", val);
					((DbDataAdapter)(object)val5).Fill(dataTable3);
					if (dataTable2.Rows.Count > 0 && ThucThiInTrucTiep(dataTable2.Rows[0], dataTable3, dataTable, chuKy))
					{
						string text3 = "UPDATE dangky SET `IN` = 'ĐÃ IN', `Nguoiduyet` = @duyet WHERE STT = @stt";
						MySqlCommand val6 = new MySqlCommand(text3, val);
						try
						{
							val6.Parameters.AddWithValue("@duyet", (object)cbduyet.Text);
							val6.Parameters.AddWithValue("@stt", (object)text2);
							((DbCommand)(object)val6).ExecuteNonQuery();
						}
						finally
						{
							((IDisposable)val6)?.Dispose();
						}
						dataGridViewRow.Cells["IN"].Value = "ĐÃ IN";
						dataGridViewRow.DefaultCellStyle.ForeColor = Color.Red;
					}
					System.Windows.Forms.Application.DoEvents();
				}
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
			MessageBox.Show("Đã hoàn tất in bệnh nhân đã chọn!");
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi MariaDB: " + ex.Message);
		}
	}

	private void label3_Click(object sender, EventArgs e)
	{
	}

	private void dgvdk_Sorted(object sender, EventArgs e)
	{
		foreach (DataGridViewRow item in (IEnumerable)dgvdk.Rows)
		{
			if (item.Cells["IN"].Value != null && item.Cells["IN"].Value.ToString() == "ĐÃ IN")
			{
				item.DefaultCellStyle.ForeColor = Color.Red;
			}
		}
	}

	private void dgvKQ_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
	{
		if (e.RowIndex < 0)
		{
			return;
		}
		object value = dgvKQ.Rows[e.RowIndex].Cells["Nhóm"].Value;
		object value2 = dgvKQ.Rows[e.RowIndex].Cells["Tên Xét Nghiệm"].Value;
		if (value != null && value.ToString() == "HEADER")
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, FontStyle.Bold);
			e.CellStyle.BackColor = Color.LightGray;
			e.CellStyle.ForeColor = Color.Black;
		}
		else if (value2 != null && value2.ToString().ToUpper().Contains("TỔNG PHÂN TÍCH TẾ BÀO MÁU"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else if (value2 != null && value2.ToString().ToUpper().Contains("ĐIỆN GIẢI ĐỒ"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else if (value2 != null && value2.ToString().ToUpper().Contains("TỔNG PHÂN TÍCH NƯỚC TIỂU"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else if (value2 != null && value2.ToString().Contains("Thời gian Prothrombin (PT)"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else if (value2 != null && value2.ToString().Contains("Thời gian Thromboplastin hoạt hoá từng phần(APTT)"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else if (value2 != null && value2.ToString().Contains("Định lượng Fibrinogen(Fib)"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else if (value2 != null && value2.ToString().Contains("Thời gian Thrombin(TT)"))
		{
			e.CellStyle.Font = new System.Drawing.Font("Times New Roman", 11f, FontStyle.Bold);
		}
		else
		{
			if (!(dgvKQ.Columns[e.ColumnIndex].Name == "Kết Quả") || e.Value == null)
			{
				return;
			}
			string text = e.Value.ToString().Trim();
			if (string.IsNullOrEmpty(text))
			{
				return;
			}
			if (double.TryParse(text, out var result))
			{
				object value3 = dgvKQ.Rows[e.RowIndex].Cells["MinVal"].Value;
				object value4 = dgvKQ.Rows[e.RowIndex].Cells["MaxVal"].Value;
				double result2 = 0.0;
				double result3 = 0.0;
				bool flag = value3 != null && double.TryParse(value3.ToString(), out result2);
				bool flag2 = value4 != null && double.TryParse(value4.ToString(), out result3);
				if (flag & flag2)
				{
					if (result > result3)
					{
						SetAbnormal(e);
					}
					if (result < result2)
					{
						SetAbnormalblue(e);
					}
				}
				else if (flag && !flag2)
				{
					if (result < result2)
					{
						SetAbnormalblue(e);
					}
				}
				else if ((!flag & flag2) && result > result3)
				{
					SetAbnormal(e);
				}
			}
			else
			{
				string text2 = text.ToUpper();
				if (text2.Contains("DƯƠNG") || text2.Contains("POS") || text2.Contains("(+)"))
				{
					SetAbnormal(e);
				}
			}
		}
	}

	private void SetAbnormalblue(DataGridViewCellFormattingEventArgs e)
	{
		e.CellStyle.Font = new System.Drawing.Font(dgvKQ.Font, FontStyle.Bold);
		e.CellStyle.ForeColor = Color.Blue;
	}

	private void SetAbnormal(DataGridViewCellFormattingEventArgs e)
	{
		e.CellStyle.Font = new System.Drawing.Font(dgvKQ.Font, FontStyle.Bold);
		e.CellStyle.ForeColor = Color.Red;
	}

	private void groupBox2_Enter(object sender, EventArgs e)
	{
	}

	private void textBox1_TextChanged(object sender, EventArgs e)
	{
	}

	private void label15_Click(object sender, EventArgs e)
	{
	}

	private async void btncapnhatKQ_Click(object sender, EventArgs e)
	{
		btncapnhatKQ.Enabled = false;
		btncapnhatKQ.Text = "Đang nạp dữ liệu, vui lòng đợi...";
		await NapHangLoatTuBangTamAsync();
		btncapnhatKQ.Text = "Cập nhật KQ";
		btncapnhatKQ.Enabled = true;
		loaddata();
	}

	private void dgvKQ_CellBeginEdit(object sender, DataGridViewCellCancelEventArgs e)
	{
		if (lbtrangthai.Text == "ĐÃ IN")
		{
			MessageBox.Show("Bệnh nhân đã in kết quả. Vui lòng mở khóa In nếu muốn sửa lại.", "Cảnh báo");
			e.Cancel = true;
		}
	}

	private void btnsuaKQ_Click(object sender, EventArgs e)
	{
		//IL_004b: Unknown result type (might be due to invalid IL or missing references)
		//IL_0051: Expected Obj, but got Unknown
		//IL_0064: Unknown result type (might be due to invalid IL or missing references)
		//IL_006b: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtidkq.Text))
		{
			MessageBox.Show("Vui lòng chọn bệnh nhân cần mở khóa!");
			return;
		}
		DialogResult dialogResult = MessageBox.Show("Bạn có chắc chắn muốn mở khóa để sửa lại kết quả cho bệnh nhân này?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
		if (dialogResult != DialogResult.Yes)
		{
			return;
		}
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "UPDATE `dangky` SET `IN` = NULL, `Nguoiduyet` = NULL WHERE `STT` = @stt";
			MySqlCommand val2 = new MySqlCommand(text, val);
			try
			{
				val2.Parameters.AddWithValue("@stt", (object)txtidkq.Text.Trim());
				int num = ((DbCommand)(object)val2).ExecuteNonQuery();
				if (num > 0)
				{
					MessageBox.Show("Đã mở khóa thành công! Bây giờ bạn có thể sửa kết quả hoặc nạp lại dữ liệu.", "Thông báo");
					lbtrangthai.Text = "";
					dgvKQ.ReadOnly = false;
					if (dgvdk.CurrentRow != null)
					{
						if (dgvdk.Columns.Contains("IN"))
						{
							dgvdk.CurrentRow.Cells["IN"].Value = DBNull.Value;
						}
						dgvdk.CurrentRow.DefaultCellStyle.ForeColor = Color.Black;
					}
				}
				else
				{
					MessageBox.Show("Không tìm thấy dữ liệu phù hợp để mở khóa.");
				}
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi khi mở khóa MariaDB: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private bool DaDuKetQua(string stt)
	{
		//IL_0008: Unknown result type (might be due to invalid IL or missing references)
		//IL_000e: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "\r\nSELECT COUNT(*)\r\nFROM ketqua k\r\nINNER JOIN danhmuc d ON k.MaXN = d.MaXN\r\nWHERE k.STT = @STT\r\n  AND k.TrangThai <> 'DEL'\r\n  AND (d.AI ='0')\r\n  AND (k.Giatri IS NULL OR TRIM(k.Giatri) = '')";
				MySqlCommand val2 = new MySqlCommand(text, val);
				try
				{
					val2.Parameters.AddWithValue("@STT", (object)stt);
					int num = Convert.ToInt32(((DbCommand)(object)val2).ExecuteScalar());
					return num == 0;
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
		catch
		{
			return false;
		}
	}

	private void dgvdk_CellEnter(object sender, DataGridViewCellEventArgs e)
	{
		int rowIndex = e.RowIndex;
		if (rowIndex >= 0)
		{
			txtidkq.Text = dgvdk.Rows[rowIndex].Cells[0].Value.ToString();
			txthotenkq.Text = dgvdk.Rows[rowIndex].Cells[1].Value.ToString();
			txttuoikq.Text = dgvdk.Rows[rowIndex].Cells[2].Value.ToString();
			txtgioikq.Text = dgvdk.Rows[rowIndex].Cells["Gioitinh"].Value.ToString();
			txtthoigiannhan.Text = dgvdk.Rows[rowIndex].Cells["Ngaylam"].Value.ToString();
			txtdiachikq.Text = dgvdk.Rows[rowIndex].Cells["Diachi"].Value.ToString();
			txtDonvikq.Text = dgvdk.Rows[rowIndex].Cells["Donvi"].Value.ToString();
			txtcccdkq.Text = dgvdk.Rows[rowIndex].Cells["CCCD"].Value.ToString();
			txtchandoankq.Text = dgvdk.Rows[rowIndex].Cells["Chandoan"].Value.ToString();
			txtbacsikq.Text = dgvdk.Rows[rowIndex].Cells["Bacsi"].Value.ToString();
			lbtrangthai.Text = dgvdk.Rows[rowIndex].Cells["IN"].Value.ToString();
			txtPhoneKQ.Text = dgvdk.Rows[rowIndex].Cells["Phone"].Value.ToString();
			txtTuVanKQ.Text = dgvdk.Rows[rowIndex].Cells["TuVanKQ"].Value.ToString();
			_noiDungCu = txtTuVanKQ.Text;
			lbvaoso.Text = dgvdk.Rows[rowIndex].Cells[12].Value.ToString();
			string text = dgvdk.Rows[rowIndex].Cells["Thanhtoan"].Value.ToString();
			if (text == "R")
			{
				ckthanhtoan.Checked = true;
				ckthanhtoan.Text = "Đã vào sổ";
				ckthanhtoan.ForeColor = Color.Blue;
			}
			else
			{
				ckthanhtoan.Checked = false;
				ckthanhtoan.Text = "Chưa vào sổ";
				ckthanhtoan.ForeColor = Color.Red;
			}
			if (txtTuVanKQ.Text == "")
			{
				lblTrangThaiAI.Text = "Chưa đọc KQ";
			}
			else
			{
				lblTrangThaiAI.Text = "Đã đọc KQ";
				lblTrangThaiAI.ForeColor = Color.Green;
			}
			loaddata();
		}
	}

	private void dgvdk_Enter(object sender, EventArgs e)
	{
	}

	private void label2_Click_1(object sender, EventArgs e)
	{
	}

	private void btnthemtk_Click(object sender, EventArgs e)
	{
		//IL_0031: Unknown result type (might be due to invalid IL or missing references)
		//IL_0037: Expected Obj, but got Unknown
		//IL_0048: Unknown result type (might be due to invalid IL or missing references)
		//IL_004f: Expected Obj, but got Unknown
		//IL_00ae: Unknown result type (might be due to invalid IL or missing references)
		//IL_00b5: Expected Obj, but got Unknown
		if (string.IsNullOrWhiteSpace(txtuser.Text))
		{
			return;
		}
		string text = txtuser.Text.Trim();
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text2 = "SELECT COUNT(*) FROM `dangnhap` WHERE `USER` = @user";
			MySqlCommand val2 = new MySqlCommand(text2, val);
			try
			{
				val2.Parameters.AddWithValue("@user", (object)text);
				if (Convert.ToInt32(((DbCommand)(object)val2).ExecuteScalar()) > 0)
				{
					MessageBox.Show("ID [" + text + "] đã tồn tại!");
					return;
				}
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
			string text3 = "INSERT INTO `dangnhap` ( `USER`, `PASSWORD`,`HOTEN`) VALUES (@USER, @PASSWORD, @HOTEN)";
			MySqlCommand val3 = new MySqlCommand(text3, val);
			try
			{
				val3.Parameters.AddWithValue("@USER", (object)text);
				val3.Parameters.AddWithValue("@PASSWORD", (object)txtpass.Text.Trim());
				val3.Parameters.AddWithValue("@HOTEN", (object)txttendaydu.Text.Trim());
				((DbCommand)(object)val3).ExecuteNonQuery();
			}
			finally
			{
				((IDisposable)val3)?.Dispose();
			}
			MessageBox.Show("Thêm thành công!");
			txtuser.Clear();
			txtpass.Clear();
			txttendaydu.Clear();
			txttendaydu.Visible = false;
			txtuser.Visible = false;
			txtpass.Visible = false;
			btnthemtk.Visible = false;
			btnthemtkmoi.Visible = true;
			labelten.Visible = false;
			labeltk.Visible = false;
			labelmk.Visible = false;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi lưu ID: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void btnsuatk_Click(object sender, EventArgs e)
	{
		//IL_0022: Unknown result type (might be due to invalid IL or missing references)
		//IL_0028: Expected Obj, but got Unknown
		//IL_0043: Unknown result type (might be due to invalid IL or missing references)
		//IL_0049: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtuser.Text))
		{
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = $"UPDATE `dangnhap` SET `PASSWORD` = @pas,`HOTEN`=@ten WHERE `USER` = @USER";
				MySqlCommand val2 = new MySqlCommand(text, val);
				try
				{
					val2.Parameters.AddWithValue("@pas", (object)txtpass.Text.Trim());
					val2.Parameters.AddWithValue("@ten", (object)txttendaydu.Text.Trim());
					val2.Parameters.AddWithValue("@USER", (object)txtuser.Text.Trim());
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
			MessageBox.Show("Thành công!");
			txttendaydu.Clear();
			txtuser.Clear();
			txtpass.Clear();
			txttendaydu.Visible = false;
			txtuser.Visible = false;
			txtpass.Visible = false;
			btnsuatk.Visible = false;
			btndoimk.Visible = true;
			labelten.Visible = false;
			labeltk.Visible = false;
			labelmk.Visible = false;
		}
		catch (Exception ex)
		{
			Debug.WriteLine("Lỗi cập nhật: " + ex.Message);
		}
	}

	private void btnchonanh_Click(object sender, EventArgs e)
	{
		using OpenFileDialog openFileDialog = new OpenFileDialog();
		openFileDialog.Filter = "Image Files(*.jpg; *.jpeg; *.png; *.bmp)|*.jpg; *.jpeg; *.png; *.bmp";
		if (openFileDialog.ShowDialog() == DialogResult.OK)
		{
			picChuky.Image = Image.FromFile(openFileDialog.FileName);
			picChuky.SizeMode = PictureBoxSizeMode.StretchImage;
			txtPath.Text = openFileDialog.FileName;
		}
	}

	private byte[] ImageToByteArray(PictureBox pic)
	{
		if (pic.Image == null)
		{
			return null;
		}
		using MemoryStream memoryStream = new MemoryStream();
		pic.Image.Save(memoryStream, ImageFormat.Png);
		return memoryStream.ToArray();
	}

	private void button2_Click(object sender, EventArgs e)
	{
		//IL_002f: Unknown result type (might be due to invalid IL or missing references)
		//IL_0035: Expected Obj, but got Unknown
		//IL_0045: Unknown result type (might be due to invalid IL or missing references)
		//IL_004c: Expected Obj, but got Unknown
		byte[] array = ImageToByteArray(picChuky);
		if (array == null)
		{
			MessageBox.Show("Vui lòng chọn ảnh trước khi lưu!");
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "UPDATE `dangnhap` SET `CHUKY` = @anh WHERE `USER` = @USER";
				MySqlCommand val2 = new MySqlCommand(text, val);
				try
				{
					val2.Parameters.AddWithValue("@anh", (object)array);
					val2.Parameters.AddWithValue("@USER", (object)txtuser.Text.Trim());
					int num = ((DbCommand)(object)val2).ExecuteNonQuery();
					if (num > 0)
					{
						MessageBox.Show("Đã lưu ảnh chữ ký vào Database thành công!");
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
			MessageBox.Show("Lỗi khi lưu ảnh: " + ex.Message);
		}
	}

	private void BindingDuLieuTaiKhoan(int rowIndex)
	{
		if (rowIndex < 0 || dgvtaikhoan.Rows.Count <= 0 || rowIndex >= dgvtaikhoan.Rows.Count)
		{
			return;
		}
		txtuser.Text = dgvtaikhoan.Rows[rowIndex].Cells[0].Value?.ToString() ?? "";
		txttendaydu.Text = dgvtaikhoan.Rows[rowIndex].Cells[1].Value?.ToString() ?? "";
		try
		{
			if (picChuky.Image != null)
			{
				picChuky.Image.Dispose();
				picChuky.Image = null;
			}
			object value = dgvtaikhoan.Rows[rowIndex].Cells["CHUKY"].Value;
			if (value != null && value != DBNull.Value)
			{
				byte[] buffer = (byte[])value;
				using MemoryStream stream = new MemoryStream(buffer);
				picChuky.Image = Image.FromStream(stream);
				picChuky.SizeMode = PictureBoxSizeMode.Zoom;
				return;
			}
			picChuky.Image = null;
		}
		catch (Exception)
		{
			picChuky.Image = null;
		}
	}

	private void dgvtaikhoan_CellClick(object sender, DataGridViewCellEventArgs e)
	{
		int rowIndex = e.RowIndex;
		if (rowIndex < 0)
		{
			return;
		}
		txtuser.Text = dgvtaikhoan.Rows[rowIndex].Cells[0].Value.ToString();
		txttendaydu.Text = dgvtaikhoan.Rows[rowIndex].Cells[1].Value.ToString();
		try
		{
			if (picChuky.Image != null)
			{
				picChuky.Image.Dispose();
				picChuky.Image = null;
			}
			object value = dgvtaikhoan.Rows[rowIndex].Cells["CHUKY"].Value;
			if (value != null && value != DBNull.Value)
			{
				byte[] buffer = (byte[])value;
				using MemoryStream stream = new MemoryStream(buffer);
				picChuky.Image = Image.FromStream(stream);
				picChuky.SizeMode = PictureBoxSizeMode.Zoom;
				return;
			}
			picChuky.Image = null;
		}
		catch (Exception)
		{
			picChuky.Image = null;
		}
	}

	private void dgvDM_CellEndEdit(object sender, DataGridViewCellEventArgs e)
	{
		//IL_00f1: Unknown result type (might be due to invalid IL or missing references)
		//IL_00f8: Expected Obj, but got Unknown
		//IL_010d: Unknown result type (might be due to invalid IL or missing references)
		//IL_0114: Expected Obj, but got Unknown
		//IL_01cb: Unknown result type (might be due to invalid IL or missing references)
		//IL_01d2: Expected Obj, but got Unknown
		//IL_0183: Unknown result type (might be due to invalid IL or missing references)
		//IL_018a: Expected Obj, but got Unknown
		if (dgvDM.DataSource == null || e.RowIndex < 0)
		{
			return;
		}
		DataGridViewRow dataGridViewRow = dgvDM.Rows[e.RowIndex];
		string text = dgvDM.Columns[e.ColumnIndex].DataPropertyName;
		if (string.IsNullOrEmpty(text))
		{
			text = dgvDM.Columns[e.ColumnIndex].Name;
		}
		object value = dataGridViewRow.Cells["Maxn"].Value;
		string text2 = ((value != null) ? value.ToString().Trim() : "");
		if (string.IsNullOrEmpty(text2))
		{
			return;
		}
		object value2 = dataGridViewRow.Cells[e.ColumnIndex].Value;
		string text3 = ((value2 != null) ? value2.ToString() : "");
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text4 = "SELECT COUNT(*) FROM `DANHMUC` WHERE `MaXN` = @maxn";
			MySqlCommand val2 = new MySqlCommand(text4, val);
			val2.Parameters.AddWithValue("@maxn", (object)text2);
			int num = Convert.ToInt32(((DbCommand)(object)val2).ExecuteScalar());
			if (num > 0)
			{
				if (text.ToLower() == "maxn")
				{
					return;
				}
				MessageBox.Show("Cập nhật thông tin vào maXN: " + text2);
				string text5 = "UPDATE `DANHMUC` SET `" + text + "` = @val WHERE `MaXN` = @maxn";
				MySqlCommand val3 = new MySqlCommand(text5, val);
				val3.Parameters.AddWithValue("@val", (object)text3);
				val3.Parameters.AddWithValue("@maxn", (object)text2);
				((DbCommand)(object)val3).ExecuteNonQuery();
			}
			else
			{
				string text6 = "INSERT INTO `DANHMUC` (MaXN, TenHienThi, STT,NHOM) VALUES (@maxn, @ten, @stt,@nhom)";
				MySqlCommand val4 = new MySqlCommand(text6, val);
				object value3 = dataGridViewRow.Cells["Tenxn"].Value;
				object value4 = dataGridViewRow.Cells["STTDM"].Value;
				val4.Parameters.AddWithValue("@maxn", (object)text2);
				val4.Parameters.AddWithValue("@ten", (object)((value3 != null) ? value3.ToString() : ""));
				val4.Parameters.AddWithValue("@stt", (object)((value4 != null) ? value4.ToString() : ""));
				val4.Parameters.AddWithValue("@nhom", (object)cbnhomdanhmuc.Text.Trim());
				((DbCommand)(object)val4).ExecuteNonQuery();
				dataGridViewRow.DefaultCellStyle.BackColor = Color.LightCyan;
			}
			dataGridViewRow.Cells[e.ColumnIndex].Style.ForeColor = Color.Blue;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi MariaDB: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void btntimkqmay_Click(object sender, EventArgs e)
	{
		LoadKetQuaTam();
	}

	private void btnupdateID_Click(object sender, EventArgs e)
	{
		string text = txtIDmoi.Text.Trim();
		string oldID = txtidkqmay.Text.Trim();
		string text2 = "";
		if (string.IsNullOrEmpty(text))
		{
			return;
		}
		if (IsNumeric(text))
		{
			text2 = DateTime.Now.ToString("ddMMyy") + "-" + text;
		}
		else
		{
			if (!text.Contains("-"))
			{
				MessageBox.Show("ID không hợp lệ. Chỉ nhập số thứ tự hoặc ddMMyy-số");
				return;
			}
			string[] array = text.Split('-');
			if (array.Length != 2 || array[0].Length != 6 || !IsNumeric(array[0]))
			{
				MessageBox.Show("Định dạng ddMMyy- số không đúng (Ví dụ: 060126-1)");
				return;
			}
			text2 = text;
		}
		CapNhatDatabase(oldID, text2);
		labelnhapid.Visible = false;
		txtIDmoi.Visible = false;
		btnupdateID.Visible = false;
	}

	private bool IsNumeric(string value)
	{
		return value.All(char.IsDigit);
	}

	private void CapNhatDatabase(string oldID, string newID)
	{
		//IL_0007: Unknown result type (might be due to invalid IL or missing references)
		//IL_000d: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "UPDATE `ketquatam` SET `STT` = @newID WHERE `STT` = @oldID AND `Tenmay`= @tenmay";
			MySqlCommand val2 = new MySqlCommand(text, val);
			val2.Parameters.AddWithValue("@newID", (object)newID);
			val2.Parameters.AddWithValue("@oldID", (object)oldID);
			val2.Parameters.AddWithValue("@tenmay", (object)cbmaykq.Text.Trim());
			int num = ((DbCommand)(object)val2).ExecuteNonQuery();
			if (num > 0)
			{
				MessageBox.Show("Đã đổi " + num + " kết quả từ " + oldID + " sang " + newID);
				txtidkqmay.Text = txtIDmoi.Text;
				txtIDmoi.Clear();
				LoadKetQuaTam();
			}
			else
			{
				MessageBox.Show("Không tìm thấy ID cũ để cập nhật.");
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi cập nhật: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private async void LoadKetQuaTam()
	{
		string ngayChon = dtngaykqmay.Value.ToString("yyyy-MM-dd");
		string tenMay = cbmaykq.Text;
		string idTimKiem = txtidkqmay.Text;
		string maXN = cbmaxnkqmay.Text.Trim();
		Cursor = Cursors.WaitCursor;
		try
		{
			DataTable dtkqmay = new DataTable();
			await Task.Run(() =>
			{
				//IL_0011: Unknown result type (might be due to invalid IL or missing references)
				//IL_0017: Expected Obj, but got Unknown
				//IL_0027: Unknown result type (might be due to invalid IL or missing references)
				//IL_002d: Expected Obj, but got Unknown
				//IL_00cc: Unknown result type (might be due to invalid IL or missing references)
				//IL_00d2: Expected Obj, but got Unknown
				MySqlConnection val = new MySqlConnection(str);
				try
				{
					((DbConnection)(object)val).Open();
					string text = "SELECT * FROM `ketquatam` \r\n                               WHERE DATE(`Thoigian`) = @ngay \r\n                               AND `Tenmay` LIKE @may \r\n                               AND `STT` LIKE @stt AND `MaXN` Like @ma\r\n                               ORDER BY Thoigian DESC \r\n                               LIMIT 1000";
					MySqlCommand val2 = new MySqlCommand(text, val);
					try
					{
						val2.Parameters.AddWithValue("@ngay", (object)ngayChon);
						val2.Parameters.AddWithValue("@may", (object)("%" + tenMay + "%"));
						val2.Parameters.AddWithValue("@stt", (object)("%" + idTimKiem + "%"));
						val2.Parameters.AddWithValue("@ma", (object)("%" + maXN + "%"));
						MySqlDataAdapter val3 = new MySqlDataAdapter(val2);
						try
						{
							((DbDataAdapter)(object)val3).Fill(dtkqmay);
						}
						finally
						{
							((IDisposable)val3)?.Dispose();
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
			});
			dgvkqmay.DataSource = dtkqmay;
		}
		catch (OutOfMemoryException)
		{
			MessageBox.Show("Dữ liệu quá lớn! Hãy lọc theo ID hoặc ngày cụ thể hơn.", "Tràn bộ nhớ");
		}
		catch (Exception ex2)
		{
			Exception ex3 = ex2;
			WriteLog("Lỗi LoadKetQuaTam: " + ex3.Message);
			MessageBox.Show("Lỗi: " + ex3.Message);
		}
		finally
		{
			Cursor = Cursors.Default;
		}
	}

	private void txtIDmoi_Leave(object sender, EventArgs e)
	{
		if (IsNumeric(txtIDmoi.Text.Trim()) && txtIDmoi.Text != "")
		{
			txtIDmoi.Text = DateTime.Now.ToString("ddMMyy") + "-" + txtIDmoi.Text.Trim();
		}
	}

	private void dgvkqmay_CellClick(object sender, DataGridViewCellEventArgs e)
	{
		if (e.RowIndex >= 0)
		{
			txtidkqmay.Text = dgvkqmay.Rows[e.RowIndex].Cells["IDkqmay"].Value.ToString();
		}
	}

	private void btndoiID_Click(object sender, EventArgs e)
	{
		labelnhapid.Visible = true;
		txtIDmoi.Visible = true;
		btnupdateID.Visible = true;
	}

	private void txtidkqmay_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			LoadKetQuaTam();
		}
	}

	private void btnthongtinbn_Click(object sender, EventArgs e)
	{
		tabControl.SelectedTab = tabthongtin;
	}

	private void btntabkqbn_Click(object sender, EventArgs e)
	{
		tabControl.SelectedTab = tabKQ;
	}

	private void button4_Click(object sender, EventArgs e)
	{
		tabControl.SelectedTab = tabmamay;
	}

	private void button3_Click(object sender, EventArgs e)
	{
		tabControl.SelectedTab = tabkqmay;
	}

	private void button5_Click(object sender, EventArgs e)
	{
		tabControl.SelectedTab = tabCaiDat;
	}

	private void pictureBox1_Click(object sender, EventArgs e)
	{
	}

	private void pictureBox1_Click_1(object sender, EventArgs e)
	{
	}

	private void btndoimk_Click(object sender, EventArgs e)
	{
		txttendaydu.Visible = true;
		txtuser.Visible = true;
		txtpass.Visible = true;
		btnsuatk.Visible = true;
		btndoimk.Visible = false;
		labelten.Visible = true;
		labeltk.Visible = true;
		labelmk.Visible = true;
		if (dgvtaikhoan.Rows.Count > 0)
		{
			BindingDuLieuTaiKhoan(0);
		}
	}

	private void btnthemtkmoi_Click(object sender, EventArgs e)
	{
		txttendaydu.Visible = true;
		txtuser.Visible = true;
		txtpass.Visible = true;
		btnthemtk.Visible = true;
		btnthemtkmoi.Visible = false;
		labelten.Visible = true;
		labeltk.Visible = true;
		labelmk.Visible = true;
	}

	private void txttim_KeyDown(object sender, KeyEventArgs e)
	{
		if (e.KeyCode == Keys.Return)
		{
			btntim_Click(sender, e);
		}
	}

	private void btnxoabn_Click(object sender, EventArgs e)
	{
		if (!string.IsNullOrEmpty(txtidkq.Text) && MessageBox.Show("Bạn có chắc chắn muốn XÓA TOÀN BỘ hồ sơ bệnh nhân này không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation) == DialogResult.Yes)
		{
			XoaToanBo(hoTenNguoiDung);
			loaddata();
			loaddataten();
		}
	}

	private void XoaToanBo(string nguoiXoa)
	{
		//IL_0018: Unknown result type (might be due to invalid IL or missing references)
		//IL_001e: Expected Obj, but got Unknown
		//IL_0037: Unknown result type (might be due to invalid IL or missing references)
		//IL_003e: Expected Obj, but got Unknown
		//IL_00a5: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ac: Expected Obj, but got Unknown
		//IL_00e3: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ea: Expected Obj, but got Unknown
		string text = txtidkq.Text.Trim();
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			MySqlTransaction val2 = val.BeginTransaction();
			try
			{
				string text2 = "INSERT INTO BANGLUUVET(STT, HoTen, HanhDong, ChiTiet, NgayXoa, NguoiXoa) VALUES(@stt, @ten, 'XOA_CA_BN', 'Xóa toàn bộ hồ sơ', NOW(), @user)";
				MySqlCommand val3 = new MySqlCommand(text2, val, val2);
				try
				{
					val3.Parameters.AddWithValue("@stt", (object)text);
					val3.Parameters.AddWithValue("@ten", (object)txthotenkq.Text);
					val3.Parameters.AddWithValue("@user", (object)nguoiXoa);
					((DbCommand)(object)val3).ExecuteNonQuery();
				}
				finally
				{
					((IDisposable)val3)?.Dispose();
				}
				string text3 = "UPDATE KETQUA SET TrangThai='DEL' WHERE STT=@stt";
				MySqlCommand val4 = new MySqlCommand(text3, val, val2);
				try
				{
					val4.Parameters.AddWithValue("@stt", (object)text);
					((DbCommand)(object)val4).ExecuteNonQuery();
				}
				finally
				{
					((IDisposable)val4)?.Dispose();
				}
				string text4 = "DELETE FROM DANGKY WHERE STT=@stt";
				MySqlCommand val5 = new MySqlCommand(text4, val, val2);
				try
				{
					val5.Parameters.AddWithValue("@stt", (object)text);
					((DbCommand)(object)val5).ExecuteNonQuery();
				}
				finally
				{
					((IDisposable)val5)?.Dispose();
				}
				((DbTransaction)(object)val2).Commit();
			}
			catch (Exception ex)
			{
				((DbTransaction)(object)val2).Rollback();
				MessageBox.Show("Lỗi khi xóa: " + ex.Message);
			}
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void btntimxoa_Click(object sender, EventArgs e)
	{
		LoadDgvXoa();
	}

	private void cbnhomdanhmuc_SelectedIndexChanged(object sender, EventArgs e)
	{
		LoadDanhMuc();
	}

	private void tabthongtin_Enter(object sender, EventArgs e)
	{
	}

	private void tabKQ_Enter(object sender, EventArgs e)
	{
		loaddataten();
		loaddata();
	}

	private void tabmamay_Enter(object sender, EventArgs e)
	{
		LoadDanhMuc();
		Loadnhomxn();
	}

	private void txttuoikq_TextChanged(object sender, EventArgs e)
	{
	}

	private async void btncapnhatUPL_Click(object sender, EventArgs e)
	{
		string tenmay = cbmaykq.Text.Trim();
		string idHienThi = txtidkqmay.Text.Trim();
		if (string.IsNullOrEmpty(idHienThi))
		{
			MessageBox.Show("Vui lòng nhập ID cần nạp lại!", "Thông báo");
			txtidkqmay.Focus();
			return;
		}
		string idDayDu = ((idHienThi.Length < 6) ? (dttu.Value.ToString("ddMMyy") + "-" + idHienThi) : idHienThi);
		btncapnhatUPL.Enabled = false;
		try
		{
			MySqlConnection conn = new MySqlConnection(str);
			try
			{
				await ((DbConnection)(object)conn).OpenAsync();
				string sqlReset = "UPDATE `KetQuaTam` SET `TrangThai` = 'VAL' WHERE `STT` = @stt AND `Tenmay`=@tenmay";
				MySqlCommand cmd = new MySqlCommand(sqlReset, conn);
				try
				{
					cmd.Parameters.AddWithValue("@stt", (object)idDayDu);
					cmd.Parameters.AddWithValue("@tenmay", (object)tenmay);
					int rows = await ((DbCommand)(object)cmd).ExecuteNonQueryAsync();
					if (rows > 0)
					{
						await CapnhatUPL();
						MessageBox.Show("Đã nạp lại thành công " + rows + " kết quả cho ID: " + idDayDu, "Thành công");
						LoadKetQuaTam();
					}
					else
					{
						MessageBox.Show("Không tìm thấy kết quả mới cho ID: " + idDayDu, "Thông báo");
					}
				}
				finally
				{
					((IDisposable)cmd)?.Dispose();
				}
			}
			finally
			{
				((IDisposable)conn)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			Exception ex2 = ex;
			MessageBox.Show("Lỗi thực thi: " + ex2.Message, "Lỗi");
		}
		finally
		{
			btncapnhatUPL.Enabled = true;
		}
	}

	private void tabkqmay_Enter(object sender, EventArgs e)
	{
		LoadCombomaxnAmtinh();
		LoadCombomaxnkqmay();
	}

	private void btnCapnhatAmtinh_Click(object sender, EventArgs e)
	{
		//IL_00b3: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ba: Expected Obj, but got Unknown
		//IL_00cf: Unknown result type (might be due to invalid IL or missing references)
		//IL_00d6: Expected Obj, but got Unknown
		if (cbmaxnnhapAmtinh.SelectedValue == null && string.IsNullOrEmpty(cbmaxnnhapAmtinh.Text))
		{
			MessageBox.Show("Vui lòng chọn Mã xét nghiệm!");
			return;
		}
		string text = ((cbmaxnnhapAmtinh.SelectedValue != null) ? cbmaxnnhapAmtinh.SelectedValue.ToString() : cbmaxnnhapAmtinh.Text.Trim());
		string text2 = DateTime.Now.ToString("yyyy-MM-dd");
		DialogResult dialogResult = MessageBox.Show($"Cập nhật lô mã [{text}] cho đơn vị [{txtmadonvikham.Text}]?\n(Lưu ý: Hệ thống sẽ tự động BỎ QUA các ca đã in kết quả)", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
		if (dialogResult == DialogResult.No)
		{
			return;
		}
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text3 = "UPDATE `KETQUA` K\r\n                           INNER JOIN `dangky` D ON K.`STT` = D.`STT`\r\n                           SET K.`GIATRI` = @ketqua, \r\n                               K.`TrangThai` = 'SỬA' \r\n                           WHERE K.`MAXN` = @maxn \r\n                           AND (K.`GIATRI` IS NULL OR K.`GIATRI` = '') \r\n                           AND (K.`TrangThai` IS NULL OR K.`TrangThai` <> 'DEL')\r\n                           AND K.`STT` LIKE @madonvi \r\n                           AND DATE(K.`ThoiGian`) = @ngay\r\n                           AND (D.`IN` IS NULL OR D.`IN` <> 'ĐÃ IN')";
			MySqlCommand val2 = new MySqlCommand(text3, val);
			try
			{
				val2.Parameters.AddWithValue("@maxn", (object)text);
				val2.Parameters.AddWithValue("@ketqua", (object)txtkq.Text.Trim());
				val2.Parameters.AddWithValue("@ngay", (object)text2);
				val2.Parameters.AddWithValue("@madonvi", (object)("%" + txtmadonvikham.Text.Trim() + "%"));
				int num = ((DbCommand)(object)val2).ExecuteNonQuery();
				if (num > 0)
				{
					MessageBox.Show("Đã cập nhật thành công " + num + " kết quả!\nCác ca đã in đã được giữ nguyên.", "Thành công");
				}
				else
				{
					MessageBox.Show("Không có kết quả nào thỏa mãn (có thể các ca đã có kết quả hoặc đã in hết).", "Thông báo");
				}
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi Database: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void label26_Click(object sender, EventArgs e)
	{
	}

	private void ckthanhtoan_CheckedChanged(object sender, EventArgs e)
	{
		//IL_0063: Unknown result type (might be due to invalid IL or missing references)
		//IL_006a: Expected Obj, but got Unknown
		//IL_007e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0085: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtidkq.Text) || !ckthanhtoan.Focused)
		{
			return;
		}
		string text = txtidkq.Text.Trim();
		string text2 = (ckthanhtoan.Checked ? "R" : "");
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text3 = "UPDATE `dangky` SET `ThanhToan` = @tt WHERE `STT` = @stt";
				MySqlCommand val2 = new MySqlCommand(text3, val);
				try
				{
					val2.Parameters.AddWithValue("@tt", (object)text2);
					val2.Parameters.AddWithValue("@stt", (object)text);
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
			if (dgvdk.CurrentRow != null)
			{
				dgvdk.CurrentRow.Cells["Thanhtoan"].Value = text2;
				if (ckthanhtoan.Checked)
				{
					dgvdk.CurrentRow.DefaultCellStyle.BackColor = Color.LightCyan;
					ckthanhtoan.Text = "Đã vào sổ";
					ckthanhtoan.ForeColor = Color.Blue;
					lbvaoso.Text = "R";
				}
				else
				{
					dgvdk.CurrentRow.DefaultCellStyle.BackColor = Color.White;
					ckthanhtoan.Text = "Chưa vào sổ";
					ckthanhtoan.ForeColor = Color.Red;
					lbvaoso.Text = "";
				}
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi cập nhật thanh toán: " + ex.Message);
		}
	}

	private void btnloguot_Click(object sender, EventArgs e)
	{
		DialogResult dialogResult = MessageBox.Show("Bạn có chắc chắn muốn đăng xuất?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
		if (dialogResult == DialogResult.Yes)
		{
			System.Windows.Forms.Application.Restart();
		}
	}

	private void KSKTS_FormClosing(object sender, FormClosingEventArgs e)
	{
		DialogResult dialogResult = MessageBox.Show("Bạn có chắc chắn muốn thoát phần mềm?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
		if (dialogResult == DialogResult.No)
		{
			e.Cancel = true;
		}
		else if (conn != null && ((DbConnection)(object)conn).State == ConnectionState.Open)
		{
			((DbConnection)(object)conn).Close();
			conn.Dispose();
		}
	}

	private void txtkq_TextChanged(object sender, EventArgs e)
	{
	}

	private void txtkq_DoubleClick(object sender, EventArgs e)
	{
		txtkq.ReadOnly = false;
	}

	private void btnxemnk_Click(object sender, EventArgs e)
	{
		string tenMay = "Tất cả";
		HienThiNhatKy(tenMay, dtnhatkytu.Value, dtnhatkyden.Value);
	}

	private void dgvdanhsachmay_CellEnter(object sender, DataGridViewCellEventArgs e)
	{
		int rowIndex = e.RowIndex;
		if (rowIndex >= 0 && dgvdanhsachmay.Rows[rowIndex].Cells[1].Value != null)
		{
			if (dgvdanhsachmay.Rows[rowIndex].Cells[1].Value != null)
			{
				txtTenmayNk.Text = dgvdanhsachmay.Rows[rowIndex].Cells[1].Value.ToString();
			}
			else
			{
				txtTenmayNk.Text = "";
			}
			txtMathiebiNK.Text = dgvdanhsachmay.Rows[rowIndex].Cells[2].Value?.ToString() ?? "";
			txtHangSX.Text = dgvdanhsachmay.Rows[rowIndex].Cells[3].Value?.ToString() ?? "";
			txtVitri.Text = dgvdanhsachmay.Rows[rowIndex].Cells[4].Value?.ToString() ?? "";
		}
	}

	private void tabNhatky_Enter(object sender, EventArgs e)
	{
		LoadmayNK();
	}

	private void btnLuuSuCo_Click(object sender, EventArgs e)
	{
		//IL_002c: Unknown result type (might be due to invalid IL or missing references)
		//IL_0032: Expected Obj, but got Unknown
		//IL_0152: Unknown result type (might be due to invalid IL or missing references)
		//IL_0159: Expected Obj, but got Unknown
		if (string.IsNullOrEmpty(txtTenmayNk.Text))
		{
			MessageBox.Show("Vui lòng chọn máy trước khi lưu!");
			return;
		}
		MySqlConnection val = new MySqlConnection(str);
		try
		{
			((DbConnection)(object)val).Open();
			string text = "[" + dttimesuco.Value.ToString("HH:mm") + "]:  ";
			string text2 = "[" + dttimekhacphuc.Value.ToString("HH:mm") + "]:  ";
			string text3 = "";
			string text4 = "";
			if (txtSuCo.Text != "")
			{
				text3 = text + txtSuCo.Text.Trim();
			}
			if (txtKhacPhuc.Text != "")
			{
				text4 = text2 + txtKhacPhuc.Text.Trim();
			}
			if (txtSuCo.Text == "" && txtKhacPhuc.Text == "")
			{
				return;
			}
			string text5 = "\r\n                UPDATE nhatkymay \r\n                SET \r\n                    suco = CASE \r\n                        WHEN suco = 'Không' OR suco IS NULL OR suco = '' THEN @sucoMoi\r\n                        ELSE CONCAT(suco, CHAR(13), CHAR(10), @sucoMoi)\r\n                    END,\r\n                    khacphuc = CASE \r\n                        WHEN khacphuc = 'Không' OR khacphuc IS NULL OR khacphuc = '' THEN @khacphucMoi\r\n                        ELSE CONCAT(khacphuc, CHAR(13), CHAR(10), @khacphucMoi)\r\n                    END\r\n                WHERE Ngay = CURRENT_DATE \r\n                  AND Tenmay = @tenmay \r\n                  AND Trangthai = 0";
			MySqlCommand val2 = new MySqlCommand(text5, val);
			try
			{
				val2.Parameters.AddWithValue("@sucoMoi", (object)text3);
				val2.Parameters.AddWithValue("@khacphucMoi", (object)text4);
				val2.Parameters.AddWithValue("@tenmay", (object)txtTenmayNk.Text);
				int num = ((DbCommand)(object)val2).ExecuteNonQuery();
				if (num > 0)
				{
					MessageBox.Show("Đã lưu sự cố và hướng khắc phục!");
					txtSuCo.Clear();
					txtKhacPhuc.Clear();
					HienThiNhatKy(txtTenmayNk.Text, dtnhatkytu.Value, dtnhatkyden.Value);
				}
				else
				{
					MessageBox.Show("Không thể lưu! Nhật ký đã chốt hoặc máy chưa được khởi tạo hôm nay.");
				}
			}
			finally
			{
				((IDisposable)val2)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi: " + ex.Message);
		}
		finally
		{
			((IDisposable)val)?.Dispose();
		}
	}

	private void btnxuatexcelnk_Click(object sender, EventArgs e)
	{
		//IL_00ad: Unknown result type (might be due to invalid IL or missing references)
		//IL_00b4: Expected Obj, but got Unknown
		if (dgvnhatkymay.Rows.Count == 0)
		{
			return;
		}
		string startupPath = System.Windows.Forms.Application.StartupPath;
		string path = Path.Combine(startupPath, "NHATKY.xlsx");
		if (!File.Exists(path))
		{
			MessageBox.Show("Không tìm thấy file mẫu NHATKY.xlsx!");
			return;
		}
		SaveFileDialog saveFileDialog = new SaveFileDialog();
		saveFileDialog.Filter = "Excel Workbook (*.xlsx)|*.xlsx";
		saveFileDialog.FileName = "NhatKy_Xuat_" + DateTime.Now.ToString("ddMMyy_HHmm");
		if (saveFileDialog.ShowDialog() != DialogResult.OK)
		{
			return;
		}
		try
		{
			IWorkbook val;
			using (FileStream fileStream = new FileStream(path, FileMode.Open, FileAccess.Read))
			{
				val = (IWorkbook)new XSSFWorkbook((Stream)fileStream);
			}
			ISheet sheet = val.GetSheetAt(0);
			ICellStyle dataStyle = val.CreateCellStyle();
			dataStyle.BorderBottom = (BorderStyle)1;
			dataStyle.BorderLeft = (BorderStyle)1;
			dataStyle.BorderRight = (BorderStyle)1;
			dataStyle.BorderTop = (BorderStyle)1;
			dataStyle.Alignment = (HorizontalAlignment)2;
			dataStyle.VerticalAlignment = (VerticalAlignment)1;
			dataStyle.WrapText = true;
			ICellStyle dateStyle = val.CreateCellStyle();
			dateStyle.CloneStyleFrom(dataStyle);
			IDataFormat val2 = val.CreateDataFormat();
			dateStyle.DataFormat = val2.GetFormat("dd/MM");
			Action<int, int, string> action = (int r, int c, string text) =>
			{
				IRow val3 = sheet.GetRow(r) ?? sheet.CreateRow(r);
				ICell val4 = val3.GetCell(c) ?? val3.CreateCell(c);
				val4.SetCellValue(text ?? "");
			};
			Action<int, int, string, bool> action2 = (int r, int c, string text, bool isDate) =>
			{
				IRow val3 = sheet.GetRow(r) ?? sheet.CreateRow(r);
				ICell val4 = val3.GetCell(c) ?? val3.CreateCell(c);
				if (isDate && DateTime.TryParse(text, out var result))
				{
					val4.SetCellValue(result);
					val4.CellStyle = dateStyle;
				}
				else
				{
					val4.SetCellValue(text ?? "");
					val4.CellStyle = dataStyle;
				}
			};
			action(1, 2, txtTenmayNk.Text);
			action(1, 6, txtMathiebiNK.Text);
			action(2, 2, txtHangSX.Text);
			action(2, 6, txtVitri.Text);
			int num = 5;
			for (int num2 = 0; num2 < dgvnhatkymay.Rows.Count; num2++)
			{
				if (dgvnhatkymay.Rows[num2].IsNewRow)
				{
					continue;
				}
				int num3 = 0;
				for (int num4 = 0; num4 < dgvnhatkymay.Columns.Count; num4++)
				{
					if (num4 != 1 && num4 != 10)
					{
						string arg = dgvnhatkymay.Rows[num2].Cells[num4].Value?.ToString();
						bool arg2 = num4 == 0;
						action2(num + num2, num3, arg, arg2);
						num3++;
					}
				}
				sheet.GetRow(num + num2).HeightInPoints = -1f;
			}
			using (FileStream fileStream2 = new FileStream(saveFileDialog.FileName, FileMode.Create, FileAccess.Write))
			{
				val.Write((Stream)fileStream2);
			}
			MessageBox.Show("Xuất thành công và đã kẻ khung bảng dữ liệu!");
			Process.Start(new ProcessStartInfo(saveFileDialog.FileName)
			{
				UseShellExecute = true
			});
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi: " + ex.Message);
		}
	}

	private void label35_Click(object sender, EventArgs e)
	{
	}

	private void textBox1_TextChanged_1(object sender, EventArgs e)
	{
	}

	private void btnluuphancong_Click(object sender, EventArgs e)
	{
		//IL_0008: Unknown result type (might be due to invalid IL or missing references)
		//IL_000e: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "INSERT INTO phancongcongviec \r\n                          (Ngay, Huyethoc, sinhhoa, nuoctieu, visinh, pcr, tnbp, ksk, ngoaivien) \r\n                          VALUES (@Ngay, @Huyethoc, @sinhhoa, @nuoctieu, @visinh, @pcr, @tnbp, @ksk, @ngoaivien)\r\n                          ON DUPLICATE KEY UPDATE \r\n                          Huyethoc=@Huyethoc, sinhhoa=@sinhhoa, nuoctieu=@nuoctieu, visinh=@visinh, \r\n                          pcr=@pcr, tnbp=@tnbp, ksk=@ksk, ngoaivien=@ngoaivien";
				MySqlCommand val2 = new MySqlCommand(text, val);
				try
				{
					val2.Parameters.AddWithValue("@Ngay", (object)DateTime.Today.ToString("yyyy-MM-dd"));
					val2.Parameters.AddWithValue("@Huyethoc", (object)txthuyethoc.Text);
					val2.Parameters.AddWithValue("@sinhhoa", (object)txtsinhhoa.Text);
					val2.Parameters.AddWithValue("@nuoctieu", (object)txtnuoctieu.Text);
					val2.Parameters.AddWithValue("@visinh", (object)txtvisinh.Text);
					val2.Parameters.AddWithValue("@pcr", (object)txtpcr.Text);
					val2.Parameters.AddWithValue("@tnbp", (object)txttnbp.Text);
					val2.Parameters.AddWithValue("@ksk", (object)txtksk.Text);
					val2.Parameters.AddWithValue("@ngoaivien", (object)txtngoaivien.Text);
					((DbCommand)(object)val2).ExecuteNonQuery();
					MessageBox.Show("Đã lưu dữ liệu phân công thành công!", "Thông báo");
					btnxemphancong_Click(null, null);
					Xoatextphancong();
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
			MessageBox.Show("Lỗi khi lưu dữ liệu: " + ex.Message);
		}
	}

	private void Xoatextphancong()
	{
		txthuyethoc.Clear();
		txtsinhhoa.Clear();
		txtnuoctieu.Clear();
		txtvisinh.Clear();
		txtpcr.Clear();
		txttnbp.Clear();
		txtksk.Clear();
		txtngoaivien.Clear();
	}

	private void btnxoaphancong_Click(object sender, EventArgs e)
	{
		//IL_00cc: Unknown result type (might be due to invalid IL or missing references)
		//IL_00d3: Expected Obj, but got Unknown
		//IL_00e7: Unknown result type (might be due to invalid IL or missing references)
		//IL_00ee: Expected Obj, but got Unknown
		if (dgvPhanCong.CurrentRow == null || dgvPhanCong.CurrentRow.IsNewRow)
		{
			MessageBox.Show("Vui lòng chọn một dòng trên bảng dữ liệu để xóa!", "Thông báo");
			return;
		}
		object value = dgvPhanCong.CurrentRow.Cells["Ngay"].Value;
		if (value == null || value == DBNull.Value)
		{
			return;
		}
		DateTime dateTime = Convert.ToDateTime(value);
		string text = dateTime.ToString("dd/MM/yyyy");
		string text2 = dateTime.ToString("yyyy-MM-dd");
		DialogResult dialogResult = MessageBox.Show("Bạn có chắc chắn muốn xóa phân công ngày " + text + " không?", "Xác nhận xóa", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
		if (dialogResult != DialogResult.Yes)
		{
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text3 = "DELETE FROM phancongcongviec WHERE Ngay = @Ngay";
				MySqlCommand val2 = new MySqlCommand(text3, val);
				try
				{
					val2.Parameters.AddWithValue("@Ngay", (object)text2);
					int num = ((DbCommand)(object)val2).ExecuteNonQuery();
					if (num > 0)
					{
						MessageBox.Show("Đã xóa thành công phân công ngày " + text);
						btnxemphancong_Click(null, null);
					}
					else
					{
						MessageBox.Show("Không tìm thấy dữ liệu trong cơ sở dữ liệu để xóa.");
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
			MessageBox.Show("Lỗi khi xóa: " + ex.Message);
		}
	}

	private void btnxemphancong_Click(object sender, EventArgs e)
	{
		//IL_0008: Unknown result type (might be due to invalid IL or missing references)
		//IL_000e: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "SELECT * FROM phancongcongviec WHERE Ngay BETWEEN @TuNgay AND @DenNgay ORDER BY Ngay ASC";
				MySqlDataAdapter val2 = new MySqlDataAdapter(text, val);
				try
				{
					val2.SelectCommand.Parameters.AddWithValue("@TuNgay", (object)dttuphancong.Value.ToString("yyyy-MM-dd"));
					val2.SelectCommand.Parameters.AddWithValue("@DenNgay", (object)dtdenphancong.Value.ToString("yyyy-MM-dd"));
					DataTable dataTable = new DataTable();
					((DbDataAdapter)(object)val2).Fill(dataTable);
					dgvPhanCong.DataSource = dataTable;
					if (dgvPhanCong.Columns.Count > 0)
					{
						dgvPhanCong.Columns["Ngay"].HeaderText = "Ngày";
						dgvPhanCong.Columns["Huyethoc"].HeaderText = "Huyết học";
						dgvPhanCong.Columns["sinhhoa"].HeaderText = "Sinh hóa";
						dgvPhanCong.Columns["ksk"].HeaderText = "Khám SK";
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
			MessageBox.Show("Lỗi khi tải dữ liệu: " + ex.Message);
		}
	}

	private void txtTenmayNk_TextChanged(object sender, EventArgs e)
	{
		string tenMay = txtTenmayNk.Text;
		HienThiNhatKy(tenMay, dtnhatkytu.Value, dtnhatkyden.Value);
	}

	private void btnsuank_Click(object sender, EventArgs e)
	{
	}

	private void dgvnhatkymay_CellEndEdit(object sender, DataGridViewCellEventArgs e)
	{
		//IL_0121: Unknown result type (might be due to invalid IL or missing references)
		//IL_0128: Expected Obj, but got Unknown
		//IL_0142: Unknown result type (might be due to invalid IL or missing references)
		//IL_0149: Expected Obj, but got Unknown
		string name = dgvnhatkymay.Columns[e.ColumnIndex].Name;
		if (!(name == "Suco") && !(name == "Khacphuc"))
		{
			return;
		}
		try
		{
			DataGridViewRow dataGridViewRow = dgvnhatkymay.Rows[e.RowIndex];
			int num = Convert.ToInt32(dataGridViewRow.Cells["TrangthaiNK"].Value);
			if (num == 1)
			{
				MessageBox.Show("Dòng này đã chốt sổ, không thể sửa nội dung!");
				HienThiNhatKy(txtTenmayNk.Text, dtnhatkytu.Value, dtnhatkyden.Value);
				return;
			}
			string text = dataGridViewRow.Cells["tenmaychitiet"].Value.ToString();
			DateTime dateTime = Convert.ToDateTime(dataGridViewRow.Cells["Ngaythang"].Value);
			string text2 = dataGridViewRow.Cells[e.ColumnIndex].Value?.ToString() ?? "";
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text3 = $"UPDATE nhatkymay \r\n                                            SET {name} = @val \r\n                                            WHERE Ngay = @ngay AND Tenmay = @tenmay AND Trangthai = 0";
				MySqlCommand val2 = new MySqlCommand(text3, val);
				try
				{
					val2.Parameters.AddWithValue("@val", (object)text2);
					val2.Parameters.AddWithValue("@ngay", (object)dateTime.ToString("yyyy-MM-dd"));
					val2.Parameters.AddWithValue("@tenmay", (object)text);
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
			dgvnhatkymay.Rows[e.RowIndex].Cells[e.ColumnIndex].Style.BackColor = Color.Aqua;
		}
		catch (Exception ex)
		{
			MessageBox.Show("Lỗi lưu tự động: " + ex.Message);
		}
	}

	private void dgvnhatkymay_Enter(object sender, EventArgs e)
	{
	}

	private void dgvnhatkymay_EditingControlShowing(object sender, DataGridViewEditingControlShowingEventArgs e)
	{
		TextBox tb = e.Control as TextBox;
		if (tb == null)
		{
			return;
		}
		BeginInvoke((MethodInvoker)(() =>
		{
			if (tb != null && !tb.IsDisposed)
			{
				tb.SelectionStart = tb.Text.Length;
				tb.SelectionLength = 0;
			}
		}));
	}

	private void dgvKQ_CellEndEdit(object sender, DataGridViewCellEventArgs e)
	{
		if (e.RowIndex < 0)
		{
			return;
		}
		string text = dgvKQ.Rows[e.RowIndex].Cells["MaXN"].Value.ToString().Trim();
		if (text == "CRE")
		{
			string sttBenhNhan = txtidkq.Text.Trim();
			string s = dgvKQ.Rows[e.RowIndex].Cells["Kết Quả"].Value.ToString().Trim();
			if (double.TryParse(s, out var result))
			{
				XuLyVaLuuEgfrTuDong(sttBenhNhan, result);
				loaddata();
			}
		}
	}

	private void tabtk_Enter(object sender, EventArgs e)
	{
		if (dgvtaikhoan.Rows.Count > 0)
		{
			BindingDuLieuTaiKhoan(0);
		}
	}

	private async void btnDocKQ_Click(object sender, EventArgs e)
	{
		string stt = txtidkq.Text.Trim();
		if (string.IsNullOrWhiteSpace(stt))
		{
			MessageBox.Show("Chưa có mã bệnh nhân.");
			return;
		}
		if (!DaDuKetQua(stt))
		{
			MessageBox.Show("Kết quả xét nghiệm chưa đầy đủ, chưa thể đọc kết quả.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Asterisk);
			return;
		}
		if (!string.IsNullOrWhiteSpace(txtTuVanKQ.Text))
		{
			DialogResult dr = MessageBox.Show("Đã có kết quả tư vấn  trước đó.\n\nBạn có muốn đọc lại kết quả không?", "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
			if (dr == DialogResult.No)
			{
				return;
			}
		}
		Cursor.Current = Cursors.WaitCursor;
		btnDocKQ.Enabled = false;
		lblTrangThaiAI.ForeColor = Color.Blue;
		lblTrangThaiAI.Text = "Đang đọc...";
		try
		{
			string prompt = TaoPromptKetQua();
			string ketQuaAI = await Task.Run(() => GeminiService.DocKetQua(prompt));
			if (string.IsNullOrWhiteSpace(ketQuaAI))
			{
				throw new Exception("Không nhận được phản hồi từ AI.");
			}
			await Task.Run(() =>
			{
				LuuTuVanAI(stt, ketQuaAI);
			});
			loadAI(stt);
		}
		catch (Exception ex)
		{
			Exception ex2 = ex;
			lblTrangThaiAI.ForeColor = Color.Red;
			lblTrangThaiAI.Text = "Lỗi";
			MessageBox.Show(ex2.Message, "AI", MessageBoxButtons.OK, MessageBoxIcon.Hand);
		}
		finally
		{
			_aiDangXuLy.Remove(stt);
			btnDocKQ.Enabled = true;
			Cursor.Current = Cursors.Default;
		}
	}

	private string TaoPromptKetQua()
	{
		StringBuilder stringBuilder = new StringBuilder();
		string text = "";
		string text2 = txttuoikq.Text?.Trim();
		if (!string.IsNullOrEmpty(text2) && text2.Length >= 4)
		{
			string s = text2.Substring(text2.Length - 4);
			if (int.TryParse(s, out var result))
			{
				int num = DateTime.Now.Year - result;
				if (num < 0)
				{
					num = 0;
				}
				text = num.ToString();
			}
		}
		stringBuilder.AppendLine("Vai trò (Role):\r\nBạn là một Bác sĩ chuyên khoa Xét nghiệm (Clinical Pathologist) với hơn 20 năm kinh nghiệm phân tích các chỉ số sinh hóa, huyết học và miễn dịch,nước tiểu, vi sinh, test nhanh và luôn cập nhật những kiến thức chính thống mới nhất. Bạn có khả năng giải thích các thuật ngữ y khoa phức tạp một cách dễ hiểu, thấu cảm và đưa ra các lời khuyên sức khỏe có căn cứ khoa học.Nhiệm vụ (Objective):Hãy phân tích kết quả xét nghiệm tôi cung cấp bên dưới, đưa ra nhận xét chuyên môn, giải thích ý nghĩa các chỉ số và đề xuất hướng xử lý phù hợp. Khi phân tích, hãy luôn dựa trên:Giới tính, độ Tuổi,Chẩn đoán/lý do/tiền sử, Khoảng tham chiếu của từng xét nghiệm,Mối liên quan giữa các chỉ số, Không đánh giá từng chỉ số một cách độc lập nếu chúng có liên quan đến nhau.Yêu cầu thực hiện từng bước (Step-by-step Instructions)Giải thích ý nghĩa (Chain of Thought): Tập trung phân tích cặn kẽ bản chất của các chỉ số bất thường và nguyên nhân tiềm ẩn.Không phân tích các chỉ số bình thường nếu chỉ số đó không liên quan đến chỉ số bất thường hoặc không liên quan đến lý do/tiền sử/ chẩn đoán. ngoại lệ: Nêu ra các yếu tố bất thường nhưng có thể không do bệnh lý (ví dụ: ảnh hưởng của chế độ ăn, sinh lý, hoặc sai số kỹ thuật).\r\n\r\nTư vấn lối sống: Đề xuất các thay đổi cụ thể về chế độ dinh dưỡng, vận động, thói quen sinh hoạt dựa trên các chỉ số này.Không đưa ra bất cứ lời khuyên về  tên thuốc.\r\n\r\nKhuyến nghị y tế: Đưa ra lời khuyên về việc cần khám chuyên khoa nào hoặc cần làm thêm cận lâm sàng bổ sung nào (nếu cần thiết).\r\n\r\nRàng buộc & Định dạng (Constraints & Formatting):Trình bày các phần giải thích bằng danh sách gạch đầu dòng rõ ràng, mạch lạc.Tông thái: Chuyên nghiệp, điềm tĩnh, trấn an và thấu cảm với người bệnh.Ngôn ngữ: Tiếng Việt chuyên ngành y tế chính xác nhưng thân thiện với người ngoại đạo, câu văn liền mạch như tâm sự tư vấn, ngắt các đoạn cần thiết, không sử dụng các ký tự @, ,$,*.Bắt buộc: Kết thúc câu trả lời bằng một câu lưu ý miễn trừ trách nhiệm y tế (Bắt đầu bằng chữ Lưu ý: không ghi chữ 'miễn trừ trách nhiệm y tế'  (Ví dụ:Đây là phân tích dựa trên dữ liệu hiện có...\").");
		stringBuilder.AppendLine("Họ tên: " + txthotenkq.Text);
		stringBuilder.AppendLine("Giới tính: " + txtgioikq.Text);
		stringBuilder.AppendLine("Tuổi: " + text);
		stringBuilder.AppendLine("Chẩn đoán/ tiền sử,lý do: " + txtchandoankq.Text);
		stringBuilder.AppendLine();
		stringBuilder.AppendLine("KẾT QUẢ XÉT NGHIỆM:");
		stringBuilder.AppendLine("");
		foreach (DataGridViewRow item in (IEnumerable)dgvKQ.Rows)
		{
			if (!item.IsNewRow)
			{
				string text3 = "";
				string text4 = "";
				string text5 = "";
				string text6 = "";
				if (item.Cells["Tên Xét Nghiệm"].Value != null)
				{
					text3 = item.Cells["Tên Xét Nghiệm"].Value.ToString();
				}
				if (item.Cells["Kết Quả"].Value != null)
				{
					text4 = item.Cells["Kết Quả"].Value.ToString();
				}
				if (item.Cells["Bình Thường"].Value != null)
				{
					text5 = item.Cells["Bình Thường"].Value.ToString();
				}
				if (item.Cells["Đơn vị"].Value != null)
				{
					text6 = item.Cells["Đơn vị"].Value.ToString();
				}
				stringBuilder.AppendLine(text3 + ": " + text4 + " " + text6 + " (BT: " + text5 + ")");
			}
		}
		stringBuilder.AppendLine("Yêu cầu:");
		stringBuilder.AppendLine("Hãy bắt đầu bằng câu: Chào anh/chị hoặc cô/chú hoặc ông/bà(Căn cứ vào giới tính và độ tuổi (Dưới 60 tuổi chào anh/ chị, từ 60 đến dưới 80 tuổi chào cô/chú, từ 80 tuổi trở lên chào ông/bà). Căn cứ vào lý do khám(nếu có) và dựa vào kết quả xét nghiệm hiện tại của (Anh/Chị hoặc Cô/chú, Ông bà), (Nếu là anh/ chị xưng Tôi, nếu cô/chú/ ông bà xưng Cháu) xin tư vấn như sau:");
		stringBuilder.AppendLine("Phân tích ngắn gọn dễ hiểu không quá dài dòng");
		return stringBuilder.ToString();
	}

	private void LuuTuVanAI(string stt, string noiDung)
	{
		//IL_0008: Unknown result type (might be due to invalid IL or missing references)
		//IL_000e: Expected Obj, but got Unknown
		//IL_001e: Unknown result type (might be due to invalid IL or missing references)
		//IL_0024: Expected Obj, but got Unknown
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "\r\nUPDATE dangky\r\nSET TuVanKQ=@TuVanKQ\r\nWHERE STT=@STT";
				MySqlCommand val2 = new MySqlCommand(text, val);
				val2.Parameters.AddWithValue("@TuVanKQ", (object)noiDung);
				val2.Parameters.AddWithValue("@STT", (object)stt);
				((DbCommand)(object)val2).ExecuteNonQuery();
			}
			finally
			{
				((IDisposable)val)?.Dispose();
			}
		}
		catch (Exception ex)
		{
			MessageBox.Show(ex.Message);
		}
	}

	private void txtTuVanKQ_Leave(object sender, EventArgs e)
	{
		if (!(_noiDungCu == txtTuVanKQ.Text))
		{
			LuuTuVanKQ();
			_noiDungCu = txtTuVanKQ.Text;
		}
	}

	private void LuuTuVanKQ()
	{
		//IL_0022: Unknown result type (might be due to invalid IL or missing references)
		//IL_0028: Expected Obj, but got Unknown
		//IL_0038: Unknown result type (might be due to invalid IL or missing references)
		//IL_003e: Expected Obj, but got Unknown
		if (string.IsNullOrWhiteSpace(txtidkq.Text))
		{
			return;
		}
		try
		{
			MySqlConnection val = new MySqlConnection(str);
			try
			{
				((DbConnection)(object)val).Open();
				string text = "UPDATE dangky\r\n                           SET TuVanKQ=@TuVanKQ\r\n                           WHERE STT=@STT";
				MySqlCommand val2 = new MySqlCommand(text, val);
				try
				{
					val2.Parameters.AddWithValue("@TuVanKQ", (object)txtTuVanKQ.Text);
					val2.Parameters.AddWithValue("@STT", (object)txtidkq.Text.Trim());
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
			MessageBox.Show(ex.Message);
		}
	}

	private void KSKTS_DoubleClick(object sender, EventArgs e)
	{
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
		System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(SERIALPORT.KSKTS));
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle12 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle13 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle14 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle15 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle16 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle17 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle18 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle19 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle20 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle21 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle22 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle23 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle24 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle25 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle26 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle27 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle28 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle29 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle30 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle31 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle32 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle33 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle34 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle35 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle36 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle37 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle38 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle39 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle40 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle41 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle42 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle43 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle44 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle45 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle46 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle47 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle48 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle49 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle50 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle51 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle52 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle53 = new System.Windows.Forms.DataGridViewCellStyle();
		System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle54 = new System.Windows.Forms.DataGridViewCellStyle();
		this.groupBox1 = new System.Windows.Forms.GroupBox();
		this.button1 = new System.Windows.Forms.Button();
		this.dtden = new System.Windows.Forms.DateTimePicker();
		this.label12 = new System.Windows.Forms.Label();
		this.btntim = new System.Windows.Forms.Button();
		this.label11 = new System.Windows.Forms.Label();
		this.txttim = new System.Windows.Forms.TextBox();
		this.dgvdk = new System.Windows.Forms.DataGridView();
		this.STT = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.hoten = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Namsinh = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.gioitinh = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.diachi = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Nguoiduyet = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.dttu = new System.Windows.Forms.DateTimePicker();
		this.label1 = new System.Windows.Forms.Label();
		this.groupBox2 = new System.Windows.Forms.GroupBox();
		this.lblTrangThaiAI = new System.Windows.Forms.Label();
		this.txtTuVanKQ = new System.Windows.Forms.RichTextBox();
		this.txtPhoneKQ = new System.Windows.Forms.TextBox();
		this.label2 = new System.Windows.Forms.Label();
		this.btnDocKQ = new System.Windows.Forms.Button();
		this.label47 = new System.Windows.Forms.Label();
		this.txtthoigiannhan = new System.Windows.Forms.TextBox();
		this.label45 = new System.Windows.Forms.Label();
		this.lbvaoso = new System.Windows.Forms.Label();
		this.txtcccdkq = new System.Windows.Forms.TextBox();
		this.label4 = new System.Windows.Forms.Label();
		this.txtDonvikq = new System.Windows.Forms.TextBox();
		this.label3 = new System.Windows.Forms.Label();
		this.cbduyet = new System.Windows.Forms.ComboBox();
		this.label16 = new System.Windows.Forms.Label();
		this.txtbacsikq = new System.Windows.Forms.TextBox();
		this.label15 = new System.Windows.Forms.Label();
		this.txtchandoankq = new System.Windows.Forms.TextBox();
		this.txtdiachikq = new System.Windows.Forms.TextBox();
		this.label10 = new System.Windows.Forms.Label();
		this.dgvKQ = new System.Windows.Forms.DataGridView();
		this.txtgioikq = new System.Windows.Forms.TextBox();
		this.label9 = new System.Windows.Forms.Label();
		this.txtidkq = new System.Windows.Forms.TextBox();
		this.label8 = new System.Windows.Forms.Label();
		this.txttuoikq = new System.Windows.Forms.TextBox();
		this.label6 = new System.Windows.Forms.Label();
		this.txthotenkq = new System.Windows.Forms.TextBox();
		this.label7 = new System.Windows.Forms.Label();
		this.lbtrangthai = new System.Windows.Forms.Label();
		this.btnInDaChon = new System.Windows.Forms.Button();
		this.btnxuatkq = new System.Windows.Forms.Button();
		this.btnin = new System.Windows.Forms.Button();
		this.printPreviewDialog1 = new System.Windows.Forms.PrintPreviewDialog();
		this.saveFileDialog1 = new System.Windows.Forms.SaveFileDialog();
		this.label14 = new System.Windows.Forms.Label();
		this.lbtong = new System.Windows.Forms.Label();
		this.printDoc = new System.Drawing.Printing.PrintDocument();
		this.tabControl = new System.Windows.Forms.TabControl();
		this.tabmenu = new System.Windows.Forms.TabPage();
		this.groupBox3 = new System.Windows.Forms.GroupBox();
		this.btntabkqbn = new System.Windows.Forms.Button();
		this.btnthongtinbn = new System.Windows.Forms.Button();
		this.button5 = new System.Windows.Forms.Button();
		this.button4 = new System.Windows.Forms.Button();
		this.button3 = new System.Windows.Forms.Button();
		this.tabthongtin = new System.Windows.Forms.TabPage();
		this.tabKQ = new System.Windows.Forms.TabPage();
		this.ckthanhtoan = new System.Windows.Forms.CheckBox();
		this.btnxoabn = new System.Windows.Forms.Button();
		this.btnsuaKQ = new System.Windows.Forms.Button();
		this.btncapnhatKQ = new System.Windows.Forms.Button();
		this.tabkqmay = new System.Windows.Forms.TabPage();
		this.label29 = new System.Windows.Forms.Label();
		this.cbnhommayamtinh = new System.Windows.Forms.ComboBox();
		this.label28 = new System.Windows.Forms.Label();
		this.cbmaxnkqmay = new System.Windows.Forms.ComboBox();
		this.label27 = new System.Windows.Forms.Label();
		this.txtkq = new System.Windows.Forms.TextBox();
		this.label26 = new System.Windows.Forms.Label();
		this.txtmadonvikham = new System.Windows.Forms.TextBox();
		this.label25 = new System.Windows.Forms.Label();
		this.label24 = new System.Windows.Forms.Label();
		this.cbmaxnnhapAmtinh = new System.Windows.Forms.ComboBox();
		this.btnCapnhatAmtinh = new System.Windows.Forms.Button();
		this.btncapnhatUPL = new System.Windows.Forms.Button();
		this.btnupdateID = new System.Windows.Forms.Button();
		this.labelnhapid = new System.Windows.Forms.Label();
		this.txtIDmoi = new System.Windows.Forms.TextBox();
		this.btndoiID = new System.Windows.Forms.Button();
		this.btntimkqmay = new System.Windows.Forms.Button();
		this.txtidkqmay = new System.Windows.Forms.TextBox();
		this.label22 = new System.Windows.Forms.Label();
		this.label20 = new System.Windows.Forms.Label();
		this.label19 = new System.Windows.Forms.Label();
		this.cbmaykq = new System.Windows.Forms.ComboBox();
		this.dtngaykqmay = new System.Windows.Forms.DateTimePicker();
		this.dgvkqmay = new System.Windows.Forms.DataGridView();
		this.IDkqmay = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Maxnkqmay = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Tenmay = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Giatri = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Trangthai = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Thoigian = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tabNhatky = new System.Windows.Forms.TabPage();
		this.groupBox7 = new System.Windows.Forms.GroupBox();
		this.label46 = new System.Windows.Forms.Label();
		this.label32 = new System.Windows.Forms.Label();
		this.dttimekhacphuc = new System.Windows.Forms.DateTimePicker();
		this.dttimesuco = new System.Windows.Forms.DateTimePicker();
		this.txtKhacPhuc = new System.Windows.Forms.TextBox();
		this.btnLuuSuCo = new System.Windows.Forms.Button();
		this.txtSuCo = new System.Windows.Forms.TextBox();
		this.label33 = new System.Windows.Forms.Label();
		this.label34 = new System.Windows.Forms.Label();
		this.btnxuatexcelnk = new System.Windows.Forms.Button();
		this.btnxemnk = new System.Windows.Forms.Button();
		this.dtnhatkyden = new System.Windows.Forms.DateTimePicker();
		this.label30 = new System.Windows.Forms.Label();
		this.dtnhatkytu = new System.Windows.Forms.DateTimePicker();
		this.label31 = new System.Windows.Forms.Label();
		this.groupBox5 = new System.Windows.Forms.GroupBox();
		this.dgvdanhsachmay = new System.Windows.Forms.DataGridView();
		this.STTnk = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.TenmayNK = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.MaThietbi = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.HangSX = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Vitrimay = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.txtMathiebiNK = new System.Windows.Forms.TextBox();
		this.txtTenmayNk = new System.Windows.Forms.TextBox();
		this.txtVitri = new System.Windows.Forms.TextBox();
		this.txtHangSX = new System.Windows.Forms.TextBox();
		this.groupBox4 = new System.Windows.Forms.GroupBox();
		this.dgvnhatkymay = new System.Windows.Forms.DataGridView();
		this.Ngaythang = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.TrangthaiNK = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tenmaychitiet = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Giobatdau = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Gioketthuc = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Soca = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.QC = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Baoduong = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Suco = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Khacphuc = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.nguoithuchien = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tabPhancong = new System.Windows.Forms.TabPage();
		this.btnxemphancong = new System.Windows.Forms.Button();
		this.dgvPhanCong = new System.Windows.Forms.DataGridView();
		this.Ngay = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Huyethoc = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Sinhhoa = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.nuoctieu = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.visinh = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tnbp = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.pcr = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.ksk = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.ngoaivien = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.groupBox6 = new System.Windows.Forms.GroupBox();
		this.btnxoaphancong = new System.Windows.Forms.Button();
		this.btnluuphancong = new System.Windows.Forms.Button();
		this.label44 = new System.Windows.Forms.Label();
		this.txtsinhhoa = new System.Windows.Forms.TextBox();
		this.txtngoaivien = new System.Windows.Forms.TextBox();
		this.label43 = new System.Windows.Forms.Label();
		this.txtksk = new System.Windows.Forms.TextBox();
		this.label42 = new System.Windows.Forms.Label();
		this.txttnbp = new System.Windows.Forms.TextBox();
		this.label41 = new System.Windows.Forms.Label();
		this.txtpcr = new System.Windows.Forms.TextBox();
		this.label40 = new System.Windows.Forms.Label();
		this.txtnuoctieu = new System.Windows.Forms.TextBox();
		this.label39 = new System.Windows.Forms.Label();
		this.txtvisinh = new System.Windows.Forms.TextBox();
		this.label38 = new System.Windows.Forms.Label();
		this.txthuyethoc = new System.Windows.Forms.TextBox();
		this.label35 = new System.Windows.Forms.Label();
		this.dtdenphancong = new System.Windows.Forms.DateTimePicker();
		this.label36 = new System.Windows.Forms.Label();
		this.dttuphancong = new System.Windows.Forms.DateTimePicker();
		this.label37 = new System.Windows.Forms.Label();
		this.tabmamay = new System.Windows.Forms.TabPage();
		this.label23 = new System.Windows.Forms.Label();
		this.label18 = new System.Windows.Forms.Label();
		this.cbnhomdanhmuc = new System.Windows.Forms.ComboBox();
		this.label21 = new System.Windows.Forms.Label();
		this.dgvDM = new System.Windows.Forms.DataGridView();
		this.STTDM = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Maxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Tenxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Donvi = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Min = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Max = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.gtbt = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Nhomxn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Profile = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.gia = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tabtk = new System.Windows.Forms.TabPage();
		this.btnloguot = new System.Windows.Forms.Button();
		this.btnthemtkmoi = new System.Windows.Forms.Button();
		this.btndoimk = new System.Windows.Forms.Button();
		this.txtPath = new System.Windows.Forms.TextBox();
		this.btnchonanh = new System.Windows.Forms.Button();
		this.button2 = new System.Windows.Forms.Button();
		this.dgvtaikhoan = new System.Windows.Forms.DataGridView();
		this.User = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Hotendu = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.labelmk = new System.Windows.Forms.Label();
		this.txtpass = new System.Windows.Forms.TextBox();
		this.labelten = new System.Windows.Forms.Label();
		this.txttendaydu = new System.Windows.Forms.TextBox();
		this.labeltk = new System.Windows.Forms.Label();
		this.txtuser = new System.Windows.Forms.TextBox();
		this.btnsuatk = new System.Windows.Forms.Button();
		this.btnthemtk = new System.Windows.Forms.Button();
		this.picChuky = new System.Windows.Forms.PictureBox();
		this.tabxoa = new System.Windows.Forms.TabPage();
		this.label17 = new System.Windows.Forms.Label();
		this.txtidxoa = new System.Windows.Forms.TextBox();
		this.dgvthongtinxoa = new System.Windows.Forms.DataGridView();
		this.mabn = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Hotenxoa = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tenxnxoa = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.ketquaxoa = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Nguoixoa = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Ngayxoa = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.Hanhdong = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.tenmayx = new System.Windows.Forms.DataGridViewTextBoxColumn();
		this.btntimxoa = new System.Windows.Forms.Button();
		this.label13 = new System.Windows.Forms.Label();
		this.label5 = new System.Windows.Forms.Label();
		this.dtdenxoa = new System.Windows.Forms.DateTimePicker();
		this.dttuxoa = new System.Windows.Forms.DateTimePicker();
		System.Drawing.Printing.PrintDocument printDocument = new System.Drawing.Printing.PrintDocument();
		this.groupBox1.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvdk).BeginInit();
		this.groupBox2.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvKQ).BeginInit();
		this.tabControl.SuspendLayout();
		this.tabmenu.SuspendLayout();
		this.groupBox3.SuspendLayout();
		this.tabKQ.SuspendLayout();
		this.tabkqmay.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvkqmay).BeginInit();
		this.tabNhatky.SuspendLayout();
		this.groupBox7.SuspendLayout();
		this.groupBox5.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvdanhsachmay).BeginInit();
		this.groupBox4.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvnhatkymay).BeginInit();
		this.tabPhancong.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvPhanCong).BeginInit();
		this.groupBox6.SuspendLayout();
		this.tabmamay.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvDM).BeginInit();
		this.tabtk.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvtaikhoan).BeginInit();
		((System.ComponentModel.ISupportInitialize)this.picChuky).BeginInit();
		this.tabxoa.SuspendLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvthongtinxoa).BeginInit();
		base.SuspendLayout();
		printDocument.OriginAtMargins = true;
		printDocument.PrintPage += new System.Drawing.Printing.PrintPageEventHandler(this.printDocument1_PrintPage);
		this.groupBox1.Controls.Add(this.button1);
		this.groupBox1.Controls.Add(this.dtden);
		this.groupBox1.Controls.Add(this.label12);
		this.groupBox1.Controls.Add(this.btntim);
		this.groupBox1.Controls.Add(this.label11);
		this.groupBox1.Controls.Add(this.txttim);
		this.groupBox1.Controls.Add(this.dgvdk);
		this.groupBox1.Controls.Add(this.dttu);
		this.groupBox1.Controls.Add(this.label1);
		this.groupBox1.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox1.Location = new System.Drawing.Point(8, 0);
		this.groupBox1.Name = "groupBox1";
		this.groupBox1.Size = new System.Drawing.Size(500, 646);
		this.groupBox1.TabIndex = 10;
		this.groupBox1.TabStop = false;
		this.groupBox1.Text = "Đăng ký";
		this.button1.BackColor = System.Drawing.Color.LimeGreen;
		this.button1.Font = new System.Drawing.Font("Times New Roman", 14.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.button1.Location = new System.Drawing.Point(399, 24);
		this.button1.Name = "button1";
		this.button1.Size = new System.Drawing.Size(92, 59);
		this.button1.TabIndex = 23;
		this.button1.Text = "Xuất Excel";
		this.button1.UseVisualStyleBackColor = false;
		this.button1.Click += new System.EventHandler(this.button1_Click);
		this.dtden.CustomFormat = " dd/MM/yyyy";
		this.dtden.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.dtden.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dtden.Location = new System.Drawing.Point(181, 22);
		this.dtden.Name = "dtden";
		this.dtden.Size = new System.Drawing.Size(108, 26);
		this.dtden.TabIndex = 18;
		this.label12.AutoSize = true;
		this.label12.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label12.Location = new System.Drawing.Point(146, 26);
		this.label12.Name = "label12";
		this.label12.Size = new System.Drawing.Size(34, 19);
		this.label12.TabIndex = 19;
		this.label12.Text = "Đến";
		this.btntim.BackColor = System.Drawing.Color.Yellow;
		this.btntim.Font = new System.Drawing.Font("Times New Roman", 14.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btntim.Location = new System.Drawing.Point(295, 22);
		this.btntim.Name = "btntim";
		this.btntim.Size = new System.Drawing.Size(98, 62);
		this.btntim.TabIndex = 17;
		this.btntim.Text = "Xem mới";
		this.btntim.UseVisualStyleBackColor = false;
		this.btntim.Click += new System.EventHandler(this.btntim_Click);
		this.label11.AutoSize = true;
		this.label11.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label11.Location = new System.Drawing.Point(0, 97);
		this.label11.Name = "label11";
		this.label11.Size = new System.Drawing.Size(0, 19);
		this.label11.TabIndex = 16;
		this.txttim.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txttim.Location = new System.Drawing.Point(10, 59);
		this.txttim.Name = "txttim";
		this.txttim.Size = new System.Drawing.Size(279, 26);
		this.txttim.TabIndex = 15;
		this.txttim.TextChanged += new System.EventHandler(this.txttim_TextChanged);
		this.txttim.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txttim_KeyDown);
		this.dgvdk.AllowUserToAddRows = false;
		this.dgvdk.AllowUserToDeleteRows = false;
		this.dgvdk.CellBorderStyle = System.Windows.Forms.DataGridViewCellBorderStyle.Raised;
		this.dgvdk.ColumnHeadersBorderStyle = System.Windows.Forms.DataGridViewHeaderBorderStyle.Single;
		dataGridViewCellStyle.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvdk.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle;
		this.dgvdk.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvdk.Columns.AddRange(this.STT, this.hoten, this.Namsinh, this.gioitinh, this.diachi, this.Nguoiduyet);
		this.dgvdk.Location = new System.Drawing.Point(13, 93);
		this.dgvdk.Name = "dgvdk";
		this.dgvdk.ReadOnly = true;
		this.dgvdk.RowHeadersVisible = false;
		this.dgvdk.RowHeadersWidth = 51;
		this.dgvdk.RowTemplate.Height = 25;
		this.dgvdk.Size = new System.Drawing.Size(481, 542);
		this.dgvdk.TabIndex = 11;
		this.dgvdk.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvdk_CellContentClick);
		this.dgvdk.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvdk_CellEnter);
		this.dgvdk.Sorted += new System.EventHandler(this.dgvdk_Sorted);
		this.dgvdk.Enter += new System.EventHandler(this.dgvdk_Enter);
		this.STT.DataPropertyName = "STT";
		dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.STT.DefaultCellStyle = dataGridViewCellStyle2;
		this.STT.HeaderText = "STT";
		this.STT.MinimumWidth = 6;
		this.STT.Name = "STT";
		this.STT.ReadOnly = true;
		this.STT.Width = 125;
		this.hoten.DataPropertyName = "Hoten";
		dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle3.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.hoten.DefaultCellStyle = dataGridViewCellStyle3;
		this.hoten.HeaderText = "Họ Tên";
		this.hoten.MinimumWidth = 6;
		this.hoten.Name = "hoten";
		this.hoten.ReadOnly = true;
		this.hoten.Width = 210;
		this.Namsinh.DataPropertyName = "Namsinh";
		dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
		dataGridViewCellStyle4.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.Namsinh.DefaultCellStyle = dataGridViewCellStyle4;
		this.Namsinh.HeaderText = " Tuổi";
		this.Namsinh.MinimumWidth = 6;
		this.Namsinh.Name = "Namsinh";
		this.Namsinh.ReadOnly = true;
		this.Namsinh.Width = 70;
		this.gioitinh.DataPropertyName = "Gioitinh";
		dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle5.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.gioitinh.DefaultCellStyle = dataGridViewCellStyle5;
		this.gioitinh.HeaderText = "Giới";
		this.gioitinh.MinimumWidth = 6;
		this.gioitinh.Name = "gioitinh";
		this.gioitinh.ReadOnly = true;
		this.gioitinh.Width = 60;
		this.diachi.DataPropertyName = "Diachi";
		dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle6.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.diachi.DefaultCellStyle = dataGridViewCellStyle6;
		this.diachi.HeaderText = "Địa Chỉ";
		this.diachi.MinimumWidth = 6;
		this.diachi.Name = "diachi";
		this.diachi.ReadOnly = true;
		this.diachi.Width = 125;
		this.Nguoiduyet.DataPropertyName = "Nguoiduyet";
		this.Nguoiduyet.HeaderText = "Người Duyệt";
		this.Nguoiduyet.MinimumWidth = 6;
		this.Nguoiduyet.Name = "Nguoiduyet";
		this.Nguoiduyet.ReadOnly = true;
		this.Nguoiduyet.Width = 120;
		this.dttu.CustomFormat = " dd/MM/yyyy";
		this.dttu.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.dttu.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dttu.Location = new System.Drawing.Point(34, 22);
		this.dttu.Name = "dttu";
		this.dttu.Size = new System.Drawing.Size(108, 26);
		this.dttu.TabIndex = 0;
		this.label1.AutoSize = true;
		this.label1.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label1.Location = new System.Drawing.Point(4, 25);
		this.label1.Name = "label1";
		this.label1.Size = new System.Drawing.Size(27, 19);
		this.label1.TabIndex = 1;
		this.label1.Text = "Từ";
		this.groupBox2.Controls.Add(this.lblTrangThaiAI);
		this.groupBox2.Controls.Add(this.txtTuVanKQ);
		this.groupBox2.Controls.Add(this.txtPhoneKQ);
		this.groupBox2.Controls.Add(this.label2);
		this.groupBox2.Controls.Add(this.btnDocKQ);
		this.groupBox2.Controls.Add(this.label47);
		this.groupBox2.Controls.Add(this.txtthoigiannhan);
		this.groupBox2.Controls.Add(this.label45);
		this.groupBox2.Controls.Add(this.lbvaoso);
		this.groupBox2.Controls.Add(this.txtcccdkq);
		this.groupBox2.Controls.Add(this.label4);
		this.groupBox2.Controls.Add(this.txtDonvikq);
		this.groupBox2.Controls.Add(this.label3);
		this.groupBox2.Controls.Add(this.cbduyet);
		this.groupBox2.Controls.Add(this.label16);
		this.groupBox2.Controls.Add(this.txtbacsikq);
		this.groupBox2.Controls.Add(this.label15);
		this.groupBox2.Controls.Add(this.txtchandoankq);
		this.groupBox2.Controls.Add(this.txtdiachikq);
		this.groupBox2.Controls.Add(this.label10);
		this.groupBox2.Controls.Add(this.dgvKQ);
		this.groupBox2.Controls.Add(this.txtgioikq);
		this.groupBox2.Controls.Add(this.label9);
		this.groupBox2.Controls.Add(this.txtidkq);
		this.groupBox2.Controls.Add(this.label8);
		this.groupBox2.Controls.Add(this.txttuoikq);
		this.groupBox2.Controls.Add(this.label6);
		this.groupBox2.Controls.Add(this.txthotenkq);
		this.groupBox2.Controls.Add(this.label7);
		this.groupBox2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox2.Location = new System.Drawing.Point(518, 1);
		this.groupBox2.Name = "groupBox2";
		this.groupBox2.Size = new System.Drawing.Size(818, 624);
		this.groupBox2.TabIndex = 11;
		this.groupBox2.TabStop = false;
		this.groupBox2.Text = "Kết Quả";
		this.groupBox2.Enter += new System.EventHandler(this.groupBox2_Enter);
		this.lblTrangThaiAI.AutoSize = true;
		this.lblTrangThaiAI.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.lblTrangThaiAI.Location = new System.Drawing.Point(709, 131);
		this.lblTrangThaiAI.Name = "lblTrangThaiAI";
		this.lblTrangThaiAI.Size = new System.Drawing.Size(0, 19);
		this.lblTrangThaiAI.TabIndex = 46;
		this.txtTuVanKQ.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtTuVanKQ.Location = new System.Drawing.Point(167, 133);
		this.txtTuVanKQ.Name = "txtTuVanKQ";
		this.txtTuVanKQ.ReadOnly = true;
		this.txtTuVanKQ.Size = new System.Drawing.Size(539, 59);
		this.txtTuVanKQ.TabIndex = 45;
		this.txtTuVanKQ.Text = "";
		this.txtTuVanKQ.Leave += new System.EventHandler(this.txtTuVanKQ_Leave);
		this.txtPhoneKQ.BackColor = System.Drawing.Color.White;
		this.txtPhoneKQ.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtPhoneKQ.ForeColor = System.Drawing.Color.Black;
		this.txtPhoneKQ.Location = new System.Drawing.Point(624, 101);
		this.txtPhoneKQ.Name = "txtPhoneKQ";
		this.txtPhoneKQ.ReadOnly = true;
		this.txtPhoneKQ.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
		this.txtPhoneKQ.Size = new System.Drawing.Size(163, 25);
		this.txtPhoneKQ.TabIndex = 44;
		this.label2.AutoSize = true;
		this.label2.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label2.Location = new System.Drawing.Point(579, 104);
		this.label2.Name = "label2";
		this.label2.Size = new System.Drawing.Size(38, 19);
		this.label2.TabIndex = 43;
		this.label2.Text = "SĐT";
		this.btnDocKQ.Enabled = false;
		this.btnDocKQ.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnDocKQ.Location = new System.Drawing.Point(714, 153);
		this.btnDocKQ.Name = "btnDocKQ";
		this.btnDocKQ.Size = new System.Drawing.Size(93, 39);
		this.btnDocKQ.TabIndex = 42;
		this.btnDocKQ.Text = "Đọc KQ";
		this.btnDocKQ.UseVisualStyleBackColor = true;
		this.btnDocKQ.Click += new System.EventHandler(this.btnDocKQ_Click);
		this.label47.AutoSize = true;
		this.label47.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label47.Location = new System.Drawing.Point(12, 145);
		this.label47.Name = "label47";
		this.label47.Size = new System.Drawing.Size(135, 19);
		this.label47.TabIndex = 41;
		this.label47.Text = "Tư vấn và duyệt KQ";
		this.txtthoigiannhan.BackColor = System.Drawing.SystemColors.ButtonHighlight;
		this.txtthoigiannhan.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtthoigiannhan.Location = new System.Drawing.Point(682, 27);
		this.txtthoigiannhan.Name = "txtthoigiannhan";
		this.txtthoigiannhan.ReadOnly = true;
		this.txtthoigiannhan.Size = new System.Drawing.Size(130, 25);
		this.txtthoigiannhan.TabIndex = 39;
		this.label45.AutoSize = true;
		this.label45.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label45.Location = new System.Drawing.Point(613, 29);
		this.label45.Name = "label45";
		this.label45.Size = new System.Drawing.Size(64, 19);
		this.label45.TabIndex = 38;
		this.label45.Text = "Thời gian";
		this.lbvaoso.AutoSize = true;
		this.lbvaoso.Font = new System.Drawing.Font("Times New Roman", 14.25f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.lbvaoso.ForeColor = System.Drawing.Color.MediumBlue;
		this.lbvaoso.Location = new System.Drawing.Point(786, 64);
		this.lbvaoso.Name = "lbvaoso";
		this.lbvaoso.Size = new System.Drawing.Size(24, 22);
		this.lbvaoso.TabIndex = 37;
		this.lbvaoso.Text = "R";
		this.txtcccdkq.BackColor = System.Drawing.Color.White;
		this.txtcccdkq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.txtcccdkq.ForeColor = System.Drawing.Color.Black;
		this.txtcccdkq.Location = new System.Drawing.Point(586, 61);
		this.txtcccdkq.Name = "txtcccdkq";
		this.txtcccdkq.ReadOnly = true;
		this.txtcccdkq.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
		this.txtcccdkq.Size = new System.Drawing.Size(109, 25);
		this.txtcccdkq.TabIndex = 36;
		this.label4.AutoSize = true;
		this.label4.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label4.Location = new System.Drawing.Point(532, 63);
		this.label4.Name = "label4";
		this.label4.Size = new System.Drawing.Size(53, 19);
		this.label4.TabIndex = 35;
		this.label4.Text = "CCCD";
		this.txtDonvikq.BackColor = System.Drawing.Color.White;
		this.txtDonvikq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtDonvikq.ForeColor = System.Drawing.Color.Black;
		this.txtDonvikq.Location = new System.Drawing.Point(376, 61);
		this.txtDonvikq.Name = "txtDonvikq";
		this.txtDonvikq.ReadOnly = true;
		this.txtDonvikq.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
		this.txtDonvikq.Size = new System.Drawing.Size(153, 25);
		this.txtDonvikq.TabIndex = 33;
		this.label3.AutoSize = true;
		this.label3.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label3.Location = new System.Drawing.Point(335, 64);
		this.label3.Name = "label3";
		this.label3.Size = new System.Drawing.Size(38, 19);
		this.label3.TabIndex = 32;
		this.label3.Text = "Đ. vị";
		this.cbduyet.BackColor = System.Drawing.Color.White;
		this.cbduyet.Enabled = false;
		this.cbduyet.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.cbduyet.FormattingEnabled = true;
		this.cbduyet.Location = new System.Drawing.Point(7, 167);
		this.cbduyet.Name = "cbduyet";
		this.cbduyet.Size = new System.Drawing.Size(154, 25);
		this.cbduyet.TabIndex = 31;
		this.label16.AutoSize = true;
		this.label16.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label16.Location = new System.Drawing.Point(364, 104);
		this.label16.Name = "label16";
		this.label16.Size = new System.Drawing.Size(46, 19);
		this.label16.TabIndex = 28;
		this.label16.Text = "Bác sĩ";
		this.txtbacsikq.BackColor = System.Drawing.Color.White;
		this.txtbacsikq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtbacsikq.ForeColor = System.Drawing.Color.Black;
		this.txtbacsikq.Location = new System.Drawing.Point(415, 101);
		this.txtbacsikq.Name = "txtbacsikq";
		this.txtbacsikq.ReadOnly = true;
		this.txtbacsikq.Size = new System.Drawing.Size(149, 25);
		this.txtbacsikq.TabIndex = 29;
		this.label15.AutoSize = true;
		this.label15.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label15.Location = new System.Drawing.Point(4, 103);
		this.label15.Name = "label15";
		this.label15.Size = new System.Drawing.Size(75, 19);
		this.label15.TabIndex = 26;
		this.label15.Text = "Chẩn đoán";
		this.label15.Click += new System.EventHandler(this.label15_Click);
		this.txtchandoankq.BackColor = System.Drawing.Color.White;
		this.txtchandoankq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtchandoankq.ForeColor = System.Drawing.Color.Black;
		this.txtchandoankq.Location = new System.Drawing.Point(82, 100);
		this.txtchandoankq.Name = "txtchandoankq";
		this.txtchandoankq.ReadOnly = true;
		this.txtchandoankq.Size = new System.Drawing.Size(276, 25);
		this.txtchandoankq.TabIndex = 27;
		this.txtchandoankq.TextChanged += new System.EventHandler(this.textBox1_TextChanged);
		this.txtdiachikq.BackColor = System.Drawing.Color.White;
		this.txtdiachikq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtdiachikq.ForeColor = System.Drawing.Color.Black;
		this.txtdiachikq.Location = new System.Drawing.Point(66, 60);
		this.txtdiachikq.Name = "txtdiachikq";
		this.txtdiachikq.ReadOnly = true;
		this.txtdiachikq.Size = new System.Drawing.Size(266, 25);
		this.txtdiachikq.TabIndex = 22;
		this.label10.AutoSize = true;
		this.label10.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label10.Location = new System.Drawing.Point(3, 62);
		this.label10.Name = "label10";
		this.label10.Size = new System.Drawing.Size(45, 19);
		this.label10.TabIndex = 21;
		this.label10.Text = "Đ. chỉ";
		this.dgvKQ.AllowUserToAddRows = false;
		this.dgvKQ.AllowUserToDeleteRows = false;
		dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle7.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle7.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle7.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle7.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle7.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvKQ.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle7;
		this.dgvKQ.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvKQ.EditMode = System.Windows.Forms.DataGridViewEditMode.EditOnEnter;
		this.dgvKQ.Location = new System.Drawing.Point(6, 199);
		this.dgvKQ.Name = "dgvKQ";
		this.dgvKQ.RowHeadersVisible = false;
		this.dgvKQ.RowHeadersWidth = 51;
		this.dgvKQ.RowTemplate.Height = 25;
		this.dgvKQ.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.CellSelect;
		this.dgvKQ.Size = new System.Drawing.Size(806, 419);
		this.dgvKQ.TabIndex = 20;
		this.dgvKQ.CellBeginEdit += new System.Windows.Forms.DataGridViewCellCancelEventHandler(this.dgvKQ_CellBeginEdit);
		this.dgvKQ.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvKQ_CellEndEdit);
		this.dgvKQ.CellFormatting += new System.Windows.Forms.DataGridViewCellFormattingEventHandler(this.dgvKQ_CellFormatting);
		this.dgvKQ.CellValueChanged += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvKQ_CellValueChanged);
		this.dgvKQ.KeyDown += new System.Windows.Forms.KeyEventHandler(this.dgvKQ_KeyDown);
		this.txtgioikq.BackColor = System.Drawing.Color.White;
		this.txtgioikq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtgioikq.ForeColor = System.Drawing.Color.Black;
		this.txtgioikq.Location = new System.Drawing.Point(733, 62);
		this.txtgioikq.Name = "txtgioikq";
		this.txtgioikq.ReadOnly = true;
		this.txtgioikq.Size = new System.Drawing.Size(50, 25);
		this.txtgioikq.TabIndex = 19;
		this.txtgioikq.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
		this.label9.AutoSize = true;
		this.label9.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label9.Location = new System.Drawing.Point(697, 64);
		this.label9.Name = "label9";
		this.label9.Size = new System.Drawing.Size(34, 19);
		this.label9.TabIndex = 18;
		this.label9.Text = "Giới";
		this.txtidkq.BackColor = System.Drawing.Color.White;
		this.txtidkq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtidkq.ForeColor = System.Drawing.Color.Black;
		this.txtidkq.Location = new System.Drawing.Point(31, 26);
		this.txtidkq.Name = "txtidkq";
		this.txtidkq.ReadOnly = true;
		this.txtidkq.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
		this.txtidkq.Size = new System.Drawing.Size(101, 25);
		this.txtidkq.TabIndex = 17;
		this.label8.AutoSize = true;
		this.label8.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label8.Location = new System.Drawing.Point(6, 29);
		this.label8.Name = "label8";
		this.label8.Size = new System.Drawing.Size(25, 19);
		this.label8.TabIndex = 16;
		this.label8.Text = "ID";
		this.txttuoikq.BackColor = System.Drawing.Color.White;
		this.txttuoikq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txttuoikq.ForeColor = System.Drawing.Color.Black;
		this.txttuoikq.Location = new System.Drawing.Point(512, 26);
		this.txttuoikq.Name = "txttuoikq";
		this.txttuoikq.ReadOnly = true;
		this.txttuoikq.Size = new System.Drawing.Size(98, 25);
		this.txttuoikq.TabIndex = 14;
		this.txttuoikq.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
		this.txttuoikq.TextChanged += new System.EventHandler(this.txttuoikq_TextChanged);
		this.label6.AutoSize = true;
		this.label6.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label6.Location = new System.Drawing.Point(137, 29);
		this.label6.Name = "label6";
		this.label6.Size = new System.Drawing.Size(50, 19);
		this.label6.TabIndex = 11;
		this.label6.Text = "Họ tên";
		this.txthotenkq.BackColor = System.Drawing.Color.White;
		this.txthotenkq.Font = new System.Drawing.Font("Times New Roman", 11.25f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.txthotenkq.ForeColor = System.Drawing.Color.Black;
		this.txthotenkq.Location = new System.Drawing.Point(190, 27);
		this.txthotenkq.Name = "txthotenkq";
		this.txthotenkq.ReadOnly = true;
		this.txthotenkq.Size = new System.Drawing.Size(244, 25);
		this.txthotenkq.TabIndex = 13;
		this.txthotenkq.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
		this.label7.AutoSize = true;
		this.label7.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label7.Location = new System.Drawing.Point(440, 29);
		this.label7.Name = "label7";
		this.label7.Size = new System.Drawing.Size(66, 19);
		this.label7.TabIndex = 12;
		this.label7.Text = "Năm sinh";
		this.lbtrangthai.AutoSize = true;
		this.lbtrangthai.BackColor = System.Drawing.Color.Red;
		this.lbtrangthai.Font = new System.Drawing.Font("Times New Roman", 9.75f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.lbtrangthai.ForeColor = System.Drawing.Color.WhiteSmoke;
		this.lbtrangthai.Location = new System.Drawing.Point(1257, 620);
		this.lbtrangthai.Name = "lbtrangthai";
		this.lbtrangthai.Size = new System.Drawing.Size(0, 15);
		this.lbtrangthai.TabIndex = 34;
		this.btnInDaChon.BackColor = System.Drawing.Color.RoyalBlue;
		this.btnInDaChon.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btnInDaChon.ForeColor = System.Drawing.SystemColors.ControlLightLight;
		this.btnInDaChon.Location = new System.Drawing.Point(1230, 637);
		this.btnInDaChon.Name = "btnInDaChon";
		this.btnInDaChon.Size = new System.Drawing.Size(100, 32);
		this.btnInDaChon.TabIndex = 25;
		this.btnInDaChon.Text = "In nhanh \ud83d\udda8";
		this.btnInDaChon.UseVisualStyleBackColor = false;
		this.btnInDaChon.Click += new System.EventHandler(this.btnInDaChon_Click);
		this.btnxuatkq.BackColor = System.Drawing.Color.LawnGreen;
		this.btnxuatkq.Location = new System.Drawing.Point(519, 638);
		this.btnxuatkq.Name = "btnxuatkq";
		this.btnxuatkq.Size = new System.Drawing.Size(136, 32);
		this.btnxuatkq.TabIndex = 24;
		this.btnxuatkq.Text = " DS Kết quả Excel";
		this.btnxuatkq.UseVisualStyleBackColor = false;
		this.btnxuatkq.Click += new System.EventHandler(this.btnxuatkq_Click);
		this.btnin.BackColor = System.Drawing.Color.CadetBlue;
		this.btnin.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btnin.ForeColor = System.Drawing.SystemColors.ControlLightLight;
		this.btnin.Location = new System.Drawing.Point(1142, 636);
		this.btnin.Name = "btnin";
		this.btnin.Size = new System.Drawing.Size(82, 32);
		this.btnin.TabIndex = 23;
		this.btnin.Text = "In \ud83d\udda8";
		this.btnin.UseVisualStyleBackColor = false;
		this.btnin.Click += new System.EventHandler(this.btnin_Click);
		this.printPreviewDialog1.AutoScrollMargin = new System.Drawing.Size(0, 0);
		this.printPreviewDialog1.AutoScrollMinSize = new System.Drawing.Size(0, 0);
		this.printPreviewDialog1.ClientSize = new System.Drawing.Size(400, 300);
		this.printPreviewDialog1.Document = printDocument;
		this.printPreviewDialog1.Enabled = true;
		this.printPreviewDialog1.Icon = (System.Drawing.Icon)resources.GetObject("printPreviewDialog1.Icon");
		this.printPreviewDialog1.Name = "printPreviewDialog1";
		this.printPreviewDialog1.Visible = false;
		this.label14.AutoSize = true;
		this.label14.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label14.Location = new System.Drawing.Point(223, 649);
		this.label14.Name = "label14";
		this.label14.Size = new System.Drawing.Size(71, 19);
		this.label14.TabIndex = 24;
		this.label14.Text = "Tổng số: ";
		this.lbtong.AutoSize = true;
		this.lbtong.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.lbtong.Location = new System.Drawing.Point(287, 649);
		this.lbtong.Name = "lbtong";
		this.lbtong.Size = new System.Drawing.Size(0, 19);
		this.lbtong.TabIndex = 25;
		this.tabControl.Controls.Add(this.tabmenu);
		this.tabControl.Controls.Add(this.tabKhamSucKhoe);
		this.tabControl.Controls.Add(this.tabthongtin);
		this.tabControl.Controls.Add(this.tabKQ);
		this.tabControl.Controls.Add(this.tabkqmay);
		// removed tabNhatky
		// removed tabPhancong
		this.tabControl.Controls.Add(this.tabmamay);
		this.tabControl.Controls.Add(this.tabtk);
		this.tabControl.Controls.Add(this.tabxoa);
		this.tabControl.Controls.Add(this.tabCaiDat);
		this.tabControl.Dock = System.Windows.Forms.DockStyle.Fill;
		this.tabControl.Font = new System.Drawing.Font("Times New Roman", 14.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabControl.Location = new System.Drawing.Point(0, 0);
		this.tabControl.Name = "tabControl";
		this.tabControl.SelectedIndex = 0;
		this.tabControl.Size = new System.Drawing.Size(1344, 719);
		this.tabControl.TabIndex = 25;
		this.tabmenu.Controls.Add(this.groupBox3);
		this.tabmenu.Location = new System.Drawing.Point(4, 30);
		this.tabmenu.Name = "tabmenu";
		this.tabmenu.Padding = new System.Windows.Forms.Padding(3);
		this.tabmenu.Size = new System.Drawing.Size(1336, 685);
		this.tabmenu.TabIndex = 5;
		this.tabmenu.Text = "Main";
		this.tabmenu.UseVisualStyleBackColor = true;
		this.groupBox3.BackColor = System.Drawing.Color.Transparent;
		this.groupBox3.BackgroundImage = LoadMainBackgroundImage();
		this.groupBox3.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
		this.groupBox3.Controls.Add(this.btntabkqbn);
		this.groupBox3.Controls.Add(this.btnthongtinbn);
		this.groupBox3.Controls.Add(this.button5);
		this.groupBox3.Controls.Add(this.button4);
		this.groupBox3.Controls.Add(this.button3);
		this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
		this.groupBox3.ForeColor = System.Drawing.SystemColors.ControlLightLight;
		this.groupBox3.Location = new System.Drawing.Point(3, 3);
		this.groupBox3.Name = "groupBox3";
		this.groupBox3.Size = new System.Drawing.Size(1330, 679);
		this.groupBox3.TabIndex = 5;
		this.groupBox3.TabStop = false;
		this.groupBox3.Text = "Menu";
		this.btntabkqbn.BackColor = System.Drawing.Color.LightSeaGreen;
		this.btntabkqbn.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
		this.btntabkqbn.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btntabkqbn.ForeColor = System.Drawing.Color.White;
		this.btntabkqbn.Location = new System.Drawing.Point(300, 540);
		this.btntabkqbn.Name = "btntabkqbn";
		this.btntabkqbn.Size = new System.Drawing.Size(165, 54);
		this.btntabkqbn.TabIndex = 1;
		this.btntabkqbn.Text = "Kết Quả Xét Nghiệm";
		this.btntabkqbn.UseVisualStyleBackColor = false;
		this.btntabkqbn.Click += new System.EventHandler(this.btntabkqbn_Click);
		this.btnthongtinbn.BackColor = System.Drawing.Color.Lime;
		this.btnthongtinbn.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
		this.btnthongtinbn.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.btnthongtinbn.ForeColor = System.Drawing.Color.White;
		this.btnthongtinbn.Location = new System.Drawing.Point(43, 540);
		this.btnthongtinbn.Name = "btnthongtinbn";
		this.btnthongtinbn.Size = new System.Drawing.Size(165, 54);
		this.btnthongtinbn.TabIndex = 0;
		this.btnthongtinbn.Text = "Thông Tin Bệnh Nhân";
		this.btnthongtinbn.UseVisualStyleBackColor = false;
		this.btnthongtinbn.Click += new System.EventHandler(this.btnthongtinbn_Click);
		this.button5.BackColor = System.Drawing.Color.Red;
		this.button5.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
		this.button5.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.button5.ForeColor = System.Drawing.Color.White;
		this.button5.Location = new System.Drawing.Point(1129, 540);
		this.button5.Name = "button5";
		this.button5.Size = new System.Drawing.Size(165, 54);
		this.button5.TabIndex = 4;
		this.button5.Text = "Cài Đặt";
		this.button5.UseVisualStyleBackColor = false;
		this.button5.Click += new System.EventHandler(this.button5_Click);
		this.button4.BackColor = System.Drawing.Color.MediumOrchid;
		this.button4.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
		this.button4.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.button4.ForeColor = System.Drawing.Color.White;
		this.button4.Location = new System.Drawing.Point(571, 540);
		this.button4.Name = "button4";
		this.button4.Size = new System.Drawing.Size(173, 54);
		this.button4.TabIndex = 3;
		this.button4.Text = "Danh Mục Xét Nghiệm";
		this.button4.UseVisualStyleBackColor = false;
		this.button4.Click += new System.EventHandler(this.button4_Click);
		this.button3.BackColor = System.Drawing.Color.Blue;
		this.button3.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
		this.button3.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.button3.ForeColor = System.Drawing.Color.White;
		this.button3.Location = new System.Drawing.Point(855, 540);
		this.button3.Name = "button3";
		this.button3.Size = new System.Drawing.Size(165, 54);
		this.button3.TabIndex = 2;
		this.button3.Text = "Kết Quả Máy";
		this.button3.UseVisualStyleBackColor = false;
		this.button3.Click += new System.EventHandler(this.button3_Click);
		this.tabthongtin.BackColor = System.Drawing.Color.Transparent;
		this.tabthongtin.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabthongtin.Location = new System.Drawing.Point(4, 30);
		this.tabthongtin.Name = "tabthongtin";
		this.tabthongtin.Padding = new System.Windows.Forms.Padding(3);
		this.tabthongtin.Size = new System.Drawing.Size(1336, 685);
		this.tabthongtin.TabIndex = 0;
		this.tabthongtin.Text = "Thông Tin Bệnh Nhân \ud83d\udc65";
		this.tabthongtin.Enter += new System.EventHandler(this.tabthongtin_Enter);
		this.tabKQ.BackColor = System.Drawing.Color.Transparent;
		this.tabKQ.Controls.Add(this.ckthanhtoan);
		this.tabKQ.Controls.Add(this.btnxoabn);
		this.tabKQ.Controls.Add(this.btnsuaKQ);
		this.tabKQ.Controls.Add(this.btncapnhatKQ);
		this.tabKQ.Controls.Add(this.groupBox1);
		this.tabKQ.Controls.Add(this.lbtrangthai);
		this.tabKQ.Controls.Add(this.lbtong);
		this.tabKQ.Controls.Add(this.groupBox2);
		this.tabKQ.Controls.Add(this.btnInDaChon);
		this.tabKQ.Controls.Add(this.btnin);
		this.tabKQ.Controls.Add(this.label14);
		this.tabKQ.Controls.Add(this.btnxuatkq);
		this.tabKQ.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabKQ.Location = new System.Drawing.Point(4, 30);
		this.tabKQ.Name = "tabKQ";
		this.tabKQ.Padding = new System.Windows.Forms.Padding(3);
		this.tabKQ.Size = new System.Drawing.Size(1336, 685);
		this.tabKQ.TabIndex = 1;
		this.tabKQ.Text = "Kết Quả Xét Nghiệm \ud83d\udcc3";
		this.tabKQ.Enter += new System.EventHandler(this.tabKQ_Enter);
		this.ckthanhtoan.AutoSize = true;
		this.ckthanhtoan.Location = new System.Drawing.Point(988, 646);
		this.ckthanhtoan.Name = "ckthanhtoan";
		this.ckthanhtoan.Size = new System.Drawing.Size(15, 14);
		this.ckthanhtoan.TabIndex = 29;
		this.ckthanhtoan.UseVisualStyleBackColor = true;
		this.ckthanhtoan.CheckedChanged += new System.EventHandler(this.ckthanhtoan_CheckedChanged);
		this.btnxoabn.BackColor = System.Drawing.Color.Red;
		this.btnxoabn.Location = new System.Drawing.Point(896, 639);
		this.btnxoabn.Name = "btnxoabn";
		this.btnxoabn.Size = new System.Drawing.Size(75, 32);
		this.btnxoabn.TabIndex = 28;
		this.btnxoabn.Text = "Xoá BN";
		this.btnxoabn.UseVisualStyleBackColor = false;
		this.btnxoabn.Click += new System.EventHandler(this.btnxoabn_Click);
		this.btnsuaKQ.BackColor = System.Drawing.Color.Yellow;
		this.btnsuaKQ.Location = new System.Drawing.Point(801, 639);
		this.btnsuaKQ.Name = "btnsuaKQ";
		this.btnsuaKQ.Size = new System.Drawing.Size(89, 32);
		this.btnsuaKQ.TabIndex = 27;
		this.btnsuaKQ.Text = "Sửa KQ";
		this.btnsuaKQ.UseVisualStyleBackColor = false;
		this.btnsuaKQ.Click += new System.EventHandler(this.btnsuaKQ_Click);
		this.btncapnhatKQ.BackColor = System.Drawing.Color.Aquamarine;
		this.btncapnhatKQ.Location = new System.Drawing.Point(661, 639);
		this.btncapnhatKQ.Name = "btncapnhatKQ";
		this.btncapnhatKQ.Size = new System.Drawing.Size(134, 32);
		this.btncapnhatKQ.TabIndex = 26;
		this.btncapnhatKQ.Text = "Load KQ đã XN";
		this.btncapnhatKQ.UseVisualStyleBackColor = false;
		this.btncapnhatKQ.Click += new System.EventHandler(this.btncapnhatKQ_Click);
		this.tabkqmay.BackColor = System.Drawing.Color.MediumSeaGreen;
		this.tabkqmay.Controls.Add(this.label29);
		this.tabkqmay.Controls.Add(this.cbnhommayamtinh);
		this.tabkqmay.Controls.Add(this.label28);
		this.tabkqmay.Controls.Add(this.cbmaxnkqmay);
		this.tabkqmay.Controls.Add(this.label27);
		this.tabkqmay.Controls.Add(this.txtkq);
		this.tabkqmay.Controls.Add(this.label26);
		this.tabkqmay.Controls.Add(this.txtmadonvikham);
		this.tabkqmay.Controls.Add(this.label25);
		this.tabkqmay.Controls.Add(this.label24);
		this.tabkqmay.Controls.Add(this.cbmaxnnhapAmtinh);
		this.tabkqmay.Controls.Add(this.btnCapnhatAmtinh);
		this.tabkqmay.Controls.Add(this.btncapnhatUPL);
		this.tabkqmay.Controls.Add(this.btnupdateID);
		this.tabkqmay.Controls.Add(this.labelnhapid);
		this.tabkqmay.Controls.Add(this.txtIDmoi);
		this.tabkqmay.Controls.Add(this.btndoiID);
		this.tabkqmay.Controls.Add(this.btntimkqmay);
		this.tabkqmay.Controls.Add(this.txtidkqmay);
		this.tabkqmay.Controls.Add(this.label22);
		this.tabkqmay.Controls.Add(this.label20);
		this.tabkqmay.Controls.Add(this.label19);
		this.tabkqmay.Controls.Add(this.cbmaykq);
		this.tabkqmay.Controls.Add(this.dtngaykqmay);
		this.tabkqmay.Controls.Add(this.dgvkqmay);
		this.tabkqmay.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabkqmay.Location = new System.Drawing.Point(4, 30);
		this.tabkqmay.Name = "tabkqmay";
		this.tabkqmay.Padding = new System.Windows.Forms.Padding(3);
		this.tabkqmay.Size = new System.Drawing.Size(1336, 685);
		this.tabkqmay.TabIndex = 4;
		this.tabkqmay.Text = "Kết Quả Máy ⚡";
		this.tabkqmay.Enter += new System.EventHandler(this.tabkqmay_Enter);
		this.label29.AutoSize = true;
		this.label29.Location = new System.Drawing.Point(1067, 480);
		this.label29.Name = "label29";
		this.label29.Size = new System.Drawing.Size(79, 19);
		this.label29.TabIndex = 24;
		this.label29.Text = "Chọn nhóm";
		this.cbnhommayamtinh.FormattingEnabled = true;
		this.cbnhommayamtinh.Items.AddRange(new object[2] { "Test nhanh", "Nước tiểu" });
		this.cbnhommayamtinh.Location = new System.Drawing.Point(1153, 477);
		this.cbnhommayamtinh.Name = "cbnhommayamtinh";
		this.cbnhommayamtinh.Size = new System.Drawing.Size(121, 27);
		this.cbnhommayamtinh.TabIndex = 23;
		this.cbnhommayamtinh.Text = "Test nhanh";
		this.label28.AutoSize = true;
		this.label28.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label28.Location = new System.Drawing.Point(1067, 104);
		this.label28.Name = "label28";
		this.label28.Size = new System.Drawing.Size(69, 19);
		this.label28.TabIndex = 22;
		this.label28.Text = "Chọn XN";
		this.cbmaxnkqmay.FormattingEnabled = true;
		this.cbmaxnkqmay.Location = new System.Drawing.Point(1151, 101);
		this.cbmaxnkqmay.Name = "cbmaxnkqmay";
		this.cbmaxnkqmay.Size = new System.Drawing.Size(139, 27);
		this.cbmaxnkqmay.TabIndex = 21;
		this.label27.AutoSize = true;
		this.label27.Location = new System.Drawing.Point(1076, 417);
		this.label27.Name = "label27";
		this.label27.Size = new System.Drawing.Size(58, 19);
		this.label27.TabIndex = 20;
		this.label27.Text = "Kết quả";
		this.txtkq.Location = new System.Drawing.Point(1153, 410);
		this.txtkq.Name = "txtkq";
		this.txtkq.ReadOnly = true;
		this.txtkq.Size = new System.Drawing.Size(100, 26);
		this.txtkq.TabIndex = 19;
		this.txtkq.Text = "ÂM TÍNH";
		this.txtkq.TextChanged += new System.EventHandler(this.txtkq_TextChanged);
		this.txtkq.DoubleClick += new System.EventHandler(this.txtkq_DoubleClick);
		this.label26.AutoSize = true;
		this.label26.Location = new System.Drawing.Point(1032, 452);
		this.label26.Name = "label26";
		this.label26.Size = new System.Drawing.Size(108, 19);
		this.label26.TabIndex = 18;
		this.label26.Text = "Mã đơn vị KSK";
		this.label26.Click += new System.EventHandler(this.label26_Click);
		this.txtmadonvikham.Location = new System.Drawing.Point(1153, 449);
		this.txtmadonvikham.Name = "txtmadonvikham";
		this.txtmadonvikham.Size = new System.Drawing.Size(100, 26);
		this.txtmadonvikham.TabIndex = 17;
		this.label25.AutoSize = true;
		this.label25.Location = new System.Drawing.Point(1032, 388);
		this.label25.Name = "label25";
		this.label25.Size = new System.Drawing.Size(156, 19);
		this.label25.TabIndex = 16;
		this.label25.Text = "Nhập kết quả test nhanh";
		this.label24.AutoSize = true;
		this.label24.Location = new System.Drawing.Point(1040, 509);
		this.label24.Name = "label24";
		this.label24.Size = new System.Drawing.Size(94, 19);
		this.label24.TabIndex = 15;
		this.label24.Text = "Chọn Mã XN";
		this.cbmaxnnhapAmtinh.AutoCompleteMode = System.Windows.Forms.AutoCompleteMode.SuggestAppend;
		this.cbmaxnnhapAmtinh.AutoCompleteSource = System.Windows.Forms.AutoCompleteSource.ListItems;
		this.cbmaxnnhapAmtinh.FormattingEnabled = true;
		this.cbmaxnnhapAmtinh.Location = new System.Drawing.Point(1153, 506);
		this.cbmaxnnhapAmtinh.Name = "cbmaxnnhapAmtinh";
		this.cbmaxnnhapAmtinh.Size = new System.Drawing.Size(156, 27);
		this.cbmaxnnhapAmtinh.TabIndex = 14;
		this.btnCapnhatAmtinh.Location = new System.Drawing.Point(1189, 543);
		this.btnCapnhatAmtinh.Name = "btnCapnhatAmtinh";
		this.btnCapnhatAmtinh.Size = new System.Drawing.Size(75, 36);
		this.btnCapnhatAmtinh.TabIndex = 13;
		this.btnCapnhatAmtinh.Text = "Cập nhật";
		this.btnCapnhatAmtinh.UseVisualStyleBackColor = true;
		this.btnCapnhatAmtinh.Click += new System.EventHandler(this.btnCapnhatAmtinh_Click);
		this.btncapnhatUPL.BackColor = System.Drawing.Color.Yellow;
		this.btncapnhatUPL.Location = new System.Drawing.Point(1017, 176);
		this.btncapnhatUPL.Name = "btncapnhatUPL";
		this.btncapnhatUPL.Size = new System.Drawing.Size(109, 36);
		this.btncapnhatUPL.TabIndex = 12;
		this.btncapnhatUPL.Text = "Cập nhật KQ";
		this.btncapnhatUPL.UseVisualStyleBackColor = false;
		this.btncapnhatUPL.Click += new System.EventHandler(this.btncapnhatUPL_Click);
		this.btnupdateID.BackColor = System.Drawing.Color.Lime;
		this.btnupdateID.Location = new System.Drawing.Point(1174, 275);
		this.btnupdateID.Name = "btnupdateID";
		this.btnupdateID.Size = new System.Drawing.Size(100, 37);
		this.btnupdateID.TabIndex = 11;
		this.btnupdateID.Text = "Đổi ID mới";
		this.btnupdateID.UseVisualStyleBackColor = false;
		this.btnupdateID.Click += new System.EventHandler(this.btnupdateID_Click);
		this.labelnhapid.AutoSize = true;
		this.labelnhapid.Location = new System.Drawing.Point(1045, 234);
		this.labelnhapid.Name = "labelnhapid";
		this.labelnhapid.Size = new System.Drawing.Size(89, 19);
		this.labelnhapid.TabIndex = 10;
		this.labelnhapid.Text = "Nhập ID mới";
		this.txtIDmoi.Location = new System.Drawing.Point(1153, 231);
		this.txtIDmoi.Name = "txtIDmoi";
		this.txtIDmoi.Size = new System.Drawing.Size(137, 26);
		this.txtIDmoi.TabIndex = 9;
		this.txtIDmoi.Leave += new System.EventHandler(this.txtIDmoi_Leave);
		this.btndoiID.BackColor = System.Drawing.Color.OrangeRed;
		this.btndoiID.Location = new System.Drawing.Point(1241, 175);
		this.btndoiID.Name = "btndoiID";
		this.btndoiID.Size = new System.Drawing.Size(93, 37);
		this.btndoiID.TabIndex = 8;
		this.btndoiID.Text = "Đổi SID";
		this.btndoiID.UseVisualStyleBackColor = false;
		this.btndoiID.Click += new System.EventHandler(this.btndoiID_Click);
		this.btntimkqmay.Location = new System.Drawing.Point(1136, 175);
		this.btntimkqmay.Name = "btntimkqmay";
		this.btntimkqmay.Size = new System.Drawing.Size(93, 37);
		this.btntimkqmay.TabIndex = 7;
		this.btntimkqmay.Text = "Tìm kiếm";
		this.btntimkqmay.UseVisualStyleBackColor = true;
		this.btntimkqmay.Click += new System.EventHandler(this.btntimkqmay_Click);
		this.txtidkqmay.Location = new System.Drawing.Point(1151, 134);
		this.txtidkqmay.Name = "txtidkqmay";
		this.txtidkqmay.Size = new System.Drawing.Size(139, 26);
		this.txtidkqmay.TabIndex = 6;
		this.txtidkqmay.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtidkqmay_KeyDown);
		this.label22.AutoSize = true;
		this.label22.Location = new System.Drawing.Point(1071, 139);
		this.label22.Name = "label22";
		this.label22.Size = new System.Drawing.Size(63, 19);
		this.label22.TabIndex = 5;
		this.label22.Text = "Nhập ID";
		this.label20.AutoSize = true;
		this.label20.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label20.Location = new System.Drawing.Point(1067, 66);
		this.label20.Name = "label20";
		this.label20.Size = new System.Drawing.Size(71, 19);
		this.label20.TabIndex = 4;
		this.label20.Text = "Chọn máy";
		this.label19.AutoSize = true;
		this.label19.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label19.Location = new System.Drawing.Point(1064, 23);
		this.label19.Name = "label19";
		this.label19.Size = new System.Drawing.Size(74, 19);
		this.label19.TabIndex = 3;
		this.label19.Text = "Chọn ngày";
		this.cbmaykq.FormattingEnabled = true;
		this.cbmaykq.Location = new System.Drawing.Point(1151, 63);
		this.cbmaykq.Name = "cbmaykq";
		this.cbmaykq.Size = new System.Drawing.Size(139, 27);
		this.cbmaykq.TabIndex = 2;
		this.dtngaykqmay.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dtngaykqmay.Location = new System.Drawing.Point(1153, 19);
		this.dtngaykqmay.Name = "dtngaykqmay";
		this.dtngaykqmay.RightToLeft = System.Windows.Forms.RightToLeft.No;
		this.dtngaykqmay.Size = new System.Drawing.Size(111, 26);
		this.dtngaykqmay.TabIndex = 1;
		this.dgvkqmay.AllowUserToAddRows = false;
		dataGridViewCellStyle8.BackColor = System.Drawing.Color.FromArgb(192, 255, 255);
		this.dgvkqmay.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle8;
		dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle9.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle9.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle9.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle9.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle9.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle9.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvkqmay.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle9;
		this.dgvkqmay.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvkqmay.Columns.AddRange(this.IDkqmay, this.Maxnkqmay, this.Tenmay, this.Giatri, this.Trangthai, this.Thoigian);
		this.dgvkqmay.Location = new System.Drawing.Point(0, 0);
		this.dgvkqmay.Name = "dgvkqmay";
		this.dgvkqmay.RowHeadersVisible = false;
		this.dgvkqmay.RowHeadersWidth = 51;
		this.dgvkqmay.RowTemplate.Height = 27;
		this.dgvkqmay.Size = new System.Drawing.Size(1004, 674);
		this.dgvkqmay.TabIndex = 0;
		this.dgvkqmay.CellClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvkqmay_CellClick);
		this.IDkqmay.DataPropertyName = "STT";
		dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.IDkqmay.DefaultCellStyle = dataGridViewCellStyle10;
		this.IDkqmay.HeaderText = "ID";
		this.IDkqmay.MinimumWidth = 6;
		this.IDkqmay.Name = "IDkqmay";
		this.IDkqmay.Width = 200;
		this.Maxnkqmay.DataPropertyName = "MaXN";
		dataGridViewCellStyle11.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		this.Maxnkqmay.DefaultCellStyle = dataGridViewCellStyle11;
		this.Maxnkqmay.HeaderText = "Mã XN";
		this.Maxnkqmay.MinimumWidth = 6;
		this.Maxnkqmay.Name = "Maxnkqmay";
		this.Maxnkqmay.Width = 150;
		this.Tenmay.DataPropertyName = "Tenmay";
		dataGridViewCellStyle12.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Tenmay.DefaultCellStyle = dataGridViewCellStyle12;
		this.Tenmay.HeaderText = "Tên Máy";
		this.Tenmay.MinimumWidth = 6;
		this.Tenmay.Name = "Tenmay";
		this.Tenmay.Width = 150;
		this.Giatri.DataPropertyName = "Giatri";
		dataGridViewCellStyle13.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
		this.Giatri.DefaultCellStyle = dataGridViewCellStyle13;
		this.Giatri.HeaderText = "Kết Quả";
		this.Giatri.MinimumWidth = 6;
		this.Giatri.Name = "Giatri";
		this.Giatri.Width = 150;
		this.Trangthai.DataPropertyName = "Trangthai";
		dataGridViewCellStyle14.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Trangthai.DefaultCellStyle = dataGridViewCellStyle14;
		this.Trangthai.HeaderText = "Trạng thái";
		this.Trangthai.MinimumWidth = 6;
		this.Trangthai.Name = "Trangthai";
		this.Trangthai.Width = 150;
		this.Thoigian.DataPropertyName = "Thoigian";
		dataGridViewCellStyle15.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Thoigian.DefaultCellStyle = dataGridViewCellStyle15;
		this.Thoigian.HeaderText = "Thời Gian";
		this.Thoigian.MinimumWidth = 6;
		this.Thoigian.Name = "Thoigian";
		this.Thoigian.Width = 200;
		this.tabNhatky.Controls.Add(this.groupBox7);
		this.tabNhatky.Controls.Add(this.btnxuatexcelnk);
		this.tabNhatky.Controls.Add(this.btnxemnk);
		this.tabNhatky.Controls.Add(this.dtnhatkyden);
		this.tabNhatky.Controls.Add(this.label30);
		this.tabNhatky.Controls.Add(this.dtnhatkytu);
		this.tabNhatky.Controls.Add(this.label31);
		this.tabNhatky.Controls.Add(this.groupBox5);
		this.tabNhatky.Controls.Add(this.groupBox4);
		this.tabNhatky.Location = new System.Drawing.Point(4, 30);
		this.tabNhatky.Name = "tabNhatky";
		this.tabNhatky.Padding = new System.Windows.Forms.Padding(3);
		this.tabNhatky.Size = new System.Drawing.Size(1336, 685);
		this.tabNhatky.TabIndex = 7;
		this.tabNhatky.Text = "Nhật ký máy";
		this.tabNhatky.UseVisualStyleBackColor = true;
		this.tabNhatky.Enter += new System.EventHandler(this.tabNhatky_Enter);
		this.groupBox7.Controls.Add(this.label46);
		this.groupBox7.Controls.Add(this.label32);
		this.groupBox7.Controls.Add(this.dttimekhacphuc);
		this.groupBox7.Controls.Add(this.dttimesuco);
		this.groupBox7.Controls.Add(this.txtKhacPhuc);
		this.groupBox7.Controls.Add(this.btnLuuSuCo);
		this.groupBox7.Controls.Add(this.txtSuCo);
		this.groupBox7.Controls.Add(this.label33);
		this.groupBox7.Controls.Add(this.label34);
		this.groupBox7.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox7.Location = new System.Drawing.Point(376, 2);
		this.groupBox7.Name = "groupBox7";
		this.groupBox7.Size = new System.Drawing.Size(952, 96);
		this.groupBox7.TabIndex = 39;
		this.groupBox7.TabStop = false;
		this.groupBox7.Text = "Ghi sự cố";
		this.label46.AutoSize = true;
		this.label46.Location = new System.Drawing.Point(574, 56);
		this.label46.Name = "label46";
		this.label46.Size = new System.Drawing.Size(96, 19);
		this.label46.TabIndex = 42;
		this.label46.Text = "Khắc phục lúc";
		this.label32.AutoSize = true;
		this.label32.Location = new System.Drawing.Point(602, 22);
		this.label32.Name = "label32";
		this.label32.Size = new System.Drawing.Size(67, 19);
		this.label32.TabIndex = 41;
		this.label32.Text = "Sự cố lúc";
		this.dttimekhacphuc.CalendarFont = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.dttimekhacphuc.CustomFormat = "HH:mm-dd/MM";
		this.dttimekhacphuc.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dttimekhacphuc.Location = new System.Drawing.Point(675, 56);
		this.dttimekhacphuc.Name = "dttimekhacphuc";
		this.dttimekhacphuc.Size = new System.Drawing.Size(121, 26);
		this.dttimekhacphuc.TabIndex = 40;
		this.dttimesuco.CalendarFont = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.dttimesuco.CustomFormat = "HH:mm-dd/MM";
		this.dttimesuco.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dttimesuco.Location = new System.Drawing.Point(675, 17);
		this.dttimesuco.Name = "dttimesuco";
		this.dttimesuco.Size = new System.Drawing.Size(121, 26);
		this.dttimesuco.TabIndex = 39;
		this.txtKhacPhuc.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtKhacPhuc.Location = new System.Drawing.Point(100, 52);
		this.txtKhacPhuc.Name = "txtKhacPhuc";
		this.txtKhacPhuc.Size = new System.Drawing.Size(468, 26);
		this.txtKhacPhuc.TabIndex = 37;
		this.btnLuuSuCo.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnLuuSuCo.Location = new System.Drawing.Point(823, 25);
		this.btnLuuSuCo.Name = "btnLuuSuCo";
		this.btnLuuSuCo.Size = new System.Drawing.Size(97, 49);
		this.btnLuuSuCo.TabIndex = 38;
		this.btnLuuSuCo.Text = "Lưu ";
		this.btnLuuSuCo.UseVisualStyleBackColor = true;
		this.btnLuuSuCo.Click += new System.EventHandler(this.btnLuuSuCo_Click);
		this.txtSuCo.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtSuCo.Location = new System.Drawing.Point(100, 19);
		this.txtSuCo.Name = "txtSuCo";
		this.txtSuCo.Size = new System.Drawing.Size(474, 26);
		this.txtSuCo.TabIndex = 34;
		this.label33.AutoSize = true;
		this.label33.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label33.Location = new System.Drawing.Point(35, 23);
		this.label33.Name = "label33";
		this.label33.Size = new System.Drawing.Size(46, 19);
		this.label33.TabIndex = 35;
		this.label33.Text = "Sự cố";
		this.label34.AutoSize = true;
		this.label34.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label34.Location = new System.Drawing.Point(6, 56);
		this.label34.Name = "label34";
		this.label34.Size = new System.Drawing.Size(75, 19);
		this.label34.TabIndex = 36;
		this.label34.Text = "Khắc phục";
		this.btnxuatexcelnk.BackColor = System.Drawing.Color.Aquamarine;
		this.btnxuatexcelnk.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnxuatexcelnk.Location = new System.Drawing.Point(260, 21);
		this.btnxuatexcelnk.Name = "btnxuatexcelnk";
		this.btnxuatexcelnk.Size = new System.Drawing.Size(104, 55);
		this.btnxuatexcelnk.TabIndex = 33;
		this.btnxuatexcelnk.Text = "Xuất Nhật ký";
		this.btnxuatexcelnk.UseVisualStyleBackColor = false;
		this.btnxuatexcelnk.Click += new System.EventHandler(this.btnxuatexcelnk_Click);
		this.btnxemnk.BackColor = System.Drawing.Color.SpringGreen;
		this.btnxemnk.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.btnxemnk.Location = new System.Drawing.Point(164, 19);
		this.btnxemnk.Name = "btnxemnk";
		this.btnxemnk.Size = new System.Drawing.Size(83, 57);
		this.btnxemnk.TabIndex = 32;
		this.btnxemnk.Text = "Xem tất cả";
		this.btnxemnk.UseVisualStyleBackColor = false;
		this.btnxemnk.Click += new System.EventHandler(this.btnxemnk_Click);
		this.dtnhatkyden.CustomFormat = " dd/MM/yyyy";
		this.dtnhatkyden.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.dtnhatkyden.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dtnhatkyden.Location = new System.Drawing.Point(53, 50);
		this.dtnhatkyden.Name = "dtnhatkyden";
		this.dtnhatkyden.Size = new System.Drawing.Size(96, 26);
		this.dtnhatkyden.TabIndex = 22;
		this.label30.AutoSize = true;
		this.label30.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label30.Location = new System.Drawing.Point(17, 55);
		this.label30.Name = "label30";
		this.label30.Size = new System.Drawing.Size(34, 19);
		this.label30.TabIndex = 23;
		this.label30.Text = "Đến";
		this.dtnhatkytu.CustomFormat = " dd/MM/yyyy";
		this.dtnhatkytu.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.dtnhatkytu.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dtnhatkytu.Location = new System.Drawing.Point(53, 18);
		this.dtnhatkytu.Name = "dtnhatkytu";
		this.dtnhatkytu.Size = new System.Drawing.Size(96, 26);
		this.dtnhatkytu.TabIndex = 20;
		this.label31.AutoSize = true;
		this.label31.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label31.Location = new System.Drawing.Point(18, 21);
		this.label31.Name = "label31";
		this.label31.Size = new System.Drawing.Size(27, 19);
		this.label31.TabIndex = 21;
		this.label31.Text = "Từ";
		this.groupBox5.Controls.Add(this.dgvdanhsachmay);
		this.groupBox5.Controls.Add(this.txtMathiebiNK);
		this.groupBox5.Controls.Add(this.txtTenmayNk);
		this.groupBox5.Controls.Add(this.txtVitri);
		this.groupBox5.Controls.Add(this.txtHangSX);
		this.groupBox5.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox5.Location = new System.Drawing.Point(8, 101);
		this.groupBox5.Name = "groupBox5";
		this.groupBox5.Size = new System.Drawing.Size(356, 563);
		this.groupBox5.TabIndex = 1;
		this.groupBox5.TabStop = false;
		this.groupBox5.Text = "Danh sách máy";
		this.dgvdanhsachmay.AllowUserToAddRows = false;
		this.dgvdanhsachmay.AllowUserToDeleteRows = false;
		this.dgvdanhsachmay.BackgroundColor = System.Drawing.Color.Turquoise;
		dataGridViewCellStyle16.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle16.BackColor = System.Drawing.Color.ForestGreen;
		dataGridViewCellStyle16.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle16.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle16.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle16.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle16.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvdanhsachmay.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle16;
		this.dgvdanhsachmay.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvdanhsachmay.Columns.AddRange(this.STTnk, this.TenmayNK, this.MaThietbi, this.HangSX, this.Vitrimay);
		this.dgvdanhsachmay.Location = new System.Drawing.Point(12, 28);
		this.dgvdanhsachmay.Name = "dgvdanhsachmay";
		this.dgvdanhsachmay.ReadOnly = true;
		this.dgvdanhsachmay.RowHeadersVisible = false;
		this.dgvdanhsachmay.RowHeadersWidth = 51;
		this.dgvdanhsachmay.RowTemplate.Height = 29;
		this.dgvdanhsachmay.Size = new System.Drawing.Size(344, 532);
		this.dgvdanhsachmay.TabIndex = 0;
		this.dgvdanhsachmay.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvdanhsachmay_CellEnter);
		this.STTnk.DataPropertyName = "STT";
		dataGridViewCellStyle17.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.STTnk.DefaultCellStyle = dataGridViewCellStyle17;
		this.STTnk.HeaderText = "STT";
		this.STTnk.MinimumWidth = 6;
		this.STTnk.Name = "STTnk";
		this.STTnk.ReadOnly = true;
		this.STTnk.Width = 40;
		this.TenmayNK.DataPropertyName = "TenMay";
		dataGridViewCellStyle18.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.TenmayNK.DefaultCellStyle = dataGridViewCellStyle18;
		this.TenmayNK.HeaderText = "Tên Máy";
		this.TenmayNK.MinimumWidth = 6;
		this.TenmayNK.Name = "TenmayNK";
		this.TenmayNK.ReadOnly = true;
		this.TenmayNK.Width = 125;
		this.MaThietbi.DataPropertyName = "MaThietbi";
		this.MaThietbi.HeaderText = "Mã Máy";
		this.MaThietbi.MinimumWidth = 6;
		this.MaThietbi.Name = "MaThietbi";
		this.MaThietbi.ReadOnly = true;
		this.MaThietbi.Width = 125;
		this.HangSX.DataPropertyName = "HangSX";
		this.HangSX.HeaderText = "Hãng SX";
		this.HangSX.MinimumWidth = 6;
		this.HangSX.Name = "HangSX";
		this.HangSX.ReadOnly = true;
		this.HangSX.Width = 125;
		this.Vitrimay.DataPropertyName = "Vitrimay";
		this.Vitrimay.HeaderText = "Vị trí";
		this.Vitrimay.MinimumWidth = 6;
		this.Vitrimay.Name = "Vitrimay";
		this.Vitrimay.ReadOnly = true;
		this.Vitrimay.Width = 125;
		this.txtMathiebiNK.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtMathiebiNK.Location = new System.Drawing.Point(119, 55);
		this.txtMathiebiNK.Name = "txtMathiebiNK";
		this.txtMathiebiNK.ReadOnly = true;
		this.txtMathiebiNK.Size = new System.Drawing.Size(55, 26);
		this.txtMathiebiNK.TabIndex = 26;
		this.txtMathiebiNK.Visible = false;
		this.txtTenmayNk.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtTenmayNk.Location = new System.Drawing.Point(59, 68);
		this.txtTenmayNk.Name = "txtTenmayNk";
		this.txtTenmayNk.ReadOnly = true;
		this.txtTenmayNk.Size = new System.Drawing.Size(105, 26);
		this.txtTenmayNk.TabIndex = 24;
		this.txtTenmayNk.Visible = false;
		this.txtTenmayNk.TextChanged += new System.EventHandler(this.txtTenmayNk_TextChanged);
		this.txtVitri.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtVitri.Location = new System.Drawing.Point(233, 68);
		this.txtVitri.Name = "txtVitri";
		this.txtVitri.ReadOnly = true;
		this.txtVitri.Size = new System.Drawing.Size(72, 26);
		this.txtVitri.TabIndex = 28;
		this.txtVitri.Visible = false;
		this.txtHangSX.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtHangSX.Location = new System.Drawing.Point(170, 68);
		this.txtHangSX.Name = "txtHangSX";
		this.txtHangSX.ReadOnly = true;
		this.txtHangSX.Size = new System.Drawing.Size(57, 26);
		this.txtHangSX.TabIndex = 30;
		this.txtHangSX.Visible = false;
		this.groupBox4.Controls.Add(this.dgvnhatkymay);
		this.groupBox4.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.groupBox4.Location = new System.Drawing.Point(370, 101);
		this.groupBox4.Name = "groupBox4";
		this.groupBox4.Size = new System.Drawing.Size(964, 563);
		this.groupBox4.TabIndex = 0;
		this.groupBox4.TabStop = false;
		this.groupBox4.Text = "Nhật ký máy";
		this.dgvnhatkymay.AllowUserToAddRows = false;
		this.dgvnhatkymay.AllowUserToDeleteRows = false;
		dataGridViewCellStyle19.BackColor = System.Drawing.Color.FromArgb(128, 255, 255);
		this.dgvnhatkymay.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle19;
		this.dgvnhatkymay.AutoSizeRowsMode = System.Windows.Forms.DataGridViewAutoSizeRowsMode.AllCells;
		this.dgvnhatkymay.BackgroundColor = System.Drawing.Color.CornflowerBlue;
		dataGridViewCellStyle20.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle20.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle20.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle20.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle20.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle20.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle20.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvnhatkymay.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle20;
		this.dgvnhatkymay.ColumnHeadersHeight = 30;
		this.dgvnhatkymay.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
		this.dgvnhatkymay.Columns.AddRange(this.Ngaythang, this.TrangthaiNK, this.tenmaychitiet, this.Giobatdau, this.Gioketthuc, this.Soca, this.QC, this.Baoduong, this.Suco, this.Khacphuc, this.nguoithuchien);
		dataGridViewCellStyle21.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle21.BackColor = System.Drawing.SystemColors.Window;
		dataGridViewCellStyle21.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle21.ForeColor = System.Drawing.SystemColors.ControlText;
		dataGridViewCellStyle21.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle21.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle21.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvnhatkymay.DefaultCellStyle = dataGridViewCellStyle21;
		this.dgvnhatkymay.GridColor = System.Drawing.Color.FromArgb(192, 192, 255);
		this.dgvnhatkymay.Location = new System.Drawing.Point(6, 25);
		this.dgvnhatkymay.Name = "dgvnhatkymay";
		this.dgvnhatkymay.RowHeadersVisible = false;
		this.dgvnhatkymay.RowHeadersWidth = 51;
		this.dgvnhatkymay.RowTemplate.Height = 29;
		this.dgvnhatkymay.Size = new System.Drawing.Size(952, 535);
		this.dgvnhatkymay.TabIndex = 0;
		this.dgvnhatkymay.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvnhatkymay_CellEndEdit);
		this.dgvnhatkymay.EditingControlShowing += new System.Windows.Forms.DataGridViewEditingControlShowingEventHandler(this.dgvnhatkymay_EditingControlShowing);
		this.dgvnhatkymay.Enter += new System.EventHandler(this.dgvnhatkymay_Enter);
		this.Ngaythang.DataPropertyName = "Ngay";
		dataGridViewCellStyle22.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Ngaythang.DefaultCellStyle = dataGridViewCellStyle22;
		this.Ngaythang.HeaderText = "Ngày";
		this.Ngaythang.MinimumWidth = 6;
		this.Ngaythang.Name = "Ngaythang";
		this.Ngaythang.ReadOnly = true;
		this.Ngaythang.Width = 125;
		this.TrangthaiNK.DataPropertyName = "Trangthai";
		this.TrangthaiNK.HeaderText = "Trạng thái";
		this.TrangthaiNK.MinimumWidth = 6;
		this.TrangthaiNK.Name = "TrangthaiNK";
		this.TrangthaiNK.Visible = false;
		this.TrangthaiNK.Width = 125;
		this.tenmaychitiet.DataPropertyName = "TenMay";
		dataGridViewCellStyle23.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.tenmaychitiet.DefaultCellStyle = dataGridViewCellStyle23;
		this.tenmaychitiet.HeaderText = "Tên Máy";
		this.tenmaychitiet.MinimumWidth = 6;
		this.tenmaychitiet.Name = "tenmaychitiet";
		this.tenmaychitiet.ReadOnly = true;
		this.tenmaychitiet.Width = 125;
		this.Giobatdau.DataPropertyName = "BatDau";
		dataGridViewCellStyle24.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle24.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle24.ForeColor = System.Drawing.Color.Green;
		this.Giobatdau.DefaultCellStyle = dataGridViewCellStyle24;
		this.Giobatdau.HeaderText = "Bắt đầu";
		this.Giobatdau.MinimumWidth = 6;
		this.Giobatdau.Name = "Giobatdau";
		this.Giobatdau.ReadOnly = true;
		this.Giobatdau.Width = 125;
		this.Gioketthuc.DataPropertyName = "KetThuc";
		dataGridViewCellStyle25.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle25.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle25.ForeColor = System.Drawing.Color.FromArgb(192, 0, 0);
		this.Gioketthuc.DefaultCellStyle = dataGridViewCellStyle25;
		this.Gioketthuc.HeaderText = "Kết thúc";
		this.Gioketthuc.MinimumWidth = 6;
		this.Gioketthuc.Name = "Gioketthuc";
		this.Gioketthuc.ReadOnly = true;
		this.Gioketthuc.Width = 125;
		this.Soca.DataPropertyName = "SoCa";
		dataGridViewCellStyle26.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle26.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.Soca.DefaultCellStyle = dataGridViewCellStyle26;
		this.Soca.HeaderText = "Số XN";
		this.Soca.MinimumWidth = 6;
		this.Soca.Name = "Soca";
		this.Soca.ReadOnly = true;
		this.Soca.Width = 70;
		this.QC.DataPropertyName = "QC";
		dataGridViewCellStyle27.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle27.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle27.ForeColor = System.Drawing.Color.FromArgb(0, 0, 192);
		this.QC.DefaultCellStyle = dataGridViewCellStyle27;
		this.QC.HeaderText = "QC";
		this.QC.MinimumWidth = 6;
		this.QC.Name = "QC";
		this.QC.ReadOnly = true;
		this.QC.Width = 70;
		this.Baoduong.DataPropertyName = "Bảo dưỡng";
		dataGridViewCellStyle28.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.Baoduong.DefaultCellStyle = dataGridViewCellStyle28;
		this.Baoduong.HeaderText = "Nội dung bảo dưỡng";
		this.Baoduong.MinimumWidth = 6;
		this.Baoduong.Name = "Baoduong";
		this.Baoduong.ReadOnly = true;
		this.Baoduong.Width = 300;
		this.Suco.DataPropertyName = "Suco";
		dataGridViewCellStyle29.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle29.ForeColor = System.Drawing.Color.FromArgb(192, 0, 0);
		this.Suco.DefaultCellStyle = dataGridViewCellStyle29;
		this.Suco.HeaderText = "Sự cố/Lỗi";
		this.Suco.MinimumWidth = 6;
		this.Suco.Name = "Suco";
		this.Suco.Width = 200;
		this.Khacphuc.DataPropertyName = "Khacphuc";
		dataGridViewCellStyle30.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle30.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle30.ForeColor = System.Drawing.Color.Green;
		this.Khacphuc.DefaultCellStyle = dataGridViewCellStyle30;
		this.Khacphuc.HeaderText = "Khắc phục";
		this.Khacphuc.MinimumWidth = 6;
		this.Khacphuc.Name = "Khacphuc";
		this.Khacphuc.Width = 200;
		this.nguoithuchien.DataPropertyName = "Người trực";
		dataGridViewCellStyle31.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle31.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.nguoithuchien.DefaultCellStyle = dataGridViewCellStyle31;
		this.nguoithuchien.HeaderText = "Thực hiện";
		this.nguoithuchien.MinimumWidth = 6;
		this.nguoithuchien.Name = "nguoithuchien";
		this.nguoithuchien.ReadOnly = true;
		this.nguoithuchien.Width = 200;
		this.tabPhancong.Controls.Add(this.btnxemphancong);
		this.tabPhancong.Controls.Add(this.dgvPhanCong);
		this.tabPhancong.Controls.Add(this.groupBox6);
		this.tabPhancong.Controls.Add(this.dtdenphancong);
		this.tabPhancong.Controls.Add(this.label36);
		this.tabPhancong.Controls.Add(this.dttuphancong);
		this.tabPhancong.Controls.Add(this.label37);
		this.tabPhancong.Location = new System.Drawing.Point(4, 30);
		this.tabPhancong.Name = "tabPhancong";
		this.tabPhancong.Padding = new System.Windows.Forms.Padding(3);
		this.tabPhancong.Size = new System.Drawing.Size(1336, 685);
		this.tabPhancong.TabIndex = 8;
		this.tabPhancong.Text = "Phân công công việc";
		this.tabPhancong.UseVisualStyleBackColor = true;
		this.btnxemphancong.Location = new System.Drawing.Point(302, 13);
		this.btnxemphancong.Name = "btnxemphancong";
		this.btnxemphancong.Size = new System.Drawing.Size(89, 32);
		this.btnxemphancong.TabIndex = 272;
		this.btnxemphancong.Text = "Xem";
		this.btnxemphancong.UseVisualStyleBackColor = true;
		this.btnxemphancong.Click += new System.EventHandler(this.btnxemphancong_Click);
		this.dgvPhanCong.AllowUserToAddRows = false;
		this.dgvPhanCong.AllowUserToDeleteRows = false;
		dataGridViewCellStyle32.BackColor = System.Drawing.Color.FromArgb(192, 255, 192);
		this.dgvPhanCong.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle32;
		this.dgvPhanCong.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.AllCells;
		dataGridViewCellStyle33.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle33.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle33.Font = new System.Drawing.Font("Times New Roman", 14.25f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle33.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle33.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle33.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle33.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvPhanCong.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle33;
		this.dgvPhanCong.ColumnHeadersHeight = 30;
		this.dgvPhanCong.Columns.AddRange(this.Ngay, this.Huyethoc, this.Sinhhoa, this.nuoctieu, this.visinh, this.tnbp, this.pcr, this.ksk, this.ngoaivien);
		this.dgvPhanCong.GridColor = System.Drawing.SystemColors.ButtonHighlight;
		this.dgvPhanCong.Location = new System.Drawing.Point(364, 53);
		this.dgvPhanCong.Name = "dgvPhanCong";
		this.dgvPhanCong.ReadOnly = true;
		this.dgvPhanCong.RowHeadersVisible = false;
		this.dgvPhanCong.RowHeadersWidth = 51;
		this.dgvPhanCong.Size = new System.Drawing.Size(951, 590);
		this.dgvPhanCong.TabIndex = 271;
		this.Ngay.DataPropertyName = "Ngay";
		this.Ngay.HeaderText = "Ngày";
		this.Ngay.MinimumWidth = 6;
		this.Ngay.Name = "Ngay";
		this.Ngay.ReadOnly = true;
		this.Ngay.Width = 74;
		this.Huyethoc.DataPropertyName = "Huyethoc";
		dataGridViewCellStyle34.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle34.BackColor = System.Drawing.Color.FromArgb(192, 192, 255);
		dataGridViewCellStyle34.ForeColor = System.Drawing.Color.Black;
		this.Huyethoc.DefaultCellStyle = dataGridViewCellStyle34;
		this.Huyethoc.HeaderText = "Huyết học";
		this.Huyethoc.MinimumWidth = 6;
		this.Huyethoc.Name = "Huyethoc";
		this.Huyethoc.ReadOnly = true;
		this.Huyethoc.Width = 112;
		this.Sinhhoa.DataPropertyName = "sinhhoa";
		dataGridViewCellStyle35.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle35.ForeColor = System.Drawing.Color.Black;
		this.Sinhhoa.DefaultCellStyle = dataGridViewCellStyle35;
		this.Sinhhoa.HeaderText = "Hoá sinh";
		this.Sinhhoa.MinimumWidth = 6;
		this.Sinhhoa.Name = "Sinhhoa";
		this.Sinhhoa.ReadOnly = true;
		this.Sinhhoa.Width = 101;
		this.nuoctieu.DataPropertyName = "nuoctieu";
		dataGridViewCellStyle36.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle36.BackColor = System.Drawing.Color.FromArgb(192, 192, 255);
		dataGridViewCellStyle36.ForeColor = System.Drawing.Color.Black;
		this.nuoctieu.DefaultCellStyle = dataGridViewCellStyle36;
		this.nuoctieu.HeaderText = "Nước tiểu";
		this.nuoctieu.MinimumWidth = 6;
		this.nuoctieu.Name = "nuoctieu";
		this.nuoctieu.ReadOnly = true;
		this.nuoctieu.Width = 108;
		this.visinh.DataPropertyName = "visinh";
		dataGridViewCellStyle37.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle37.ForeColor = System.Drawing.Color.Black;
		this.visinh.DefaultCellStyle = dataGridViewCellStyle37;
		this.visinh.HeaderText = "Vi sinh";
		this.visinh.MinimumWidth = 6;
		this.visinh.Name = "visinh";
		this.visinh.ReadOnly = true;
		this.visinh.Width = 86;
		this.tnbp.DataPropertyName = "tnbp";
		dataGridViewCellStyle38.BackColor = System.Drawing.Color.FromArgb(192, 192, 255);
		dataGridViewCellStyle38.ForeColor = System.Drawing.Color.Black;
		this.tnbp.DefaultCellStyle = dataGridViewCellStyle38;
		this.tnbp.HeaderText = "TNBP";
		this.tnbp.MinimumWidth = 6;
		this.tnbp.Name = "tnbp";
		this.tnbp.ReadOnly = true;
		this.tnbp.Width = 83;
		this.pcr.DataPropertyName = "pcr";
		dataGridViewCellStyle39.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle39.ForeColor = System.Drawing.Color.Black;
		this.pcr.DefaultCellStyle = dataGridViewCellStyle39;
		this.pcr.HeaderText = "PCR";
		this.pcr.MinimumWidth = 6;
		this.pcr.Name = "pcr";
		this.pcr.ReadOnly = true;
		this.pcr.Width = 72;
		this.ksk.DataPropertyName = "ksk";
		dataGridViewCellStyle40.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle40.BackColor = System.Drawing.Color.FromArgb(192, 192, 255);
		dataGridViewCellStyle40.ForeColor = System.Drawing.Color.Black;
		this.ksk.DefaultCellStyle = dataGridViewCellStyle40;
		this.ksk.HeaderText = "KSK";
		this.ksk.MinimumWidth = 6;
		this.ksk.Name = "ksk";
		this.ksk.ReadOnly = true;
		this.ksk.Width = 72;
		this.ngoaivien.DataPropertyName = "ngoaivien";
		dataGridViewCellStyle41.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle41.ForeColor = System.Drawing.Color.Black;
		this.ngoaivien.DefaultCellStyle = dataGridViewCellStyle41;
		this.ngoaivien.HeaderText = "Ngoại viện";
		this.ngoaivien.MinimumWidth = 6;
		this.ngoaivien.Name = "ngoaivien";
		this.ngoaivien.ReadOnly = true;
		this.ngoaivien.Width = 114;
		this.groupBox6.Controls.Add(this.btnxoaphancong);
		this.groupBox6.Controls.Add(this.btnluuphancong);
		this.groupBox6.Controls.Add(this.label44);
		this.groupBox6.Controls.Add(this.txtsinhhoa);
		this.groupBox6.Controls.Add(this.txtngoaivien);
		this.groupBox6.Controls.Add(this.label43);
		this.groupBox6.Controls.Add(this.txtksk);
		this.groupBox6.Controls.Add(this.label42);
		this.groupBox6.Controls.Add(this.txttnbp);
		this.groupBox6.Controls.Add(this.label41);
		this.groupBox6.Controls.Add(this.txtpcr);
		this.groupBox6.Controls.Add(this.label40);
		this.groupBox6.Controls.Add(this.txtnuoctieu);
		this.groupBox6.Controls.Add(this.label39);
		this.groupBox6.Controls.Add(this.txtvisinh);
		this.groupBox6.Controls.Add(this.label38);
		this.groupBox6.Controls.Add(this.txthuyethoc);
		this.groupBox6.Controls.Add(this.label35);
		this.groupBox6.Location = new System.Drawing.Point(18, 53);
		this.groupBox6.Name = "groupBox6";
		this.groupBox6.Size = new System.Drawing.Size(359, 586);
		this.groupBox6.TabIndex = 123;
		this.groupBox6.TabStop = false;
		this.groupBox6.Text = "Phân công công việc";
		this.btnxoaphancong.Location = new System.Drawing.Point(251, 383);
		this.btnxoaphancong.Name = "btnxoaphancong";
		this.btnxoaphancong.Size = new System.Drawing.Size(75, 30);
		this.btnxoaphancong.TabIndex = 403;
		this.btnxoaphancong.Text = "Xoá";
		this.btnxoaphancong.UseVisualStyleBackColor = true;
		this.btnxoaphancong.Click += new System.EventHandler(this.btnxoaphancong_Click);
		this.btnluuphancong.Location = new System.Drawing.Point(99, 383);
		this.btnluuphancong.Name = "btnluuphancong";
		this.btnluuphancong.Size = new System.Drawing.Size(75, 30);
		this.btnluuphancong.TabIndex = 401;
		this.btnluuphancong.Text = "Lưu";
		this.btnluuphancong.UseVisualStyleBackColor = true;
		this.btnluuphancong.Click += new System.EventHandler(this.btnluuphancong_Click);
		this.label44.AutoSize = true;
		this.label44.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label44.Location = new System.Drawing.Point(11, 327);
		this.label44.Name = "label44";
		this.label44.Size = new System.Drawing.Size(74, 19);
		this.label44.TabIndex = 140;
		this.label44.Text = "Ngoại viện";
		this.txtsinhhoa.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtsinhhoa.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtsinhhoa.Location = new System.Drawing.Point(92, 74);
		this.txtsinhhoa.Name = "txtsinhhoa";
		this.txtsinhhoa.Size = new System.Drawing.Size(248, 26);
		this.txtsinhhoa.TabIndex = 2;
		this.txtngoaivien.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtngoaivien.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtngoaivien.Location = new System.Drawing.Point(92, 324);
		this.txtngoaivien.Name = "txtngoaivien";
		this.txtngoaivien.Size = new System.Drawing.Size(248, 26);
		this.txtngoaivien.TabIndex = 8;
		this.label43.AutoSize = true;
		this.label43.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label43.Location = new System.Drawing.Point(20, 74);
		this.label43.Name = "label43";
		this.label43.Size = new System.Drawing.Size(61, 19);
		this.label43.TabIndex = 120;
		this.label43.Text = "Sinh hoá";
		this.txtksk.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtksk.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtksk.Location = new System.Drawing.Point(92, 279);
		this.txtksk.Name = "txtksk";
		this.txtksk.Size = new System.Drawing.Size(248, 26);
		this.txtksk.TabIndex = 7;
		this.label42.AutoSize = true;
		this.label42.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label42.Location = new System.Drawing.Point(43, 282);
		this.label42.Name = "label42";
		this.label42.Size = new System.Drawing.Size(42, 19);
		this.label42.TabIndex = 100;
		this.label42.Text = "KSK";
		this.txttnbp.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txttnbp.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txttnbp.Location = new System.Drawing.Point(92, 236);
		this.txttnbp.Name = "txttnbp";
		this.txttnbp.Size = new System.Drawing.Size(248, 26);
		this.txttnbp.TabIndex = 6;
		this.label41.AutoSize = true;
		this.label41.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label41.Location = new System.Drawing.Point(34, 239);
		this.label41.Name = "label41";
		this.label41.Size = new System.Drawing.Size(49, 19);
		this.label41.TabIndex = 80;
		this.label41.Text = "TNBP";
		this.txtpcr.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtpcr.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtpcr.Location = new System.Drawing.Point(92, 193);
		this.txtpcr.Name = "txtpcr";
		this.txtpcr.Size = new System.Drawing.Size(248, 26);
		this.txtpcr.TabIndex = 5;
		this.label40.AutoSize = true;
		this.label40.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label40.Location = new System.Drawing.Point(43, 193);
		this.label40.Name = "label40";
		this.label40.Size = new System.Drawing.Size(39, 19);
		this.label40.TabIndex = 60;
		this.label40.Text = "PCR";
		this.txtnuoctieu.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtnuoctieu.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtnuoctieu.Location = new System.Drawing.Point(92, 115);
		this.txtnuoctieu.Name = "txtnuoctieu";
		this.txtnuoctieu.Size = new System.Drawing.Size(248, 26);
		this.txtnuoctieu.TabIndex = 3;
		this.label39.AutoSize = true;
		this.label39.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label39.Location = new System.Drawing.Point(11, 117);
		this.label39.Name = "label39";
		this.label39.Size = new System.Drawing.Size(70, 19);
		this.label39.TabIndex = 400;
		this.label39.Text = "Nước tiểu";
		this.txtvisinh.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txtvisinh.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txtvisinh.Location = new System.Drawing.Point(92, 152);
		this.txtvisinh.Name = "txtvisinh";
		this.txtvisinh.Size = new System.Drawing.Size(248, 26);
		this.txtvisinh.TabIndex = 4;
		this.label38.AutoSize = true;
		this.label38.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label38.Location = new System.Drawing.Point(33, 152);
		this.label38.Name = "label38";
		this.label38.Size = new System.Drawing.Size(49, 19);
		this.label38.TabIndex = 200;
		this.label38.Text = "Vi sinh";
		this.txthuyethoc.CharacterCasing = System.Windows.Forms.CharacterCasing.Upper;
		this.txthuyethoc.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.txthuyethoc.Location = new System.Drawing.Point(92, 31);
		this.txthuyethoc.Name = "txthuyethoc";
		this.txthuyethoc.Size = new System.Drawing.Size(248, 26);
		this.txthuyethoc.TabIndex = 1;
		this.txthuyethoc.TextChanged += new System.EventHandler(this.textBox1_TextChanged_1);
		this.label35.AutoSize = true;
		this.label35.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label35.Location = new System.Drawing.Point(10, 34);
		this.label35.Name = "label35";
		this.label35.Size = new System.Drawing.Size(71, 19);
		this.label35.TabIndex = 111;
		this.label35.Text = "Huyết học";
		this.label35.Click += new System.EventHandler(this.label35_Click);
		this.dtdenphancong.CustomFormat = " dd/MM/yyyy";
		this.dtdenphancong.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.dtdenphancong.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dtdenphancong.Location = new System.Drawing.Point(193, 15);
		this.dtdenphancong.Name = "dtdenphancong";
		this.dtdenphancong.Size = new System.Drawing.Size(96, 26);
		this.dtdenphancong.TabIndex = 25;
		this.label36.AutoSize = true;
		this.label36.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label36.Location = new System.Drawing.Point(157, 20);
		this.label36.Name = "label36";
		this.label36.Size = new System.Drawing.Size(34, 19);
		this.label36.TabIndex = 270;
		this.label36.Text = "Đến";
		this.dttuphancong.CustomFormat = " dd/MM/yyyy";
		this.dttuphancong.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Italic, System.Drawing.GraphicsUnit.Point, 0);
		this.dttuphancong.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dttuphancong.Location = new System.Drawing.Point(44, 15);
		this.dttuphancong.Name = "dttuphancong";
		this.dttuphancong.Size = new System.Drawing.Size(107, 26);
		this.dttuphancong.TabIndex = 24;
		this.label37.AutoSize = true;
		this.label37.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.label37.Location = new System.Drawing.Point(14, 18);
		this.label37.Name = "label37";
		this.label37.Size = new System.Drawing.Size(27, 19);
		this.label37.TabIndex = 250;
		this.label37.Text = "Từ";
		this.tabmamay.Controls.Add(this.label23);
		this.tabmamay.Controls.Add(this.label18);
		this.tabmamay.Controls.Add(this.cbnhomdanhmuc);
		this.tabmamay.Controls.Add(this.label21);
		this.tabmamay.Controls.Add(this.dgvDM);
		this.tabmamay.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabmamay.Location = new System.Drawing.Point(4, 30);
		this.tabmamay.Name = "tabmamay";
		this.tabmamay.Padding = new System.Windows.Forms.Padding(3);
		this.tabmamay.Size = new System.Drawing.Size(1336, 685);
		this.tabmamay.TabIndex = 2;
		this.tabmamay.Text = "Danh Mục Xét Nghiệm";
		this.tabmamay.UseVisualStyleBackColor = true;
		this.tabmamay.Enter += new System.EventHandler(this.tabmamay_Enter);
		this.label23.AutoSize = true;
		this.label23.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, 0);
		this.label23.ForeColor = System.Drawing.Color.Red;
		this.label23.Location = new System.Drawing.Point(390, 10);
		this.label23.Name = "label23";
		this.label23.Size = new System.Drawing.Size(718, 19);
		this.label23.TabIndex = 8;
		this.label23.Text = "Thêm XN mới: Chọn nhóm-Xuống dưới cùng- Nhập STT tiếp theo-nhập Mã XN.....(Không nhập Nhóm XN)";
		this.label18.AutoSize = true;
		this.label18.Location = new System.Drawing.Point(18, 10);
		this.label18.Name = "label18";
		this.label18.Size = new System.Drawing.Size(151, 19);
		this.label18.TabIndex = 7;
		this.label18.Text = "Chọn nhóm Xét nghiệm";
		this.cbnhomdanhmuc.FormattingEnabled = true;
		this.cbnhomdanhmuc.Location = new System.Drawing.Point(191, 6);
		this.cbnhomdanhmuc.Name = "cbnhomdanhmuc";
		this.cbnhomdanhmuc.Size = new System.Drawing.Size(180, 27);
		this.cbnhomdanhmuc.TabIndex = 6;
		this.cbnhomdanhmuc.SelectedIndexChanged += new System.EventHandler(this.cbnhomdanhmuc_SelectedIndexChanged);
		this.label21.AutoSize = true;
		this.label21.Location = new System.Drawing.Point(287, 41);
		this.label21.Name = "label21";
		this.label21.Size = new System.Drawing.Size(0, 19);
		this.label21.TabIndex = 5;
		dataGridViewCellStyle42.BackColor = System.Drawing.SystemColors.GradientInactiveCaption;
		this.dgvDM.AlternatingRowsDefaultCellStyle = dataGridViewCellStyle42;
		dataGridViewCellStyle43.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle43.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle43.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle43.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle43.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle43.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle43.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvDM.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle43;
		this.dgvDM.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvDM.Columns.AddRange(this.STTDM, this.Maxn, this.Tenxn, this.Donvi, this.Min, this.Max, this.gtbt, this.Nhomxn, this.Profile, this.gia);
		this.dgvDM.Location = new System.Drawing.Point(3, 41);
		this.dgvDM.Name = "dgvDM";
		this.dgvDM.RowHeadersVisible = false;
		this.dgvDM.RowHeadersWidth = 51;
		this.dgvDM.RowTemplate.Height = 28;
		this.dgvDM.Size = new System.Drawing.Size(1336, 630);
		this.dgvDM.TabIndex = 0;
		this.dgvDM.CellEndEdit += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvDM_CellEndEdit);
		this.STTDM.DataPropertyName = "STT";
		dataGridViewCellStyle44.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle44.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.STTDM.DefaultCellStyle = dataGridViewCellStyle44;
		this.STTDM.HeaderText = "STT";
		this.STTDM.MinimumWidth = 6;
		this.STTDM.Name = "STTDM";
		this.STTDM.Width = 60;
		this.Maxn.DataPropertyName = "MaXN";
		dataGridViewCellStyle45.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle45.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.Maxn.DefaultCellStyle = dataGridViewCellStyle45;
		this.Maxn.HeaderText = "Mã XN";
		this.Maxn.MinimumWidth = 6;
		this.Maxn.Name = "Maxn";
		this.Maxn.Width = 120;
		this.Tenxn.DataPropertyName = "TenHienThi";
		dataGridViewCellStyle46.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
		dataGridViewCellStyle46.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.Tenxn.DefaultCellStyle = dataGridViewCellStyle46;
		this.Tenxn.HeaderText = "Tên Xét nghiệm";
		this.Tenxn.MinimumWidth = 6;
		this.Tenxn.Name = "Tenxn";
		this.Tenxn.Width = 400;
		this.Donvi.DataPropertyName = "Donvi";
		dataGridViewCellStyle47.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Donvi.DefaultCellStyle = dataGridViewCellStyle47;
		this.Donvi.HeaderText = "Đ.Vị tính";
		this.Donvi.MinimumWidth = 6;
		this.Donvi.Name = "Donvi";
		this.Donvi.Width = 125;
		this.Min.DataPropertyName = "MIN";
		dataGridViewCellStyle48.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Min.DefaultCellStyle = dataGridViewCellStyle48;
		this.Min.HeaderText = "Min";
		this.Min.MinimumWidth = 6;
		this.Min.Name = "Min";
		this.Min.Width = 80;
		this.Max.DataPropertyName = "MAX";
		dataGridViewCellStyle49.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Max.DefaultCellStyle = dataGridViewCellStyle49;
		this.Max.HeaderText = "Max";
		this.Max.MinimumWidth = 6;
		this.Max.Name = "Max";
		this.Max.Width = 80;
		this.gtbt.DataPropertyName = "GTBT";
		dataGridViewCellStyle50.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.gtbt.DefaultCellStyle = dataGridViewCellStyle50;
		this.gtbt.HeaderText = "Khoảng tham chiếu";
		this.gtbt.MinimumWidth = 6;
		this.gtbt.Name = "gtbt";
		this.gtbt.Width = 160;
		this.Nhomxn.DataPropertyName = "Nhom";
		dataGridViewCellStyle51.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Nhomxn.DefaultCellStyle = dataGridViewCellStyle51;
		this.Nhomxn.HeaderText = "Nhóm XN";
		this.Nhomxn.MinimumWidth = 6;
		this.Nhomxn.Name = "Nhomxn";
		this.Nhomxn.Width = 116;
		this.Profile.DataPropertyName = "PROFILE";
		dataGridViewCellStyle52.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		this.Profile.DefaultCellStyle = dataGridViewCellStyle52;
		this.Profile.HeaderText = "Profile";
		this.Profile.MinimumWidth = 6;
		this.Profile.Name = "Profile";
		this.Profile.Width = 105;
		this.gia.DataPropertyName = "Gia";
		dataGridViewCellStyle53.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
		this.gia.DefaultCellStyle = dataGridViewCellStyle53;
		this.gia.HeaderText = "Giá";
		this.gia.MinimumWidth = 6;
		this.gia.Name = "gia";
		this.gia.Width = 110;
		this.tabtk.BackColor = System.Drawing.Color.CadetBlue;
		this.tabtk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
		this.tabtk.Controls.Add(this.btnloguot);
		this.tabtk.Controls.Add(this.btnthemtkmoi);
		this.tabtk.Controls.Add(this.btndoimk);
		this.tabtk.Controls.Add(this.txtPath);
		this.tabtk.Controls.Add(this.btnchonanh);
		this.tabtk.Controls.Add(this.button2);
		this.tabtk.Controls.Add(this.dgvtaikhoan);
		this.tabtk.Controls.Add(this.labelmk);
		this.tabtk.Controls.Add(this.txtpass);
		this.tabtk.Controls.Add(this.labelten);
		this.tabtk.Controls.Add(this.txttendaydu);
		this.tabtk.Controls.Add(this.labeltk);
		this.tabtk.Controls.Add(this.txtuser);
		this.tabtk.Controls.Add(this.btnsuatk);
		this.tabtk.Controls.Add(this.btnthemtk);
		this.tabtk.Controls.Add(this.picChuky);
		this.tabtk.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabtk.Location = new System.Drawing.Point(4, 30);
		this.tabtk.Name = "tabtk";
		this.tabtk.Padding = new System.Windows.Forms.Padding(3);
		this.tabtk.Size = new System.Drawing.Size(1336, 685);
		this.tabtk.TabIndex = 3;
		this.tabtk.Text = "Tài Khoản";
		this.tabtk.Enter += new System.EventHandler(this.tabtk_Enter);
		this.btnloguot.Location = new System.Drawing.Point(282, 102);
		this.btnloguot.Name = "btnloguot";
		this.btnloguot.Size = new System.Drawing.Size(120, 32);
		this.btnloguot.TabIndex = 16;
		this.btnloguot.Text = "Đăng Xuất TK";
		this.btnloguot.UseVisualStyleBackColor = true;
		this.btnloguot.Click += new System.EventHandler(this.btnloguot_Click);
		this.btnthemtkmoi.Location = new System.Drawing.Point(112, 102);
		this.btnthemtkmoi.Name = "btnthemtkmoi";
		this.btnthemtkmoi.Size = new System.Drawing.Size(75, 32);
		this.btnthemtkmoi.TabIndex = 15;
		this.btnthemtkmoi.Text = "Thêm mới";
		this.btnthemtkmoi.UseVisualStyleBackColor = true;
		this.btnthemtkmoi.Click += new System.EventHandler(this.btnthemtkmoi_Click);
		this.btndoimk.Location = new System.Drawing.Point(201, 102);
		this.btndoimk.Name = "btndoimk";
		this.btndoimk.Size = new System.Drawing.Size(75, 32);
		this.btndoimk.TabIndex = 14;
		this.btndoimk.Text = "Đổi MK";
		this.btndoimk.UseVisualStyleBackColor = true;
		this.btndoimk.Click += new System.EventHandler(this.btndoimk_Click);
		this.txtPath.Location = new System.Drawing.Point(684, 25);
		this.txtPath.Name = "txtPath";
		this.txtPath.PasswordChar = '*';
		this.txtPath.Size = new System.Drawing.Size(132, 26);
		this.txtPath.TabIndex = 13;
		this.txtPath.Visible = false;
		this.btnchonanh.Location = new System.Drawing.Point(557, 21);
		this.btnchonanh.Name = "btnchonanh";
		this.btnchonanh.Size = new System.Drawing.Size(102, 32);
		this.btnchonanh.TabIndex = 12;
		this.btnchonanh.Text = "Chọn chữ ký";
		this.btnchonanh.UseVisualStyleBackColor = true;
		this.btnchonanh.Click += new System.EventHandler(this.btnchonanh_Click);
		this.button2.Location = new System.Drawing.Point(557, 74);
		this.button2.Name = "button2";
		this.button2.Size = new System.Drawing.Size(102, 32);
		this.button2.TabIndex = 11;
		this.button2.Text = "Lưu chữ ký ";
		this.button2.UseVisualStyleBackColor = true;
		this.button2.Click += new System.EventHandler(this.button2_Click);
		this.dgvtaikhoan.AllowUserToAddRows = false;
		this.dgvtaikhoan.BackgroundColor = System.Drawing.Color.CadetBlue;
		this.dgvtaikhoan.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvtaikhoan.Columns.AddRange(this.User, this.Hotendu);
		this.dgvtaikhoan.Location = new System.Drawing.Point(36, 156);
		this.dgvtaikhoan.Name = "dgvtaikhoan";
		this.dgvtaikhoan.RowHeadersVisible = false;
		this.dgvtaikhoan.RowHeadersWidth = 51;
		this.dgvtaikhoan.Size = new System.Drawing.Size(515, 515);
		this.dgvtaikhoan.TabIndex = 9;
		this.dgvtaikhoan.CellClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.dgvtaikhoan_CellClick);
		this.User.DataPropertyName = "USER";
		this.User.HeaderText = "Tài Khoản";
		this.User.MinimumWidth = 6;
		this.User.Name = "User";
		this.User.Width = 150;
		this.Hotendu.DataPropertyName = "Hoten";
		this.Hotendu.HeaderText = "Họ Tên";
		this.Hotendu.MinimumWidth = 6;
		this.Hotendu.Name = "Hotendu";
		this.Hotendu.Width = 365;
		this.labelmk.AutoSize = true;
		this.labelmk.Location = new System.Drawing.Point(209, 55);
		this.labelmk.Name = "labelmk";
		this.labelmk.Size = new System.Drawing.Size(67, 19);
		this.labelmk.TabIndex = 8;
		this.labelmk.Text = "Mật khẩu";
		this.txtpass.Location = new System.Drawing.Point(282, 52);
		this.txtpass.Name = "txtpass";
		this.txtpass.PasswordChar = '*';
		this.txtpass.Size = new System.Drawing.Size(109, 26);
		this.txtpass.TabIndex = 7;
		this.labelten.AutoSize = true;
		this.labelten.Location = new System.Drawing.Point(20, 21);
		this.labelten.Name = "labelten";
		this.labelten.Size = new System.Drawing.Size(77, 19);
		this.labelten.TabIndex = 6;
		this.labelten.Text = "Tên đầy đủ";
		this.txttendaydu.Location = new System.Drawing.Point(103, 20);
		this.txttendaydu.Name = "txttendaydu";
		this.txttendaydu.Size = new System.Drawing.Size(288, 26);
		this.txttendaydu.TabIndex = 5;
		this.labeltk.AutoSize = true;
		this.labeltk.Location = new System.Drawing.Point(20, 55);
		this.labeltk.Name = "labeltk";
		this.labeltk.Size = new System.Drawing.Size(69, 19);
		this.labeltk.TabIndex = 4;
		this.labeltk.Text = "Tài khoản";
		this.txtuser.Location = new System.Drawing.Point(103, 52);
		this.txtuser.Name = "txtuser";
		this.txtuser.Size = new System.Drawing.Size(100, 26);
		this.txtuser.TabIndex = 3;
		this.btnsuatk.Location = new System.Drawing.Point(201, 102);
		this.btnsuatk.Name = "btnsuatk";
		this.btnsuatk.Size = new System.Drawing.Size(75, 32);
		this.btnsuatk.TabIndex = 1;
		this.btnsuatk.Text = "Lưu";
		this.btnsuatk.UseVisualStyleBackColor = true;
		this.btnsuatk.Click += new System.EventHandler(this.btnsuatk_Click);
		this.btnthemtk.Location = new System.Drawing.Point(112, 102);
		this.btnthemtk.Name = "btnthemtk";
		this.btnthemtk.Size = new System.Drawing.Size(75, 32);
		this.btnthemtk.TabIndex = 0;
		this.btnthemtk.Text = "Xong";
		this.btnthemtk.UseVisualStyleBackColor = true;
		this.btnthemtk.Click += new System.EventHandler(this.btnthemtk_Click);
		this.picChuky.BackColor = System.Drawing.Color.LightCyan;
		this.picChuky.Location = new System.Drawing.Point(419, 20);
		this.picChuky.Name = "picChuky";
		this.picChuky.Size = new System.Drawing.Size(132, 98);
		this.picChuky.TabIndex = 10;
		this.picChuky.TabStop = false;
		this.tabxoa.Controls.Add(this.label17);
		this.tabxoa.Controls.Add(this.txtidxoa);
		this.tabxoa.Controls.Add(this.dgvthongtinxoa);
		this.tabxoa.Controls.Add(this.btntimxoa);
		this.tabxoa.Controls.Add(this.label13);
		this.tabxoa.Controls.Add(this.label5);
		this.tabxoa.Controls.Add(this.dtdenxoa);
		this.tabxoa.Controls.Add(this.dttuxoa);
		this.tabxoa.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		this.tabxoa.Location = new System.Drawing.Point(4, 30);
		this.tabxoa.Name = "tabxoa";
		this.tabxoa.Padding = new System.Windows.Forms.Padding(3);
		this.tabxoa.Size = new System.Drawing.Size(1336, 685);
		this.tabxoa.TabIndex = 6;
		this.tabxoa.Text = "Đã Xoá";
		this.tabxoa.UseVisualStyleBackColor = true;
		this.label17.AutoSize = true;
		this.label17.Location = new System.Drawing.Point(80, 44);
		this.label17.Name = "label17";
		this.label17.Size = new System.Drawing.Size(34, 19);
		this.label17.TabIndex = 7;
		this.label17.Text = "SID";
		this.txtidxoa.Location = new System.Drawing.Point(120, 41);
		this.txtidxoa.Name = "txtidxoa";
		this.txtidxoa.Size = new System.Drawing.Size(272, 26);
		this.txtidxoa.TabIndex = 6;
		dataGridViewCellStyle54.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
		dataGridViewCellStyle54.BackColor = System.Drawing.SystemColors.Control;
		dataGridViewCellStyle54.Font = new System.Drawing.Font("Times New Roman", 12f, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, 0);
		dataGridViewCellStyle54.ForeColor = System.Drawing.SystemColors.WindowText;
		dataGridViewCellStyle54.SelectionBackColor = System.Drawing.SystemColors.Highlight;
		dataGridViewCellStyle54.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
		dataGridViewCellStyle54.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
		this.dgvthongtinxoa.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle54;
		this.dgvthongtinxoa.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
		this.dgvthongtinxoa.Columns.AddRange(this.mabn, this.Hotenxoa, this.tenxnxoa, this.ketquaxoa, this.Nguoixoa, this.Ngayxoa, this.Hanhdong, this.tenmayx);
		this.dgvthongtinxoa.Location = new System.Drawing.Point(8, 73);
		this.dgvthongtinxoa.Name = "dgvthongtinxoa";
		this.dgvthongtinxoa.RowHeadersVisible = false;
		this.dgvthongtinxoa.RowHeadersWidth = 51;
		this.dgvthongtinxoa.Size = new System.Drawing.Size(1326, 593);
		this.dgvthongtinxoa.TabIndex = 5;
		this.mabn.DataPropertyName = "STT";
		this.mabn.HeaderText = "Mã BN";
		this.mabn.MinimumWidth = 6;
		this.mabn.Name = "mabn";
		this.mabn.Width = 150;
		this.Hotenxoa.DataPropertyName = "Hoten";
		this.Hotenxoa.HeaderText = "Họ Tên";
		this.Hotenxoa.MinimumWidth = 6;
		this.Hotenxoa.Name = "Hotenxoa";
		this.Hotenxoa.Width = 250;
		this.tenxnxoa.DataPropertyName = "TENXN";
		this.tenxnxoa.HeaderText = "Tên XN";
		this.tenxnxoa.MinimumWidth = 6;
		this.tenxnxoa.Name = "tenxnxoa";
		this.tenxnxoa.Width = 130;
		this.ketquaxoa.DataPropertyName = "KETQUA";
		this.ketquaxoa.HeaderText = "Kết Quả";
		this.ketquaxoa.MinimumWidth = 6;
		this.ketquaxoa.Name = "ketquaxoa";
		this.ketquaxoa.Width = 125;
		this.Nguoixoa.DataPropertyName = "NguoiXoa";
		this.Nguoixoa.HeaderText = "Người Xoá";
		this.Nguoixoa.MinimumWidth = 6;
		this.Nguoixoa.Name = "Nguoixoa";
		this.Nguoixoa.Width = 250;
		this.Ngayxoa.DataPropertyName = "NgayXoa";
		this.Ngayxoa.HeaderText = "Ngày Xoá";
		this.Ngayxoa.MinimumWidth = 6;
		this.Ngayxoa.Name = "Ngayxoa";
		this.Ngayxoa.Width = 200;
		this.Hanhdong.DataPropertyName = "Hanhdong";
		this.Hanhdong.HeaderText = "Hành động xoá";
		this.Hanhdong.MinimumWidth = 6;
		this.Hanhdong.Name = "Hanhdong";
		this.Hanhdong.Width = 150;
		this.tenmayx.DataPropertyName = "Tenmay";
		this.tenmayx.HeaderText = "Tên máy";
		this.tenmayx.MinimumWidth = 6;
		this.tenmayx.Name = "tenmayx";
		this.tenmayx.Width = 125;
		this.btntimxoa.Location = new System.Drawing.Point(408, 14);
		this.btntimxoa.Name = "btntimxoa";
		this.btntimxoa.Size = new System.Drawing.Size(81, 53);
		this.btntimxoa.TabIndex = 4;
		this.btntimxoa.Text = "Xem";
		this.btntimxoa.UseVisualStyleBackColor = true;
		this.btntimxoa.Click += new System.EventHandler(this.btntimxoa_Click);
		this.label13.AutoSize = true;
		this.label13.Location = new System.Drawing.Point(239, 15);
		this.label13.Name = "label13";
		this.label13.Size = new System.Drawing.Size(34, 19);
		this.label13.TabIndex = 3;
		this.label13.Text = "Đến";
		this.label5.AutoSize = true;
		this.label5.Location = new System.Drawing.Point(87, 16);
		this.label5.Name = "label5";
		this.label5.Size = new System.Drawing.Size(27, 19);
		this.label5.TabIndex = 2;
		this.label5.Text = "Từ";
		this.dtdenxoa.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dtdenxoa.Location = new System.Drawing.Point(281, 10);
		this.dtdenxoa.Name = "dtdenxoa";
		this.dtdenxoa.Size = new System.Drawing.Size(111, 26);
		this.dtdenxoa.TabIndex = 1;
		this.dttuxoa.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
		this.dttuxoa.Location = new System.Drawing.Point(120, 10);
		this.dttuxoa.Name = "dttuxoa";
		this.dttuxoa.Size = new System.Drawing.Size(111, 26);
		this.dttuxoa.TabIndex = 0;
		base.AutoScaleDimensions = new System.Drawing.SizeF(96f, 96f);
		base.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi;
		this.BackgroundImage = (System.Drawing.Image)resources.GetObject("$this.BackgroundImage");
		base.ClientSize = new System.Drawing.Size(1344, 719);
		base.Controls.Add(this.tabControl);
		base.Icon = (System.Drawing.Icon)resources.GetObject("$this.Icon");
		base.Name = "KSKTS";
		base.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
		this.Text = "KSKTS";
		base.WindowState = System.Windows.Forms.FormWindowState.Maximized;
		base.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.KSKTS_FormClosing);
		base.FormClosed += new System.Windows.Forms.FormClosedEventHandler(this.KSKTS_FormClosed);
		base.Load += new System.EventHandler(this.KSKTS_Load);
		base.DoubleClick += new System.EventHandler(this.KSKTS_DoubleClick);
		this.groupBox1.ResumeLayout(false);
		this.groupBox1.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvdk).EndInit();
		this.groupBox2.ResumeLayout(false);
		this.groupBox2.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvKQ).EndInit();
		InitCustomTabsAndMainButtons();
		this.tabControl.ResumeLayout(false);
		this.tabmenu.ResumeLayout(false);
		this.groupBox3.ResumeLayout(false);
		this.tabKQ.ResumeLayout(false);
		this.tabKQ.PerformLayout();
		this.tabkqmay.ResumeLayout(false);
		this.tabkqmay.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvkqmay).EndInit();
		this.tabNhatky.ResumeLayout(false);
		this.tabNhatky.PerformLayout();
		this.groupBox7.ResumeLayout(false);
		this.groupBox7.PerformLayout();
		this.groupBox5.ResumeLayout(false);
		this.groupBox5.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvdanhsachmay).EndInit();
		this.groupBox4.ResumeLayout(false);
		((System.ComponentModel.ISupportInitialize)this.dgvnhatkymay).EndInit();
		this.tabPhancong.ResumeLayout(false);
		this.tabPhancong.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvPhanCong).EndInit();
		this.groupBox6.ResumeLayout(false);
		this.groupBox6.PerformLayout();
		this.tabmamay.ResumeLayout(false);
		this.tabmamay.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvDM).EndInit();
		this.tabtk.ResumeLayout(false);
		this.tabtk.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvtaikhoan).EndInit();
		((System.ComponentModel.ISupportInitialize)this.picChuky).EndInit();
		this.tabxoa.ResumeLayout(false);
		this.tabxoa.PerformLayout();
		((System.ComponentModel.ISupportInitialize)this.dgvthongtinxoa).EndInit();
		base.ResumeLayout(false);
	}

	private static Image LoadMainBackgroundImage()
	{
		try
		{
			var asm = System.Reflection.Assembly.GetExecutingAssembly();
			using (var s = asm.GetManifestResourceStream("QLKhamsuckhoe.main_bg.png"))
			{
				if (s != null) return Image.FromStream(s);
			}
		}
		catch { }
		return null;
	}

	private void TryLoadInitialMySqlData()
	{
		if (!QLKhamsuckhoe.AppConfig.CanReachMySqlQuick(700)) return;
		try { LoadComboduyet(); } catch { }
		try { Loadnhomxn(); } catch { }
		try { taikhoan(); } catch { }
		try { LoadDanhMuc(); } catch { }
	}

	private void InitCustomTabsAndMainButtons()
	{
		// 1. Tab Khám sức khỏe (chứa toàn bộ TubeCode)
		this.tabKhamSucKhoe = new TabPage
		{
			Name = "tabKhamSucKhoe",
			Text = "Khám sức khỏe",
			UseVisualStyleBackColor = true,
			Padding = new Padding(0)
		};
		this.tubeCodeControl = new QLKhamsuckhoe.TubeCodeControl
		{
			Dock = DockStyle.Fill,
			MinimizeHost = (minimize) =>
			{
				if (minimize)
				{
					this.WindowState = FormWindowState.Minimized;
				}
				else
				{
					this.WindowState = FormWindowState.Maximized;
					this.Activate();
				}
			}
		};
		this.tabKhamSucKhoe.Controls.Add(this.tubeCodeControl);

		// 2. Thêm nút Khám Sức Khỏe trên màn hình chờ Main và căn gọn hàng nút
		this.btnMainKsk = new Button
		{
			Name = "btnMainKsk",
			Text = "Khám Sức Khỏe",
			BackColor = Color.FromArgb(14, 116, 144),
			ForeColor = Color.White,
			FlatStyle = FlatStyle.Popup,
			Font = new Font("Times New Roman", 12f, FontStyle.Bold),
			Size = new Size(165, 54),
			Cursor = Cursors.Hand
		};
		this.btnMainKsk.Click += (s, e) => { this.tabControl.SelectedTab = this.tabKhamSucKhoe; };
		this.groupBox3.Controls.Add(this.btnMainKsk);

		var pnlMainTitle = new Label
		{
			Text = "QLab Pro\nKHOA XÉT NGHIỆM - GIẢI PHẪU BỆNH LÝ\nVIỆN Y HỌC HẢI QUÂN",
			AutoSize = false,
			Size = new Size(760, 120),
			Location = new Point(44, 48),
			BackColor = Color.Transparent,
			ForeColor = Color.FromArgb(15, 45, 95),
			Font = new Font("Times New Roman", 20f, FontStyle.Bold),
			TextAlign = ContentAlignment.MiddleLeft
		};
		this.groupBox3.Controls.Add(pnlMainTitle);

		Action layoutMainButtons = () =>
		{
			var btns = new[] { this.btnMainKsk, this.btnthongtinbn, this.btntabkqbn, this.button3, this.button4, this.button5 };
			int w = this.groupBox3.ClientSize.Width;
			int h = this.groupBox3.ClientSize.Height;
			int btnW = 168;
			int gap = Math.Max(14, (w - 80 - btns.Length * btnW) / Math.Max(1, btns.Length - 1));
			if (gap > 42) gap = 42;
			int totalW = btns.Length * btnW + (btns.Length - 1) * gap;
			int startX = Math.Max(20, (w - totalW) / 2);
			int y = Math.Max(200, h - 96);
			for (int i = 0; i < btns.Length; i++)
			{
				btns[i].Size = new Size(btnW, 54);
				btns[i].Location = new Point(startX + i * (btnW + gap), y);
				btns[i].Cursor = Cursors.Hand;
			}
		};
		this.groupBox3.Resize += (s, e) => layoutMainButtons();
		layoutMainButtons();

		// 3. Tab Cài đặt (Tài khoản + Kết nối MySQL + Giới thiệu QLab Pro)
		this.tabCaiDat = new TabPage
		{
			Name = "tabCaiDat",
			Text = "Cài đặt",
			BackColor = Color.FromArgb(248, 250, 252),
			Padding = new Padding(18),
			AutoScroll = true
		};
		BuildCaiDatTabUI();
	}

	private void BuildCaiDatTabUI()
	{
		var grpDb = new GroupBox
		{
			Text = "Cấu hình kết nối Cơ sở dữ liệu (MySQL)",
			Location = new Point(22, 18),
			Size = new Size(560, 310),
			Font = new Font("Times New Roman", 12f, FontStyle.Bold),
			ForeColor = Color.FromArgb(30, 58, 138)
		};

		Func<string, int, TextBox> addRow = (lbl, y) =>
		{
			grpDb.Controls.Add(new Label
			{
				Text = lbl,
				Location = new Point(20, y + 4),
				Width = 145,
				Font = new Font("Times New Roman", 11.5f, FontStyle.Regular),
				ForeColor = Color.Black
			});
			var tb = new TextBox
			{
				Location = new Point(170, y),
				Width = 355,
				Font = new Font("Times New Roman", 11.5f, FontStyle.Regular)
			};
			grpDb.Controls.Add(tb);
			return tb;
		};

		var txtSrv = addRow("Server / IP:", 36);
		txtSrv.Text = QLKhamsuckhoe.AppConfig.MySqlServer;
		var txtPort = addRow("Port:", 76);
		txtPort.Text = QLKhamsuckhoe.AppConfig.MySqlPort;
		var txtDb = addRow("Database:", 116);
		txtDb.Text = QLKhamsuckhoe.AppConfig.MySqlDatabase;
		var txtUid = addRow("Tài khoản DB (Uid):", 156);
		txtUid.Text = QLKhamsuckhoe.AppConfig.MySqlUser;
		var txtPwd = addRow("Mật khẩu DB (Pwd):", 196);
		txtPwd.UseSystemPasswordChar = true;
		txtPwd.Text = QLKhamsuckhoe.AppConfig.MySqlPassword;

		var btnTest = new Button
		{
			Text = "Kiểm tra kết nối",
			Location = new Point(170, 246),
			Size = new Size(165, 36),
			BackColor = Color.FromArgb(14, 116, 144),
			ForeColor = Color.White,
			FlatStyle = FlatStyle.Flat,
			Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
			Cursor = Cursors.Hand
		};
		var btnSaveDb = new Button
		{
			Text = "Lưu & Nạp lại dữ liệu",
			Location = new Point(345, 246),
			Size = new Size(180, 36),
			BackColor = Color.FromArgb(22, 163, 74),
			ForeColor = Color.White,
			FlatStyle = FlatStyle.Flat,
			Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
			Cursor = Cursors.Hand
		};

		Action applyDbInputs = () =>
		{
			QLKhamsuckhoe.AppConfig.MySqlServer = txtSrv.Text.Trim();
			QLKhamsuckhoe.AppConfig.MySqlPort = txtPort.Text.Trim();
			QLKhamsuckhoe.AppConfig.MySqlDatabase = txtDb.Text.Trim();
			QLKhamsuckhoe.AppConfig.MySqlUser = txtUid.Text.Trim();
			QLKhamsuckhoe.AppConfig.MySqlPassword = txtPwd.Text;
		};

		btnTest.Click += (s, e) =>
		{
			applyDbInputs();
			try
			{
				using (var c = new MySql.Data.MySqlClient.MySqlConnection(QLKhamsuckhoe.AppConfig.MySqlConnectionString))
				{
					c.Open();
					MessageBox.Show(this, "Kết nối MySQL thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
				}
			}
			catch (Exception ex)
			{
				MessageBox.Show(this, "Không thể kết nối MySQL:\n" + ex.Message, "Lỗi kết nối", MessageBoxButtons.OK, MessageBoxIcon.Warning);
			}
		};

		btnSaveDb.Click += (s, e) =>
		{
			applyDbInputs();
			QLKhamsuckhoe.AppConfig.Save();
			TryLoadInitialMySqlData();
			MessageBox.Show(this, "Đã lưu cấu hình kết nối MySQL!", "Đã lưu", MessageBoxButtons.OK, MessageBoxIcon.Information);
		};

		grpDb.Controls.Add(btnTest);
		grpDb.Controls.Add(btnSaveDb);
		this.tabCaiDat.Controls.Add(grpDb);

		// Tài khoản đăng nhập QLab
		var grpAcc = new GroupBox
		{
			Text = "Tài khoản làm việc",
			Location = new Point(604, 18),
			Size = new Size(520, 310),
			Font = new Font("Times New Roman", 12f, FontStyle.Bold),
			ForeColor = Color.FromArgb(30, 58, 138)
		};

		var lblAccStatus = new Label
		{
			Text = string.Format("Đang đăng nhập: {0} ({1}) - Quyền: {2}", this.TenNguoiDung, this.taikhoanluu, this.QUYEN),
			Location = new Point(20, 36),
			Size = new Size(480, 28),
			Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
			ForeColor = Color.FromArgb(22, 163, 74)
		};
		grpAcc.Controls.Add(lblAccStatus);

		grpAcc.Controls.Add(new Label { Text = "Tài khoản:", Location = new Point(20, 82), Width = 120, Font = new Font("Times New Roman", 11.5f), ForeColor = Color.Black });
		var txtAccUser = new TextBox { Location = new Point(145, 78), Width = 330, Font = new Font("Times New Roman", 11.5f), Text = QLKhamsuckhoe.AppConfig.CurrentUser };
		grpAcc.Controls.Add(txtAccUser);

		grpAcc.Controls.Add(new Label { Text = "Mật khẩu:", Location = new Point(20, 126), Width = 120, Font = new Font("Times New Roman", 11.5f), ForeColor = Color.Black });
		var txtAccPass = new TextBox { Location = new Point(145, 122), Width = 330, Font = new Font("Times New Roman", 11.5f), UseSystemPasswordChar = true };
		grpAcc.Controls.Add(txtAccPass);

		var btnLoginAcc = new Button
		{
			Text = "Đăng nhập MySQL",
			Location = new Point(145, 174),
			Size = new Size(165, 36),
			BackColor = Color.FromArgb(37, 99, 235),
			ForeColor = Color.White,
			FlatStyle = FlatStyle.Flat,
			Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
			Cursor = Cursors.Hand
		};
		btnLoginAcc.Click += (s, e) =>
		{
			try
			{
				using (var c = new MySql.Data.MySqlClient.MySqlConnection(QLKhamsuckhoe.AppConfig.MySqlConnectionString))
				{
					c.Open();
					using (var cmd = new MySql.Data.MySqlClient.MySqlCommand("SELECT HoTen, QUYEN FROM `dangnhap` WHERE `user`=@u AND `password`=@p", c))
					{
						cmd.Parameters.AddWithValue("@u", txtAccUser.Text.Trim());
						cmd.Parameters.AddWithValue("@p", txtAccPass.Text.Trim());
						using (var rd = cmd.ExecuteReader())
						{
							if (rd.Read())
							{
								string ht = rd["HoTen"].ToString();
								string q = rd["QUYEN"].ToString();
								string u = txtAccUser.Text.Trim();
								this.TenNguoiDung = ht;
								this.taikhoanluu = u;
								this.QUYEN = q;
								QLKhamsuckhoe.AppConfig.CurrentUser = u;
								QLKhamsuckhoe.AppConfig.CurrentFullName = ht;
								QLKhamsuckhoe.AppConfig.CurrentRole = q;
								QLKhamsuckhoe.AppConfig.Save();
								lblAccStatus.Text = string.Format("Đang đăng nhập: {0} ({1}) - Quyền: {2}", ht, u, q);
								MessageBox.Show(this, "Đăng nhập thành công: " + ht, "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
							}
							else
							{
								MessageBox.Show(this, "Sai tài khoản hoặc mật khẩu!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
							}
						}
					}
				}
			}
			catch (Exception ex)
			{
				MessageBox.Show(this, "Lỗi đăng nhập: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
			}
		};
		grpAcc.Controls.Add(btnLoginAcc);

		grpAcc.Controls.Add(new Label { Text = "Gemini Key:", Location = new Point(20, 232), Width = 120, Font = new Font("Times New Roman", 11.5f), ForeColor = Color.Black });
		var txtGeminiKey = new TextBox { Location = new Point(145, 228), Width = 240, Font = new Font("Times New Roman", 11.5f), UseSystemPasswordChar = true, Text = QLKhamsuckhoe.AppConfig.GeminiApiKey };
		grpAcc.Controls.Add(txtGeminiKey);
		var btnSaveKey = new Button
		{
			Text = "Lưu Key",
			Location = new Point(392, 226),
			Size = new Size(84, 30),
			BackColor = Color.FromArgb(22, 163, 74),
			ForeColor = Color.White,
			FlatStyle = FlatStyle.Flat,
			Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
			Cursor = Cursors.Hand
		};
		btnSaveKey.Click += (s, e) =>
		{
			QLKhamsuckhoe.AppConfig.GeminiApiKey = txtGeminiKey.Text.Trim();
			QLKhamsuckhoe.AppConfig.Save();
			MessageBox.Show(this, "Đã lưu Gemini API Key!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
		};
		grpAcc.Controls.Add(btnSaveKey);
		this.tabCaiDat.Controls.Add(grpAcc);

		// Giới thiệu phần mềm QLab Pro
		var grpAbout = new GroupBox
		{
			Text = "Giới thiệu phần mềm QLab Pro",
			Location = new Point(22, 344),
			Size = new Size(1102, 190),
			Font = new Font("Times New Roman", 12f, FontStyle.Bold),
			ForeColor = Color.FromArgb(30, 58, 138)
		};
		var picAbout = new PictureBox
		{
			Location = new Point(24, 36),
			Size = new Size(96, 96),
			SizeMode = PictureBoxSizeMode.Zoom,
			Image = QLKhamsuckhoe.UIHelper.AppLogo
		};
		grpAbout.Controls.Add(picAbout);
		grpAbout.Controls.Add(new Label
		{
			Text = "QLab Pro - Phiên bản " + Application.ProductVersion,
			Location = new Point(140, 36),
			AutoSize = true,
			Font = new Font("Times New Roman", 15f, FontStyle.Bold),
			ForeColor = Color.FromArgb(15, 23, 42)
		});
		grpAbout.Controls.Add(new Label
		{
			Text = "Hệ thống tích hợp Quản lý Khám sức khỏe, Cấp & Khớp Barcode HIS và Quản lý Kết quả Xét nghiệm\n" +
			       "Đơn vị: Khoa Xét nghiệm - Giải phẫu bệnh lý - Viện Y học Hải quân\n" +
			       "Tác giả: Bs Phê   |   Điện thoại hỗ trợ: 0582580999",
			Location = new Point(140, 74),
			Size = new Size(920, 88),
			Font = new Font("Times New Roman", 11.5f, FontStyle.Regular),
			ForeColor = Color.FromArgb(51, 65, 85)
		});
		this.tabCaiDat.Controls.Add(grpAbout);
	}

}
