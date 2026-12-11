using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Text;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class FormThongKe : Form
    {
        private class StatRecord
        {
            public string Stt { get; set; }
            public string Sid { get; set; }
            public string UnitName { get; set; }
            public string WorkDateIso { get; set; }
        }

        private RadioButton rbTheoNgay;
        private RadioButton rbTheoDonVi;
        private Label lblChonNgay;
        private ComboBox cboChonNgay;
        private DateTimePicker dtTuNgay;
        private DateTimePicker dtDenNgay;
        private Button btnXuatExcel;
        private Button btnDong;
        private Label lblSummary;
        private DataGridView dgvStats;

        private readonly List<StatRecord> currentRecords = new List<StatRecord>();
        private bool isUpdatingCombos = false;

        public FormThongKe(DateTime initialFrom, DateTime initialTo)
        {
            BuildUI(initialFrom, initialTo);
            ReloadData();
        }

        private void BuildUI(DateTime initialFrom, DateTime initialTo)
        {
            this.Text = "Thống kê khám sức khỏe";
            this.Size = new Size(1060, 620);
            this.MinimumSize = new Size(920, 500);
            this.StartPosition = FormStartPosition.CenterParent;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 12f, FontStyle.Regular);

            var top = new Panel
            {
                Dock = DockStyle.Top,
                Height = 96,
                Padding = new Padding(10, 8, 10, 6),
                BorderStyle = BorderStyle.FixedSingle
            };

            // Hàng 1: Kiểu thống kê + Chọn ngày (khi Theo đơn vị) + Tổng quan
            top.Controls.Add(new Label
            {
                Text = "Kiểu thống kê:",
                Location = new Point(12, 14),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            });

            rbTheoNgay = new RadioButton
            {
                Text = "Theo ngày",
                Location = new Point(132, 12),
                AutoSize = true,
                Checked = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };
            rbTheoDonVi = new RadioButton
            {
                Text = "Theo đơn vị",
                Location = new Point(245, 12),
                AutoSize = true,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };
            rbTheoNgay.CheckedChanged += (s, e) => { if (rbTheoNgay.Checked) OnModeChanged(); };
            rbTheoDonVi.CheckedChanged += (s, e) => { if (rbTheoDonVi.Checked) OnModeChanged(); };
            top.Controls.Add(rbTheoNgay);
            top.Controls.Add(rbTheoDonVi);

            lblChonNgay = new Label
            {
                Text = "Xem ngày:",
                Location = new Point(380, 14),
                AutoSize = true,
                Visible = false,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold)
            };
            cboChonNgay = new ComboBox
            {
                Location = new Point(468, 10),
                Width = 175,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Visible = false,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular)
            };
            cboChonNgay.SelectedIndexChanged += (s, e) =>
            {
                if (!isUpdatingCombos) RenderCurrentStats();
            };
            top.Controls.Add(lblChonNgay);
            top.Controls.Add(cboChonNgay);

            lblSummary = new Label
            {
                Text = "",
                Location = new Point(660, 14),
                Size = new Size(370, 24),
                TextAlign = ContentAlignment.MiddleRight,
                Anchor = AnchorStyles.Top | AnchorStyles.Right,
                Font = new Font("Times New Roman", 12f, FontStyle.Bold),
                ForeColor = Color.DarkRed
            };
            top.Controls.Add(lblSummary);

            // Hàng 2: Từ ngày - Đến ngày - Xuất Excel - Đóng
            top.Controls.Add(new Label
            {
                Text = "Từ ngày:",
                Location = new Point(12, 54),
                AutoSize = true
            });
            dtTuNgay = new DateTimePicker
            {
                Location = new Point(88, 50),
                Width = 155,
                Format = DateTimePickerFormat.Short,
                Value = initialFrom.Date
            };
            dtTuNgay.ValueChanged += (s, e) => ReloadData();
            top.Controls.Add(dtTuNgay);

            top.Controls.Add(new Label
            {
                Text = "Đến ngày:",
                Location = new Point(262, 54),
                AutoSize = true
            });
            dtDenNgay = new DateTimePicker
            {
                Location = new Point(345, 50),
                Width = 155,
                Format = DateTimePickerFormat.Short,
                Value = initialTo.Date
            };
            dtDenNgay.ValueChanged += (s, e) => ReloadData();
            top.Controls.Add(dtDenNgay);

            btnXuatExcel = new Button
            {
                Text = "Xuất Excel",
                Location = new Point(530, 47),
                Size = new Size(135, 34),
                Font = new Font("Times New Roman", 12f, FontStyle.Bold),
                BackColor = Color.FromArgb(22, 163, 74),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnXuatExcel.Click += BtnXuatExcel_Click;
            top.Controls.Add(btnXuatExcel);

            btnDong = new Button
            {
                Text = "Đóng",
                Location = new Point(678, 47),
                Size = new Size(95, 34),
                Font = new Font("Times New Roman", 12f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnDong.Click += (s, e) => this.Close();
            top.Controls.Add(btnDong);

            dgvStats = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                BackgroundColor = SystemColors.Window,
                Font = new Font("Times New Roman", 12f, FontStyle.Regular),
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 38
            };
            dgvStats.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgvStats.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(248, 250, 252);
            dgvStats.ColumnHeadersDefaultCellStyle.Font = new Font("Times New Roman", 11.5f, FontStyle.Bold);

            this.Controls.Add(dgvStats);
            this.Controls.Add(top);
            UIHelper.ApplyFormStyle(this);
        }

        private void OnModeChanged()
        {
            bool byUnit = rbTheoDonVi.Checked;
            lblChonNgay.Visible = byUnit;
            cboChonNgay.Visible = byUnit;
            RenderCurrentStats();
        }

        private void ReloadData()
        {
            DateTime from = dtTuNgay.Value.Date;
            DateTime to = dtDenNgay.Value.Date;
            if (from > to)
            {
                DateTime tmp = from;
                from = to;
                to = tmp;
            }

            currentRecords.Clear();
            var unitMap = DatabaseHelper.GetUnitNameMap();
            DataTable dt = DatabaseHelper.GetPatientsForStats(from, to);

            var distinctDates = new SortedSet<string>(StringComparer.Ordinal);
            foreach (DataRow r in dt.Rows)
            {
                string stt = r["stt"]?.ToString()?.Trim() ?? "";
                string sid = stt.Length >= 3 ? stt.Substring(0, 3) : stt;
                string unitName = r["unit_name"]?.ToString()?.Trim() ?? "";
                if (string.IsNullOrEmpty(unitName) && !string.IsNullOrEmpty(sid) && unitMap.ContainsKey(sid))
                    unitName = unitMap[sid];
                if (string.IsNullOrEmpty(unitName))
                    unitName = "(Chưa có đơn vị)";

                string wdate = r["work_date"]?.ToString()?.Trim() ?? "";
                if (!string.IsNullOrEmpty(wdate))
                    distinctDates.Add(wdate);

                currentRecords.Add(new StatRecord
                {
                    Stt = stt,
                    Sid = sid,
                    UnitName = unitName,
                    WorkDateIso = wdate
                });
            }

            isUpdatingCombos = true;
            try
            {
                string prevSel = cboChonNgay.SelectedItem?.ToString() ?? "Tất cả các ngày";
                cboChonNgay.Items.Clear();
                cboChonNgay.Items.Add("Tất cả các ngày");
                var descDates = new List<string>(distinctDates);
                descDates.Reverse();
                foreach (string iso in descDates)
                {
                    cboChonNgay.Items.Add(FormatDateVn(iso));
                }
                int idx = cboChonNgay.Items.IndexOf(prevSel);
                cboChonNgay.SelectedIndex = idx >= 0 ? idx : 0;
            }
            finally
            {
                isUpdatingCombos = false;
            }

            RenderCurrentStats();
        }

        private static string FormatDateVn(string iso)
        {
            DateTime d;
            if (DateTime.TryParseExact(iso, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out d))
                return d.ToString("dd/MM/yyyy");
            return iso;
        }

        private void RenderCurrentStats()
        {
            dgvStats.Columns.Clear();
            dgvStats.Rows.Clear();

            if (rbTheoNgay.Checked)
                RenderByDate();
            else
                RenderByUnit();
        }

        private void RenderByDate()
        {
            dgvStats.Columns.Add("NgayKham", "NGÀY KHÁM");
            dgvStats.Columns.Add("SoDonVi", "SỐ ĐƠN VỊ");
            dgvStats.Columns.Add("CacDonVi", "CÁC ĐƠN VỊ KHÁM TRONG NGÀY");
            dgvStats.Columns.Add("MaSid", "MÃ SID");
            dgvStats.Columns.Add("TongSoNguoi", "TỔNG SỐ NGƯỜI");

            dgvStats.Columns["NgayKham"].FillWeight = 14;
            dgvStats.Columns["SoDonVi"].FillWeight = 12;
            dgvStats.Columns["CacDonVi"].FillWeight = 44;
            dgvStats.Columns["MaSid"].FillWeight = 18;
            dgvStats.Columns["TongSoNguoi"].FillWeight = 12;

            var byDate = new SortedDictionary<string, List<StatRecord>>(StringComparer.Ordinal);
            foreach (var rec in currentRecords)
            {
                string key = rec.WorkDateIso ?? "";
                if (!byDate.ContainsKey(key)) byDate[key] = new List<StatRecord>();
                byDate[key].Add(rec);
            }

            var keysDesc = new List<string>(byDate.Keys);
            keysDesc.Reverse();

            int totalPeople = 0;
            foreach (string dateIso in keysDesc)
            {
                var list = byDate[dateIso];
                totalPeople += list.Count;

                var unitNames = new List<string>();
                var unitSeen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var sids = new List<string>();
                var sidSeen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (var rec in list)
                {
                    if (!string.IsNullOrEmpty(rec.UnitName) && unitSeen.Add(rec.UnitName))
                        unitNames.Add(rec.UnitName);
                    if (!string.IsNullOrEmpty(rec.Sid) && sidSeen.Add(rec.Sid))
                        sids.Add(rec.Sid);
                }

                dgvStats.Rows.Add(
                    FormatDateVn(dateIso),
                    unitNames.Count + " đoàn",
                    string.Join(", ", unitNames),
                    string.Join(", ", sids),
                    list.Count.ToString()
                );
            }

            lblSummary.Text = string.Format("Tổng: {0} ngày | {1} lượt khám", keysDesc.Count, totalPeople);
        }

        private void RenderByUnit()
        {
            dgvStats.Columns.Add("MaDonVi", "MÃ ĐƠN VỊ");
            dgvStats.Columns.Add("TenDonVi", "TÊN ĐƠN VỊ");
            dgvStats.Columns.Add("SoNgayKham", "SỐ NGÀY KHÁM");
            dgvStats.Columns.Add("SoLuotKham", "SỐ LƯỢT KHÁM");
            dgvStats.Columns.Add("IdDaCap", "ID ĐÃ CẤP");

            dgvStats.Columns["MaDonVi"].FillWeight = 12;
            dgvStats.Columns["TenDonVi"].FillWeight = 32;
            dgvStats.Columns["SoNgayKham"].FillWeight = 13;
            dgvStats.Columns["SoLuotKham"].FillWeight = 13;
            dgvStats.Columns["IdDaCap"].FillWeight = 30;

            string selectedDateVn = cboChonNgay.SelectedItem?.ToString() ?? "Tất cả các ngày";
            bool filterOneDay = selectedDateVn != "Tất cả các ngày";

            var grouped = new SortedDictionary<string, List<StatRecord>>(StringComparer.OrdinalIgnoreCase);
            foreach (var rec in currentRecords)
            {
                if (filterOneDay && FormatDateVn(rec.WorkDateIso) != selectedDateVn)
                    continue;
                string key = string.IsNullOrEmpty(rec.Sid) ? rec.UnitName : rec.Sid;
                if (!grouped.ContainsKey(key)) grouped[key] = new List<StatRecord>();
                grouped[key].Add(rec);
            }

            int totalPeople = 0;
            foreach (var kv in grouped)
            {
                var list = kv.Value;
                totalPeople += list.Count;

                string sid = list[0].Sid;
                var unitNames = new List<string>();
                var unitSeen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var days = new HashSet<string>(StringComparer.Ordinal);
                var ids = new List<string>();

                foreach (var rec in list)
                {
                    if (!string.IsNullOrEmpty(rec.UnitName) && unitSeen.Add(rec.UnitName))
                        unitNames.Add(rec.UnitName);
                    if (!string.IsNullOrEmpty(rec.WorkDateIso))
                        days.Add(rec.WorkDateIso);
                    if (!string.IsNullOrEmpty(rec.Stt))
                        ids.Add(rec.Stt);
                }

                dgvStats.Rows.Add(
                    sid,
                    string.Join(" / ", unitNames),
                    days.Count.ToString(),
                    list.Count.ToString(),
                    CompressIdRanges(ids)
                );
            }

            lblSummary.Text = string.Format("Tổng: {0} đơn vị | {1} lượt khám", grouped.Count, totalPeople);
        }

        private static string CompressIdRanges(List<string> rawIds)
        {
            var numMap = new SortedDictionary<long, string>();
            var nonNumeric = new List<string>();

            foreach (string s in rawIds)
            {
                string t = (s ?? "").Trim();
                if (string.IsNullOrEmpty(t)) continue;
                long val;
                if (long.TryParse(t, out val))
                {
                    if (!numMap.ContainsKey(val))
                        numMap[val] = t;
                }
                else if (!nonNumeric.Contains(t))
                {
                    nonNumeric.Add(t);
                }
            }

            var parts = new List<string>();
            long? rangeStart = null;
            long? rangeEnd = null;
            string startStr = "";
            string endStr = "";

            foreach (var kv in numMap)
            {
                if (!rangeStart.HasValue)
                {
                    rangeStart = rangeEnd = kv.Key;
                    startStr = endStr = kv.Value;
                }
                else if (kv.Key == rangeEnd.Value + 1)
                {
                    rangeEnd = kv.Key;
                    endStr = kv.Value;
                }
                else
                {
                    parts.Add(rangeStart.Value == rangeEnd.Value ? startStr : (startStr + "-" + endStr));
                    rangeStart = rangeEnd = kv.Key;
                    startStr = endStr = kv.Value;
                }
            }
            if (rangeStart.HasValue)
                parts.Add(rangeStart.Value == rangeEnd.Value ? startStr : (startStr + "-" + endStr));

            parts.AddRange(nonNumeric);
            return string.Join(", ", parts);
        }

        private void BtnXuatExcel_Click(object sender, EventArgs e)
        {
            if (dgvStats.Rows.Count == 0)
            {
                MessageBox.Show(this, "Không có dữ liệu thống kê để xuất.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string mode = rbTheoNgay.Checked ? "TheoNgay" : "TheoDonVi";
            using (var sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook (*.xlsx)|*.xlsx",
                FileName = string.Format("ThongKe_{0}_{1}.xlsx", mode, DateTime.Now.ToString("yyyyMMdd_HHmm"))
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    ExcelExporter.ExportGenericGrid(sfd.FileName, mode, dgvStats);
                    MessageBox.Show(this, "Đã xuất Excel thống kê thành công!", "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "Lỗi xuất Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
    }
}
