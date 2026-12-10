using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class FormInDanhSach : Form
    {
        private class RowItem
        {
            public string MaId { get; set; }
            public string HoTen { get; set; }
            public string NamSinh { get; set; }
            public string SoCccd { get; set; }
            public string GhiChu { get; set; }
        }

        private readonly List<RowItem> rows = new List<RowItem>();
        private readonly List<string> customColumns = new List<string>();
        private string defaultUnitName = "ĐƠN VỊ KHÁM SỨC KHỎE";

        private TextBox txtDonVi;
        private TextBox txtNgay;
        private Label lblSoLuong;
        private Label lblOrientation;

        private CheckBox chkHbSAg;
        private CheckBox chkHCV;
        private CheckBox chkABO;
        private CheckBox chkMienDich;
        private CheckBox chkMaTuy;
        private CheckBox chkGhiChu;

        private TextBox txtCustomCol;
        private FlowLayoutPanel flpCustomCols;

        private PrintPreviewControl previewCtrl;
        private Panel fallbackPanel;
        private PictureBox picFallback;
        private double fallbackZoom = 0.9;

        private PrintDocument printDoc;
        private int printRowIdx = 0;

        public FormInDanhSach(DataGridView dgv)
        {
            LoadRowsFromGrid(dgv);
            BuildUI();
            this.Shown += (s, e) => RefreshPreview();
        }

        private static string SafeCell(DataGridView dgv, DataGridViewRow r, string colName)
        {
            if (dgv == null || r == null || !dgv.Columns.Contains(colName)) return "";
            object val = r.Cells[colName].Value;
            return val == null || val == DBNull.Value ? "" : val.ToString().Trim();
        }

        private void LoadRowsFromGrid(DataGridView dgv)
        {
            if (dgv == null) return;
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                string maId = SafeCell(dgv, r, "stt");
                string hoTen = SafeCell(dgv, r, "full_name");
                string namSinh = SafeCell(dgv, r, "dob");
                string cccd = SafeCell(dgv, r, "id_card");
                string ghiChu = SafeCell(dgv, r, "note");
                string unit = SafeCell(dgv, r, "unit_name");
                if (!string.IsNullOrEmpty(unit) && defaultUnitName == "ĐƠN VỊ KHÁM SỨC KHỎE")
                    defaultUnitName = unit;

                if (string.IsNullOrWhiteSpace(maId) && string.IsNullOrWhiteSpace(hoTen)) continue;
                rows.Add(new RowItem
                {
                    MaId = maId,
                    HoTen = hoTen,
                    NamSinh = namSinh,
                    SoCccd = cccd,
                    GhiChu = ghiChu
                });
            }
        }

        private void BuildUI()
        {
            this.Text = "Xem trước & In danh sách";
            this.Size = new Size(1080, 720);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Times New Roman", 11.25f);

            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 148,
                BorderStyle = BorderStyle.FixedSingle
            };

            topPanel.Controls.Add(new Label { Text = "Tên đơn vị:", Location = new Point(12, 14), AutoSize = true });
            txtDonVi = new TextBox { Location = new Point(105, 10), Width = 280, Text = defaultUnitName };
            txtDonVi.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtDonVi);

            topPanel.Controls.Add(new Label { Text = "Ngày:", Location = new Point(398, 14), AutoSize = true });
            txtNgay = new TextBox { Location = new Point(448, 10), Width = 115, Text = DateTime.Now.ToString("dd/MM/yyyy") };
            txtNgay.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtNgay);

            lblSoLuong = new Label
            {
                Text = "Số lượng: " + rows.Count + " người",
                Location = new Point(575, 14),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.25f, FontStyle.Bold)
            };
            topPanel.Controls.Add(lblSoLuong);

            lblOrientation = new Label
            {
                Text = "Khổ giấy: Dọc",
                Location = new Point(730, 14),
                AutoSize = true,
                ForeColor = Color.DarkBlue
            };
            topPanel.Controls.Add(lblOrientation);

            var btnPrint = new Button
            {
                Text = "In danh sách",
                Location = new Point(915, 8),
                Size = new Size(135, 32),
                Font = new Font("Times New Roman", 11.25f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnPrint.Click += BtnPrint_Click;
            topPanel.Controls.Add(btnPrint);

            // Hàng 2: Chọn thêm cột có sẵn
            topPanel.Controls.Add(new Label { Text = "Chọn thêm cột:", Location = new Point(12, 52), AutoSize = true, Font = new Font("Times New Roman", 11.25f, FontStyle.Bold) });
            chkHbSAg = AddCheck("HbSAg", 140, false, topPanel);
            chkHCV = AddCheck("HCV", 225, false, topPanel);
            chkABO = AddCheck("ABO", 295, false, topPanel);
            chkMienDich = AddCheck("Miễn Dịch", 365, false, topPanel);
            chkMaTuy = AddCheck("Ma túy", 480, false, topPanel);
            chkGhiChu = AddCheck("Ghi chú", 570, true, topPanel);

            var btnZoomIn = new Button { Text = "Phóng to", Location = new Point(830, 48), Size = new Size(105, 30), UseVisualStyleBackColor = true };
            btnZoomIn.Click += (s, e) =>
            {
                if (PrinterSettings.InstalledPrinters.Count > 0 && previewCtrl != null)
                    previewCtrl.Zoom = Math.Min(2.0, previewCtrl.Zoom + 0.15);
                else
                {
                    fallbackZoom = Math.Min(1.8, fallbackZoom + 0.15);
                    RefreshPreview();
                }
            };
            var btnZoomOut = new Button { Text = "Thu nhỏ", Location = new Point(945, 48), Size = new Size(105, 30), UseVisualStyleBackColor = true };
            btnZoomOut.Click += (s, e) =>
            {
                if (PrinterSettings.InstalledPrinters.Count > 0 && previewCtrl != null)
                    previewCtrl.Zoom = Math.Max(0.4, previewCtrl.Zoom - 0.15);
                else
                {
                    fallbackZoom = Math.Max(0.5, fallbackZoom - 0.15);
                    RefreshPreview();
                }
            };
            topPanel.Controls.Add(btnZoomIn);
            topPanel.Controls.Add(btnZoomOut);

            // Hàng 3: Thêm cột tùy chỉnh (nằm trước Ghi chú) + danh sách cột đã thêm (bấm để xóa)
            topPanel.Controls.Add(new Label { Text = "Thêm cột:", Location = new Point(12, 92), AutoSize = true, Font = new Font("Times New Roman", 11.25f, FontStyle.Bold) });
            txtCustomCol = new TextBox { Location = new Point(105, 88), Width = 175 };
            txtCustomCol.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    AddCustomColumn();
                }
            };
            topPanel.Controls.Add(txtCustomCol);

            var btnAddCol = new Button { Text = "Thêm cột", Location = new Point(288, 86), Size = new Size(95, 30), UseVisualStyleBackColor = true };
            btnAddCol.Click += (s, e) => AddCustomColumn();
            topPanel.Controls.Add(btnAddCol);

            flpCustomCols = new FlowLayoutPanel
            {
                Location = new Point(392, 85),
                Size = new Size(660, 56),
                AutoScroll = true
            };
            topPanel.Controls.Add(flpCustomCols);

            printDoc = new PrintDocument();
            printDoc.BeginPrint += (s, e) => { printRowIdx = 0; };
            printDoc.PrintPage += PrintDoc_PrintPage;

            previewCtrl = new PrintPreviewControl
            {
                Dock = DockStyle.Fill,
                Zoom = 0.85,
                UseAntiAlias = true,
                Visible = false
            };

            fallbackPanel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.DimGray,
                Visible = false
            };
            picFallback = new PictureBox
            {
                Location = new Point(16, 16),
                SizeMode = PictureBoxSizeMode.AutoSize,
                BackColor = Color.White
            };
            fallbackPanel.Controls.Add(picFallback);

            this.Controls.Add(previewCtrl);
            this.Controls.Add(fallbackPanel);
            this.Controls.Add(topPanel);
        }

        private void AddCustomColumn()
        {
            string colName = (txtCustomCol.Text ?? "").Trim();
            if (string.IsNullOrEmpty(colName)) return;
            foreach (string existing in customColumns)
            {
                if (string.Equals(existing, colName, StringComparison.OrdinalIgnoreCase))
                {
                    txtCustomCol.SelectAll();
                    txtCustomCol.Focus();
                    return;
                }
            }
            customColumns.Add(colName);
            txtCustomCol.Text = "";
            txtCustomCol.Focus();
            RebuildCustomColumnChips();
            RefreshPreview();
        }

        private void RebuildCustomColumnChips()
        {
            flpCustomCols.Controls.Clear();
            foreach (string colName in customColumns)
            {
                string captured = colName;
                var chip = new Button
                {
                    Text = captured + "  [X]",
                    AutoSize = true,
                    Height = 26,
                    Margin = new Padding(3),
                    UseVisualStyleBackColor = true,
                    Font = new Font("Times New Roman", 10.5f, FontStyle.Regular)
                };
                chip.Click += (s, e) =>
                {
                    customColumns.Remove(captured);
                    RebuildCustomColumnChips();
                    RefreshPreview();
                };
                flpCustomCols.Controls.Add(chip);
            }
        }

        private CheckBox AddCheck(string text, int x, bool isChecked, Control parent)
        {
            var cb = new CheckBox
            {
                Text = text,
                Checked = isChecked,
                Location = new Point(x, 50),
                AutoSize = true
            };
            cb.CheckedChanged += (s, e) => RefreshPreview();
            parent.Controls.Add(cb);
            return cb;
        }

        private List<string> BuildColumns()
        {
            var cols = new List<string> { "STT", "Mã ID", "Họ và tên", "Ngày sinh", "Số CCCD" };
            if (chkHbSAg.Checked) cols.Add("HbSAg");
            if (chkHCV.Checked) cols.Add("HCV");
            if (chkABO.Checked) cols.Add("ABO");
            if (chkMienDich.Checked) cols.Add("Miễn Dịch");
            if (chkMaTuy.Checked) cols.Add("Ma túy");
            // Các cột nhập thêm nằm trước cột Ghi chú
            foreach (string c in customColumns)
                cols.Add(c);
            if (chkGhiChu.Checked) cols.Add("Ghi chú");
            return cols;
        }

        private void RefreshPreview()
        {
            try
            {
                var cols = BuildColumns();
                bool landscape = cols.Count >= 7;

                if (PrinterSettings.InstalledPrinters.Count > 0)
                {
                    fallbackPanel.Visible = false;
                    previewCtrl.Visible = true;
                    if (previewCtrl.Document == null)
                        previewCtrl.Document = printDoc;
                    printDoc.DefaultPageSettings.Landscape = landscape;
                    lblOrientation.Text = landscape ? "Khổ giấy: Ngang (tự động)" : "Khổ giấy: Dọc (tự động)";
                    previewCtrl.InvalidatePreview();
                }
                else
                {
                    // Máy chưa cài máy in: tuyệt đối không gán Document cho PrintPreviewControl để tránh InvalidPrinterException
                    previewCtrl.Document = null;
                    previewCtrl.Visible = false;
                    fallbackPanel.Visible = true;
                    lblOrientation.Text = (landscape ? "Khổ giấy: Ngang" : "Khổ giấy: Dọc") + " (Chưa có máy in)";
                    RenderFallbackPreview(landscape);
                }
            }
            catch (Exception ex)
            {
                lblOrientation.Text = "Lỗi xem trước: " + ex.Message;
            }
        }

        private void RenderFallbackPreview(bool landscape)
        {
            int w = (int)((landscape ? 1050 : 760) * fallbackZoom);
            int h = (int)((landscape ? 760 : 1050) * fallbackZoom);
            var bmp = new Bitmap(Math.Max(200, w), Math.Max(200, h));
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.White);
                g.ScaleTransform((float)fallbackZoom, (float)fallbackZoom);
                int baseW = landscape ? 1050 : 760;
                int baseH = landscape ? 760 : 1050;
                var margin = new Rectangle(40, 40, baseW - 80, baseH - 80);
                int rowIdx = 0;
                DrawListPage(g, margin, ref rowIdx);
            }
            Image old = picFallback.Image;
            picFallback.Image = bmp;
            if (old != null) old.Dispose();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                if (PrinterSettings.InstalledPrinters.Count == 0)
                {
                    MessageBox.Show("Máy tính chưa cài đặt máy in nào (hoặc thiếu Microsoft Print to PDF).",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                using (var dlg = new PrintDialog { Document = printDoc })
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                        printDoc.Print();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi in danh sách: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void PrintDoc_PrintPage(object sender, PrintPageEventArgs e)
        {
            e.HasMorePages = DrawListPage(e.Graphics, e.MarginBounds, ref printRowIdx);
        }

        private bool DrawListPage(Graphics g, Rectangle margin, ref int currentRowIdx)
        {
            var cols = BuildColumns();

            using (var titleFont = new Font("Times New Roman", 14f, FontStyle.Bold))
            using (var subFont = new Font("Times New Roman", 11f, FontStyle.Regular))
            using (var headerFont = new Font("Times New Roman", 10f, FontStyle.Bold))
            using (var cellFont = new Font("Times New Roman", 10f, FontStyle.Regular))
            using (var centerSf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            using (var leftSf = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter })
            {
                float y = margin.Top;
                string title = "DANH SÁCH " + (txtDonVi.Text ?? "").Trim().ToUpper();
                g.DrawString(title, titleFont, Brushes.Black, new RectangleF(margin.Left, y, margin.Width, 26), centerSf);
                y += 28;

                string sub = string.Format("Ngày: {0}    |    Số lượng: {1} người", txtNgay.Text.Trim(), rows.Count);
                g.DrawString(sub, subFont, Brushes.Black, new RectangleF(margin.Left, y, margin.Width, 22), centerSf);
                y += 28;

                var weights = new List<float>();
                foreach (string c in cols)
                {
                    if (c == "STT") weights.Add(0.7f);
                    else if (c == "Mã ID") weights.Add(1.2f);
                    else if (c == "Họ và tên") weights.Add(2.8f);
                    else if (c == "Ngày sinh") weights.Add(1.3f);
                    else if (c == "Số CCCD") weights.Add(1.8f);
                    else if (c == "Ghi chú") weights.Add(1.8f);
                    else weights.Add(1.1f);
                }
                float totalW = 0;
                foreach (float w in weights) totalW += w;
                float[] colWidths = new float[cols.Count];
                for (int i = 0; i < cols.Count; i++)
                    colWidths[i] = margin.Width * (weights[i] / totalW);

                float rowH = 24f;
                float x = margin.Left;
                for (int i = 0; i < cols.Count; i++)
                {
                    var rect = new RectangleF(x, y, colWidths[i], rowH);
                    g.FillRectangle(Brushes.WhiteSmoke, rect);
                    g.DrawRectangle(Pens.Black, rect.X, rect.Y, rect.Width, rect.Height);
                    g.DrawString(cols[i], headerFont, Brushes.Black, rect, centerSf);
                    x += colWidths[i];
                }
                y += rowH;

                while (currentRowIdx < rows.Count)
                {
                    if (y + rowH > margin.Bottom)
                        return true;

                    var item = rows[currentRowIdx];
                    x = margin.Left;
                    for (int i = 0; i < cols.Count; i++)
                    {
                        var rect = new RectangleF(x, y, colWidths[i], rowH);
                        g.DrawRectangle(Pens.Black, rect.X, rect.Y, rect.Width, rect.Height);

                        string val = "";
                        StringFormat sf = centerSf;
                        string colName = cols[i];
                        if (colName == "STT") val = (currentRowIdx + 1).ToString();
                        else if (colName == "Mã ID") val = item.MaId;
                        else if (colName == "Họ và tên") { val = " " + item.HoTen; sf = leftSf; }
                        else if (colName == "Ngày sinh") val = item.NamSinh;
                        else if (colName == "Số CCCD") val = item.SoCccd;
                        else if (colName == "Ghi chú") { val = " " + item.GhiChu; sf = leftSf; }

                        g.DrawString(val, cellFont, Brushes.Black, rect, sf);
                        x += colWidths[i];
                    }
                    y += rowH;
                    currentRowIdx++;
                }

                return false;
            }
        }
    }
}
