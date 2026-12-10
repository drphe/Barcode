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

        private PrintPreviewControl previewCtrl;
        private PrintDocument printDoc;
        private int printRowIdx = 0;

        public FormInDanhSach(DataGridView dgv)
        {
            LoadRowsFromGrid(dgv);
            BuildUI();
            RefreshPreview();
        }

        private void LoadRowsFromGrid(DataGridView dgv)
        {
            if (dgv == null) return;
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                string maId = r.Cells["stt"]?.Value?.ToString() ?? "";
                string hoTen = r.Cells["full_name"]?.Value?.ToString() ?? "";
                string namSinh = r.Cells["dob"]?.Value?.ToString() ?? "";
                string cccd = r.Cells["id_card"]?.Value?.ToString() ?? "";
                string ghiChu = r.Cells["note"]?.Value?.ToString() ?? "";
                if (string.IsNullOrWhiteSpace(maId) && string.IsNullOrWhiteSpace(hoTen)) continue;
                rows.Add(new RowItem
                {
                    MaId = maId.Trim(),
                    HoTen = hoTen.Trim(),
                    NamSinh = namSinh.Trim(),
                    SoCccd = cccd.Trim(),
                    GhiChu = ghiChu.Trim()
                });
            }
        }

        private void BuildUI()
        {
            this.Text = "XEM TRƯỚC & IN DANH SÁCH";
            this.Size = new Size(1020, 680);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Segoe UI", 9.5f);

            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 96,
                BackColor = Color.FromArgb(235, 238, 250)
            };

            topPanel.Controls.Add(new Label { Text = "Tên đơn vị:", Location = new Point(12, 12), AutoSize = true });
            txtDonVi = new TextBox { Location = new Point(98, 9), Size = new Size(280, 24), Text = "ĐƠN VỊ KHÁM SỨC KHỎE" };
            txtDonVi.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtDonVi);

            topPanel.Controls.Add(new Label { Text = "Ngày:", Location = new Point(392, 12), AutoSize = true });
            txtNgay = new TextBox { Location = new Point(438, 9), Size = new Size(110, 24), Text = DateTime.Now.ToString("dd/MM/yyyy") };
            txtNgay.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtNgay);

            lblSoLuong = new Label
            {
                Text = "Số lượng: " + rows.Count + " người",
                Location = new Point(565, 12),
                AutoSize = true,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };
            topPanel.Controls.Add(lblSoLuong);

            lblOrientation = new Label
            {
                Text = "Khổ giấy: Dọc",
                Location = new Point(715, 12),
                AutoSize = true,
                ForeColor = Color.DarkBlue
            };
            topPanel.Controls.Add(lblOrientation);

            var btnPrint = new Button
            {
                Text = "🖨 In danh sách",
                Location = new Point(850, 7),
                Size = new Size(140, 30),
                BackColor = Color.FromArgb(40, 120, 200),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold)
            };
            btnPrint.Click += BtnPrint_Click;
            topPanel.Controls.Add(btnPrint);

            topPanel.Controls.Add(new Label { Text = "Chọn thêm cột:", Location = new Point(12, 50), AutoSize = true, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold) });
            chkHbSAg = AddCheck("HbSAg", 125, false, topPanel);
            chkHCV = AddCheck("HCV", 205, false, topPanel);
            chkABO = AddCheck("ABO", 275, false, topPanel);
            chkMienDich = AddCheck("Miễn Dịch", 345, false, topPanel);
            chkMaTuy = AddCheck("Ma túy", 450, false, topPanel);
            chkGhiChu = AddCheck("Ghi chú", 535, true, topPanel);

            var btnZoomIn = new Button { Text = "Phóng to", Location = new Point(730, 46), Size = new Size(80, 26) };
            btnZoomIn.Click += (s, e) => previewCtrl.Zoom = Math.Min(2.0, previewCtrl.Zoom + 0.15);
            var btnZoomOut = new Button { Text = "Thu nhỏ", Location = new Point(818, 46), Size = new Size(80, 26) };
            btnZoomOut.Click += (s, e) => previewCtrl.Zoom = Math.Max(0.4, previewCtrl.Zoom - 0.15);
            topPanel.Controls.Add(btnZoomIn);
            topPanel.Controls.Add(btnZoomOut);

            printDoc = new PrintDocument();
            printDoc.BeginPrint += (s, e) => { printRowIdx = 0; };
            printDoc.PrintPage += PrintDoc_PrintPage;

            previewCtrl = new PrintPreviewControl
            {
                Dock = DockStyle.Fill,
                Document = printDoc,
                Zoom = 0.85,
                UseAntiAlias = true
            };

            this.Controls.Add(previewCtrl);
            this.Controls.Add(topPanel);
        }

        private CheckBox AddCheck(string text, int x, bool isChecked, Control parent)
        {
            var cb = new CheckBox
            {
                Text = text,
                Checked = isChecked,
                Location = new Point(x, 49),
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
            if (chkGhiChu.Checked) cols.Add("Ghi chú");
            return cols;
        }

        private void RefreshPreview()
        {
            var cols = BuildColumns();
            bool landscape = cols.Count >= 7;
            printDoc.DefaultPageSettings.Landscape = landscape;
            lblOrientation.Text = landscape ? "Khổ giấy: Ngang (tự động)" : "Khổ giấy: Dọc (tự động)";
            previewCtrl.InvalidatePreview();
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            using (var dlg = new PrintDialog { Document = printDoc })
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    printDoc.Print();
            }
        }

        private void PrintDoc_PrintPage(object sender, PrintPageEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle margin = e.MarginBounds;
            var cols = BuildColumns();

            using (var titleFont = new Font("Times New Roman", 14f, FontStyle.Bold))
            using (var subFont = new Font("Times New Roman", 10.5f, FontStyle.Regular))
            using (var headerFont = new Font("Times New Roman", 9.5f, FontStyle.Bold))
            using (var cellFont = new Font("Times New Roman", 9.5f, FontStyle.Regular))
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

                while (printRowIdx < rows.Count)
                {
                    if (y + rowH > margin.Bottom)
                    {
                        e.HasMorePages = true;
                        return;
                    }
                    var item = rows[printRowIdx];
                    x = margin.Left;
                    for (int i = 0; i < cols.Count; i++)
                    {
                        var rect = new RectangleF(x, y, colWidths[i], rowH);
                        g.DrawRectangle(Pens.Black, rect.X, rect.Y, rect.Width, rect.Height);

                        string val = "";
                        StringFormat sf = centerSf;
                        string colName = cols[i];
                        if (colName == "STT") val = (printRowIdx + 1).ToString();
                        else if (colName == "Mã ID") val = item.MaId;
                        else if (colName == "Họ và tên") { val = " " + item.HoTen; sf = leftSf; }
                        else if (colName == "Ngày sinh") val = item.NamSinh;
                        else if (colName == "Số CCCD") val = item.SoCccd;
                        else if (colName == "Ghi chú") { val = " " + item.GhiChu; sf = leftSf; }

                        g.DrawString(val, cellFont, Brushes.Black, rect, sf);
                        x += colWidths[i];
                    }
                    y += rowH;
                    printRowIdx++;
                }

                e.HasMorePages = false;
            }
        }
    }
}
