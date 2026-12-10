using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Printing;
using System.Globalization;
using System.IO;
using System.Text;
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
        private readonly List<Bitmap> renderedPages = new List<Bitmap>();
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
        private FlowLayoutPanel pdfViewerPanel;
        private double previewZoom = 0.80;

        private PrintDocument printDoc;
        private int printRowIdx = 0;

        public FormInDanhSach(DataGridView dgv)
        {
            LoadRowsFromGrid(dgv);
            BuildUI();
            this.Shown += (s, e) => RefreshPreview();
            this.FormClosed += (s, e) => DisposePages();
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
            this.Text = "Xem trước & In danh sách (PDF)";
            this.Size = new Size(1100, 740);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Times New Roman", 11.25f);

            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 148,
                BorderStyle = BorderStyle.FixedSingle
            };

            topPanel.Controls.Add(new Label { Text = "Tên đơn vị:", Location = new Point(12, 14), AutoSize = true });
            txtDonVi = new TextBox { Location = new Point(105, 10), Width = 265, Text = defaultUnitName };
            txtDonVi.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtDonVi);

            topPanel.Controls.Add(new Label { Text = "Ngày:", Location = new Point(382, 14), AutoSize = true });
            txtNgay = new TextBox { Location = new Point(430, 10), Width = 110, Text = DateTime.Now.ToString("dd/MM/yyyy") };
            txtNgay.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtNgay);

            lblSoLuong = new Label
            {
                Text = "Số lượng: " + rows.Count + " người",
                Location = new Point(550, 14),
                AutoSize = true,
                Font = new Font("Times New Roman", 11.25f, FontStyle.Bold)
            };
            topPanel.Controls.Add(lblSoLuong);

            lblOrientation = new Label
            {
                Text = "Khổ giấy: Dọc",
                Location = new Point(695, 14),
                AutoSize = true,
                ForeColor = Color.DarkBlue
            };
            topPanel.Controls.Add(lblOrientation);

            var btnExportPdf = new Button
            {
                Text = "Xuất / Mở PDF",
                Location = new Point(825, 8),
                Size = new Size(125, 32),
                Font = new Font("Times New Roman", 11.25f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnExportPdf.Click += BtnExportPdf_Click;
            topPanel.Controls.Add(btnExportPdf);

            var btnPrint = new Button
            {
                Text = "In danh sách",
                Location = new Point(958, 8),
                Size = new Size(115, 32),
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

            var btnZoomIn = new Button { Text = "Phóng to", Location = new Point(860, 48), Size = new Size(100, 30), UseVisualStyleBackColor = true };
            btnZoomIn.Click += (s, e) => { previewZoom = Math.Min(1.5, previewZoom + 0.15); RebuildViewerPictures(); };
            var btnZoomOut = new Button { Text = "Thu nhỏ", Location = new Point(968, 48), Size = new Size(100, 30), UseVisualStyleBackColor = true };
            btnZoomOut.Click += (s, e) => { previewZoom = Math.Max(0.45, previewZoom - 0.15); RebuildViewerPictures(); };
            topPanel.Controls.Add(btnZoomIn);
            topPanel.Controls.Add(btnZoomOut);

            // Hàng 3: Thêm cột tùy chỉnh (nằm trước Ghi chú)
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
                Size = new Size(680, 56),
                AutoScroll = true
            };
            topPanel.Controls.Add(flpCustomCols);

            printDoc = new PrintDocument();
            printDoc.BeginPrint += (s, e) => { printRowIdx = 0; };
            printDoc.PrintPage += PrintDoc_PrintPage;

            pdfViewerPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                BackColor = Color.FromArgb(82, 86, 89),
                Padding = new Padding(20)
            };

            this.Controls.Add(pdfViewerPanel);
            this.Controls.Add(topPanel);
            UIHelper.ApplyFormStyle(this);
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
                    Cursor = Cursors.Hand,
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
            foreach (string c in customColumns)
                cols.Add(c);
            if (chkGhiChu.Checked) cols.Add("Ghi chú");
            return cols;
        }

        private void DisposePages()
        {
            foreach (var bmp in renderedPages)
                bmp.Dispose();
            renderedPages.Clear();
        }

        private void RefreshPreview()
        {
            try
            {
                var cols = BuildColumns();
                bool landscape = cols.Count >= 7;

                DisposePages();

                int baseW = landscape ? 1169 : 827;
                int baseH = landscape ? 827 : 1169;
                var margin = new Rectangle(45, 45, baseW - 90, baseH - 90);

                int rowIdx = 0;
                int safety = 0;
                do
                {
                    var bmp = new Bitmap(baseW * 2, baseH * 2);
                    bmp.SetResolution(192f, 192f);
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        g.Clear(Color.White);
                        g.ScaleTransform(2f, 2f);
                        bool hasMore = DrawListPage(g, margin, ref rowIdx);
                        renderedPages.Add(bmp);
                        if (!hasMore) break;
                    }
                    safety++;
                } while (rowIdx < rows.Count && safety < 200);

                lblOrientation.Text = string.Format("{0} | {1} trang",
                    landscape ? "Khổ giấy: Ngang" : "Khổ giấy: Dọc",
                    renderedPages.Count);

                RebuildViewerPictures();
            }
            catch (Exception ex)
            {
                lblOrientation.Text = "Lỗi xem trước: " + ex.Message;
            }
        }

        private void RebuildViewerPictures()
        {
            pdfViewerPanel.SuspendLayout();
            pdfViewerPanel.Controls.Clear();
            for (int i = 0; i < renderedPages.Count; i++)
            {
                var bmp = renderedPages[i];
                int dispW = (int)(bmp.Width / 2.0 * previewZoom);
                int dispH = (int)(bmp.Height / 2.0 * previewZoom);

                var pic = new PictureBox
                {
                    Image = bmp,
                    SizeMode = PictureBoxSizeMode.Zoom,
                    Size = new Size(dispW, dispH),
                    BackColor = Color.White,
                    BorderStyle = BorderStyle.FixedSingle,
                    Margin = new Padding(0, 0, 0, 14)
                };
                pdfViewerPanel.Controls.Add(pic);
            }
            pdfViewerPanel.ResumeLayout();
        }

        private void BtnExportPdf_Click(object sender, EventArgs e)
        {
            if (renderedPages.Count == 0) return;
            using (var sfd = new SaveFileDialog
            {
                Filter = "PDF Document (*.pdf)|*.pdf",
                FileName = "DanhSach_KSK_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".pdf"
            })
            {
                if (sfd.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    WritePdfFromPages(sfd.FileName, renderedPages);
                    if (MessageBox.Show("Đã xuất file PDF: " + sfd.FileName + "\n\nBạn có muốn mở xem ngay không?",
                        "Xuất PDF thành công", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        Process.Start(new ProcessStartInfo(sfd.FileName) { UseShellExecute = true });
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi xuất PDF: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // Pure-C# multi-page PDF 1.4 writer (zero external dependencies)
        private static void WritePdfFromPages(string filePath, List<Bitmap> pages)
        {
            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write))
            {
                var offsets = new List<long> { 0 };
                byte[] header = Encoding.ASCII.GetBytes("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
                fs.Write(header, 0, header.Length);

                int pageCount = pages.Count;
                // Objects: 1=Catalog, 2=Pages, then per page (3 objects: Page, Contents, ImageXObject)
                var pageObjIds = new List<int>();
                for (int i = 0; i < pageCount; i++)
                    pageObjIds.Add(3 + i * 3);

                // Obj 1: Catalog
                WritePdfObj(fs, offsets, 1, Encoding.ASCII.GetBytes("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"));

                // Obj 2: Pages
                var kids = new StringBuilder();
                foreach (int id in pageObjIds) kids.Append(id).Append(" 0 R ");
                WritePdfObj(fs, offsets, 2, Encoding.ASCII.GetBytes(
                    string.Format("2 0 obj\n<< /Type /Pages /Kids [ {0}] /Count {1} >>\nendobj\n", kids, pageCount)));

                for (int i = 0; i < pageCount; i++)
                {
                    Bitmap bmp = pages[i];
                    int pageId = 3 + i * 3;
                    int contentId = pageId + 1;
                    int imgId = pageId + 2;

                    // Convert pixel dimensions (at 192 DPI) to PDF points (72 DPI)
                    double ptW = bmp.Width * 72.0 / 192.0;
                    double ptH = bmp.Height * 72.0 / 192.0;
                    string ptWStr = ptW.ToString("0.##", CultureInfo.InvariantCulture);
                    string ptHStr = ptH.ToString("0.##", CultureInfo.InvariantCulture);

                    string pageDict = string.Format(
                        "{0} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {1} {2}] /Resources << /XObject << /Im0 {3} 0 R >> >> /Contents {4} 0 R >>\nendobj\n",
                        pageId, ptWStr, ptHStr, imgId, contentId);
                    WritePdfObj(fs, offsets, pageId, Encoding.ASCII.GetBytes(pageDict));

                    string contentStream = string.Format("q\n{0} 0 0 {1} 0 0 cm\n/Im0 Do\nQ\n", ptWStr, ptHStr);
                    byte[] contentBytes = Encoding.ASCII.GetBytes(contentStream);
                    var contentObj = new MemoryStream();
                    byte[] cHead = Encoding.ASCII.GetBytes(string.Format("{0} 0 obj\n<< /Length {1} >>\nstream\n", contentId, contentBytes.Length));
                    byte[] cTail = Encoding.ASCII.GetBytes("\nendstream\nendobj\n");
                    contentObj.Write(cHead, 0, cHead.Length);
                    contentObj.Write(contentBytes, 0, contentBytes.Length);
                    contentObj.Write(cTail, 0, cTail.Length);
                    WritePdfObj(fs, offsets, contentId, contentObj.ToArray());

                    byte[] jpgBytes;
                    using (var msJpg = new MemoryStream())
                    {
                        bmp.Save(msJpg, ImageFormat.Jpeg);
                        jpgBytes = msJpg.ToArray();
                    }
                    var imgObj = new MemoryStream();
                    byte[] iHead = Encoding.ASCII.GetBytes(string.Format(
                        "{0} 0 obj\n<< /Type /XObject /Subtype /Image /Width {1} /Height {2} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length {3} >>\nstream\n",
                        imgId, bmp.Width, bmp.Height, jpgBytes.Length));
                    byte[] iTail = Encoding.ASCII.GetBytes("\nendstream\nendobj\n");
                    imgObj.Write(iHead, 0, iHead.Length);
                    imgObj.Write(jpgBytes, 0, jpgBytes.Length);
                    imgObj.Write(iTail, 0, iTail.Length);
                    WritePdfObj(fs, offsets, imgId, imgObj.ToArray());
                }

                long xrefPos = fs.Position;
                var xref = new StringBuilder();
                xref.AppendFormat("xref\n0 {0}\n0000000000 65535 f \n", offsets.Count);
                for (int i = 1; i < offsets.Count; i++)
                    xref.AppendFormat("{0:D10} 00000 n \n", offsets[i]);
                xref.AppendFormat("trailer\n<< /Size {0} /Root 1 0 R >>\nstartxref\n{1}\n%%EOF\n", offsets.Count, xrefPos);
                byte[] xrefBytes = Encoding.ASCII.GetBytes(xref.ToString());
                fs.Write(xrefBytes, 0, xrefBytes.Length);
            }
        }

        private static void WritePdfObj(Stream fs, List<long> offsets, int objId, byte[] data)
        {
            while (offsets.Count <= objId) offsets.Add(0);
            offsets[objId] = fs.Position;
            fs.Write(data, 0, data.Length);
        }

        private void BtnPrint_Click(object sender, EventArgs e)
        {
            try
            {
                if (PrinterSettings.InstalledPrinters.Count == 0)
                {
                    MessageBox.Show("Máy tính chưa cài đặt máy in nào. Bạn có thể bấm 'Xuất / Mở PDF' để xem hoặc in từ trình đọc PDF.",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                var cols = BuildColumns();
                printDoc.DefaultPageSettings.Landscape = cols.Count >= 7;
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
