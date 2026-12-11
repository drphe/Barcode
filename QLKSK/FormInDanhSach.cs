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
            public string GioiTinh { get; set; }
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
        private Label lblFontSize;

        private CheckBox chkFullDob;
        private CheckBox chkHbSAg;
        private CheckBox chkHCV;
        private CheckBox chkABO;
        private CheckBox chkMienDich;
        private CheckBox chkMaTuy;
        private CheckBox chkGhiChu;

        private TextBox txtCustomCol;
        private FlowLayoutPanel flpCustomCols;
        private FlowLayoutPanel pdfViewerPanel;

        private double previewZoom = 0.90;
        private float baseFontPt = 14.0f;
        private bool? manualLandscape = null;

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
                string gioi = SafeCell(dgv, r, "gender");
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
                    GioiTinh = gioi,
                    SoCccd = cccd,
                    GhiChu = ghiChu
                });
            }
        }

        private void BuildUI()
        {
            this.Text = "Xem trước & In danh sách KSK";
            var wa = Screen.PrimaryScreen.WorkingArea;
            this.Size = new Size(Math.Min(1160, wa.Width - 20), Math.Min(740, wa.Height - 20));
            this.StartPosition = FormStartPosition.CenterScreen;
            this.WindowState = FormWindowState.Maximized;
            this.Font = new Font("Times New Roman", 10.5f);

            var topPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 142,
                BorderStyle = BorderStyle.FixedSingle,
                AutoScroll = true
            };

            // Hàng 1: Tên đơn vị, Ngày, Số lượng, A-/A+, Xoay trang, Xuất PDF, In, Đóng
            topPanel.Controls.Add(new Label { Text = "Đơn vị:", Location = new Point(10, 14), AutoSize = true });
            txtDonVi = new TextBox { Location = new Point(70, 10), Width = 200, Text = defaultUnitName };
            txtDonVi.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtDonVi);

            topPanel.Controls.Add(new Label { Text = "Ngày:", Location = new Point(278, 14), AutoSize = true });
            txtNgay = new TextBox { Location = new Point(322, 10), Width = 92, Text = DateTime.Now.ToString("dd/MM/yyyy") };
            txtNgay.TextChanged += (s, e) => RefreshPreview();
            topPanel.Controls.Add(txtNgay);

            lblSoLuong = new Label
            {
                Text = rows.Count + " người",
                Location = new Point(422, 14),
                AutoSize = true,
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold)
            };
            topPanel.Controls.Add(lblSoLuong);

            var btnFontMinus = new Button { Text = "A-", Location = new Point(496, 9), Size = new Size(34, 28), UseVisualStyleBackColor = true };
            btnFontMinus.Click += (s, e) => { baseFontPt = Math.Max(10.0f, baseFontPt - 1.0f); lblFontSize.Text = baseFontPt.ToString("0.#") + "px"; RefreshPreview(); };
            lblFontSize = new Label { Text = "14px", Location = new Point(532, 14), Size = new Size(40, 20), TextAlign = ContentAlignment.MiddleCenter };
            var btnFontPlus = new Button { Text = "A+", Location = new Point(574, 9), Size = new Size(34, 28), UseVisualStyleBackColor = true };
            btnFontPlus.Click += (s, e) => { baseFontPt = Math.Min(20.0f, baseFontPt + 1.0f); lblFontSize.Text = baseFontPt.ToString("0.#") + "px"; RefreshPreview(); };
            topPanel.Controls.Add(btnFontMinus);
            topPanel.Controls.Add(lblFontSize);
            topPanel.Controls.Add(btnFontPlus);

            var btnRotate = new Button { Text = "Xoay dọc/ngang", Location = new Point(616, 9), Size = new Size(116, 28), UseVisualStyleBackColor = true };
            btnRotate.Click += (s, e) => { manualLandscape = !IsLandscapeActive(); RefreshPreview(); };
            topPanel.Controls.Add(btnRotate);

            var btnExportPdf = new Button
            {
                Text = "Xuất PDF",
                Location = new Point(738, 8),
                Size = new Size(92, 30),
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnExportPdf.Click += BtnExportPdf_Click;
            topPanel.Controls.Add(btnExportPdf);

            var btnPrint = new Button
            {
                Text = "In danh sách",
                Location = new Point(836, 8),
                Size = new Size(106, 30),
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnPrint.Click += BtnPrint_Click;
            topPanel.Controls.Add(btnPrint);

            var btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(948, 8),
                Size = new Size(72, 30),
                Font = new Font("Times New Roman", 10.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true
            };
            btnClose.Click += (s, e) => this.Close();
            topPanel.Controls.Add(btnClose);

            // Hàng 2: Chọn thêm cột + Hiển thị ngày sinh đầy đủ + Zoom
            topPanel.Controls.Add(new Label { Text = "Thêm cột:", Location = new Point(10, 50), AutoSize = true, Font = new Font("Times New Roman", 10.5f, FontStyle.Bold) });
            chkHbSAg = AddCheck("HbSAg", 86, false, topPanel);
            chkHCV = AddCheck("HCV", 156, false, topPanel);
            chkABO = AddCheck("ABO", 214, false, topPanel);
            chkMienDich = AddCheck("Miễn Dịch", 272, false, topPanel);
            chkMaTuy = AddCheck("Ma túy", 368, false, topPanel);
            chkGhiChu = AddCheck("Ghi chú", 442, true, topPanel);
            chkFullDob = AddCheck("Ngày sinh đầy đủ", 522, false, topPanel);

            lblOrientation = new Label
            {
                Text = "Khổ dọc",
                Location = new Point(668, 50),
                AutoSize = true,
                ForeColor = Color.DarkBlue
            };
            topPanel.Controls.Add(lblOrientation);

            var btnZoomIn = new Button { Text = "Phóng to", Location = new Point(836, 46), Size = new Size(88, 28), UseVisualStyleBackColor = true };
            btnZoomIn.Click += (s, e) => { previewZoom = Math.Min(1.5, previewZoom + 0.15); RebuildViewerPictures(); };
            var btnZoomOut = new Button { Text = "Thu nhỏ", Location = new Point(932, 46), Size = new Size(88, 28), UseVisualStyleBackColor = true };
            btnZoomOut.Click += (s, e) => { previewZoom = Math.Max(0.45, previewZoom - 0.15); RebuildViewerPictures(); };
            topPanel.Controls.Add(btnZoomIn);
            topPanel.Controls.Add(btnZoomOut);

            // Hàng 3: Thêm cột tùy chỉnh (nằm trước Ghi chú)
            topPanel.Controls.Add(new Label { Text = "Cột khác:", Location = new Point(12, 92), AutoSize = true, Font = new Font("Times New Roman", 11.25f, FontStyle.Bold) });
            txtCustomCol = new TextBox { Location = new Point(102, 88), Width = 185 };
            txtCustomCol.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    AddCustomColumn();
                }
            };
            topPanel.Controls.Add(txtCustomCol);

            var btnAddCol = new Button { Text = "Thêm cột", Location = new Point(295, 86), Size = new Size(95, 30), UseVisualStyleBackColor = true };
            btnAddCol.Click += (s, e) => AddCustomColumn();
            topPanel.Controls.Add(btnAddCol);

            flpCustomCols = new FlowLayoutPanel
            {
                Location = new Point(400, 85),
                Size = new Size(710, 58),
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
                BackColor = Color.FromArgb(226, 232, 240),
                Padding = new Padding(24)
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
            manualLandscape = null;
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
                    manualLandscape = null;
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
            cb.CheckedChanged += (s, e) => { manualLandscape = null; RefreshPreview(); };
            parent.Controls.Add(cb);
            return cb;
        }

        private List<string> BuildColumns()
        {
            string dobTitle = chkFullDob != null && chkFullDob.Checked ? "Ngày sinh" : "Năm sinh";
            var cols = new List<string> { "STT", "ID", "Họ và tên", dobTitle, "Giới", "CCCD" };
            if (chkHbSAg.Checked) cols.Add("HbSAg");
            if (chkHCV.Checked) cols.Add("HCV");
            if (chkABO.Checked) cols.Add("ABO");
            if (chkMienDich.Checked) cols.Add("Miễn dịch");
            if (chkMaTuy.Checked) cols.Add("Ma túy");
            foreach (string c in customColumns)
                cols.Add(c);
            if (chkGhiChu.Checked) cols.Add("Ghi chú");
            return cols;
        }

        private bool IsLandscapeActive()
        {
            if (manualLandscape.HasValue) return manualLandscape.Value;
            int extraCount = 0;
            if (chkHbSAg.Checked) extraCount++;
            if (chkHCV.Checked) extraCount++;
            if (chkABO.Checked) extraCount++;
            if (chkMienDich.Checked) extraCount++;
            if (chkMaTuy.Checked) extraCount++;
            extraCount += customColumns.Count;
            return extraCount > 1;
        }

        private void ClearViewerPictures()
        {
            if (pdfViewerPanel == null) return;
            pdfViewerPanel.SuspendLayout();
            while (pdfViewerPanel.Controls.Count > 0)
            {
                var ctrl = pdfViewerPanel.Controls[0];
                pdfViewerPanel.Controls.RemoveAt(0);
                var pic = ctrl as PictureBox;
                if (pic != null) pic.Image = null;
                ctrl.Dispose();
            }
            pdfViewerPanel.ResumeLayout();
        }

        private void DisposePages()
        {
            ClearViewerPictures();
            foreach (var bmp in renderedPages)
                bmp.Dispose();
            renderedPages.Clear();
        }

        private void RefreshPreview()
        {
            try
            {
                bool landscape = IsLandscapeActive();

                DisposePages();

                int baseW = landscape ? 1169 : 827;
                int baseH = landscape ? 827 : 1169;
                var margin = new Rectangle(36, 36, baseW - 72, baseH - 72);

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
                    landscape ? "Khổ ngang (A4)" : "Khổ dọc (A4)",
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
            ClearViewerPictures();
            pdfViewerPanel.SuspendLayout();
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
                    Margin = new Padding(0, 0, 0, 18)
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

        private static void WritePdfFromPages(string filePath, List<Bitmap> pages)
        {
            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write))
            {
                var offsets = new List<long> { 0 };
                byte[] header = Encoding.ASCII.GetBytes("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
                fs.Write(header, 0, header.Length);

                int pageCount = pages.Count;
                var pageObjIds = new List<int>();
                for (int i = 0; i < pageCount; i++)
                    pageObjIds.Add(3 + i * 3);

                WritePdfObj(fs, offsets, 1, Encoding.ASCII.GetBytes("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n"));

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
                printDoc.DefaultPageSettings.Landscape = IsLandscapeActive();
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

        private string FormatDobForPrint(string raw)
        {
            string s = (raw ?? "").Trim();
            if (string.IsNullOrEmpty(s)) return "—";
            if (chkFullDob != null && chkFullDob.Checked)
                return s;
            var m = System.Text.RegularExpressions.Regex.Match(s, @"(\d{4})");
            return m.Success ? m.Groups[1].Value : s;
        }

        private bool DrawListPage(Graphics g, Rectangle margin, ref int currentRowIdx)
        {
            var cols = BuildColumns();

            using (var subFont = new Font("Times New Roman", baseFontPt, FontStyle.Italic, GraphicsUnit.Pixel))
            using (var headerFont = new Font("Times New Roman", baseFontPt, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var cellFont = new Font("Times New Roman", baseFontPt, FontStyle.Regular, GraphicsUnit.Pixel))
            using (var boldCellFont = new Font("Times New Roman", baseFontPt, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var headerFill = new SolidBrush(Color.FromArgb(243, 244, 246)))
            using (var borderPen = new Pen(Color.Black, 0.9f))
            using (var headerSf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            using (var centerSf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter })
            using (var wrapLeftSf = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center })
            {
                float y = margin.Top;
                string title = "DANH SÁCH KSK " + (txtDonVi.Text ?? "").Trim().ToUpper();
                float titlePx = baseFontPt + 2.0f; // Mặc định 16px khi nội dung 14px
                using (var sfTitle = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
                {
                    while (titlePx > 12.0f)
                    {
                        using (var testTf = new Font("Times New Roman", titlePx, FontStyle.Bold, GraphicsUnit.Pixel))
                        {
                            if (g.MeasureString(title, testTf, 2000, sfTitle).Width <= margin.Width - 10f)
                                break;
                        }
                        titlePx -= 0.5f;
                    }
                    using (var titleFont = new Font("Times New Roman", titlePx, FontStyle.Bold, GraphicsUnit.Pixel))
                    {
                        g.DrawString(title, titleFont, Brushes.Black, new RectangleF(margin.Left, y, margin.Width, 24), centerSf);
                    }
                }
                y += 24;

                string sub = string.Format("Ngày: {0}  |  Tổng số: {1} người", txtNgay.Text.Trim(), rows.Count);
                g.DrawString(sub, subFont, Brushes.Black, new RectangleF(margin.Left, y, margin.Width, 20), centerSf);
                y += 24;

                var minWidths = new float[cols.Count];
                var weights = new float[cols.Count];
                for (int i = 0; i < cols.Count; i++)
                {
                    string c = cols[i];
                    if (c == "STT") { minWidths[i] = 44f; weights[i] = 0.45f; }
                    else if (c == "ID") { minWidths[i] = 72f; weights[i] = 0.85f; }
                    else if (c == "Họ và tên") { minWidths[i] = 175f; weights[i] = 2.80f; }
                    else if (c == "Ngày sinh") { minWidths[i] = 92f; weights[i] = 1.05f; }
                    else if (c == "Năm sinh") { minWidths[i] = 66f; weights[i] = 0.75f; }
                    else if (c == "Giới") { minWidths[i] = 48f; weights[i] = 0.55f; }
                    else if (c == "CCCD") { minWidths[i] = 118f; weights[i] = 1.40f; }
                    else if (c == "Ghi chú") { minWidths[i] = 74f; weights[i] = 0.90f; }
                    else { minWidths[i] = 60f; weights[i] = 0.75f; }
                }

                float sumMin = 0;
                foreach (float mw in minWidths) sumMin += mw;
                float[] colWidths = new float[cols.Count];
                if (sumMin >= margin.Width)
                {
                    for (int i = 0; i < cols.Count; i++)
                        colWidths[i] = margin.Width * (minWidths[i] / sumMin);
                }
                else
                {
                    float extra = margin.Width - sumMin;
                    float totalW = 0;
                    foreach (float w in weights) totalW += w;
                    for (int i = 0; i < cols.Count; i++)
                        colWidths[i] = minWidths[i] + extra * (weights[i] / totalW);
                }

                float baseRowH = Math.Max(24f, baseFontPt * 1.25f + 8f);
                float headerH = Math.Max(34f, baseRowH + 12f);
                float x = margin.Left;
                for (int i = 0; i < cols.Count; i++)
                {
                    var rect = new RectangleF(x, y, colWidths[i], headerH);
                    g.FillRectangle(headerFill, rect);
                    g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);
                    var hRect = new RectangleF(rect.X + 2, rect.Y + 2, Math.Max(1, rect.Width - 4), Math.Max(1, rect.Height - 4));
                    g.SetClip(rect);
                    g.DrawString(cols[i], headerFont, Brushes.Black, hRect, headerSf);
                    g.ResetClip();
                    x += colWidths[i];
                }
                y += headerH;

                int nameColIdx = cols.IndexOf("Họ và tên");
                float nameColW = nameColIdx >= 0 ? Math.Max(40f, colWidths[nameColIdx] - 8f) : 180f;

                while (currentRowIdx < rows.Count)
                {
                    var item = rows[currentRowIdx];
                    string fullName = string.IsNullOrEmpty(item.HoTen) ? "—" : item.HoTen.ToUpper();
                    SizeF nameSz = g.MeasureString(fullName, boldCellFont, (int)nameColW, wrapLeftSf);
                    float thisRowH = Math.Max(baseRowH, nameSz.Height * 1.25f + 6f);

                    if (y + thisRowH > margin.Bottom)
                        return true;

                    x = margin.Left;
                    for (int i = 0; i < cols.Count; i++)
                    {
                        var rect = new RectangleF(x, y, colWidths[i], thisRowH);
                        g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);

                        string val = "";
                        Font f = cellFont;
                        StringFormat sf = centerSf;
                        var textRect = new RectangleF(rect.X + 4, rect.Y + 2, Math.Max(1, rect.Width - 8), Math.Max(1, rect.Height - 4));

                        string colName = cols[i];
                        if (colName == "STT") { val = (currentRowIdx + 1).ToString(); }
                        else if (colName == "ID") { val = string.IsNullOrEmpty(item.MaId) ? "—" : item.MaId; f = boldCellFont; }
                        else if (colName == "Họ và tên")
                        {
                            val = fullName;
                            f = boldCellFont;
                            sf = wrapLeftSf;
                        }
                        else if (colName == "Ngày sinh" || colName == "Năm sinh") { val = FormatDobForPrint(item.NamSinh); }
                        else if (colName == "Giới") { val = string.IsNullOrEmpty(item.GioiTinh) ? "—" : item.GioiTinh; }
                        else if (colName == "CCCD") { val = string.IsNullOrEmpty(item.SoCccd) ? "—" : item.SoCccd; }
                        else if (colName == "Ghi chú")
                        {
                            val = item.GhiChu;
                            sf = wrapLeftSf;
                        }

                        g.SetClip(rect);
                        g.DrawString(val, f, Brushes.Black, textRect, sf);
                        g.ResetClip();
                        x += colWidths[i];
                    }
                    y += thisRowH;
                    currentRowIdx++;
                }

                return false;
            }
        }
    }
}
