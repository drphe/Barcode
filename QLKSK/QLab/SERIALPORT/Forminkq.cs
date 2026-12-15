using System;
using System.Data;
using System.Drawing;
using System.Drawing.Printing;
using System.Windows.Forms;

namespace SERIALPORT
{
    public class Forminkq : Form
    {
        public DataTable dtinkq;
        public DataTable tbthongtin;
        public string hoten;
        public string id;
        public string ns;
        public string gioi;
        public string dc;
        public string dv;
        public string cccd;
        public string duyet;
        public string chandoan;
        public string bacsi;

        public DataTable dbRP { get; set; }
        public DataTable ketquaRP { get; set; }

        private PrintPreviewControl previewControl;
        private PrintDocument printDoc;
        private int currentRowIndex;

        public Forminkq()
        {
            BuildUI();
        }

        private void BuildUI()
        {
            this.Text = "Xem trước & In kết quả xét nghiệm - QLab Pro";
            this.Size = new Size(920, 740);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Times New Roman", 11f);

            var topBar = new Panel { Dock = DockStyle.Top, Height = 46, BackColor = Color.FromArgb(241, 245, 249) };
            var btnPrint = new Button
            {
                Text = "In kết quả",
                Location = new Point(12, 8),
                Size = new Size(120, 30),
                BackColor = Color.FromArgb(37, 99, 235),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Times New Roman", 11f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnPrint.Click += (s, e) => InNhanh();

            var btnPageSetup = new Button
            {
                Text = "Chọn máy in...",
                Location = new Point(140, 8),
                Size = new Size(125, 30),
                UseVisualStyleBackColor = true,
                Cursor = Cursors.Hand
            };
            btnPageSetup.Click += (s, e) =>
            {
                using (var dlg = new PrintDialog { Document = printDoc })
                {
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        printDoc.PrinterSettings = dlg.PrinterSettings;
                        currentRowIndex = 0;
                        previewControl.InvalidatePreview();
                    }
                }
            };

            var btnClose = new Button
            {
                Text = "Đóng",
                Location = new Point(273, 8),
                Size = new Size(85, 30),
                UseVisualStyleBackColor = true,
                Cursor = Cursors.Hand
            };
            btnClose.Click += (s, e) => this.Close();

            topBar.Controls.Add(btnPrint);
            topBar.Controls.Add(btnPageSetup);
            topBar.Controls.Add(btnClose);
            this.Controls.Add(topBar);

            printDoc = new PrintDocument();
            printDoc.DefaultPageSettings.Margins = new Margins(36, 36, 36, 36);
            printDoc.OriginAtMargins = false;
            printDoc.BeginPrint += (s, e) => { currentRowIndex = 0; };
            printDoc.PrintPage += PrintDoc_PrintPage;

            previewControl = new PrintPreviewControl
            {
                Dock = DockStyle.Fill,
                Document = printDoc,
                Zoom = 1.0,
                UseAntiAlias = true
            };
            this.Controls.Add(previewControl);
            previewControl.BringToFront();
        }

        public void InNhanh()
        {
            try
            {
                currentRowIndex = 0;
                printDoc.Print();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Lỗi in kết quả: " + ex.Message, "Lỗi in", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void PrintDoc_PrintPage(object sender, PrintPageEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle b = e.PageBounds;
            int left = b.Left + 40;
            int right = b.Right - 40;
            int width = right - left;
            int y = b.Top + 36;

            using (var fHosp = new Font("Times New Roman", 11f, FontStyle.Bold))
            using (var fTitle = new Font("Times New Roman", 15f, FontStyle.Bold))
            using (var fBold = new Font("Times New Roman", 10.5f, FontStyle.Bold))
            using (var fReg = new Font("Times New Roman", 10.5f, FontStyle.Regular))
            using (var fSmall = new Font("Times New Roman", 9.5f, FontStyle.Italic))
            using (var pen = new Pen(Color.Black, 0.8f))
            {
                if (currentRowIndex == 0)
                {
                    g.DrawString("VIỆN Y HỌC HẢI QUÂN", fHosp, Brushes.Black, left, y);
                    g.DrawString("Mã XN: " + (id ?? ""), fBold, Brushes.Black, right - 180, y);
                    y += 20;
                    g.DrawString("KHOA XÉT NGHIỆM - GIẢI PHẪU BỆNH LÝ", fReg, Brushes.Black, left, y);
                    y += 28;

                    var sfCenter = new StringFormat { Alignment = StringAlignment.Center };
                    g.DrawString("PHIẾU KẾT QUẢ XÉT NGHIỆM", fTitle, Brushes.DarkBlue, new RectangleF(left, y, width, 28), sfCenter);
                    y += 34;

                    g.DrawString("Họ và tên: " + (hoten ?? ""), fBold, Brushes.Black, left, y);
                    g.DrawString("Năm sinh: " + (ns ?? "") + "   Giới: " + (gioi ?? ""), fReg, Brushes.Black, left + 330, y);
                    y += 20;
                    g.DrawString("CCCD: " + (cccd ?? ""), fReg, Brushes.Black, left, y);
                    g.DrawString("Đơn vị: " + (dv ?? ""), fReg, Brushes.Black, left + 220, y);
                    y += 20;
                    g.DrawString("Địa chỉ: " + (dc ?? ""), fReg, Brushes.Black, left, y);
                    y += 20;
                    g.DrawString("Chẩn đoán: " + (chandoan ?? "") + "   |   Bác sĩ CĐ: " + (bacsi ?? ""), fReg, Brushes.Black, left, y);
                    y += 26;
                }

                DataTable dt = dtinkq;
                if (dt != null && dt.Columns.Count > 0)
                {
                    int colCount = Math.Min(dt.Columns.Count, 5);
                    int colW = width / colCount;
                    int hdrH = 26;
                    g.FillRectangle(Brushes.WhiteSmoke, left, y, width, hdrH);
                    g.DrawRectangle(pen, left, y, width, hdrH);
                    for (int c = 0; c < colCount; c++)
                    {
                        int cx = left + c * colW;
                        if (c > 0) g.DrawLine(pen, cx, y, cx, y + hdrH);
                        g.DrawString(dt.Columns[c].ColumnName, fBold, Brushes.Black, new RectangleF(cx + 4, y + 4, colW - 8, hdrH - 6));
                    }
                    y += hdrH;

                    int maxY = b.Bottom - 110;
                    while (currentRowIndex < dt.Rows.Count)
                    {
                        int rowH = 22;
                        if (y + rowH > maxY)
                        {
                            e.HasMorePages = true;
                            return;
                        }
                        DataRow r = dt.Rows[currentRowIndex];
                        g.DrawRectangle(pen, left, y, width, rowH);
                        for (int c = 0; c < colCount; c++)
                        {
                            int cx = left + c * colW;
                            if (c > 0) g.DrawLine(pen, cx, y, cx, y + rowH);
                            string val = r[c] != null ? r[c].ToString() : "";
                            g.DrawString(val, fReg, Brushes.Black, new RectangleF(cx + 4, y + 3, colW - 8, rowH - 4));
                        }
                        y += rowH;
                        currentRowIndex++;
                    }
                }

                y += 20;
                g.DrawString("Ngày in: " + DateTime.Now.ToString("dd/MM/yyyy HH:mm"), fSmall, Brushes.Black, left, y);
                g.DrawString("Người duyệt kết quả", fBold, Brushes.Black, right - 180, y);
                y += 45;
                g.DrawString(duyet ?? "", fBold, Brushes.Black, right - 180, y);
            }
            e.HasMorePages = false;
        }
    }
}
