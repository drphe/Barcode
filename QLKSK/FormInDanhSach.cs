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
            public string UnitCode { get; set; }
            public string UnitName { get; set; }
        }

        private class UnitGroup
        {
            public int Index { get; set; }
            public string UnitCode { get; set; }
            public string UnitName { get; set; }
            public List<RowItem> Rows { get; set; }
            public List<string> ExtraCols { get; set; }
        }

        private class EditHitBox
        {
            public RectangleF Rect { get; set; }
            public UnitGroup Group { get; set; }
        }

        private readonly List<RowItem> rows = new List<RowItem>();
        private readonly List<UnitGroup> groups = new List<UnitGroup>();
        private readonly List<string> customColumns = new List<string>();
        private readonly List<Bitmap> renderedPages = new List<Bitmap>();
        private readonly List<List<EditHitBox>> pageHitBoxes = new List<List<EditHitBox>>();
        private string defaultUnitName = "ĐƠN VỊ KHÁM SỨC KHỎE";

        private TextBox txtDonVi;
        private TextBox txtNgay;
        private Label lblSoLuong;
        private Label lblOrientation;
        private Label lblFontSize;

        private CheckBox chkFullDob;
        private CheckBox chkHIV;
        private CheckBox chkHbSAg;
        private CheckBox chkHCV;
        private CheckBox chkABO;
        private CheckBox chkRh;
        private CheckBox chkHbA1C;
        private CheckBox chkMienDich;
        private CheckBox chkGhiChu;

        private TextBox txtCustomCol;
        private FlowLayoutPanel flpCustomCols;
        private Panel pdfViewerPanel;
        private Button btnPageFirst;
        private Button btnPagePrev;
        private Button btnPageNext;
        private Button btnPageLast;
        private Label lblPageInfo;
        private int currentPageIndex = 0;

        private double previewZoom = 0.90;
        private float baseFontPt = 14.0f;
        private bool? manualLandscape = null;

        private PrintDocument printDoc;
        private int printGroupIdx = 0;
        private int printRowIdx = 0;
        private bool printFirstPage = true;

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
            var groupMap = new Dictionary<string, UnitGroup>(StringComparer.OrdinalIgnoreCase);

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

                if (string.IsNullOrWhiteSpace(maId) && string.IsNullOrWhiteSpace(hoTen)) continue;

                string code3 = (maId.Length >= 3 && char.IsDigit(maId[0]) && char.IsDigit(maId[1]) && char.IsDigit(maId[2]))
                    ? maId.Substring(0, 3) : "";
                if (string.IsNullOrEmpty(unit) && !string.IsNullOrEmpty(code3))
                {
                    string lookedUp = DatabaseHelper.GetUnitNameByCode(code3);
                    if (!string.IsNullOrEmpty(lookedUp)) unit = lookedUp;
                }
                if (string.IsNullOrEmpty(unit)) unit = "ĐƠN VỊ KHÁM SỨC KHỎE";

                if (defaultUnitName == "ĐƠN VỊ KHÁM SỨC KHỎE" && unit != "ĐƠN VỊ KHÁM SỨC KHỎE")
                    defaultUnitName = unit;

                var item = new RowItem
                {
                    MaId = maId,
                    HoTen = hoTen,
                    NamSinh = namSinh,
                    GioiTinh = gioi,
                    SoCccd = cccd,
                    GhiChu = ghiChu,
                    UnitCode = code3,
                    UnitName = unit
                };
                rows.Add(item);

                string key = code3 + "|" + unit.Trim().ToUpper();
                UnitGroup grp;
                if (!groupMap.TryGetValue(key, out grp))
                {
                    grp = new UnitGroup
                    {
                        Index = groups.Count + 1,
                        UnitCode = code3,
                        UnitName = unit.Trim(),
                        Rows = new List<RowItem>(),
                        ExtraCols = new List<string> { "Ghi chú" }
                    };
                    groupMap[key] = grp;
                    groups.Add(grp);
                }
                grp.Rows.Add(item);
            }
        }

        private void BuildUI()
        {
            this.Text = "Xem trước & In danh sách KSK";
            var wa = Screen.PrimaryScreen.WorkingArea;
            this.Size = new Size(Math.Min(1180, wa.Width - 20), Math.Min(760, wa.Height - 20));
            this.StartPosition = FormStartPosition.CenterScreen;
            this.WindowState = FormWindowState.Maximized;
            this.BackColor = SystemColors.Control;
            this.Font = new Font("Times New Roman", 11.5f);

            var topContainer = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(8, 6, 8, 6),
                AutoScroll = false
            };

            Func<FlowLayoutPanel> makeRow = () => new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                Margin = new Padding(0, 2, 0, 2)
            };

            // Hàng 1: Đơn vị, Ngày, Số lượng, A-/A+, Xoay trang, Xuất PDF, In, Đóng
            var row1 = makeRow();
            row1.Controls.Add(new Label { Text = "Đơn vị:", AutoSize = true, Margin = new Padding(0, 6, 4, 0) });
            txtDonVi = new TextBox { Width = 200, Text = defaultUnitName, Margin = new Padding(0, 2, 10, 2) };
            txtDonVi.TextChanged += (s, e) => RefreshPreview();
            row1.Controls.Add(txtDonVi);

            row1.Controls.Add(new Label { Text = "Ngày:", AutoSize = true, Margin = new Padding(0, 6, 4, 0) });
            txtNgay = new TextBox { Width = 96, Text = DateTime.Now.ToString("dd/MM/yyyy"), Margin = new Padding(0, 2, 10, 2) };
            txtNgay.TextChanged += (s, e) => RefreshPreview();
            row1.Controls.Add(txtNgay);

            lblSoLuong = new Label
            {
                Text = rows.Count + " người",
                AutoSize = true,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                Margin = new Padding(0, 6, 10, 0)
            };
            row1.Controls.Add(lblSoLuong);

            var btnFontMinus = new Button { Text = "A-", Size = new Size(36, 30), UseVisualStyleBackColor = true, Margin = new Padding(0, 1, 2, 1) };
            btnFontMinus.Click += (s, e) => { baseFontPt = Math.Max(10.0f, baseFontPt - 1.0f); lblFontSize.Text = baseFontPt.ToString("0.#") + "px"; RefreshPreview(); };
            lblFontSize = new Label { Text = "14px", Size = new Size(44, 24), TextAlign = ContentAlignment.MiddleCenter, Margin = new Padding(0, 4, 2, 0) };
            var btnFontPlus = new Button { Text = "A+", Size = new Size(36, 30), UseVisualStyleBackColor = true, Margin = new Padding(0, 1, 10, 1) };
            btnFontPlus.Click += (s, e) => { baseFontPt = Math.Min(20.0f, baseFontPt + 1.0f); lblFontSize.Text = baseFontPt.ToString("0.#") + "px"; RefreshPreview(); };
            row1.Controls.Add(btnFontMinus);
            row1.Controls.Add(lblFontSize);
            row1.Controls.Add(btnFontPlus);

            var btnRotate = new Button { Text = "Xoay dọc/ngang", Size = new Size(124, 30), UseVisualStyleBackColor = true, Margin = new Padding(0, 1, 8, 1) };
            btnRotate.Click += (s, e) => { manualLandscape = !IsLandscapeActive(); RefreshPreview(); };
            row1.Controls.Add(btnRotate);

            var btnExportPdf = new Button
            {
                Text = "Xuất PDF",
                Size = new Size(96, 30),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true,
                Margin = new Padding(0, 1, 6, 1)
            };
            btnExportPdf.Click += BtnExportPdf_Click;
            row1.Controls.Add(btnExportPdf);

            var btnPrint = new Button
            {
                Text = "In danh sách",
                Size = new Size(112, 30),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true,
                Margin = new Padding(0, 1, 6, 1)
            };
            btnPrint.Click += BtnPrint_Click;
            row1.Controls.Add(btnPrint);

            var btnClose = new Button
            {
                Text = "Đóng",
                Size = new Size(76, 30),
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                UseVisualStyleBackColor = true,
                Margin = new Padding(0, 1, 0, 1)
            };
            btnClose.Click += (s, e) => this.Close();
            row1.Controls.Add(btnClose);

            // Hàng 2: Chọn thêm cột + Ngày sinh đầy đủ + Khổ giấy + Zoom
            var row2 = makeRow();
            row2.Controls.Add(new Label { Text = "Thêm cột:", AutoSize = true, Font = new Font("Times New Roman", 11.5f, FontStyle.Bold), Margin = new Padding(0, 6, 6, 0) });
            chkHIV = AddCheck("HIV", 0, false, row2);
            chkHbSAg = AddCheck("HBsAg", 0, false, row2);
            chkHCV = AddCheck("HCV", 0, false, row2);
            chkABO = AddCheck("ABO", 0, false, row2);
            chkRh = AddCheck("Rh", 0, false, row2);
            chkHbA1C = AddCheck("HbA1C", 0, false, row2);
            chkMienDich = AddCheck("Miễn dịch", 0, false, row2);
            chkGhiChu = AddCheck("Ghi chú", 0, true, row2);
            chkFullDob = AddCheck("Ngày sinh đầy đủ", 0, false, row2);

            lblOrientation = new Label
            {
                Text = "Khổ dọc",
                AutoSize = true,
                ForeColor = Color.DarkBlue,
                Margin = new Padding(6, 6, 10, 0)
            };
            row2.Controls.Add(lblOrientation);

            var btnZoomIn = new Button { Text = "Phóng to", Size = new Size(90, 28), UseVisualStyleBackColor = true, Margin = new Padding(0, 2, 6, 2) };
            btnZoomIn.Click += (s, e) => { previewZoom = Math.Min(1.5, previewZoom + 0.15); RebuildViewerPictures(); };
            var btnZoomOut = new Button { Text = "Thu nhỏ", Size = new Size(90, 28), UseVisualStyleBackColor = true, Margin = new Padding(0, 2, 0, 2) };
            btnZoomOut.Click += (s, e) => { previewZoom = Math.Max(0.45, previewZoom - 0.15); RebuildViewerPictures(); };
            row2.Controls.Add(btnZoomIn);
            row2.Controls.Add(btnZoomOut);

            // Hàng 3: Thêm cột tùy chỉnh
            var row3 = makeRow();
            row3.Controls.Add(new Label { Text = "Cột khác:", AutoSize = true, Font = new Font("Times New Roman", 11.5f, FontStyle.Bold), Margin = new Padding(0, 6, 6, 0) });
            txtCustomCol = new TextBox { Width = 180, Margin = new Padding(0, 2, 6, 2) };
            txtCustomCol.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    AddCustomColumn();
                }
            };
            row3.Controls.Add(txtCustomCol);

            var btnAddCol = new Button { Text = "Thêm cột", Size = new Size(92, 28), UseVisualStyleBackColor = true, Margin = new Padding(0, 1, 8, 1) };
            btnAddCol.Click += (s, e) => AddCustomColumn();
            row3.Controls.Add(btnAddCol);

            flpCustomCols = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                Margin = new Padding(0)
            };
            row3.Controls.Add(flpCustomCols);

            topContainer.Controls.Add(row1);
            topContainer.Controls.Add(row2);
            topContainer.Controls.Add(row3);

            Action syncWrapWidth = () =>
            {
                int w = Math.Max(320, this.ClientSize.Width - 24);
                row1.MaximumSize = new Size(w, 0);
                row2.MaximumSize = new Size(w, 0);
                row3.MaximumSize = new Size(w, 0);
            };
            this.SizeChanged += (s, e) => syncWrapWidth();
            this.Shown += (s, e) => syncWrapWidth();

            printDoc = new PrintDocument();
            printDoc.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
            printDoc.OriginAtMargins = false;
            printDoc.BeginPrint += (s, e) => { printGroupIdx = 0; printRowIdx = 0; printFirstPage = true; };
            printDoc.PrintPage += PrintDoc_PrintPage;

            pdfViewerPanel = new Panel
            {
                Dock = DockStyle.Fill,
                AutoScroll = true,
                BackColor = Color.FromArgb(226, 232, 240),
                Padding = new Padding(18)
            };
            pdfViewerPanel.SizeChanged += (s, e) => CenterCurrentPagePicture();

            // Thanh chuyển trang chuyên nghiệp ở dưới cùng
            var bottomBar = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 46,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = SystemColors.Control
            };
            var navFlow = new FlowLayoutPanel
            {
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false
            };
            btnPageFirst = new Button { Text = "|<< Đầu", Size = new Size(84, 30), UseVisualStyleBackColor = true, Margin = new Padding(4, 6, 4, 6) };
            btnPagePrev = new Button { Text = "< Trước", Size = new Size(84, 30), UseVisualStyleBackColor = true, Margin = new Padding(4, 6, 8, 6) };
            lblPageInfo = new Label
            {
                Text = "Trang 1 / 1",
                AutoSize = false,
                Size = new Size(120, 30),
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Times New Roman", 11.5f, FontStyle.Bold),
                Margin = new Padding(4, 6, 4, 6)
            };
            btnPageNext = new Button { Text = "Sau >", Size = new Size(84, 30), UseVisualStyleBackColor = true, Margin = new Padding(8, 6, 4, 6) };
            btnPageLast = new Button { Text = "Cuối >>|", Size = new Size(84, 30), UseVisualStyleBackColor = true, Margin = new Padding(4, 6, 4, 6) };

            btnPageFirst.Click += (s, e) => GoToPage(0);
            btnPagePrev.Click += (s, e) => GoToPage(currentPageIndex - 1);
            btnPageNext.Click += (s, e) => GoToPage(currentPageIndex + 1);
            btnPageLast.Click += (s, e) => GoToPage(renderedPages.Count - 1);

            navFlow.Controls.Add(btnPageFirst);
            navFlow.Controls.Add(btnPagePrev);
            navFlow.Controls.Add(lblPageInfo);
            navFlow.Controls.Add(btnPageNext);
            navFlow.Controls.Add(btnPageLast);
            bottomBar.Controls.Add(navFlow);
            bottomBar.SizeChanged += (s, e) =>
            {
                navFlow.Location = new Point(Math.Max(8, (bottomBar.ClientSize.Width - navFlow.Width) / 2), 2);
            };

            this.Controls.Add(pdfViewerPanel);
            this.Controls.Add(bottomBar);
            this.Controls.Add(topContainer);
            UIHelper.ApplyFormStyle(this);
        }

        private List<string> GetGlobalExtraCols()
        {
            var extras = new List<string>();
            if (chkHIV != null && chkHIV.Checked) extras.Add("HIV");
            if (chkHbSAg != null && chkHbSAg.Checked) extras.Add("HBsAg");
            if (chkHCV != null && chkHCV.Checked) extras.Add("HCV");
            if (chkABO != null && chkABO.Checked) extras.Add("ABO");
            if (chkRh != null && chkRh.Checked) extras.Add("Rh");
            if (chkHbA1C != null && chkHbA1C.Checked) extras.Add("HbA1C");
            if (chkMienDich != null && chkMienDich.Checked) extras.Add("Miễn dịch");
            foreach (string c in customColumns)
                extras.Add(c);
            if (chkGhiChu != null && chkGhiChu.Checked) extras.Add("Ghi chú");
            return extras;
        }

        private void ApplyGlobalExtraColsToAllGroups()
        {
            var extras = GetGlobalExtraCols();
            foreach (var g in groups)
                g.ExtraCols = new List<string>(extras);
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
            ApplyGlobalExtraColsToAllGroups();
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
                    ApplyGlobalExtraColsToAllGroups();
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
                AutoSize = true,
                Margin = new Padding(0, 5, 10, 2)
            };
            cb.CheckedChanged += (s, e) =>
            {
                ApplyGlobalExtraColsToAllGroups();
                manualLandscape = null;
                RefreshPreview();
            };
            parent.Controls.Add(cb);
            return cb;
        }

        private List<string> BuildColumnsForGroup(UnitGroup grp)
        {
            string dobTitle = chkFullDob != null && chkFullDob.Checked ? "Ngày sinh" : "Năm sinh";
            var cols = new List<string> { "STT", "ID", "Họ và tên", dobTitle, "Giới", "CCCD" };
            if (grp != null && grp.ExtraCols != null)
            {
                foreach (string c in grp.ExtraCols)
                    cols.Add(c);
            }
            return cols;
        }

        private bool IsLandscapeActive()
        {
            if (manualLandscape.HasValue) return manualLandscape.Value;
            int maxExtra = 0;
            foreach (var g in groups)
            {
                int cnt = 0;
                if (g.ExtraCols != null)
                {
                    foreach (string c in g.ExtraCols)
                        if (c != "Ghi chú") cnt++;
                }
                if (cnt > maxExtra) maxExtra = cnt;
            }
            return maxExtra > 1;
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
                pageHitBoxes.Clear();

                int baseW = landscape ? 1169 : 827;
                int baseH = landscape ? 827 : 1169;
                var margin = new Rectangle(36, 36, baseW - 72, baseH - 72);

                int gIdx = 0;
                int rIdx = 0;
                bool firstPage = true;
                int safety = 0;
                do
                {
                    var bmp = new Bitmap(baseW * 2, baseH * 2);
                    bmp.SetResolution(192f, 192f);
                    var hitBoxes = new List<EditHitBox>();
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        g.Clear(Color.White);
                        g.ScaleTransform(2f, 2f);
                        bool hasMore = DrawPagesMultiGroup(g, margin, ref gIdx, ref rIdx, ref firstPage, hitBoxes);
                        renderedPages.Add(bmp);
                        pageHitBoxes.Add(hitBoxes);
                        if (!hasMore) break;
                    }
                    safety++;
                } while (gIdx < groups.Count && safety < 200);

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

        private void GoToPage(int idx)
        {
            if (renderedPages.Count == 0) return;
            currentPageIndex = Math.Max(0, Math.Min(renderedPages.Count - 1, idx));
            RebuildViewerPictures();
        }

        private void CenterCurrentPagePicture()
        {
            if (pdfViewerPanel == null || pdfViewerPanel.Controls.Count == 0) return;
            var pic = pdfViewerPanel.Controls[0];
            int x = Math.Max(18, (pdfViewerPanel.ClientSize.Width - pic.Width) / 2);
            pic.Location = new Point(x, 18);
        }

        private void RebuildViewerPictures()
        {
            ClearViewerPictures();
            if (renderedPages.Count == 0)
            {
                if (lblPageInfo != null) lblPageInfo.Text = "Trang 0 / 0";
                if (btnPageFirst != null) btnPageFirst.Enabled = false;
                if (btnPagePrev != null) btnPagePrev.Enabled = false;
                if (btnPageNext != null) btnPageNext.Enabled = false;
                if (btnPageLast != null) btnPageLast.Enabled = false;
                return;
            }

            if (currentPageIndex >= renderedPages.Count) currentPageIndex = renderedPages.Count - 1;
            if (currentPageIndex < 0) currentPageIndex = 0;

            int pageIndex = currentPageIndex;
            var bmp = renderedPages[pageIndex];
            int dispW = (int)(bmp.Width / 2.0 * previewZoom);
            int dispH = (int)(bmp.Height / 2.0 * previewZoom);

            pdfViewerPanel.SuspendLayout();
            var pic = new PictureBox
            {
                Image = bmp,
                SizeMode = PictureBoxSizeMode.Zoom,
                Size = new Size(dispW, dispH),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };
            pic.MouseMove += (s, ev) =>
            {
                var hit = FindEditHitBox(pageIndex, ev.Location);
                pic.Cursor = hit != null ? Cursors.Hand : Cursors.Default;
            };
            pic.MouseClick += (s, ev) =>
            {
                var hit = FindEditHitBox(pageIndex, ev.Location);
                if (hit != null) OpenEditGroupColumnsDialog(hit.Group);
            };
            pdfViewerPanel.Controls.Add(pic);
            CenterCurrentPagePicture();
            pdfViewerPanel.ResumeLayout();

            if (lblPageInfo != null)
                lblPageInfo.Text = string.Format("Trang {0} / {1}", pageIndex + 1, renderedPages.Count);
            if (btnPageFirst != null) btnPageFirst.Enabled = pageIndex > 0;
            if (btnPagePrev != null) btnPagePrev.Enabled = pageIndex > 0;
            if (btnPageNext != null) btnPageNext.Enabled = pageIndex < renderedPages.Count - 1;
            if (btnPageLast != null) btnPageLast.Enabled = pageIndex < renderedPages.Count - 1;
        }

        private EditHitBox FindEditHitBox(int pageIndex, Point mousePt)
        {
            if (pageIndex < 0 || pageIndex >= pageHitBoxes.Count) return null;
            float logicalX = (float)(mousePt.X / previewZoom);
            float logicalY = (float)(mousePt.Y / previewZoom);
            foreach (var hb in pageHitBoxes[pageIndex])
            {
                if (hb.Rect.Contains(logicalX, logicalY)) return hb;
            }
            return null;
        }

        private void OpenEditGroupColumnsDialog(UnitGroup grp)
        {
            if (grp == null) return;
            var allChoices = new List<string> { "HIV", "HBsAg", "HCV", "ABO", "Rh", "HbA1C", "Miễn dịch" };
            foreach (string c in customColumns)
                if (!allChoices.Contains(c)) allChoices.Add(c);
            allChoices.Add("Ghi chú");

            using (var dlg = new Form
            {
                Text = "Sửa cột - " + grp.UnitName,
                Size = new Size(440, 340),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = SystemColors.Control,
                Font = new Font("Times New Roman", 11.5f)
            })
            {
                dlg.Controls.Add(new Label
                {
                    Text = string.Format("Đơn vị: [{0}] {1}", grp.UnitCode, grp.UnitName),
                    Location = new Point(16, 14),
                    Size = new Size(400, 26),
                    Font = new Font("Times New Roman", 12f, FontStyle.Bold)
                });

                var clb = new CheckedListBox
                {
                    Location = new Point(16, 46),
                    Size = new Size(392, 195),
                    CheckOnClick = true,
                    Font = new Font("Times New Roman", 11.5f)
                };
                foreach (string col in allChoices)
                {
                    bool isChecked = grp.ExtraCols != null && grp.ExtraCols.Contains(col);
                    clb.Items.Add(col, isChecked);
                }
                dlg.Controls.Add(clb);

                var btnThis = new Button { Text = "Áp dụng bảng này", Location = new Point(16, 254), Size = new Size(145, 34), UseVisualStyleBackColor = true };
                btnThis.Click += (s, e) =>
                {
                    var chosen = new List<string>();
                    foreach (object item in clb.CheckedItems) chosen.Add(item.ToString());
                    grp.ExtraCols = chosen;
                    manualLandscape = null;
                    dlg.Close();
                    RefreshPreview();
                };

                var btnAll = new Button { Text = "Áp dụng tất cả bảng", Location = new Point(168, 254), Size = new Size(155, 34), UseVisualStyleBackColor = true };
                btnAll.Click += (s, e) =>
                {
                    var chosen = new List<string>();
                    foreach (object item in clb.CheckedItems) chosen.Add(item.ToString());
                    foreach (var g in groups) g.ExtraCols = new List<string>(chosen);
                    manualLandscape = null;
                    dlg.Close();
                    RefreshPreview();
                };

                var btnCancel = new Button { Text = "Đóng", Location = new Point(330, 254), Size = new Size(78, 34), UseVisualStyleBackColor = true };
                btnCancel.Click += (s, e) => dlg.Close();

                dlg.Controls.Add(btnThis);
                dlg.Controls.Add(btnAll);
                dlg.Controls.Add(btnCancel);
                UIHelper.ApplyFormStyle(dlg);
                dlg.ShowDialog(this);
            }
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
                    var cleanPages = RenderCleanPagesForPdf();
                    try
                    {
                        WritePdfFromPages(sfd.FileName, cleanPages);
                    }
                    finally
                    {
                        foreach (var b in cleanPages) b.Dispose();
                    }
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

                    double dpiX = bmp.HorizontalResolution > 10 ? bmp.HorizontalResolution : 288.0;
                    double dpiY = bmp.VerticalResolution > 10 ? bmp.VerticalResolution : 288.0;
                    double ptW = bmp.Width * 72.0 / dpiX;
                    double ptH = bmp.Height * 72.0 / dpiY;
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
                        ImageCodecInfo jpgCodec = null;
                        foreach (var c in ImageCodecInfo.GetImageEncoders())
                        {
                            if (c.FormatID == ImageFormat.Jpeg.Guid) { jpgCodec = c; break; }
                        }
                        if (jpgCodec != null)
                        {
                            using (var ep = new EncoderParameters(1))
                            {
                                ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 100L);
                                bmp.Save(msJpg, jpgCodec, ep);
                            }
                        }
                        else
                        {
                            bmp.Save(msJpg, ImageFormat.Jpeg);
                        }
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
                printDoc.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
                printDoc.OriginAtMargins = false;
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
            var pb = e.PageBounds;
            int m = 36;
            var compactMargin = new Rectangle(pb.Left + m, pb.Top + m, Math.Max(100, pb.Width - m * 2), Math.Max(100, pb.Height - m * 2));
            e.HasMorePages = DrawPagesMultiGroup(e.Graphics, compactMargin, ref printGroupIdx, ref printRowIdx, ref printFirstPage, null);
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

        private List<Bitmap> RenderCleanPagesForPdf()
        {
            var list = new List<Bitmap>();
            bool landscape = IsLandscapeActive();
            int baseW = landscape ? 1169 : 827;
            int baseH = landscape ? 827 : 1169;
            var margin = new Rectangle(36, 36, baseW - 72, baseH - 72);
            int gIdx = 0, rIdx = 0;
            bool firstPage = true;
            int safety = 0;
            const int pdfScale = 3;
            do
            {
                var bmp = new Bitmap(baseW * pdfScale, baseH * pdfScale);
                bmp.SetResolution(96f * pdfScale, 96f * pdfScale);
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                    g.Clear(Color.White);
                    g.ScaleTransform(pdfScale, pdfScale);
                    bool hasMore = DrawPagesMultiGroup(g, margin, ref gIdx, ref rIdx, ref firstPage, null);
                    list.Add(bmp);
                    if (!hasMore) break;
                }
                safety++;
            } while (gIdx < groups.Count && safety < 200);
            return list;
        }

        private bool DrawPagesMultiGroup(Graphics g, Rectangle margin, ref int groupIdx, ref int rowIdx, ref bool isFirstPage, List<EditHitBox> hitBoxes)
        {
            bool multiGroup = groups.Count > 1;

            using (var subFont = new Font("Times New Roman", baseFontPt, FontStyle.Italic, GraphicsUnit.Pixel))
            using (var headerFont = new Font("Times New Roman", baseFontPt, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var cellFont = new Font("Times New Roman", baseFontPt, FontStyle.Regular, GraphicsUnit.Pixel))
            using (var boldCellFont = new Font("Times New Roman", baseFontPt, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var grpTitleFont = new Font("Times New Roman", baseFontPt + 1.5f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var btnFont = new Font("Times New Roman", 12f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var headerFill = new SolidBrush(Color.FromArgb(243, 244, 246)))
            using (var btnFill = new SolidBrush(Color.FromArgb(254, 243, 199)))
            using (var btnBorder = new Pen(Color.FromArgb(217, 119, 6), 1f))
            using (var btnBrush = new SolidBrush(Color.FromArgb(180, 83, 9)))
            using (var borderPen = new Pen(Color.Black, 0.9f))
            using (var headerSf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            using (var centerSf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter })
            using (var leftSf = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter })
            using (var wrapLeftSf = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center })
            {
                float y = margin.Top;

                if (isFirstPage)
                {
                    string mainTitle = multiGroup
                        ? "DANH SÁCH KHÁM SỨC KHỎE"
                        : ("DANH SÁCH KSK " + (txtDonVi.Text ?? "").Trim().ToUpper());
                    float titlePx = baseFontPt + 2.0f;
                    using (var sfTitle = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
                    {
                        while (titlePx > 12.0f)
                        {
                            using (var testTf = new Font("Times New Roman", titlePx, FontStyle.Bold, GraphicsUnit.Pixel))
                            {
                                if (g.MeasureString(mainTitle, testTf, 2000, sfTitle).Width <= margin.Width - 10f)
                                    break;
                            }
                            titlePx -= 0.5f;
                        }
                        using (var titleFont = new Font("Times New Roman", titlePx, FontStyle.Bold, GraphicsUnit.Pixel))
                        {
                            g.DrawString(mainTitle, titleFont, Brushes.Black, new RectangleF(margin.Left, y, margin.Width, 24), centerSf);
                        }
                    }
                    y += 24;

                    string sub = multiGroup
                        ? string.Format("Ngày: {0}  |  Tổng số: {1} người  |  {2} đơn vị", txtNgay.Text.Trim(), rows.Count, groups.Count)
                        : string.Format("Ngày: {0}  |  Tổng số: {1} người", txtNgay.Text.Trim(), rows.Count);
                    g.DrawString(sub, subFont, Brushes.Black, new RectangleF(margin.Left, y, margin.Width, 20), centerSf);
                    y += 24;
                    isFirstPage = false;
                }

                if (groups.Count == 0) return false;

                while (groupIdx < groups.Count)
                {
                    var grp = groups[groupIdx];
                    var cols = BuildColumnsForGroup(grp);

                    float baseRowH = Math.Max(24f, baseFontPt * 1.25f + 8f);
                    float headerH = Math.Max(34f, baseRowH + 12f);

                    if (multiGroup && rowIdx == 0)
                    {
                        if (y + 30 + headerH + baseRowH > margin.Bottom)
                            return true;

                        string gTitle = string.IsNullOrEmpty(grp.UnitCode)
                            ? string.Format("{0}. {1}", grp.Index, grp.UnitName.ToUpper())
                            : string.Format("{0}. [{1}] {2}", grp.Index, grp.UnitCode, grp.UnitName.ToUpper());

                        float btnW = hitBoxes != null ? 84f : 0f;
                        g.DrawString(gTitle, grpTitleFont, Brushes.Black,
                            new RectangleF(margin.Left, y, margin.Width - btnW - 8f, 26), leftSf);

                        if (hitBoxes != null)
                        {
                            var btnRect = new RectangleF(margin.Right - btnW, y + 1f, btnW, 24f);
                            g.FillRectangle(btnFill, btnRect);
                            g.DrawRectangle(btnBorder, btnRect.X, btnRect.Y, btnRect.Width, btnRect.Height);
                            g.DrawString("Sửa cột", btnFont, btnBrush, btnRect, centerSf);
                            hitBoxes.Add(new EditHitBox { Rect = btnRect, Group = grp });
                        }
                        y += 28;
                    }
                    else if (y + headerH + baseRowH > margin.Bottom)
                    {
                        return true;
                    }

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
                        else { minWidths[i] = 56f; weights[i] = 0.70f; }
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

                    while (rowIdx < grp.Rows.Count)
                    {
                        var item = grp.Rows[rowIdx];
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
                            if (colName == "STT") { val = (rowIdx + 1).ToString(); }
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
                        rowIdx++;
                    }

                    groupIdx++;
                    rowIdx = 0;
                    if (multiGroup && groupIdx < groups.Count)
                        y += 16;
                }

                return false;
            }
        }
    }
}
