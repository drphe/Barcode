using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class BarcodePrintItem
    {
        public string Code { get; set; }
        public string Title { get; set; }
        public string SubTitle { get; set; }
        public string AgeText { get; set; }
        public int TubeIndex { get; set; }
        public int TubeTotal { get; set; }
    }

    public static class BarcodeHelper
    {
        private static readonly string[] Code128Patterns = new string[]
        {
            "212222","222122","222221","121223","121322","131222","122213","122312","132212","221213",
            "221312","231212","112232","122132","122231","113222","123122","123221","223211","221132",
            "221231","213212","223112","312131","311222","321122","321221","312212","322112","322211",
            "212123","212321","232121","111323","131123","131321","112313","132113","132311","211313",
            "231113","231311","112133","112331","132131","113123","113321","133121","313121","211331",
            "231131","213113","213311","213131","311123","311321","331121","312113","312311","332111",
            "314111","221411","431111","111224","111422","121124","121421","141122","141221","112214",
            "112412","122114","122411","142112","142211","241211","221114","413111","241112","134111",
            "111242","121142","121241","114212","124112","124211","411212","421112","421211","212141",
            "214121","412121","111143","111341","131141","114113","114311","411113","411311","113141",
            "114131","311141","411131","211412","211214","211232","2331112"
        };

        private static int CountDigitsFrom(string s, int index)
        {
            int c = 0;
            while (index + c < s.Length && s[index + c] >= '0' && s[index + c] <= '9')
                c++;
            return c;
        }

        private static bool[] EncodeCode128Auto(string text)
        {
            if (string.IsNullOrEmpty(text)) return new bool[0];

            var codes = new List<int>();
            int pos = 0;
            int leadDigits = CountDigitsFrom(text, 0);
            bool inCodeC = (leadDigits >= 4) || (leadDigits == text.Length && leadDigits >= 2);
            codes.Add(inCodeC ? 105 : 104); // 105 = Start C, 104 = Start B

            while (pos < text.Length)
            {
                int digits = CountDigitsFrom(text, pos);
                if (inCodeC)
                {
                    if (digits >= 2)
                    {
                        int pairVal = (text[pos] - '0') * 10 + (text[pos + 1] - '0');
                        codes.Add(pairVal);
                        pos += 2;
                    }
                    else
                    {
                        codes.Add(100); // Switch to Code B
                        inCodeC = false;
                    }
                }
                else
                {
                    if (digits >= 4)
                    {
                        codes.Add(99); // Switch to Code C
                        inCodeC = true;
                    }
                    else
                    {
                        char ch = text[pos];
                        int val = (ch >= 32 && ch <= 126) ? (ch - 32) : 0;
                        codes.Add(val);
                        pos++;
                    }
                }
            }

            int checksum = codes[0];
            for (int i = 1; i < codes.Count; i++)
                checksum += codes[i] * i;
            codes.Add(checksum % 103);
            codes.Add(106);

            var modules = new List<bool>();
            foreach (int code in codes)
            {
                string pat = Code128Patterns[code];
                bool isBar = true;
                foreach (char c in pat)
                {
                    int w = c - '0';
                    for (int k = 0; k < w; k++)
                        modules.Add(isBar);
                    isBar = !isBar;
                }
            }
            return modules.ToArray();
        }

        public static string LoadSavedPrinterName()
        {
            string cfg = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "TubeCode", "printer_name.txt");
            if (File.Exists(cfg))
                return File.ReadAllText(cfg, Encoding.UTF8).Trim();
            return "";
        }

        public static void SavePrinterName(string name)
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "TubeCode");
            Directory.CreateDirectory(dir);
            File.WriteAllText(Path.Combine(dir, "printer_name.txt"), name ?? "", Encoding.UTF8);
        }

        public static void PrintPatientBarcodes(string code, string patientName, string dob, int copies, bool useBarTender, string printerName)
        {
            string title = string.IsNullOrWhiteSpace(dob) ? (patientName ?? "") : (patientName ?? "") + " (" + dob + ")";
            var items = new List<BarcodePrintItem>();
            int total = copies <= 0 ? 4 : copies;
            for (int i = 1; i <= total; i++)
                items.Add(new BarcodePrintItem { Code = code, Title = title, TubeIndex = i, TubeTotal = total });

            if (useBarTender)
                PrintBatchBarTender(items);
            else
                PrintBatchWindows(items, printerName);
        }

        public static string ExtractBirthYear(string dob)
        {
            string s = (dob ?? "").Trim();
            if (string.IsNullOrEmpty(s)) return "";
            var m = System.Text.RegularExpressions.Regex.Match(s, @"(\d{4})");
            return m.Success ? m.Groups[1].Value : s;
        }

        public static void PrintPatient4LabelsWindows(string code, string unitName, string fullName, string dob, string printerName, int copies = 4)
        {
            int count = (copies == 2) ? 2 : 4;
            string unitLine = (unitName ?? "").Trim();
            string nameUp = (fullName ?? "").Trim().ToUpper();
            string birthYear = ExtractBirthYear(dob);
            string patientLine = string.IsNullOrEmpty(birthYear) ? nameUp : (nameUp + " (" + birthYear + ")");
            var items = new List<BarcodePrintItem>();
            for (int i = 1; i <= count; i++)
            {
                items.Add(new BarcodePrintItem
                {
                    Code = code,
                    Title = unitLine,
                    SubTitle = patientLine,
                    AgeText = "",
                    TubeIndex = i,
                    TubeTotal = count
                });
            }
            PrintBatchWindows(items, printerName);
        }

        public static void Print4LabelsWindows(string code, string patientName, string printerName)
        {
            var items = new List<BarcodePrintItem>();
            for (int i = 1; i <= 4; i++)
                items.Add(new BarcodePrintItem { Code = code, Title = patientName, TubeIndex = i, TubeTotal = 4 });
            PrintBatchWindows(items, printerName);
        }

        public static void PrintBatchWindows(List<BarcodePrintItem> items, string printerName)
        {
            if (items == null || items.Count == 0) return;
            int pageStartIdx = 0;

            using (var doc = new PrintDocument())
            {
                if (!string.IsNullOrWhiteSpace(printerName))
                    doc.PrinterSettings.PrinterName = printerName;

                bool twoUpOnly = items.Count <= 2;
                int slotsPerPage = twoUpOnly ? 2 : 4;
                int paperW = 394;
                int paperH = twoUpOnly ? 98 : 197;

                doc.DocumentName = "Barcode_" + items[0].Code;
                // In 2 tem dùng khổ 100x25mm (394x98), in 4 tem dùng khổ 100x50mm (394x197)
                doc.DefaultPageSettings.PaperSize = new PaperSize(twoUpOnly ? "Barcode2Up" : "Barcode4Up", paperW, paperH);
                doc.DefaultPageSettings.Margins = new Margins(0, 0, 0, 0);
                doc.OriginAtMargins = false;
                doc.PrintController = new StandardPrintController();

                doc.PrintPage += (s, ev) =>
                {
                    Graphics g = ev.Graphics;
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                    g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.None;

                    RectangleF page = new RectangleF(0, 0, ev.PageBounds.Width, ev.PageBounds.Height);
                    if (page.Width <= 0 || page.Height <= 0)
                        page = new RectangleF(0, 0, paperW, paperH);

                    g.FillRectangle(Brushes.White, 0, 0, page.Width, page.Height);

                    float outerPadX = 1f;
                    float outerPadY = 2f;
                    float usableW = page.Width - outerPadX * 2f;
                    float usableH = page.Height - outerPadY * 2f;
                    float cellW = usableW / 2f;
                    float cellH = twoUpOnly ? usableH : (usableH / 2f);

                    for (int slot = 0; slot < slotsPerPage; slot++)
                    {
                        int itemIdx = pageStartIdx + slot;
                        if (itemIdx >= items.Count) break;

                        int col = slot % 2;
                        int row = twoUpOnly ? 0 : (slot / 2);
                        var cell = new RectangleF(outerPadX + col * cellW, outerPadY + row * cellH, cellW, cellH);
                        DrawSmallBarcodeLabel(g, cell, items[itemIdx]);
                    }

                    pageStartIdx += slotsPerPage;
                    ev.HasMorePages = pageStartIdx < items.Count;
                };

                doc.Print();
            }
        }

        private static void DrawSmallBarcodeLabel(Graphics g, RectangleF cell, BarcodePrintItem item)
        {
            string fullCode = (item.Code ?? "").Trim();
            if (string.IsNullOrEmpty(fullCode) && string.IsNullOrWhiteSpace(item.Title) && string.IsNullOrWhiteSpace(item.SubTitle))
                return;
            string short3 = fullCode.Length >= 3 ? fullCode.Substring(fullCode.Length - 3) : fullCode;

            float padX = 2f;
            float padY = 4.5f;
            var inner = new RectangleF(cell.X + padX, cell.Y + padY, cell.Width - padX * 2f, cell.Height - padY * 2f);

            float leftW = inner.Width * 0.155f;
            float rightX = inner.X + leftW + 1f;
            bool hasUnit = !string.IsNullOrWhiteSpace(item.Title);
            bool hasPatient = !string.IsNullOrWhiteSpace(item.SubTitle);
            float headerBottomY = inner.Y;

            if (hasPatient)
            {
                // Tem bệnh nhân: ưu tiên hiển thị tối đa TÊN (NĂM SINH) sát góc trái; nếu 1 dòng thì in đơn vị nhỏ ở dòng dưới, nếu dài 2 dòng thì ẩn đơn vị
                string patText = item.SubTitle.Trim().ToUpper();
                string unitText = hasUnit ? item.Title.Trim() : "";
                using (var patFont = new Font("Times New Roman", 8.8f, FontStyle.Bold))
                using (var unitFont = new Font("Times New Roman", 6.5f, FontStyle.Regular))
                using (var sfWrapPat = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Near, Trimming = StringTrimming.EllipsisWord })
                using (var sfUnitLine = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
                {
                    float singleLineH = g.MeasureString("A", patFont).Height;
                    SizeF patSz = g.MeasureString(patText, patFont, (int)inner.Width, sfWrapPat);
                    bool isTwoLines = patSz.Height > singleLineH * 1.45f;

                    if (isTwoLines)
                    {
                        float boxH = Math.Min(inner.Height * 0.40f, singleLineH * 2.1f);
                        g.DrawString(patText, patFont, Brushes.Black, new RectangleF(inner.X, inner.Y, inner.Width, boxH), sfWrapPat);
                        headerBottomY = inner.Y + boxH;
                    }
                    else
                    {
                        float line1H = singleLineH + 1f;
                        g.DrawString(patText, patFont, Brushes.Black, new RectangleF(inner.X, inner.Y, inner.Width, line1H), sfWrapPat);
                        headerBottomY = inner.Y + line1H;
                        if (!string.IsNullOrEmpty(unitText))
                        {
                            float unitH = 9.5f;
                            g.DrawString(unitText, unitFont, Brushes.Black, new RectangleF(inner.X, headerBottomY, inner.Width, unitH), sfUnitLine);
                            headerBottomY += unitH;
                        }
                    }
                }
            }
            else if (hasUnit)
            {
                // Tem in hàng loạt: tên đơn vị in hoa to, in đậm đặt sát góc trái
                float topH = inner.Height * 0.27f;
                using (var unitFont = new Font("Times New Roman", 9.5f, FontStyle.Bold))
                using (var sfUnit = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
                {
                    g.DrawString(item.Title.Trim().ToUpper(), unitFont, Brushes.Black,
                        new RectangleF(inner.X, inner.Y, inner.Width, topH), sfUnit);
                }
                headerBottomY = inner.Y + topH;
            }

            // Cột trái: xoay dọc -90° 3 số cuối ID để tiết kiệm chiều ngang, đẩy mã vạch vào đúng giữa tem
            bool hasTopHeader = hasPatient || hasUnit;
            float leftY = hasTopHeader ? (headerBottomY + 1f) : inner.Y;
            float leftH = hasTopHeader ? (inner.Bottom - leftY) : inner.Height;
            float bigSize = 18.5f;
            using (var sfLeft = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
            {
                while (bigSize > 9.0f)
                {
                    using (var testFont = new Font("Times New Roman", bigSize, FontStyle.Bold))
                    {
                        SizeF sz = g.MeasureString(short3, testFont, 500, sfLeft);
                        if (sz.Width <= leftH - 2f && sz.Height <= leftW + 1f)
                            break;
                    }
                    bigSize -= 0.5f;
                }
                using (var bigFont = new Font("Times New Roman", bigSize, FontStyle.Bold))
                {
                    var state = g.Save();
                    float cx = inner.X + leftW / 2f;
                    float cy = leftY + leftH / 2f;
                    g.TranslateTransform(cx, cy);
                    g.RotateTransform(-90f);
                    g.DrawString(short3, bigFont, Brushes.Black, new RectangleF(-leftH / 2f, -leftW / 2f, leftH, leftW), sfLeft);
                    g.Restore(state);
                }
            }

            float botH = inner.Height * 0.23f;
            float barTop = hasTopHeader ? (headerBottomY + 2f) : (inner.Y + inner.Height * 0.08f);
            float barH = Math.Max(12f, inner.Height - (barTop - inner.Y) - botH - 2f);

            // Căn cụm mã vạch vào đúng giữa tem, giới hạn trong vùng an toàn giữa ID dọc và lề phải
            float rightReserve = inner.Width * 0.05f;
            float availBarW = Math.Max(40f, inner.Right - rightX - rightReserve);
            float codeTextX = rightX;
            float codeTextW = availBarW;

            bool[] bars = EncodeCode128Auto(fullCode);
            if (bars.Length > 0)
            {
                int quietModules = 10;
                float totalModules = bars.Length + quietModules * 2;
                float modW = Math.Min(1.25f, availBarW / totalModules);
                float barsDrawW = bars.Length * modW;
                float idealStartX = cell.X + (cell.Width - barsDrawW) / 2f;
                float minStartX = rightX + quietModules * modW;
                float maxStartX = inner.Right - rightReserve - quietModules * modW - barsDrawW;
                float startX = idealStartX;
                if (startX < minStartX) startX = minStartX;
                if (startX > maxStartX) startX = Math.Max(minStartX, maxStartX);

                int runStart = -1;
                for (int i = 0; i <= bars.Length; i++)
                {
                    bool isBar = (i < bars.Length) && bars[i];
                    if (isBar && runStart < 0)
                    {
                        runStart = i;
                    }
                    else if (!isBar && runStart >= 0)
                    {
                        float x1 = startX + runStart * modW;
                        float w = (i - runStart) * modW;
                        g.FillRectangle(Brushes.Black, x1, barTop, w, barH);
                        runStart = -1;
                    }
                }

                codeTextX = startX - 6f;
                codeTextW = barsDrawW + 12f;
            }

            using (var codeFont = new Font("Times New Roman", 11.5f, FontStyle.Bold))
            using (var sfCode = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
            {
                g.DrawString(fullCode, codeFont, Brushes.Black,
                    new RectangleF(codeTextX, inner.Bottom - botH, codeTextW, botH), sfCode);
            }
        }

        public static void Print4LabelsBarTender(string code, string patientName)
        {
            var items = new List<BarcodePrintItem>();
            for (int i = 1; i <= 4; i++)
                items.Add(new BarcodePrintItem { Code = code, Title = patientName, TubeIndex = i, TubeTotal = 4 });
            PrintBatchBarTender(items);
        }

        public static void PrintBatchBarTender(List<BarcodePrintItem> items)
        {
            if (items == null || items.Count == 0) return;
            string tempDir = Path.Combine(Path.GetTempPath(), "TubeCode_Barcode");
            Directory.CreateDirectory(tempDir);
            string csvPath = Path.Combine(tempDir, "barcode_" + items[0].Code + ".csv");

            var sb = new StringBuilder();
            sb.AppendLine("full_code,patient_name,tube_index");
            foreach (var it in items)
            {
                string safeName = (it.Title ?? "").Replace("\"", "\"\"");
                sb.AppendLine(string.Format("{0},\"{1}\",{2}", it.Code, safeName, it.TubeIndex));
            }
            File.WriteAllText(csvPath, sb.ToString(), new UTF8Encoding(true));

            string btwPath = Path.Combine(Application.StartupPath, "MÃ KSK.btw");
            if (!File.Exists(btwPath))
                throw new FileNotFoundException("Không tìm thấy file mẫu MÃ KSK.btw cạnh phần mềm. Đã xuất CSV tại: " + csvPath);

            string bartendExe = FindBarTenderExe();
            if (string.IsNullOrEmpty(bartendExe))
                throw new FileNotFoundException("Không tìm thấy bartend.exe trên máy. Đã xuất CSV tại: " + csvPath);

            var psi = new ProcessStartInfo
            {
                FileName = bartendExe,
                Arguments = string.Format("/F=\"{0}\" /D=\"{1}\" /P /X", btwPath, csvPath),
                UseShellExecute = false,
                CreateNoWindow = true
            };
            Process.Start(psi);
        }

        private static string FindBarTenderExe()
        {
            string[] candidates = new[]
            {
                @"C:\Program Files\Seagull\BarTender Suite\bartend.exe",
                @"C:\Program Files (x86)\Seagull\BarTender Suite\bartend.exe",
                @"C:\Program Files\Seagull\BarTender 2022\bartend.exe",
                @"C:\Program Files\Seagull\BarTender 2021\bartend.exe",
                @"C:\Program Files\Seagull\BarTender 2019\bartend.exe"
            };
            foreach (string c in candidates)
            {
                if (File.Exists(c)) return c;
            }
            return null;
        }
    }
}
