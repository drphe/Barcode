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

        private static bool[] EncodeCode128B(string text)
        {
            var codes = new List<int> { 104 };
            int checksum = 104;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                int val = (ch >= 32 && ch <= 126) ? (ch - 32) : 0;
                codes.Add(val);
                checksum += val * (i + 1);
            }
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
            int idx = 0;

            using (var doc = new PrintDocument())
            {
                if (!string.IsNullOrWhiteSpace(printerName))
                    doc.PrinterSettings.PrinterName = printerName;

                doc.DocumentName = "Barcode_" + items[0].Code;
                doc.DefaultPageSettings.PaperSize = new PaperSize("Barcode50x25", 197, 98);
                doc.DefaultPageSettings.Margins = new Margins(4, 4, 4, 4);
                doc.PrintController = new StandardPrintController();

                doc.PrintPage += (s, ev) =>
                {
                    var item = items[idx];
                    idx++;

                    bool[] bars = EncodeCode128B(item.Code);
                    Graphics g = ev.Graphics;
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                    g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.None;

                    RectangleF bounds = new RectangleF(0, 0, ev.PageBounds.Width, ev.PageBounds.Height);
                    if (bounds.Width <= 0 || bounds.Height <= 0)
                        bounds = new RectangleF(0, 0, 197, 98);

                    g.FillRectangle(Brushes.White, 0, 0, bounds.Width, bounds.Height);

                    float barTop = string.IsNullOrWhiteSpace(item.Title) ? bounds.Height * 0.10f : bounds.Height * 0.23f;
                    float barHeight = bounds.Height * 0.48f;

                    if (!string.IsNullOrWhiteSpace(item.Title))
                    {
                        using (var nameFont = new Font("Arial", 7.5f, FontStyle.Bold))
                        using (var sf = new StringFormat { Alignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter })
                        {
                            g.DrawString(item.Title.Trim(), nameFont, Brushes.Black,
                                new RectangleF(4, bounds.Height * 0.03f, bounds.Width - 8, bounds.Height * 0.19f), sf);
                        }
                    }

                    if (bars.Length > 0)
                    {
                        int quietModules = 10;
                        float totalModules = bars.Length + quietModules * 2;
                        float modW = (bounds.Width * 0.92f) / totalModules;
                        float startX = (bounds.Width - totalModules * modW) / 2f + quietModules * modW;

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
                                g.FillRectangle(Brushes.Black, x1, barTop, w, barHeight);
                                runStart = -1;
                            }
                        }
                    }

                    using (var codeFont = new Font("Arial", 8.5f, FontStyle.Bold))
                    using (var sf = new StringFormat { Alignment = StringAlignment.Center })
                    {
                        string label = string.Format("{0}  ({1}/{2})", item.Code, item.TubeIndex, item.TubeTotal);
                        g.DrawString(label, codeFont, Brushes.Black,
                            new RectangleF(2, bounds.Height * 0.73f, bounds.Width - 4, bounds.Height * 0.24f), sf);
                    }

                    ev.HasMorePages = idx < items.Count;
                };

                doc.Print();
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
