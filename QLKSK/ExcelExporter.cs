using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public static class ExcelExporter
    {
        private static string CellRef(int colIndex1Based, int rowIndex1Based)
        {
            string col = "";
            int n = colIndex1Based;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                col = (char)('A' + rem) + col;
                n = (n - 1) / 26;
            }
            return col + rowIndex1Based;
        }

        private static string SafeCell(DataGridView dgv, DataGridViewRow r, string colName)
        {
            if (!dgv.Columns.Contains(colName)) return "";
            object v = r.Cells[colName].Value;
            return v == null || v == DBNull.Value ? "" : v.ToString().Trim();
        }

        private static string EscXml(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                if (ch == 0x9 || ch == 0xA || ch == 0xD || (ch >= 0x20 && ch <= 0xD7FF) || (ch >= 0xE000 && ch <= 0xFFFD))
                    sb.Append(ch);
            }
            return SecurityElement.Escape(sb.ToString()) ?? "";
        }

        public static void ExportDataSheet(string filePath, DataGridView dgv)
        {
            var headers = new[]
            {
                "STT",
                "Họ và tên",
                "Năm sinh",
                "Nơi cư trú",
                "Giới tính",
                "Số CCCD/Mã ĐD",
                "Đơn vị",
                "Ngày làm",
                "Lấy mẫu"
            };

            var rows = new List<string[]>();
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                string gRaw = SafeCell(dgv, r, "gender");
                string gCode = (gRaw == "2" || gRaw.ToLower().Contains("nữ") || gRaw.ToLower() == "f") ? "2" : "1";
                rows.Add(new[]
                {
                    SafeCell(dgv, r, "stt"),
                    SafeCell(dgv, r, "full_name").ToUpper(),
                    SafeCell(dgv, r, "dob"),
                    SafeCell(dgv, r, "address"),
                    gCode,
                    SafeCell(dgv, r, "id_card"),
                    SafeCell(dgv, r, "unit_name"),
                    SafeCell(dgv, r, "work_date"),
                    SafeCell(dgv, r, "note")
                });
            }

            var sheetXml = new StringBuilder();
            sheetXml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sheetXml.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            sheetXml.Append("<cols>");
            double[] widths = { 12, 28, 14, 42, 11, 18, 20, 14, 16 };
            for (int c = 0; c < widths.Length; c++)
                sheetXml.AppendFormat("<col min=\"{0}\" max=\"{0}\" width=\"{1}\" customWidth=\"1\"/>", c + 1, widths[c]);
            sheetXml.Append("</cols>");
            sheetXml.Append("<sheetData>");

            // Row 1: Header (style 1 = bold + border)
            sheetXml.Append("<row r=\"1\">");
            for (int c = 0; c < headers.Length; c++)
            {
                sheetXml.AppendFormat("<c r=\"{0}\" t=\"inlineStr\" s=\"1\"><is><t>{1}</t></is></c>",
                    CellRef(c + 1, 1), EscXml(headers[c]));
            }
            sheetXml.Append("</row>");

            // Data rows (style 2 = normal + border)
            for (int i = 0; i < rows.Count; i++)
            {
                int rowNum = i + 2;
                sheetXml.AppendFormat("<row r=\"{0}\">", rowNum);
                string[] vals = rows[i];
                for (int c = 0; c < vals.Length; c++)
                {
                    sheetXml.AppendFormat("<c r=\"{0}\" t=\"inlineStr\" s=\"2\"><is><t>{1}</t></is></c>",
                        CellRef(c + 1, rowNum), EscXml(vals[c]));
                }
                sheetXml.Append("</row>");
            }

            sheetXml.Append("</sheetData></worksheet>");

            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                    "</Types>");

                WriteEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");

                WriteEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"DATA\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                    "</workbook>");

                WriteEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                    "</Relationships>");

                WriteEntry(zip, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<fonts count=\"2\">" +
                    "<font><sz val=\"11\"/><name val=\"Times New Roman\"/></font>" +
                    "<font><b/><sz val=\"11\"/><name val=\"Times New Roman\"/></font>" +
                    "</fonts>" +
                    "<fills count=\"2\">" +
                    "<fill><patternFill patternType=\"none\"/></fill>" +
                    "<fill><patternFill patternType=\"gray125\"/></fill>" +
                    "</fills>" +
                    "<borders count=\"2\">" +
                    "<border><left/><right/><top/><bottom/><diagonal/></border>" +
                    "<border><left style=\"thin\"/><right style=\"thin\"/><top style=\"thin\"/><bottom style=\"thin\"/><diagonal/></border>" +
                    "</borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"3\">" +
                    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                    "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\"/>" +
                    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\"/>" +
                    "</cellXfs>" +
                    "</styleSheet>");

                WriteEntry(zip, "xl/worksheets/sheet1.xml", sheetXml.ToString());
            }
        }

        public static void ExportGenericGrid(string filePath, string sheetTitle, DataGridView dgv)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            sb.Append("<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>");
            sb.Append("<sheetData>");

            int colCount = dgv.Columns.Count;
            sb.Append("<row r=\"1\">");
            for (int c = 0; c < colCount; c++)
            {
                string h = dgv.Columns[c].HeaderText ?? "";
                sb.AppendFormat("<c r=\"{0}\" t=\"inlineStr\" s=\"1\"><is><t>{1}</t></is></c>", CellRef(c + 1, 1), EscXml(h));
            }
            sb.Append("</row>");

            int excelRow = 2;
            foreach (DataGridViewRow row in dgv.Rows)
            {
                if (row.IsNewRow) continue;
                sb.AppendFormat("<row r=\"{0}\">", excelRow);
                for (int c = 0; c < colCount; c++)
                {
                    string v = row.Cells[c].Value?.ToString() ?? "";
                    sb.AppendFormat("<c r=\"{0}\" t=\"inlineStr\"><is><t>{1}</t></is></c>", CellRef(c + 1, excelRow), EscXml(v));
                }
                sb.Append("</row>");
                excelRow++;
            }

            sb.Append("</sheetData></worksheet>");
            WriteXlsxPackage(filePath, string.IsNullOrWhiteSpace(sheetTitle) ? "ThongKe" : sheetTitle, sb.ToString());
        }

        public static void ExportUnitsSheet(string filePath, DataGridView dgv)
        {
            var headers = new[] { "Mã đơn vị", "Tên đơn vị", "STT gần nhất", "Lần in gần nhất" };
            var rows = new List<string[]>();
            foreach (DataGridViewRow r in dgv.Rows)
            {
                if (r.IsNewRow) continue;
                rows.Add(new[]
                {
                    SafeCell(dgv, r, "code"),
                    SafeCell(dgv, r, "name"),
                    SafeCell(dgv, r, "last_serial"),
                    SafeCell(dgv, r, "last_printed_at")
                });
            }

            var sheetXml = new StringBuilder();
            sheetXml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sheetXml.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            sheetXml.Append("<cols>");
            double[] widths = { 14, 38, 16, 22 };
            for (int c = 0; c < widths.Length; c++)
                sheetXml.AppendFormat("<col min=\"{0}\" max=\"{0}\" width=\"{1}\" customWidth=\"1\"/>", c + 1, widths[c]);
            sheetXml.Append("</cols><sheetData><row r=\"1\">");
            for (int c = 0; c < headers.Length; c++)
                sheetXml.AppendFormat("<c r=\"{0}\" t=\"inlineStr\" s=\"1\"><is><t>{1}</t></is></c>", CellRef(c + 1, 1), EscXml(headers[c]));
            sheetXml.Append("</row>");
            for (int i = 0; i < rows.Count; i++)
            {
                int rowNum = i + 2;
                sheetXml.AppendFormat("<row r=\"{0}\">", rowNum);
                for (int c = 0; c < rows[i].Length; c++)
                    sheetXml.AppendFormat("<c r=\"{0}\" t=\"inlineStr\" s=\"2\"><is><t>{1}</t></is></c>", CellRef(c + 1, rowNum), EscXml(rows[i][c]));
                sheetXml.Append("</row>");
            }
            sheetXml.Append("</sheetData></worksheet>");

            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                    "</Types>");
                WriteEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");
                WriteEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"MA_DON_VI\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                    "</workbook>");
                WriteEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                    "</Relationships>");
                WriteEntry(zip, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Times New Roman\"/></font><font><b/><sz val=\"11\"/><name val=\"Times New Roman\"/></font></fonts>" +
                    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                    "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style=\"thin\"/><right style=\"thin\"/><top style=\"thin\"/><bottom style=\"thin\"/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\"/><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\"/></cellXfs>" +
                    "</styleSheet>");
                WriteEntry(zip, "xl/worksheets/sheet1.xml", sheetXml.ToString());
            }
        }

        private static void WriteXlsxPackage(string filePath, string sheetName, string sheetXml)
        {
            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                    "</Types>");
                WriteEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");
                WriteEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"" + EscXml(sheetName) + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                    "</workbook>");
                WriteEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                    "</Relationships>");
                WriteEntry(zip, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Times New Roman\"/></font><font><b/><sz val=\"11\"/><name val=\"Times New Roman\"/></font></fonts>" +
                    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                    "<borders count=\"2\"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style=\"thin\"/><right style=\"thin\"/><top style=\"thin\"/><bottom style=\"thin\"/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"3\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\"/><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"1\" xfId=\"0\" applyFont=\"1\" applyBorder=\"1\"/></cellXfs>" +
                    "</styleSheet>");
                WriteEntry(zip, "xl/worksheets/sheet1.xml", sheetXml);
            }
        }

        private static void WriteEntry(ZipArchive zip, string path, string content)
        {
            var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
            using (var sw = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }
    }
}
