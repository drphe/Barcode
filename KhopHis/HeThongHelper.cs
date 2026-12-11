using System;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace WindowsFormsApplication1
{
    public static class HeThongHelper
    {
        private const string LanPath = @"\\192.168.1.139\DATA\MaDonVi.txt";
        //private static string LanPath => Path.Combine(Application.StartupPath, "MaDonVi.txt");

        public static string GetFileMaDonVi()
        {
            try
            {
                string lanDir = Path.GetDirectoryName(LanPath);
                if (!string.IsNullOrEmpty(lanDir) && !Directory.Exists(lanDir))
                {
                    Directory.CreateDirectory(lanDir);
                }

                if (!File.Exists(LanPath))
                {
                    File.WriteAllText(LanPath, string.Empty, Encoding.UTF8);
                }
            }
            catch
            {
                // Bỏ qua nếu thư mục hoặc file đang bị khóa tạm thời
            }

            return LanPath;
        }
    }
}