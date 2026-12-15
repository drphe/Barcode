using System;
using System.Threading;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    internal static class Program
    {
        private static Mutex mutex = new Mutex(true, "QLabPro-SingleInstance-Mutex-089D4EDC");

        [STAThread]
        private static void Main()
        {
            if (!mutex.WaitOne(TimeSpan.Zero, true))
            {
                MessageBox.Show("Phần mềm QLab Pro đang chạy trên hệ thống!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                AppConfig.Load();
                Application.Run(new SERIALPORT.KSKTS(AppConfig.CurrentFullName, AppConfig.CurrentUser, AppConfig.CurrentRole));
            }
            finally
            {
                try { mutex.ReleaseMutex(); } catch { }
                mutex.Dispose();
            }
        }
    }
}
