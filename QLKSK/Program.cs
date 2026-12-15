using System;
using System.Threading;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    static class Program
    {
        [STAThread]
        static void Main()
        {
            bool createdNew;
            using (var mutex = new Mutex(true, "TubeCode_SingleInstance_Mutex_V2", out createdNew))
            {
                if (!createdNew)
                {
                    MessageBox.Show(
                        "Phần mềm TubeCode đang được mở! Vui lòng kiểm tra cửa sổ đang chạy.",
                        "Cảnh báo mở trùng",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return;
                }

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new Form1());
            }
        }
    }
}
