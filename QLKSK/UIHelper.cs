using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace QLKhamsuckhoe
{
    public class UpperTextBox : TextBox
    {
        public UpperTextBox()
        {
            this.CharacterCasing = CharacterCasing.Upper;
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0102 || m.Msg == 0x0286) // WM_CHAR or WM_IME_CHAR
            {
                char c = (char)m.WParam.ToInt32();
                if (char.IsLower(c))
                    m.WParam = (IntPtr)char.ToUpper(c);
            }
            base.WndProc(ref m);
        }
    }

    public static class UIHelper
    {
        private static Icon cachedIcon;
        private static Image cachedLogo;

        public static Icon AppIcon
        {
            get
            {
                if (cachedIcon != null) return cachedIcon;
                try
                {
                    var asm = Assembly.GetExecutingAssembly();
                    using (Stream s = asm.GetManifestResourceStream("QLKhamsuckhoe.app.ico"))
                    {
                        if (s != null) cachedIcon = new Icon(s);
                    }
                }
                catch { }
                return cachedIcon;
            }
        }

        public static Image AppLogo
        {
            get
            {
                if (cachedLogo != null) return cachedLogo;
                try
                {
                    var asm = Assembly.GetExecutingAssembly();
                    using (Stream s = asm.GetManifestResourceStream("QLKhamsuckhoe.logo.png"))
                    {
                        if (s != null) cachedLogo = Image.FromStream(s);
                    }
                }
                catch { }
                return cachedLogo;
            }
        }

        public static void ApplyControlStyle(Control root)
        {
            if (root != null) ApplyControlsRecursive(root);
        }

        public static void ApplyFormStyle(Form form)
        {
            if (form == null) return;
            if (AppIcon != null)
                form.Icon = AppIcon;
            ApplyControlsRecursive(form);
        }

        private static void ApplyControlsRecursive(Control parent)
        {
            foreach (Control c in parent.Controls)
            {
                if (c is Button || c is CheckBox || c is RadioButton || c is MenuStrip)
                {
                    c.Cursor = Cursors.Hand;
                }
                else if (c is TextBox tb)
                {
                    tb.Enter += (s, e) =>
                    {
                        if (!tb.ReadOnly)
                            tb.BackColor = Color.FromArgb(255, 255, 192);
                    };
                    tb.Leave += (s, e) =>
                    {
                        tb.BackColor = tb.ReadOnly ? SystemColors.Control : SystemColors.Window;
                    };
                }
                else if (c is ComboBox cb)
                {
                    cb.Cursor = Cursors.Hand;
                    cb.Enter += (s, e) => { cb.BackColor = Color.FromArgb(255, 255, 192); };
                    cb.Leave += (s, e) => { cb.BackColor = SystemColors.Window; };
                }
                else if (c is DateTimePicker dtp)
                {
                    dtp.Cursor = Cursors.Hand;
                }

                if (c.HasChildren)
                    ApplyControlsRecursive(c);
            }
        }
    }
}
