using System;

namespace WindowsFormsApplication1
{
    public class DonViInfo
    {
        public string Ma { get; set; } = string.Empty;
        public string Ten { get; set; } = string.Empty;
        public string Nam { get; set; } = string.Empty;
        public string IDGanNhat { get; set; } = string.Empty;

        public string LayIDHieuLucTheoNam()
        {
            string namHienTai = DateTime.Now.Year.ToString();
            bool laNamHienTai = string.Equals(Nam?.Trim(), namHienTai, StringComparison.Ordinal);

            if (!laNamHienTai || string.IsNullOrWhiteSpace(IDGanNhat))
            {
                return (Ma ?? string.Empty).Trim() + "001";
            }

            return IDGanNhat.Trim();
        }

        public string ToFileLine()
        {
            return $"{Ma?.Trim()}|{Ten?.Trim()}|{Nam?.Trim()}|{IDGanNhat?.Trim()}";
        }
    }
}