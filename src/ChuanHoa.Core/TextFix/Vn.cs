using System.Globalization;
using System.Linq;
using System.Text;

namespace ChuanHoa.Core
{
    /// <summary>Tiện ích xử lý chuỗi tiếng Việt.</summary>
    public static class Vn
    {
        public static readonly CultureInfo Culture = CultureInfo.GetCultureInfo("vi-VN");

        /// <summary>Bỏ dấu, viết hoa, gộp khoảng trắng, quy mọi loại gạch về "-". Dùng để so khớp.</summary>
        public static string Fold(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var sb = new StringBuilder(s.Length);
            foreach (var c in s.Normalize(NormalizationForm.FormD))
            {
                if (CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark) continue;
                if (char.IsWhiteSpace(c))
                {
                    if (sb.Length > 0 && sb[sb.Length - 1] != ' ') sb.Append(' ');
                }
                else if (c == '–' || c == '—' || c == '‑' || c == '−') sb.Append('-');
                else if (c == 'đ' || c == 'Đ') sb.Append('D');
                else sb.Append(char.ToUpperInvariant(c));
            }
            return sb.ToString().Trim();
        }

        public static string Upper(string s) { return s.ToUpper(Culture); }

        /// <summary>Có chữ cái và mọi chữ cái đều viết hoa.</summary>
        public static bool IsUpper(string s)
        {
            return s.Any(char.IsLetter) && !s.Any(char.IsLower);
        }

        public static string TitleCase(string s)
        {
            return Culture.TextInfo.ToTitleCase(s.ToLower(Culture));
        }

        public static int WordCount(string s)
        {
            return s.Split(new[] { ' ', '\u00A0', '\t' }, System.StringSplitOptions.RemoveEmptyEntries).Length;
        }
    }
}
