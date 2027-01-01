using System;
using System.Collections.Generic;
using System.Text;

namespace ChuanHoa.Core
{
    /// <summary>Chuyển chữ gõ bằng bảng mã TCVN3 (phông .Vn…) và VNI (phông VNI-…) sang Unicode dựng sẵn.</summary>
    public static class LegacyEncoding
    {
        private static readonly Dictionary<char, char> Tcvn3 = new Dictionary<char, char>();
        private static readonly Dictionary<string, char> VniPair = new Dictionary<string, char>();
        private static readonly Dictionary<char, char> VniSingle = new Dictionary<char, char>();

        static LegacyEncoding()
        {
            // Vị trí byte TCVN 5712 (TCVN3), đọc theo windows-1252.
            const string from = "µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉË®ÌÐÎÏÑªÒÕÓÔÖ×ÝØÜÞßãáâä«åèæçé¬êíëìîïóñòô\u00ADõøö÷ùúýûüþ¡¢£¤¥¦§";
            const string to = "àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵĂÂÊÔƠƯĐ";
            for (int i = 0; i < from.Length; i++) Tcvn3[from[i]] = to[i];
            Tcvn3['\u001F'] = 'ư'; // Word trả dấu nối mềm (0xAD) thành U+001F

            Vni("a", "ùøûõïâáàåãäêéèúüë", "áàảãạâấầẩẫậăắằẳẵặ");
            Vni("e", "ùøûõïâáàåãä", "éèẻẽẹêếềểễệ");
            Vni("o", "ùøûõïâáàåãä", "óòỏõọôốồổỗộ");
            Vni("ô", "ùøûõï", "ớờởỡợ");
            Vni("u", "ùøûõï", "úùủũụ");
            Vni("ö", "ùøûõï", "ứừửữự");
            Vni("y", "ùøûõ", "ýỳỷỹ");
            const string vf = "ôöæóòîñ", vt = "ơưỉĩịỵđ";
            for (int i = 0; i < vf.Length; i++)
            {
                VniSingle[vf[i]] = vt[i];
                VniSingle[char.ToUpperInvariant(vf[i])] = char.ToUpperInvariant(vt[i]);
            }
        }

        private static void Vni(string b, string marks, string result)
        {
            for (int i = 0; i < marks.Length; i++)
            {
                char up = char.ToUpperInvariant(b[0]), rUp = char.ToUpper(result[i], Vn.Culture), mUp = char.ToUpperInvariant(marks[i]);
                VniPair[b + marks[i]] = result[i];
                VniPair[b + mUp] = result[i];
                VniPair[up.ToString() + marks[i]] = rUp;
                VniPair[up.ToString() + mUp] = rUp;
            }
        }

        public static bool IsTcvn3(string font) { return font != null && font.StartsWith(".Vn", StringComparison.OrdinalIgnoreCase); }
        public static bool IsVni(string font) { return font != null && font.StartsWith("VNI-", StringComparison.OrdinalIgnoreCase); }
        public static bool IsLegacy(string font) { return IsTcvn3(font) || IsVni(font); }

        public static string Convert(string text, string font)
        {
            if (IsTcvn3(font)) return FromTcvn3(text, font.EndsWith("H", StringComparison.Ordinal));
            return IsVni(font) ? FromVni(text) : text;
        }

        /// <param name="capitalFont">Phông .Vn…H hiển thị chữ thường thành chữ hoa.</param>
        public static string FromTcvn3(string s, bool capitalFont)
        {
            var sb = new StringBuilder(s.Length);
            foreach (var c in s)
            {
                char r;
                sb.Append(Tcvn3.TryGetValue(c, out r) ? r : c);
            }
            return capitalFont ? Vn.Upper(sb.ToString()) : sb.ToString();
        }

        public static string FromVni(string s)
        {
            var sb = new StringBuilder(s.Length);
            for (int i = 0; i < s.Length; i++)
            {
                char r;
                if (i + 1 < s.Length && VniPair.TryGetValue(s.Substring(i, 2), out r)) { sb.Append(r); i++; }
                else if (VniSingle.TryGetValue(s[i], out r)) sb.Append(r);
                else sb.Append(s[i]);
            }
            return sb.ToString();
        }
    }
}
