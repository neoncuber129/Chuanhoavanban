using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ChuanHoa.Core
{
    public sealed class TextEdit
    {
        public int Start, Length;
        public string Replacement;
        public string Message;
        public bool Suggestion;
        public string Reference;
    }

    /// <summary>Tìm lỗi gõ trong một đoạn. Không thay đổi chuỗi, chỉ trả về danh sách chỗ cần sửa.</summary>
    public static class TextFixer
    {
        private sealed class Rule
        {
            public Regex Rx; public string With; public string Message; public bool Suggestion; public string Ref;
        }

        private static Rule Fix(string rx, string with, string msg)
        {
            return new Rule { Rx = new Regex(rx, RegexOptions.CultureInvariant), With = with, Message = msg };
        }

        private static Rule Cap(string rx, string with, string item)
        {
            return new Rule
            {
                Rx = new Regex(rx, RegexOptions.CultureInvariant), With = with, Suggestion = true,
                Message = "Nên viết hoa theo quy định", Ref = "NĐ 30/2020, Phụ lục II, Mục " + item
            };
        }

        /// <summary>Địa chỉ web, thư điện tử: không sửa bên trong.</summary>
        private static readonly Regex Link = new Regex(@"\S*(://|www\.|@)\S*", RegexOptions.IgnoreCase);

        private static readonly Rule[] Typing =
        {
            Fix(@"(?<=\S) {2,}(?=\S)", " ", "Thừa khoảng trắng"),
            Fix(@"(?<=[\p{L}\p{N}\)”]) +([,;])(?=\p{L})", "$1 ", "Khoảng trắng phải đặt sau dấu câu, không đặt trước"),
            Fix(@"(?<=[\p{L}\p{N}\)”""]) +(?=[,;:!\?](\s|$))", "", "Thừa khoảng trắng trước dấu câu"),
            Fix(@"(?<=[\p{L}\p{N}\)”""]) +(?=\.(\s|$))", "", "Thừa khoảng trắng trước dấu chấm"),
            Fix(@"(?<=\() +(?=\S)", "", "Thừa khoảng trắng sau dấu mở ngoặc"),
            Fix(@"(?<=[^\s]) +(?=\))", "", "Thừa khoảng trắng trước dấu đóng ngoặc"),
            Fix(@"(?<=\p{L}[,;])(?=\p{L})", " ", "Thiếu khoảng trắng sau dấu câu"),
            Fix(@"(?<=\p{L}:)(?=\p{L}{2})", " ", "Thiếu khoảng trắng sau dấu hai chấm"),
            Fix(@"(?<=\p{Ll}{2}\.)(?=\p{Lu}\p{Ll})", " ", "Thiếu khoảng trắng sau dấu chấm"),
            Fix(@"(?<=\p{L}{2})(?=\(\p{L})", " ", "Thiếu khoảng trắng trước dấu mở ngoặc"),
            Fix(@",{2,}", ",", "Lặp dấu phẩy"),
            Fix(@";{2,}", ";", "Lặp dấu chấm phẩy"),
        };

        private static readonly Rule[] Capitals =
        {
            Cap(@"\bnhà nước\b", "Nhà nước", "V.1"),
            Cap(@"(?<!\b(ban|đồng|án|sát|an|đội|sĩ|giáo|quân|tín|ưu tú|chứng|báo) )\bnhân dân\b(?! tệ)", "Nhân dân", "V.1"),
            Cap(@"\bthủ đô Hà Nội\b", "Thủ đô Hà Nội", "III.1.c"),
            Cap(@"\bthành phố Hồ Chí Minh\b", "Thành phố Hồ Chí Minh", "III.1.c"),
            Cap(@"\bđiều(?= \d+\b)", "Điều", "V.7"),
            Cap(@"\bchương(?= [IVX]+\b)", "Chương", "V.7"),
            Cap(@"\bmục(?= (\d+|[IVX]+) (Chương|Phần|của|Nghị|Luật|Thông))", "Mục", "V.7"),
            Cap(@"(?<=\p{L} )Khoản(?= \d+\b)", "khoản", "V.7"),
            Cap(@"(?<=\p{L} )Điểm(?= [a-zđ]\b)", "điểm", "V.7"),
            Cap(@"\bquốc khánh(?= (2[-/]9|0?2))", "Quốc khánh", "V.5"),
            Cap(@"\bchủ tịch(?= (Quốc hội|nước|Ủy ban|UBND|Hồ Chí Minh)\b)", "Chủ tịch", "V.3"),
            Cap(@"\bthủ tướng(?= Chính phủ\b)", "Thủ tướng", "V.3"),
            Cap(@"\bchính phủ\b", "Chính phủ", "IV.1"),
            Cap(@"\bquốc hội\b", "Quốc hội", "IV.1"),
            Cap(@"\bđảng cộng sản việt nam\b", "Đảng Cộng sản Việt Nam", "V.4"),
            Cap(@"\bviệt nam\b", "Việt Nam", "III.1"),
        };

        public static List<TextEdit> Find(string text, bool nfcOnly = false)
        {
            var edits = new List<TextEdit>();
            FindDecomposed(text, edits);
            if (!nfcOnly)
            {
                Apply(text, Typing, edits);
                Apply(text, Capitals, edits);
            }
            return NoOverlap(edits);
        }

        private static void Apply(string text, Rule[] rules, List<TextEdit> edits)
        {
            var links = Link.Matches(text).Cast<Match>().ToList();
            foreach (var r in rules)
                foreach (Match m in r.Rx.Matches(text).Cast<Match>().Where(m => !links.Any(l => m.Index >= l.Index && m.Index < l.Index + l.Length)))
                    edits.Add(new TextEdit
                    {
                        Start = m.Index, Length = m.Length, Replacement = m.Result(r.With), Message = r.Message,
                        Suggestion = r.Suggestion, Reference = r.Ref
                    });
        }

        /// <summary>Unicode tổ hợp (chữ và dấu là các ký tự rời) sang Unicode dựng sẵn.</summary>
        private static void FindDecomposed(string text, List<TextEdit> edits)
        {
            int i = 0;
            while (i < text.Length)
            {
                int j = i + 1;
                while (j < text.Length && IsMark(text[j])) j++;
                if (j > i + 1)
                {
                    int s = i;
                    // Gộp các cụm liền nhau thành một lần sửa cho gọn.
                    while (j < text.Length && !char.IsWhiteSpace(text[j])) j++;
                    var old = text.Substring(s, j - s);
                    var nfc = old.Normalize(NormalizationForm.FormC);
                    if (nfc != old)
                        edits.Add(new TextEdit { Start = s, Length = j - s, Replacement = nfc, Message = "Chữ dùng Unicode tổ hợp, cần chuyển sang Unicode dựng sẵn (TCVN 6909:2001)" });
                }
                i = j;
            }
        }

        private static bool IsMark(char c) { return c >= '\u0300' && c <= '\u036F'; }

        private static List<TextEdit> NoOverlap(List<TextEdit> edits)
        {
            var result = new List<TextEdit>();
            int end = -1;
            foreach (var e in edits.OrderBy(x => x.Start).ThenBy(x => x.Suggestion))
            {
                if (e.Start < end) continue;
                result.Add(e);
                end = e.Start + (e.Length == 0 ? 1 : e.Length);
            }
            return result;
        }

        /// <summary>Áp dụng các chỗ sửa vào chuỗi (phục vụ kiểm thử và xem trước).</summary>
        public static string ApplyAll(string text, bool suggestions = false)
        {
            foreach (var e in Find(text).Where(e => suggestions || !e.Suggestion).OrderByDescending(e => e.Start))
                text = text.Substring(0, e.Start) + e.Replacement + text.Substring(e.Start + e.Length);
            return text;
        }
    }
}
