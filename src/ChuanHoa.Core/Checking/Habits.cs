using System;
using System.Collections.Generic;
using System.Linq;

namespace ChuanHoa.Core
{
    /// <summary>
    /// Cách trình bày mà người soạn dùng thống nhất cho từng loại đề mục, danh sách trong chính văn bản đó.
    /// Chỉ coi là cố ý khi khác hẳn đoạn văn thường; văn bản gõ thô, chưa định dạng, vẫn được đưa về chuẩn.
    /// </summary>
    internal sealed class Habits
    {
        public struct Indent
        {
            public double Left, First;
            public bool Same(Indent o) { return Math.Abs(Left - o.Left) <= 2 && Math.Abs(First - o.First) <= 2; }
        }

        private sealed class Style
        {
            public Tri? Bold;
            public bool? Upper;
            public Align? Align;
            public double? Size;
        }

        private const double Majority = 0.8;
        private readonly Dictionary<Role, Style> _styles = new Dictionary<Role, Style>();
        private readonly Dictionary<string, Indent> _indents = new Dictionary<string, Indent>();
        private readonly HashSet<string> _leftLists = new HashSet<string>();

        public Habits(DocumentModel doc, Profile pf)
        {
            foreach (var s in pf.RoleList.Where(s => s.IsFlexible("bold") || s.IsFlexible("upper") || s.IsFlexible("align") || s.IsFlexible("size")))
            {
                var ps = doc.Paragraphs.Where(p => p.Role == s.Role && !p.LegacyFont).ToList();
                if (ps.Count < 2) continue;
                var h = new Style { Bold = Top(ps, p => p.Bold), Upper = Top(ps, IsUpper), Align = Top(ps, p => p.Align), Size = Top(ps.Where(p => p.Size.HasValue).ToList(), p => p.Size.Value) };
                bool distinct = h.Bold == Tri.Yes || h.Upper == true || h.Align == Core.Align.Center || Top(ps, p => p.Italic) == Tri.Yes || Top(ps, p => p.Underline) == Tri.Yes;
                if (distinct) _styles[s.Role] = h;
            }

            var plain = Cluster(doc.Paragraphs.Where(p => p.Role == Role.Body && Marker(p) == null).ToList(), 0) ?? new Indent();
            foreach (var g in doc.Paragraphs.Where(p => Key(p, pf) != null).GroupBy(p => Key(p, pf)))
            {
                var ps = g.ToList();
                var top = ps.Count < 2 ? null : Cluster(ps, Majority);
                if (top == null) continue;
                var v = top.Value;
                bool sane = v.Left >= -1 && v.Left <= Units.Cm(2.5) + 1 && v.Left + v.First >= -1 && v.First <= Units.Cm(2.5) + 1;
                // Trùng với đoạn thường: không phải kiểu riêng của danh sách.
                if (!sane || v.Same(plain) || v.Same(new Indent())) continue;
                _indents[g.Key] = v;
                if (v.First < -1 && Top(ps, p => p.Align) == Align.Left) _leftLists.Add(g.Key);
            }
        }

        public Tri? Bold(RoleSpec s) { var h = Get(s, "bold"); return h == null ? null : h.Bold; }
        public bool? Upper(RoleSpec s) { var h = Get(s, "upper"); return h == null ? null : h.Upper; }
        public Align? Alignment(RoleSpec s) { var h = Get(s, "align"); return h == null ? null : h.Align; }
        public double? Size(RoleSpec s) { var h = Get(s, "size"); return h == null ? null : h.Size; }

        public Indent? IndentOf(ParagraphInfo p, Profile pf)
        {
            Indent v;
            var k = Key(p, pf);
            return k != null && _indents.TryGetValue(k, out v) ? v : (Indent?)null;
        }

        /// <summary>Danh sách có dòng sau thụt vào, canh trái thống nhất.</summary>
        public bool LeftList(ParagraphInfo p, Profile pf) { var k = Key(p, pf); return k != null && _leftLists.Contains(k); }

        private Style Get(RoleSpec s, string attr)
        {
            Style h;
            return s.IsFlexible(attr) && _styles.TryGetValue(s.Role, out h) ? h : null;
        }

        private static bool IsUpper(ParagraphInfo p) { return !p.Text.Any(char.IsLower); }

        /// <summary>Nhóm các đoạn phải thụt giống nhau: cùng loại đề mục, cùng ký hiệu đầu dòng.</summary>
        private static string Key(ParagraphInfo p, Profile pf)
        {
            var s = pf[p.Role];
            if (s == null || !s.IsFlexible("indent")) return null;
            var m = Marker(p);
            if (p.Role == Role.Body && m == null) return null;
            return p.Role + (p.ListText.Length > 0 ? "#" : "") + (p.Role == Role.Body ? m : "");
        }

        /// <summary>Ký hiệu gạch đầu dòng; null nếu là đoạn thường.</summary>
        internal static string Marker(ParagraphInfo p)
        {
            var t = p.ListText.Length > 0 ? p.ListText : p.Trimmed;
            if (t.Length == 0) return null;
            if (p.ListText.Length > 0) return char.IsLetterOrDigit(t[0]) ? "1" : t.Substring(0, 1);
            if ("-–—".IndexOf(t[0]) >= 0) return "-";
            return "+•·*".IndexOf(t[0]) >= 0 ? t.Substring(0, 1) : null;
        }

        private static T? Top<T>(List<ParagraphInfo> ps, Func<ParagraphInfo, T> pick) where T : struct
        {
            if (ps.Count < 2) return null;
            var g = ps.GroupBy(pick).OrderByDescending(x => x.Count()).First();
            return g.Count() >= Majority * ps.Count ? g.Key : (T?)null;
        }

        private static Indent? Cluster(List<ParagraphInfo> ps, double share)
        {
            Indent best = new Indent();
            int n = 0;
            foreach (var c in ps.Select(p => new Indent { Left = p.Left, First = p.FirstLine }).Distinct())
            {
                int k = ps.Count(p => c.Same(new Indent { Left = p.Left, First = p.FirstLine }));
                if (k > n) { n = k; best = c; }
            }
            return n > 0 && n >= share * ps.Count ? best : (Indent?)null;
        }
    }
}
