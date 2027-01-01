using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Core
{
    /// <summary>
    /// Gán thành phần thể thức cho từng đoạn dựa vào nội dung, vị trí và cách trình bày.
    /// Nguyên tắc: không chắc thì để <see cref="Role.Unknown"/> chứ không đoán.
    /// </summary>
    public static class Classifier
    {
        private const RegexOptions IC = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

        private static readonly Regex SeparatorText = new Regex(@"^[-_–—*─═=\s]+$");
        private static readonly Regex NumberLine = new Regex(@"^Số\b.*[/\-–]", IC);
        private static readonly Regex DateLine = new Regex(@"ngày\b.*\btháng\b.*\bnăm\b", IC);
        private static readonly Regex LetterAbs = new Regex(@"^(V\s*/\s*v\b|về việc\b)", IC);
        private static readonly Regex KinhGui = new Regex(@"^Kính\s+(gửi|trình)\b", IC);
        private static readonly Regex Basis = new Regex(@"^[-–]?\s*(Căn cứ|Theo đề nghị|Xét đề nghị|Xét|Thực hiện|Trên cơ sở)\b", IC);
        private static readonly Regex PartRx = new Regex(@"^(Phần|Chương)\s+([IVXLC]+|\d+|thứ\s+\p{L}+(\s\p{L}+)?)\s*([\.:\-–]\s*(?<t>.+))?[\.:]?$", IC);
        private static readonly Regex SectionRx = new Regex(@"^(Mục|Tiểu mục)\s+(\d+|[IVXLC]+)\s*([\.:\-–]\s*(?<t>.+))?[\.:]?$", IC);
        private static readonly Regex RomanRx = new Regex(@"^[IVX]+\s*[\.\-–\)/]\s*\S");
        private static readonly Regex ArticleRx = new Regex(@"^Điều\s+\d+[a-zđ]?\s*[\.:]", IC);
        private static readonly Regex ClauseRx = new Regex(@"^(\d{1,2}\s*[\.\)]|\d{1,2}(\.\d{1,2})+\.?)\s*[^\d\s]");
        private static readonly Regex PointRx = new Regex(@"^[a-zđ]\s*[\)\.]\s*[^\s\.]");
        private static readonly Regex RecipientRx = new Regex(@"^Nơi\s+(nhận|gửi)\s*:?$", IC);
        private static readonly Regex AppendixRx = new Regex(@"^Phụ\s+lục(\s+([IVX]+|\d+))?\s*[:\.]?$", IC);
        private static readonly Regex NoteRx = new Regex(@"^\(?\s*(Ban hành\s+)?kèm\s+theo\b", IC);
        internal static readonly Regex SignPrefix = new Regex(@"^(TUQ|TM|KT|TL|Q|T\s*/\s*M|K\s*/\s*T|T\s*/\s*L)(\s*\.\s*|\s+)(?=\S)", IC);

        private static readonly string[] OrgWords =
        {
            "BO", "SO", "UBND", "UY BAN", "HDND", "HOI DONG", "TINH UY", "THANH UY", "HUYEN UY", "QUAN UY", "DANG BO",
            "DANG UY", "CHI BO", "CUC", "TONG CUC", "CHI CUC", "TRUONG", "PHONG", "VAN PHONG", "BAN", "CONG TY", "TONG CONG TY",
            "TAP DOAN", "TRUNG TAM", "VIEN", "BENH VIEN", "HOC VIEN", "KHO BAC", "BAO", "DAI", "TAP CHI", "VU", "THANH TRA",
            "TOA AN", "CONG AN", "BO CHI HUY", "HOI", "LIEN DOAN", "DOAN", "MAT TRAN", "CONG DOAN", "QUY", "NGAN HANG", "DAI HOI",
            "BAN CHAP HANH", "TO", "XI NGHIEP", "NHA MAY", "TRAM", "KHOA", "DON VI", "VKSND", "TAND"
        };

        /// <summary>Từ mở đầu phần nối tiếp của một tên cơ quan bị ngắt dòng.</summary>
        private static readonly string[] ContinuationWords = { "TINH", "THANH PHO", "QUAN", "HUYEN", "XA", "PHUONG", "THI TRAN", "THI XA", "DAC KHU", "VA", "CUA", "CAC", "TRUC THUOC" };

        private static readonly string[] TitleWords =
        {
            "CHU TICH", "PHO", "GIAM DOC", "TONG GIAM DOC", "BI THU", "TONG BI THU", "TRUONG", "CHANH", "THU TRUONG", "BO TRUONG",
            "VIEN TRUONG", "HIEU TRUONG", "CUC TRUONG", "CHI CUC TRUONG", "VU TRUONG", "CHU NHIEM", "TONG", "THU KY", "CHU TOA",
            "CHU TRI", "NGUOI", "THU TUONG", "KE TOAN", "DAI DIEN", "UY VIEN", "THUONG TRUC", "TO TRUONG", "CHI HUY", "QUYEN"
        };

        private static readonly HashSet<string> DocTypes = new HashSet<string>(
            Profile.Nd30.DocTypes.Concat(Profile.Dang.DocTypes).Select(t => Vn.Fold(t.Name)));

        /// <summary>Loại văn bản quy phạm pháp luật, có thể thức riêng.</summary>
        private static readonly HashSet<string> LegalTypes = new HashSet<string> { "LUAT", "BO LUAT", "PHAP LENH", "NGHI DINH", "THONG TU", "THONG TU LIEN TICH", "SAC LENH", "LENH" };

        public static bool IsLegislation(DocumentModel d)
        {
            return d.Paragraphs.Take(40).Any(p => !p.InTable && Vn.IsUpper(p.Trimmed) && LegalTypes.Contains(Vn.Fold(p.Trimmed)));
        }

        /// <summary>Tự nhận bộ quy định theo tiêu đề; null nếu không có căn cứ.</summary>
        public static Profile Detect(DocumentModel d)
        {
            foreach (var p in d.Paragraphs.Take(60))
            {
                var f = Vn.Fold(p.Text);
                if (f.Contains("CONG HOA XA HOI CHU NGHIA VIET NAM") && Vn.IsUpper(p.Trimmed)) return Profile.Nd30;
                if (f.Contains("DANG CONG SAN VIET NAM") && Vn.IsUpper(p.Trimmed)) return Profile.Dang;
            }
            return null;
        }

        /// <summary>Phần đầu văn bản gõ bằng tab/khoảng trắng thay vì bảng hai cột.</summary>
        public static bool HasInlineHeader(DocumentModel d)
        {
            return d.Paragraphs.Take(40).Any(p => !p.InTable &&
                (IsNational(Vn.Fold(p.Text), false) || IsPartyTitle(p, false)));
        }

        private static bool IsNational(string fold, bool exact)
        {
            const string s = "CONG HOA XA HOI CHU NGHIA VIET NAM";
            return exact ? fold.TrimEnd('.', ',') == s : fold.Contains(s);
        }

        private static bool IsPartyTitle(ParagraphInfo p, bool exact)
        {
            if (!Vn.IsUpper(p.Trimmed)) return false;
            var f = Vn.Fold(p.Text);
            return exact ? f == "DANG CONG SAN VIET NAM" : f.EndsWith("DANG CONG SAN VIET NAM");
        }

        internal static bool IsMotto(string fold)
        {
            return fold.Replace(" ", "").TrimEnd('.') == "DOCLAP-TUDO-HANHPHUC";
        }

        public static void Classify(DocumentModel doc)
        {
            var ps = doc.Paragraphs;
            foreach (var p in ps)
            {
                if (p.IsBlank) p.Role = p.HasLine ? Role.Separator : Role.Empty;
                else if (SeparatorText.IsMatch(p.Trimmed) && p.ListText.Length == 0) p.Role = Role.Separator;
                else p.Role = p.InTable ? Role.DataTable : Role.Unknown;
            }

            var layout = new HashSet<int>();
            ClassifyHeaders(ps, layout);
            ClassifySignatures(ps, layout);
            ClassifyFlow(ps, layout);
        }

        // ---------------------------------------------------------------- Phần đầu

        private static void ClassifyHeaders(List<ParagraphInfo> ps, HashSet<int> layout)
        {
            foreach (var g in ps.Where(p => p.InTable).GroupBy(p => p.Table))
            {
                var anchor = g.FirstOrDefault(p => IsNational(Vn.Fold(p.Text), true) || IsPartyTitle(p, true));
                if (anchor == null || anchor.Column == 1) continue;
                layout.Add(g.Key);
                ClassifyHeaderCells(g.ToList(), anchor);
                // Một số văn bản đặt số, ký hiệu và ngày tháng ở bảng thứ hai ngay bên dưới.
                int last = g.Last().Index;
                var next = ps.Skip(last + 1).FirstOrDefault(p => !p.IsBlank);
                if (next != null && next.InTable && next.Index - last <= 3 && NumberLine.IsMatch(next.Trimmed))
                {
                    layout.Add(next.Table);
                    ClassifyHeaderCells(ps.Where(p => p.Table == next.Table).ToList(), null);
                }
            }
        }

        private static void ClassifyHeaderCells(List<ParagraphInfo> cells, ParagraphInfo anchor)
        {
            var agency = new List<ParagraphInfo>();
            bool numberSeen = false, abs = false;
            foreach (var p in cells)
            {
                if (p.Role == Role.Empty || p.Role == Role.Separator) { continue; }
                p.Role = Role.Unknown;
                var t = p.Trimmed;
                var f = Vn.Fold(t);
                if (anchor != null && p.Column >= anchor.Column)
                {
                    if (IsNational(f, true)) p.Role = Role.National;
                    else if (IsPartyTitle(p, true)) p.Role = Role.PartyTitle;
                    else if (IsMotto(f)) p.Role = Role.Motto;
                    else if (DateLine.IsMatch(t)) p.Role = Role.PlaceDate;
                    continue;
                }
                if (DateLine.IsMatch(t) && p.Column > 1) p.Role = Role.PlaceDate;
                else if (p.Column > 1) continue;
                else if (f == "HOA TOC" || f == "THUONG KHAN" || f == "KHAN") p.Role = Role.Urgency;
                else if (NumberLine.IsMatch(t) && !numberSeen) { p.Role = Role.Number; numberSeen = true; }
                else if (LetterAbs.IsMatch(t)) { p.Role = Role.LetterAbstract; abs = true; }
                else if (abs) p.Role = Role.LetterAbstract;
                else if (!numberSeen && anchor != null) agency.Add(p);
            }
            AssignAgency(agency);
        }

        /// <summary>Tên cơ quan có thể dài nhiều dòng: mỗi đơn vị bắt đầu bằng một từ chỉ loại hình tổ chức; đơn vị cuối là cơ quan ban hành.</summary>
        private static void AssignAgency(List<ParagraphInfo> lines)
        {
            if (lines.Count == 0) return;
            int start = lines.Count - 1;
            while (start > 0 && !OrgWords.Any(w => StartsWithWord(Vn.Fold(lines[start].Trimmed), w))) start--;
            // "ỦY BAN NHÂN DÂN" đứng sau cơ quan chủ quản luôn là đơn vị mới; "VĂN PHÒNG" đứng một mình cũng vậy.
            // Người soạn đã tô đậm riêng cơ quan ban hành: ranh giới đó đáng tin hơn đoán theo từ khoá.
            int bold = lines.FindIndex(l => l.Bold == Tri.Yes);
            if (bold > 0 && lines.Skip(bold).All(l => l.Bold == Tri.Yes) && lines.Take(bold).All(l => l.Bold == Tri.No)
                && !ContinuationWords.Any(w => StartsWithWord(Vn.Fold(lines[bold].Trimmed), w))) start = bold;
            for (int i = 0; i < lines.Count; i++) lines[i].Role = i < start ? Role.ParentAgency : Role.Agency;
        }

        private static bool StartsWithWord(string fold, string word)
        {
            return fold.StartsWith(word, StringComparison.Ordinal) && (fold.Length == word.Length || !char.IsLetterOrDigit(fold[word.Length]));
        }

        // ---------------------------------------------------------------- Chữ ký, nơi nhận

        private static void ClassifySignatures(List<ParagraphInfo> ps, HashSet<int> layout)
        {
            foreach (var g in ps.Where(p => p.InTable).GroupBy(p => p.Table).Where(g => !layout.Contains(g.Key)))
            {
                var label = g.FirstOrDefault(p => RecipientRx.IsMatch(p.Trimmed));
                if (label == null && !LooksLikeSignature(g.ToList())) continue;
                layout.Add(g.Key);
                foreach (var col in g.GroupBy(p => p.Column))
                {
                    if (label != null && col.Key == label.Column) MarkRecipients(col.ToList(), label);
                    else MarkSigners(col.ToList());
                }
            }

            // Nơi nhận gõ ngoài bảng: chỉ nhận danh sách gạch đầu dòng.
            for (int i = 0; i < ps.Count; i++)
            {
                if (ps[i].InTable || !RecipientRx.IsMatch(ps[i].Trimmed)) continue;
                ps[i].Role = Role.RecipientLabel;
                for (int j = i + 1; j < ps.Count && !ps[j].InTable && !ps[j].IsBlank; j++)
                    if (IsDash(ps[j])) ps[j].Role = Role.RecipientItem;
            }
        }

        private static bool LooksLikeSignature(List<ParagraphInfo> cells)
        {
            var filled = cells.Where(p => !p.IsBlank).ToList();
            if (filled.Count == 0 || filled.Count > 30 || filled.Max(p => p.Row) > 4) return false;
            var first = filled[0].Trimmed;
            // Ký liên tịch, nhiều người ký: cột nào cũng mở đầu bằng chữ in hoa và có ít nhất một dòng chức vụ.
            var tops = filled.GroupBy(p => p.Column).Select(c => c.Take(3).ToList()).ToList();
            if (tops.Count >= 2 && tops.Count <= 4 && cells.Count(p => p.IsBlank) >= tops.Count && tops.All(c => Vn.IsUpper(c[0].Trimmed) && c.Any(IsSignerLine))) return true;
            if (filled.Count > 14) return false;
            return Vn.IsUpper(first) && (SignPrefix.IsMatch(first) || TitleWords.Any(w => StartsWithWord(Vn.Fold(first), w)))
                && cells.Count(p => p.IsBlank) >= 2;
        }

        private static bool IsSignerLine(ParagraphInfo p)
        {
            return Vn.IsUpper(p.Trimmed) && (SignPrefix.IsMatch(p.Trimmed) || TitleWords.Any(w => StartsWithWord(Vn.Fold(p.Trimmed), w)));
        }

        private static void MarkRecipients(List<ParagraphInfo> cell, ParagraphInfo label)
        {
            foreach (var p in cell)
            {
                if (p.IsBlank || p.Role == Role.Separator) continue;
                p.Role = p == label ? Role.RecipientLabel : p.Index > label.Index ? Role.RecipientItem : Role.Unknown;
            }
        }

        private static void MarkSigners(List<ParagraphInfo> cell)
        {
            int blanks = 0;
            Role prev = Role.Empty;
            for (int i = 0; i < cell.Count; i++)
            {
                var p = cell[i];
                if (p.IsBlank) { blanks++; continue; }
                var t = p.Trimmed;
                bool last = cell.Skip(i + 1).All(x => x.IsBlank);
                p.Role = Role.Unknown;
                if (t.StartsWith("(") || t.StartsWith("[")) { }
                else if (Vn.IsUpper(t))
                {
                    bool title = TitleWords.Any(w => StartsWithWord(Vn.Fold(t), w));
                    if (SignPrefix.IsMatch(t)) p.Role = Role.SignAuthority;
                    else if (blanks >= 2 && last && !title && prev != Role.Empty && Vn.WordCount(t) >= 2 && Vn.WordCount(t) <= 6) p.Role = Role.SignName;
                    else if (!title && prev == Role.SignAuthority && blanks == 0) p.Role = Role.SignAuthority;
                    else p.Role = Role.SignTitle;
                }
                // Chức vụ, cấp bậc ghi kèm bằng chữ thường phía trên họ tên: không chắc là gì nên giữ nguyên.
                else if (blanks == 0 && !last && !cell[i + 1].IsBlank) { }
                else if (prev != Role.Empty && blanks == 0 && TitleWords.Any(w => StartsWithWord(Vn.Fold(t), w))) { }
                else if (prev != Role.Empty && !t.Any(char.IsDigit) && t.Length < 50 && Vn.WordCount(t) >= 2 && Vn.WordCount(t) <= 8 && char.IsUpper(t[0]))
                    p.Role = Role.SignName;
                if (p.Role != Role.Unknown) prev = p.Role;
                blanks = 0;
            }
        }

        // ---------------------------------------------------------------- Dòng chảy chính

        private enum Zone { Start, Abstract, Front, Content, Appendix, AfterSign }

        private static bool IsDash(ParagraphInfo p)
        {
            var t = p.Trimmed;
            return t.StartsWith("-") || t.StartsWith("–") || t.StartsWith("—") || t.StartsWith("+") ||
                   (p.ListText.Length == 1 && !char.IsLetterOrDigit(p.ListText[0]));
        }

        private static void ClassifyFlow(List<ParagraphInfo> ps, HashSet<int> layout)
        {
            var zone = Zone.Start;
            bool typeSeen = false, inKinhGui = false;
            int inAbstract = 0;
            ParagraphInfo prev = null;      // đoạn có chữ gần nhất ngoài bảng
            bool gap = false;               // có dòng trống hoặc vạch ngăn kể từ prev

            for (int i = 0; i < ps.Count; i++)
            {
                var p = ps[i];
                if (p.InTable)
                {
                    if (layout.Contains(p.Table))
                    {
                        if (p.Role == Role.National || p.Role == Role.PartyTitle) { zone = Zone.Start; typeSeen = false; }
                        if (p.Role == Role.RecipientLabel || p.Role == Role.SignTitle || p.Role == Role.SignAuthority) { zone = Zone.AfterSign; typeSeen = false; }
                    }
                    prev = null; inKinhGui = false;
                    continue;
                }
                if (p.Role == Role.Empty || p.Role == Role.Separator) { gap = true; continue; }
                if (p.HasObject && !p.Text.Any(char.IsLetterOrDigit)) { gap = true; continue; } // chỉ có hình
                if (p.Role == Role.RecipientLabel || p.Role == Role.RecipientItem) { zone = Zone.AfterSign; typeSeen = false; continue; }

                var t = (p.ListText.Length > 0 ? p.ListText + " " : "") + p.Trimmed;
                p.Role = Decide(ps, i, p, t, ref zone, ref typeSeen, ref inAbstract, ref inKinhGui, prev, gap);
                prev = p;
                gap = false;
            }
        }

        private static Role Decide(List<ParagraphInfo> ps, int i, ParagraphInfo p, string t, ref Zone zone, ref bool typeSeen,
            ref int inAbstract, ref bool inKinhGui, ParagraphInfo prev, bool gap)
        {
            var f = Vn.Fold(t);
            bool upper = Vn.IsUpper(t);

            // Phần đầu không nằm trong bảng: báo một lỗi chung, không đụng vào từng dòng.
            if (IsNational(f, false) || IsPartyTitle(p, false) || f.Contains("DOC LAP - TU DO - HANH PHUC")) return Role.Unknown;
            if (zone == Zone.Start && !typeSeen && (NumberLine.IsMatch(t) || DateLine.IsMatch(t) && t.Length < 120 && !Basis.IsMatch(t))) return Role.Unknown;

            if (AppendixRx.IsMatch(t))
            {
                zone = Zone.Appendix; typeSeen = true; inAbstract = 0;
                return Role.Appendix;
            }
            if (zone == Zone.Appendix)
            {
                if (NoteRx.IsMatch(t)) return Role.AppendixNote;
                if (inAbstract < 3 && !Structural(t) && t.Length < 250 && (upper || p.Align == Align.Center)) { inAbstract++; return Role.AppendixTitle; }
                zone = Zone.Content;
            }

            if (upper && t.Length < 90 && (f == "QUYET DINH:" || f == "QUYET NGHI:" || (typeSeen && (f == "QUYET DINH" || f == "QUYET NGHI"))))
            {
                zone = Zone.Content;
                return Role.Decide;
            }
            if (!typeSeen && upper && t.Length < 120 && zone != Zone.Content)
            {
                var m = DocTypes.Where(d => StartsWithWord(f, d)).OrderByDescending(d => d.Length).FirstOrDefault();
                if (m != null && (f.Length == m.Length || StartsWithWord(f.Substring(m.Length).Trim(), "CUA")))
                {
                    zone = Zone.Abstract; typeSeen = true; inAbstract = 0;
                    return Role.DocType;
                }
            }
            if (KinhGui.IsMatch(t))
            {
                zone = Zone.Front; inKinhGui = true;
                return Role.KinhGui;
            }
            if (inKinhGui)
            {
                if (IsDash(p)) return Role.KinhGuiItem;
                inKinhGui = false;
                zone = Zone.Content;
            }
            if (zone == Zone.Abstract)
            {
                if (NoteRx.IsMatch(t)) return Role.AppendixNote;
                bool done = inAbstract > 0 && gap;
                bool sentence = t.Length > 300 || (t.EndsWith(".") && t.Length > 120) || t.EndsWith(";") || t.EndsWith(":");
                bool styled = p.Align == Align.Center || p.Bold == Tri.Yes;
                if (!done && !sentence && !Structural(t) && !(Basis.IsMatch(t) && (!styled || f.StartsWith("CAN CU"))) && inAbstract < 4 && (styled || inAbstract == 0) &&
                    !(upper && NextIsBasis(ps, i) && inAbstract > 0))
                {
                    inAbstract++;
                    return Role.Abstract;
                }
                zone = Zone.Front;
            }
            if (zone == Zone.Front || zone == Zone.Start)
            {
                if (upper && t.Length < 150 && (NextIsBasis(ps, i) || NextIsDecide(ps, i))) { zone = Zone.Front; return Role.Authority; }
                if (IsBasis(ps, i, t, prev)) { zone = Zone.Front; return Role.LegalBasis; }
            }

            var struc = StructuralRole(t);
            if (struc != Role.Unknown)
            {
                if (zone != Zone.AfterSign) zone = Zone.Content;
                return struc;
            }
            if (prev != null && !HasInlineTitle(prev) && t.Length < 200 && (upper || p.Align == Align.Center || p.Bold == Tri.Yes))
            {
                if (prev.Role == Role.Part || prev.Role == Role.PartTitle && !gap) return Role.PartTitle;
                if (prev.Role == Role.Section || prev.Role == Role.SectionTitle && !gap) return Role.SectionTitle;
            }

            // Dòng ngắn canh giữa hoặc canh phải: có thể là tên bảng, hình, tiêu đề tự đặt.
            if ((p.Align == Align.Center || p.Align == Align.Right) && t.Length < 150) return Role.Unknown;
            if (zone == Zone.Start && upper) return Role.Unknown;
            if (zone != Zone.AfterSign) zone = Zone.Content;
            return Role.Body;
        }

        private static bool Structural(string t) { return StructuralRole(t) != Role.Unknown; }

        private static Role StructuralRole(string t)
        {
            if (t.Length < 200 && PartRx.IsMatch(t)) return Role.Part;
            if (t.Length < 200 && SectionRx.IsMatch(t)) return Role.Section;
            if (ArticleRx.IsMatch(t)) return Role.Article;
            if (t.Length < 250 && RomanRx.IsMatch(t)) return Role.RomanHeading;
            if (ClauseRx.IsMatch(t)) return Role.Clause;
            if (PointRx.IsMatch(t)) return Role.Point;
            return Role.Unknown;
        }

        /// <summary>"Chương I. QUY ĐỊNH CHUNG" viết chung một dòng.</summary>
        internal static bool HasInlineTitle(ParagraphInfo p)
        {
            var m = p.Role == Role.Part ? PartRx.Match(p.Trimmed) : p.Role == Role.Section ? SectionRx.Match(p.Trimmed) : Match.Empty;
            return m.Success && m.Groups["t"].Success;
        }

        private static ParagraphInfo NextFilled(List<ParagraphInfo> ps, int i)
        {
            for (int j = i + 1; j < ps.Count; j++)
                if (!ps[j].IsBlank && ps[j].Role != Role.Separator) return ps[j];
            return null;
        }

        private static bool NextIsBasis(List<ParagraphInfo> ps, int i)
        {
            var n = NextFilled(ps, i);
            return n != null && !n.InTable && Regex.IsMatch(n.Trimmed, @"^[-–]?\s*Căn cứ\b", IC);
        }

        private static bool NextIsDecide(List<ParagraphInfo> ps, int i)
        {
            var n = NextFilled(ps, i);
            return n != null && !n.InTable && Regex.IsMatch(Vn.Fold(n.Trimmed), "^QUYET (DINH|NGHI):?$");
        }

        private static bool IsBasis(List<ParagraphInfo> ps, int i, string t, ParagraphInfo prev)
        {
            if (!Basis.IsMatch(t) || t.EndsWith(":")) return false;
            bool afterBasis = prev != null && prev.Role == Role.LegalBasis;
            if (!afterBasis && !Regex.IsMatch(t, @"^[-–]?\s*Căn cứ\b", IC)) return false;
            if (t.EndsWith(";")) return true;
            var n = NextFilled(ps, i);
            if (n == null || n.InTable) return false;
            var nt = Vn.Fold(n.Trimmed);
            if (Basis.IsMatch(n.Trimmed) && !n.Trimmed.EndsWith(":")) return true;
            return nt.StartsWith("QUYET DINH") || nt.StartsWith("QUYET NGHI") || (afterBasis && t.Length < 400 && !t.Contains(" như sau"));
        }
    }
}
