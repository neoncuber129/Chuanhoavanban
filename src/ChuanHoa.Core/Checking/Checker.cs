using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Core
{
    /// <summary>So văn bản với bộ quy định và trả về danh sách lỗi kèm cách sửa.</summary>
    public sealed partial class Checker
    {
        private readonly DocumentModel _doc;
        private readonly Profile _pf;
        private readonly CheckOptions _opt;
        private readonly List<Issue> _out = new List<Issue>();
        private double _header, _body;
        /// <summary>null khi kiểm tra đúng chuẩn tuyệt đối.</summary>
        private Habits _habits;
        private readonly Dictionary<string, Issue> _kept = new Dictionary<string, Issue>();

        private Checker(DocumentModel doc, Profile pf, CheckOptions opt)
        {
            _doc = doc; _pf = pf; _opt = opt ?? new CheckOptions();
        }

        /// <summary>Nhận diện thành phần rồi kiểm tra toàn bộ.</summary>
        public static List<Issue> Check(DocumentModel doc, Profile pf, CheckOptions opt = null)
        {
            Classifier.Classify(doc);
            return new Checker(doc, pf, opt).Run();
        }

        private List<Issue> Run()
        {
            _header = HeaderBase();
            _body = BodyBase();
            if (!_opt.Strict) _habits = new Habits(_doc, _pf);
            CheckDocument();
            foreach (var s in _doc.Sections) CheckSection(s);
            for (int i = 0; i < _doc.Paragraphs.Count; i++) CheckParagraph(i);
            CheckLayoutTables();
            CheckLines();
            CheckBlankParagraphs();
            foreach (var i in _kept.Values) i.Message = (i.Also.Count + 1) + " " + i.Message;
            return _out.OrderBy(x => x.Paragraph).ToList();
        }

        // ---------------------------------------------------------------- Cỡ chữ nền

        private double HeaderBase()
        {
            var r = _pf.HeaderSize;
            foreach (var role in new[] { Role.National, Role.Agency, Role.ParentAgency })
            {
                var p = _doc.First(role);
                if (p != null && p.Size.HasValue && r.Contains(p.Size.Value, 0.01)) return p.Size.Value;
            }
            var m = _doc.First(Role.Motto);
            if (!_pf.IsParty && m != null && m.Size.HasValue && r.Contains(m.Size.Value - 1, 0.01)) return m.Size.Value - 1;
            return Clamp(_opt.HeaderSize ?? r.Default, r);
        }

        /// <summary>Cỡ chữ chiếm đa số trong phần nội dung, nếu hợp lệ.</summary>
        private double BodyBase()
        {
            var r = _pf.Body.Size;
            var top = _doc.Paragraphs
                .Where(p => Roles.IsIndented(p.Role) && p.Size.HasValue)
                .GroupBy(p => p.Size.Value)
                .OrderByDescending(g => g.Sum(p => p.Text.Length))
                .FirstOrDefault();
            if (top != null && r.Contains(top.Key, 0.01)) return top.Key;
            return Clamp(_opt.BodySize ?? r.Default, r);
        }

        private static double Clamp(double v, RangeSpec r) { return Math.Max(r.Min, Math.Min(r.Max, v)); }

        private double TargetSize(RoleSpec s)
        {
            double v = s.Max;
            if (!string.IsNullOrEmpty(s.Follow))
            {
                var parts = s.Follow.Split('+');
                v = (parts[0] == "header" ? _header : _body) + int.Parse(parts[1]);
            }
            return Math.Max(s.Min, Math.Min(s.Max, v));
        }

        // ---------------------------------------------------------------- Ghi lỗi

        private Issue Add(Severity sev, ParagraphInfo p, string msg, string reference, Fix fix, bool auto = true)
        {
            var i = new Issue
            {
                Severity = sev, Paragraph = p == null ? -1 : p.Index, Role = p == null ? Role.Unknown : p.Role,
                Message = msg, Reference = reference, Fix = fix, Auto = auto
            };
            _out.Add(i);
            return i;
        }

        /// <summary>Việc nên làm nhưng thuộc quyền người soạn: chỉ nhắc, bấm vào mới sửa.</summary>
        private Issue Soft(Issue i)
        {
            if (!_opt.Strict) { i.Severity = Severity.Hint; i.Auto = false; }
            return i;
        }

        /// <summary>Khác chuẩn nhưng thống nhất trong văn bản: giữ nguyên, gộp thành một gợi ý cho cả nhóm.</summary>
        private void Keep(ParagraphInfo p, RoleSpec s, string what, Fix standard)
        {
            string name = p.Role == Role.Body ? "gạch đầu dòng" : "\"" + s.Name + "\"";
            string key = p.Role + Habits.Marker(p) + what;
            Issue i;
            if (_kept.TryGetValue(key, out i)) { i.Also.Add(p.Index); return; }
            i = Add(Severity.Hint, p, name + " " + what + ": khác quy định nhưng thống nhất nên được giữ. Bấm sửa để đưa cả nhóm về chuẩn.", s.Ref, standard, false);
            i.Also = new List<int>();
            _kept[key] = i;
        }

        private static Fix F(FixKind k, double v = 0, string text = null) { return new Fix { Kind = k, Value = v, Text = text }; }

        private static string N(double v) { return Math.Round(v, 2).ToString("0.##", Vn.Culture); }

        // ---------------------------------------------------------------- Cấp văn bản, cấp trang

        private void CheckDocument()
        {
            if (Classifier.IsLegislation(_doc))
                Add(Severity.Warning, null, "Đây có vẻ là văn bản quy phạm pháp luật, có quy định thể thức riêng. Kết quả kiểm tra chỉ để tham khảo.", null, null);
            if (Classifier.HasInlineHeader(_doc))
            {
                var p = _doc.Paragraphs.First(x => !x.InTable && !x.IsBlank);
                Add(Severity.Warning, p, "Phần đầu văn bản không nằm trong bảng hai cột nên không tự chỉnh được. Nên dùng \"Tạo từ mẫu\" rồi chép nội dung sang.", null, null);
            }
            else if (_pf.IsParty ? !_doc.Has(Role.PartyTitle) : !_doc.Has(Role.National))
                Add(Severity.Warning, null, _pf.IsParty ? "Không tìm thấy tiêu đề \"ĐẢNG CỘNG SẢN VIỆT NAM\"." : "Không tìm thấy Quốc hiệu.",
                    _pf[_pf.IsParty ? Role.PartyTitle : Role.National].Ref, null);
            if (!_pf.IsParty && _doc.Has(Role.National) && !_doc.Has(Role.Motto))
                Add(Severity.Error, _doc.First(Role.National), "Không tìm thấy Tiêu ngữ bên dưới Quốc hiệu.", _pf[Role.Motto].Ref, null);

            bool header = _doc.Has(Role.National) || _doc.Has(Role.PartyTitle);
            if (header && !_doc.Has(Role.Number)) Add(Severity.Warning, null, "Không tìm thấy số, ký hiệu văn bản.", _pf[Role.Number].Ref, null);
            if (header && !_doc.Has(Role.PlaceDate) && !IsMinutes()) Add(Severity.Warning, null, "Không tìm thấy địa danh, ngày tháng năm.", _pf[Role.PlaceDate].Ref, null);
            if (header && !_doc.Has(Role.RecipientLabel)) Add(Severity.Warning, null, "Không tìm thấy phần \"Nơi nhận\".", _pf[Role.RecipientLabel].Ref, null);
            if (header && !_doc.Has(Role.SignName)) Add(Severity.Warning, null, "Không nhận diện được họ tên người ký.", _pf[Role.SignName].Ref, null);
        }

        private bool IsMinutes()
        {
            var t = _doc.First(Role.DocType);
            return t != null && Vn.Fold(t.Text).StartsWith("BIEN BAN");
        }

        private void CheckSection(SectionInfo s)
        {
            var pg = _pf.Page;
            double w = Units.ToMm(s.Landscape ? s.PageHeight : s.PageWidth), h = Units.ToMm(s.Landscape ? s.PageWidth : s.PageHeight);
            string where = _doc.Sections.Count > 1 ? " (phần " + (s.Index + 1) + ")" : "";
            if (Math.Abs(w - pg.Width) > 1 || Math.Abs(h - pg.Height) > 1)
                AddSection(s, "Khổ giấy " + N(w) + " × " + N(h) + " mm, phải là A4" + where + ".", pg.MarginRef, F(FixKind.PaperSize));

            if (!s.Landscape)
            {
                var bad = new List<string>();
                Margin(bad, "trên", s.Top, pg.Top);
                Margin(bad, "dưới", s.Bottom, pg.Bottom);
                Margin(bad, s.MirrorMargins ? "trong" : "trái", s.Left, pg.Left);
                Margin(bad, s.MirrorMargins ? "ngoài" : "phải", s.Right, pg.Right);
                if (bad.Count > 0)
                    AddSection(s, "Lề trang chưa đúng" + where + ": " + string.Join("; ", bad) + ".", pg.MarginRef, F(FixKind.Margins));
            }

            if (pg.HeaderDistance.HasValue && Math.Abs(Units.ToMm(s.HeaderDistance) - pg.HeaderDistance.Value) > 0.5)
                AddSection(s, "Số trang phải cách mép trên " + N(pg.HeaderDistance.Value) + " mm, đang là " + N(Units.ToMm(s.HeaderDistance)) + " mm" + where + ".",
                    pg.PageNumberRef, F(FixKind.HeaderDistance));

            if (s.Index > 0) return;
            string n = null;
            if (!s.PageNumberInHeader && _doc.PageCount > 1) n = s.PageNumberInFooter ? "Số trang đang ở chân trang, phải đặt ở giữa lề trên" : "Chưa có số trang ở giữa lề trên";
            else if (s.PageNumberInHeader && s.PageNumberInFooter) n = "Thừa số trang ở chân trang";
            else if (s.PageNumberInHeader && !s.PageNumberCentered) n = "Số trang phải canh giữa";
            else if (s.PageNumberInHeader && s.PageNumberOnFirstPage) n = "Trang thứ nhất không được hiển thị số trang";
            else if (s.PageNumberInHeader && !(s.PageNumberSize.HasValue && pg.PageNumberSize.Contains(s.PageNumberSize.Value)))
                n = "Cỡ chữ số trang phải là " + Range(pg.PageNumberSize.Min, pg.PageNumberSize.Max);
            if (n != null)
            {
                var i = AddSection(s, n + ".", pg.PageNumberRef, s.ComplexHeader ? null : F(FixKind.PageNumber));
                if (s.ComplexHeader) i.Message += " Đầu/chân trang có bố cục riêng nên cần chỉnh tay.";
            }
        }

        private static void Margin(List<string> bad, string name, double pt, RangeSpec r)
        {
            double mm = Units.ToMm(pt);
            if (!r.Contains(mm, 0.3)) bad.Add(name + " " + N(mm) + " mm (quy định " + Range(r.Min, r.Max) + " mm)");
        }

        private Issue AddSection(SectionInfo s, string msg, string reference, Fix fix)
        {
            var i = Add(Severity.Error, null, msg, reference, fix);
            i.Section = s.Index;
            return i;
        }

        private static string Range(double a, double b) { return a == b ? N(a) : N(a) + "-" + N(b); }

        // ---------------------------------------------------------------- Từng đoạn

        private void CheckParagraph(int index)
        {
            var p = _doc.Paragraphs[index];
            if (p.Role == Role.Empty || p.Role == Role.Separator) return;
            string fontRef = _pf.IsParty ? "HD 05-HD/VPTW, Phần II, Mục IV.1" : "NĐ 30/2020, Phụ lục I, Phần I, Mục I.4";

            if (p.LegacyFont)
                Add(Severity.Error, p, "Chữ dùng bảng mã cũ (TCVN3/VNI), cần chuyển sang Unicode, phông Times New Roman.", fontRef, F(FixKind.ConvertLegacy));
            else if (p.Font != "Times New Roman")
                Add(Severity.Error, p, "Phông chữ phải là Times New Roman" + (p.Font == null ? " (đang dùng nhiều phông)." : " (đang là " + p.Font + ")."), fontRef, F(FixKind.Font, 0, "Times New Roman"));
            if (!p.BlackText) Add(Severity.Error, p, "Chữ phải màu đen.", fontRef, F(FixKind.BlackText));

            var spec = _pf[p.Role];
            if (spec != null)
            {
                CheckStyle(p, spec);
                if (Roles.IsContent(p.Role)) CheckLayout(index, p);
                else CheckCompact(p, spec);
                if (!p.HasObject && !p.LegacyFont) CheckWording(index, p, spec);
            }
            if (_opt.Typing && !p.HasObject && !p.LegacyFont) CheckTyping(p);
        }

        private void CheckStyle(ParagraphInfo p, RoleSpec s)
        {
            double target = TargetSize(s);
            var size = _habits == null ? null : _habits.Size(s);
            if (size.HasValue && size.Value >= s.Min - 0.01 && size.Value <= s.Max + 0.01) target = size.Value; // trong khoảng cho phép: theo cỡ đang dùng
            if (!p.Size.HasValue)
                Add(Severity.Error, p, s.Name + ": cỡ chữ không thống nhất trong đoạn, cần " + N(target) + ".", s.Ref, F(FixKind.Size, target));
            else if (p.Size.Value < s.Min - 0.01 || p.Size.Value > s.Max + 0.01)
                Add(Severity.Error, p, s.Name + ": cỡ chữ " + N(p.Size.Value) + ", quy định " + Range(s.Min, s.Max) + ".", s.Ref, F(FixKind.Size, target));
            else if (!string.IsNullOrEmpty(s.Follow) && Math.Abs(p.Size.Value - target) > 0.01)
                Add(Severity.Warning, p, s.Name + ": cỡ chữ " + N(p.Size.Value) + " chưa đồng bộ với các phần khác, nên là " + N(target) + ".", s.Ref, F(FixKind.Size, target));

            var bold = _habits == null || !s.Bold.HasValue ? null : _habits.Bold(s);
            if (bold.HasValue && bold != Tri.Mixed && (bold == Tri.Yes) != s.Bold.Value)
            {
                if (p.Bold == bold) Keep(p, s, bold == Tri.Yes ? "chữ đậm" : "không đậm", F(FixKind.Bold, s.Bold.Value ? 1 : 0));
                else Add(Severity.Warning, p, s.Name + ": đậm nhạt chưa thống nhất với các đề mục cùng loại.", s.Ref, F(FixKind.Bold, bold == Tri.Yes ? 1 : 0));
            }
            else Toggle(p, s, p.Bold, s.Bold, FixKind.Bold, "đậm");
            Toggle(p, s, p.Italic, s.Italic, FixKind.Italic, "nghiêng");
            Toggle(p, s, p.Underline, s.Underline, FixKind.Underline, "gạch chân");

            bool lower = p.Text.Any(char.IsLower);
            if (s.Upper && !p.LegacyFont && _habits != null && _habits.Upper(s) == false)
            {
                if (lower) Keep(p, s, "chữ in thường", F(FixKind.UpperCase));
                // Không tự hạ chữ hoa: máy không biết đâu là tên riêng.
                else Add(Severity.Hint, p, s.Name + " này viết in hoa, các đề mục cùng loại viết in thường.", s.Ref, null);
            }
            else if (s.Upper && lower && !p.LegacyFont)
                Add(Severity.Error, p, s.Name + " phải viết in hoa.", s.Ref, F(FixKind.UpperCase));
            var align = s.Center && _habits != null ? _habits.Alignment(s) : null;
            if (align.HasValue && align != Align.Center && align != Align.Other)
            {
                if (p.Align == align) Keep(p, s, AlignName(align.Value), F(FixKind.Align, (int)Align.Center));
                else Add(Severity.Warning, p, s.Name + ": canh lề chưa thống nhất với các đề mục cùng loại.", s.Ref, F(FixKind.Align, (int)align.Value));
                return;
            }
            if (s.Center && p.Align != Align.Center)
                Add(Severity.Error, p, s.Name + " phải canh giữa.", s.Ref, F(FixKind.Align, (int)Align.Center));
            if (s.Center && (Math.Abs(p.FirstLine) > 1 || Math.Abs(p.Left - p.Right) > 3))
                Add(Severity.Warning, p, s.Name + " bị lệch tâm do thụt lề.", s.Ref, F(FixKind.LeftIndent, 0));
        }

        private void Toggle(ParagraphInfo p, RoleSpec s, Tri actual, bool? want, FixKind kind, string word)
        {
            if (!want.HasValue || actual == (want.Value ? Tri.Yes : Tri.No)) return;
            Add(Severity.Error, p, s.Name + (want.Value ? ": phải là chữ " : ": không được ") + word + ".", s.Ref, F(kind, want.Value ? 1 : 0));
        }

        private static string AlignName(Align a)
        {
            return a == Align.Left ? "canh trái" : a == Align.Right ? "canh phải" : a == Align.Center ? "canh giữa" : "canh đều";
        }

        /// <returns>true nếu đoạn theo kiểu thụt dòng, canh lề riêng của đề mục, danh sách.</returns>
        private bool OwnLayout(ParagraphInfo p)
        {
            var s = _pf[p.Role];
            if (_habits == null || s == null) return false;
            if (p.Role == Role.RomanHeading && _habits.Alignment(s) == Align.Center)
            {
                if (p.Align == Align.Center) Keep(p, s, "canh giữa", F(FixKind.Align, (int)Align.Justify));
                else Add(Severity.Warning, p, s.Name + ": canh lề chưa thống nhất với các đề mục cùng loại.", s.Ref, F(FixKind.Align, (int)Align.Center));
                if (Math.Abs(p.FirstLine) > 1 || Math.Abs(p.Left - p.Right) > 3)
                    Add(Severity.Warning, p, s.Name + " bị lệch tâm do thụt lề.", s.Ref, F(FixKind.LeftIndent, 0));
                return true;
            }
            var own = _habits.IndentOf(p, _pf);
            if (!own.HasValue) return false;
            var v = own.Value;
            // Kiểu thụt trùng chuẩn thì để quy tắc chung xử lý.
            if (Math.Abs(v.Left) <= 1 && _pf.Body.FirstLine.Any(x => Math.Abs(x - Units.ToCm(v.First)) <= _pf.Body.FirstLineTolerance)) return false;
            if (v.Same(new Habits.Indent { Left = p.Left, First = p.FirstLine }))
                Keep(p, s, v.First < -1 ? "lùi " + N(Units.ToCm(v.Left + v.First)) + " cm, dòng sau thụt " + N(Units.ToCm(v.Left)) + " cm" : "lùi " + N(Units.ToCm(v.Left + v.First)) + " cm",
                    F(FixKind.FirstLine, Units.Cm(FirstLineTarget())));
            else
                Add(Severity.Warning, p, "Độ lùi chưa thống nhất với các dòng cùng loại.", s.Ref, new Fix { Kind = FixKind.FirstLine, Value = v.First, Left = v.Left });
            var want = _habits.LeftList(p, _pf) ? Align.Left : Align.Justify;
            if (p.Align != want) Add(Severity.Error, p, "Canh lề chưa thống nhất với nội dung cùng loại.", _pf.Body.Ref, F(FixKind.Align, (int)want));
            if (Math.Abs(p.Right) > 1) Add(Severity.Error, p, "Đoạn bị thụt ở lề phải.", _pf.Body.Ref, F(FixKind.RightIndent, 0));
            return true;
        }

        private void CheckLayout(int index, ParagraphInfo p)
        {
            var b = _pf.Body;
            if (Roles.IsIndented(p.Role) && !OwnLayout(p))
            {
                if (p.Align != Align.Justify)
                    Add(Severity.Error, p, "Nội dung phải canh đều hai lề.", b.Ref, F(FixKind.Align, (int)Align.Justify));
                double cm = Units.ToCm(p.FirstLine);
                if (!b.FirstLine.Any(v => Math.Abs(v - cm) <= b.FirstLineTolerance) || Math.Abs(p.Left) > 1)
                {
                    double want = FirstLineTarget();
                    Add(Severity.Error, p, "Đầu dòng phải lùi vào " + string.Join(" hoặc ", b.FirstLine.Select(N)) + " cm, các dòng sau sát lề trái (đang lùi " + N(cm) +
                        " cm" + (Math.Abs(p.Left) > 1 ? ", lề đoạn " + N(Units.ToCm(p.Left)) + " cm" : "") + ").", b.Ref, F(FixKind.FirstLine, Units.Cm(want)));
                }
                if (Math.Abs(p.Right) > 1)
                    Add(Severity.Error, p, "Đoạn bị thụt ở lề phải.", b.Ref, F(FixKind.RightIndent, 0));
            }

            var next = index + 1 < _doc.Paragraphs.Count ? _doc.Paragraphs[index + 1] : null;
            if (next != null && !next.InTable && Roles.IsContent(next.Role) && p.After + next.Before < b.MinSpacing - 0.1)
                Add(Severity.Error, p, "Khoảng cách với đoạn sau là " + N(p.After + next.Before) + "pt, tối thiểu " + N(b.MinSpacing) + "pt.", b.Ref,
                    F(FixKind.SpaceAfter, SpaceAfterTarget()));

            CheckLineSpacing(p, b);
        }

        /// <summary>Phần đầu, chữ ký, nơi nhận: các dòng cách nhau dòng đơn.</summary>
        private void CheckCompact(ParagraphInfo p, RoleSpec s)
        {
            if (!p.InTable && p.Role != Role.RecipientLabel && p.Role != Role.RecipientItem) return;
            if (p.LineRule != LineRule.Single && !(p.LineRule == LineRule.Multiple && Math.Abs(p.LineSpacing - 12) < 0.3))
                Add(Severity.Warning, p, s.Name + ": các dòng nên cách nhau dòng đơn.", s.Ref, new Fix { Kind = FixKind.LineSpacing, LineRule = LineRule.Single, Value = 12 });
            Gap(p, s, "dưới", p.After, x => x.After, FixKind.SpaceAfter);
            Gap(p, s, "trên", p.Before, x => x.Before, FixKind.SpaceBefore);
        }

        /// <summary>
        /// Mọi dòng trong ô đều cách rộng như nhau là khoảng cách mặc định của Word, không phải chủ ý: đưa về dòng đơn.
        /// Chỉ vài dòng cách rộng hơn là chủ ý, quá 12pt mới nhắc.
        /// </summary>
        private void Gap(ParagraphInfo p, RoleSpec s, string where, double v, Func<ParagraphInfo, double> pick, FixKind kind)
        {
            if (v <= 6.1) return;
            var lines = _doc.Paragraphs.Where(x => !x.IsBlank && SameCell(x, p) && (p.InTable || x.Role == p.Role)).ToList();
            bool inherited = _opt.Strict || lines.Count > 1 && lines.All(x => Math.Abs(pick(x) - v) < 0.1);
            if (!inherited && v <= 12.1) return;
            var i = Add(Severity.Warning, p, s.Name + ": khoảng trống bên " + where + " quá rộng.", s.Ref, F(kind, 0));
            if (!inherited) Soft(i);
        }

        /// <summary>Quốc hiệu, tiêu đề Đảng phải nằm trọn một dòng; bảng không được tràn khỏi vùng chữ.</summary>
        private void CheckLayoutTables()
        {
            if (_doc.Sections.Count == 0 || _doc.Sections[0].Landscape) return;
            var s = _doc.Sections[0];
            double area = s.PageWidth - s.Left - s.Right;
            foreach (var g in _doc.Paragraphs.Where(p => p.InTable && p.TableWidth > 0 && p.Role != Role.DataTable && p.Role != Role.Empty).GroupBy(p => p.Table))
            {
                double need = 0;
                ParagraphInfo narrow = null;
                foreach (var p in g.Where(p => p.Role == Role.National || p.Role == Role.Motto || p.Role == Role.PartyTitle))
                {
                    double w = p.UnitWidth * TargetSize(_pf[p.Role] ?? _pf[Role.Agency]) + 4;
                    need = Math.Max(need, w);
                    if (w > p.CellWidth + 0.5 && narrow == null) narrow = p;
                }
                var first = g.First();
                // Tên cơ quan dài bị xuống dòng trong khi cột phải còn dư: nhường bớt bề rộng.
                ParagraphInfo wrapped = null;
                double left = 0, spare = 0;
                if (need > 0)
                {
                    var right = g.Where(p => p.Column == 2).ToList();
                    foreach (var p in right.Where(p => p.Role == Role.PlaceDate)) need = Math.Max(need, p.UnitWidth * TargetSize(_pf[p.Role]) + 4);
                    spare = right.Max(p => p.CellWidth) - need;
                    foreach (var p in g.Where(p => p.Column == 1 && (p.Role == Role.ParentAgency || p.Role == Role.Agency)))
                    {
                        double w = p.UnitWidth * TargetSize(_pf[p.Role]) + 4;
                        left = Math.Max(left, w);
                        if (w > p.CellWidth + 0.5 && wrapped == null) wrapped = p;
                    }
                }
                var fit = new Fix { Kind = FixKind.FitTable, Value = need, Left = left };
                if (narrow != null)
                    Add(Severity.Warning, narrow, (_pf[narrow.Role] ?? _pf[Role.Agency]).Name + " bị xuống dòng vì cột quá hẹp.", null, fit);
                else if (first.TableWidth > area + 12)
                    Add(Severity.Warning, first, "Bảng trình bày rộng quá vùng chữ, tràn sang lề phải.", null, fit);
                else if (wrapped != null && spare > 6)
                    Add(Severity.Warning, wrapped, _pf[wrapped.Role].Name + " bị xuống dòng trong khi cột bên phải còn rộng.", null, fit);
            }
        }

        /// <summary>Mức thụt đầu dòng đang dùng nhiều nhất nếu hợp lệ, để cả văn bản thống nhất.</summary>
        private double FirstLineTarget()
        {
            var b = _pf.Body;
            var top = b.FirstLine
                .Select(v => new { v, n = _doc.Paragraphs.Count(p => Roles.IsIndented(p.Role) && Math.Abs(p.Left) <= 1 && Math.Abs(Units.ToCm(p.FirstLine) - v) <= b.FirstLineTolerance) })
                .OrderByDescending(x => x.n).First();
            if (top.n > 0) return top.v;
            var o = _opt.FirstLineCm;
            return o.HasValue && b.FirstLine.Contains(o.Value) ? o.Value : b.FirstLine[0];
        }

        /// <summary>Khoảng cách đoạn hợp lệ đang dùng nhiều nhất, để đoạn được sửa đồng đều với phần còn lại.</summary>
        private double SpaceAfterTarget()
        {
            var b = _pf.Body;
            var top = _doc.Paragraphs.Where(p => Roles.IsIndented(p.Role) && p.After >= b.MinSpacing && p.After <= 12)
                .GroupBy(p => p.After).OrderByDescending(g => g.Count()).FirstOrDefault();
            return top != null ? top.Key : Math.Max(b.MinSpacing, _opt.SpaceAfter ?? 0);
        }

        /// <summary>Giãn dòng hợp lệ đang dùng nhiều nhất; không có thì theo cài đặt.</summary>
        private double LineTarget(BodySpec b)
        {
            bool exact = b.LineMode == "exactly";
            var top = _doc.Paragraphs.Where(p => Roles.IsIndented(p.Role))
                .Select(p => exact ? (p.LineRule == LineRule.Exactly ? p.LineSpacing : 0)
                    : p.LineRule == LineRule.Single ? 1 : p.LineRule == LineRule.OneAndHalf ? 1.5 : p.LineRule == LineRule.Multiple ? p.LineSpacing / 12 : 0)
                .Where(v => v > 0 && b.Line.Contains(v, 0.01))
                .GroupBy(v => Math.Round(v, 3)).OrderByDescending(g => g.Count()).FirstOrDefault();
            return top != null ? top.Key : Clamp(_opt.LineSpacing ?? b.Line.Default, b.Line);
        }

        private void CheckLineSpacing(ParagraphInfo p, BodySpec b)
        {
            double want = LineTarget(b);
            if (b.LineMode == "exactly")
            {
                if (p.LineRule == LineRule.Exactly && b.Line.Contains(p.LineSpacing)) return;
                Add(Severity.Error, p, "Khoảng cách dòng phải là Exactly " + Range(b.Line.Min, b.Line.Max) + "pt.", b.Ref,
                    new Fix { Kind = FixKind.LineSpacing, LineRule = LineRule.Exactly, Value = want });
                return;
            }
            double lines;
            switch (p.LineRule)
            {
                case LineRule.Single: lines = 1; break;
                case LineRule.OneAndHalf: lines = 1.5; break;
                case LineRule.Double: lines = 2; break;
                // Word lưu bội số dòng theo đơn vị 12pt = 1 dòng; dòng đơn của Times New Roman bằng 1,15 lần cỡ chữ.
                case LineRule.Multiple: lines = p.LineSpacing / 12; break;
                case LineRule.AtLeast: lines = Math.Max(1, p.LineSpacing / (1.15 * (p.Size ?? _body))); break;
                default: lines = p.LineSpacing / (1.15 * (p.Size ?? _body)); break;
            }
            if (b.Line.Contains(lines, 0.02)) return;
            Add(Severity.Error, p, "Khoảng cách dòng tương đương " + N(lines) + " dòng, quy định từ dòng đơn đến 1,5 dòng.", b.Ref,
                new Fix { Kind = FixKind.LineSpacing, LineRule = LineRule.Multiple, Value = want * 12 });
        }

        // ---------------------------------------------------------------- Vạch ngăn, dòng trống

        private void CheckLines()
        {
            var ps = _doc.Paragraphs;
            var anchors = new List<int>(_doc.LineAnchors);
            var missing = new List<Issue>();
            foreach (var s in _pf.RoleList.Where(x => x.RuleFraction > 0 || !string.IsNullOrEmpty(x.Mark)))
            {
                var role = s.Role;
                for (int i = 0; i < ps.Count; i++)
                {
                    if (ps[i].Role != role) continue;
                    // Dòng cuối của thành phần (tên cơ quan, trích yếu có thể dài nhiều dòng).
                    int j = NextFilledInCell(i);
                    if (j >= 0 && ps[j].Role == role) continue;
                    var last = ps[i];

                    bool line = last.HasLine, mark = false;
                    ParagraphInfo ruler = null;
                    for (int k = i + 1; k < ps.Count && SameCell(ps[k], last) && (ps[k].Role == Role.Empty || ps[k].Role == Role.Separator); k++)
                    {
                        if (ps[k].Role != Role.Separator) continue;
                        if (ps[k].HasLine || ps[k].Trimmed.StartsWith("_") || ps[k].Trimmed.StartsWith("─")) { line = true; ruler = ps[k]; }
                        else mark = true;
                        break;
                    }

                    if (s.RuleFraction > 0 && !line)
                    {
                        if (mark) Add(Severity.Error, last, "Bên dưới " + Lower(s.Name) + " phải là đường kẻ nét liền, không dùng dấu gạch nối hay dấu sao.", s.Ref, null);
                        else if (!Claim(anchors, last))
                            missing.Add(Add(Severity.Error, last, "Thiếu đường kẻ nét liền bên dưới " + Lower(s.Name) + ".", s.Ref, F(FixKind.InsertRule, s.RuleFraction)));
                    }
                    if (!string.IsNullOrEmpty(s.Mark) && !mark)
                    {
                        Add(Severity.Error, last, "Bên dưới " + Lower(s.Name) + " phải có dấu \"" + s.Mark + "\" ngăn cách.", s.Ref, F(FixKind.InsertMark, 0, s.Mark));
                        if (ruler != null && ruler.IsBlank) Add(Severity.Error, ruler, "Đường kẻ này không có trong thể thức văn bản Đảng.", s.Ref, F(FixKind.DeleteParagraph));
                    }
                }
            }
            // Nét vẽ ở phần đầu chưa rõ thuộc về đâu: coi như đã kẻ, tránh kẻ thành hai đường.
            foreach (var i in missing)
            {
                int k = anchors.FindIndex(a => a < 40);
                if (k < 0) break;
                anchors.RemoveAt(k);
                _out.Remove(i);
            }
        }

        /// <summary>Tìm nét vẽ neo cùng cột (trong bảng) hoặc cách không quá 3 đoạn.</summary>
        private bool Claim(List<int> anchors, ParagraphInfo p)
        {
            int k = anchors.FindIndex(a =>
            {
                var q = _doc.Paragraphs[a];
                return p.InTable ? q.Table == p.Table && q.Column == p.Column : !q.InTable && Math.Abs(a - p.Index) <= 3;
            });
            if (k < 0) return false;
            anchors.RemoveAt(k);
            return true;
        }

        private static string Lower(string s)
        {
            return s == "Quốc hiệu" || s == "Tiêu ngữ" ? s : char.ToLower(s[0]) + s.Substring(1);
        }

        private static bool SameCell(ParagraphInfo a, ParagraphInfo b)
        {
            return a.Table == b.Table && (!a.InTable || a.Row == b.Row && a.Column == b.Column);
        }

        private int NextFilledInCell(int i)
        {
            var ps = _doc.Paragraphs;
            for (int k = i + 1; k < ps.Count && SameCell(ps[k], ps[i]); k++)
                if (ps[k].Role != Role.Empty) return ps[k].Role == Role.Separator ? -1 : k;
            return -1;
        }

        private void CheckBlankParagraphs()
        {
            var ps = _doc.Paragraphs;
            for (int i = 1; i + 1 < ps.Count; i++)
            {
                var p = ps[i];
                if (p.Role != Role.Empty || p.InTable || p.HasObject || p.HasLine || p.PageBreakBefore) continue;
                int a = i - 1, b = i + 1;
                while (a >= 0 && ps[a].Role == Role.Empty) a--;
                while (b < ps.Count && ps[b].Role == Role.Empty) b++;
                if (a < 0 || b >= ps.Count || ps[a].InTable) continue;
                // Một dòng trống trước Phần, Chương và trước khối chữ ký là cách ngăn khối thường dùng.
                bool sign = ps[b].InTable && (ps[b].Role == Role.RecipientLabel || ps[b].Role == Role.SignAuthority || ps[b].Role == Role.SignTitle);
                if (ps[b].InTable && !sign) continue;
                if ((sign || ps[b].Role == Role.Part) && i == a + 1 && !_opt.Strict) continue;
                if (Roles.IsContent(ps[a].Role) && (sign && i > a + 1 || Roles.IsContent(ps[b].Role)))
                    Add(Severity.Warning, p, "Dòng trống giữa các đoạn: nên bỏ, dùng khoảng cách đoạn.", _pf.Body.Ref, F(FixKind.DeleteParagraph));
            }
        }

        // ---------------------------------------------------------------- Lỗi gõ

        private void CheckTyping(ParagraphInfo p)
        {
            // Số và ngày tháng thường để khoảng trắng chờ điền tay; đoạn không rõ vai trò có thể căn chỉnh bằng khoảng trắng.
            bool limited = p.Role == Role.Unknown || p.Role == Role.DataTable || p.Role == Role.Number || p.Role == Role.PlaceDate;
            foreach (var e in TextFixer.Find(p.Text, limited))
            {
                var i = Replace(p, e.Start, e.Length, e.Replacement, e.Suggestion ? Severity.Hint : Severity.Warning,
                    e.Message + ": " + Context(p.Text, e), e.Reference);
                i.Typing = true;
                i.Auto = !e.Suggestion;
            }
        }

        private static string Context(string t, TextEdit e)
        {
            int a = Math.Max(0, e.Start - 12), b = Math.Min(t.Length, e.Start + e.Length + 12);
            return "\"" + (a > 0 ? "…" : "") + t.Substring(a, b - a) + (b < t.Length ? "…" : "") + "\"";
        }

        private Issue Replace(ParagraphInfo p, int start, int len, string with, Severity sev, string msg, string reference)
        {
            return Add(sev, p, msg, reference, new Fix
            {
                Kind = FixKind.ReplaceText, Start = start, Length = len, Text = with, Expect = p.Text.Substring(start, len)
            });
        }
    }
}
