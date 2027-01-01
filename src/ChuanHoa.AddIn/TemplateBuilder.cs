using System;
using System.Collections.Generic;
using System.Linq;
using ChuanHoa.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn
{
    public sealed class TemplateData
    {
        public Profile Profile;
        public string Type;
        public AgencyInfo Agency;
        public string Abstract = "";
        public List<string> To = new List<string>();
    }

    /// <summary>
    /// Dựng khung văn bản mới. Ở đây chỉ lo nội dung và bố cục; kiểu chữ lấy từ bộ quy định,
    /// đường kẻ, số trang, giãn dòng do chính bộ chuẩn hoá hoàn thiện, nên mẫu luôn khớp với phần kiểm tra.
    /// </summary>
    internal static class TemplateBuilder
    {
        private const string Letter = "Công văn", Minutes = "Biên bản", Invite = "Giấy mời", Submission = "Tờ trình";

        public static string[] Types(Profile p)
        {
            return p.IsParty
                ? new[] { Letter, "Quyết định", Submission, "Báo cáo", "Kế hoạch", "Thông báo", "Nghị quyết", "Kết luận" }
                : new[] { Letter, "Quyết định", Submission, "Báo cáo", "Kế hoạch", "Thông báo", Minutes, Invite };
        }

        public static bool HasKinhGui(Profile p, string type)
        {
            return type == Letter || type == Submission || (type == "Báo cáo" && !p.IsParty);
        }

        private sealed class Line
        {
            public Role Role; public string Text;
            public Line(Role r, string t) { Role = r; Text = t; }
        }

        public static Word.Document Create(Word.Application app, TemplateData d, Settings st)
        {
            var doc = app.Documents.Add();
            Engine.InOneUndo(doc, "Tạo văn bản từ mẫu", () => Build(doc, d, st));
            doc.Range(0, 0).Select();
            return doc;
        }

        private static void Build(Word.Document doc, TemplateData d, Settings st)
        {
            var pf = d.Profile;
            var pg = pf.Page;
            var ps = doc.PageSetup;
            ps.PageWidth = (float)Units.Mm(pg.Width); ps.PageHeight = (float)Units.Mm(pg.Height);
            ps.TopMargin = (float)Units.Mm(pg.Top.Default); ps.BottomMargin = (float)Units.Mm(pg.Bottom.Default);
            ps.LeftMargin = (float)Units.Mm(pg.Left.Default); ps.RightMargin = (float)Units.Mm(pg.Right.Default);
            ps.HeaderDistance = (float)Units.Mm(10);

            var normal = doc.Styles[Word.WdBuiltinStyle.wdStyleNormal];
            normal.Font.Name = "Times New Roman"; normal.Font.Size = (float)st.ChoiceFor(pf).BodySize;
            normal.ParagraphFormat.SpaceAfter = 0; normal.ParagraphFormat.SpaceBefore = 0;
            normal.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
            normal.LanguageID = Word.WdLanguageID.wdVietnamese;

            var c = st.ChoiceFor(pf);
            var w = new Writer(doc, pf, c);
            var a = d.Agency;
            bool letter = d.Type == Letter;

            // ---- Phần đầu: hàng 1 là cơ quan và Quốc hiệu, hàng 2 là số ký hiệu và ngày tháng để hai bên thẳng hàng.
            var left = Split(a.Parent).Select(t => new Line(Role.ParentAgency, Vn.Upper(t))).Concat(Split(a.Agency).Select(t => new Line(Role.Agency, Vn.Upper(t)))).ToList();
            var right = pf.IsParty
                ? new List<Line> { new Line(Role.PartyTitle, "ĐẢNG CỘNG SẢN VIỆT NAM") }
                : new List<Line> { new Line(Role.National, "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"), new Line(Role.Motto, "Độc lập - Tự do - Hạnh phúc") };
            var number = new List<Line> { new Line(Role.Number, Number(d)) };
            var abs = Words(d.Abstract, "…");
            if (letter) number.Add(new Line(Role.LetterAbstract, (pf.IsParty ? "về việc " : "V/v ") + StripLead(abs)));
            var date = new List<Line>();
            if (d.Type != Minutes)
                date.Add(new Line(Role.PlaceDate, Words(a.Place, "…") + ", ngày      tháng " + Month() + " năm " + DateTime.Today.Year));

            // Cột phải phải đủ rộng để Quốc hiệu nằm trọn một dòng.
            double total = Units.Mm(pg.Width - pg.Left.Default - pg.Right.Default);
            var wide = pf.IsParty ? total * 0.5 : Math.Max(total * 0.58, WordFixer.TextWidth(right[0].Text, (float)c.HeaderSize, true) + 8);
            var t1 = w.Table(2, total - wide, wide);
            w.Cell(t1.Cell(1, 1), left); w.Cell(t1.Cell(1, 2), right);
            w.Cell(t1.Cell(2, 1), number); w.Cell(t1.Cell(2, 2), date);
            w.Blank();

            // ---- Tên loại, trích yếu, nơi gửi
            if (!letter)
            {
                w.Para(Role.DocType, Vn.Upper(d.Type));
                w.Para(Role.Abstract, d.Type == "Quyết định" && !pf.IsParty && !StartsAction(abs) ? "Về việc " + StripLead(abs) : abs);
                if (!pf.IsParty) w.Blank();
            }
            if (HasKinhGui(pf, d.Type)) w.KinhGui(d.Type == Submission && pf.IsParty ? "Kính trình:" : "Kính gửi:", d.To.Count > 0 ? d.To : new List<string> { "…" });

            foreach (var l in Content(d)) w.Para(l.Role, l.Text);

            // ---- Chữ ký, nơi nhận
            w.Blank();
            var sign = new List<Line>();
            sign.AddRange(Split(a.Authority).Select(t => new Line(Role.SignAuthority, Vn.Upper(t))));
            sign.Add(new Line(Role.SignTitle, Vn.Upper(Words(a.Title, "CHỨC VỤ NGƯỜI KÝ"))));
            for (int i = 0; i < 4; i++) sign.Add(new Line(Role.Empty, ""));
            sign.Add(new Line(Role.SignName, Words(a.Name, "Họ và tên")));

            var to = new List<Line> { new Line(Role.RecipientLabel, "Nơi nhận:") };
            if (HasKinhGui(pf, d.Type)) to.Add(new Line(Role.RecipientItem, "- Như trên;"));
            if (d.Type == "Quyết định") to.Add(new Line(Role.RecipientItem, "- Như Điều 3;"));
            to.AddRange(Split(a.Recipients).Select(t => new Line(Role.RecipientItem, "- " + t.TrimStart('-', ' ').TrimEnd(';', '.', ' ') + ";")));
            to.Add(new Line(Role.RecipientItem, pf.IsParty ? "- Lưu Văn phòng." : "- Lưu: VT" + (a.Unit.Length > 0 ? ", " + a.Unit : "") + "."));

            if (d.Type == Minutes)
            {
                var t2 = w.Table(1, total / 2, total / 2);
                w.Cell(t2.Cell(1, 1), new List<Line> { new Line(Role.SignTitle, "THƯ KÝ"), new Line(Role.Empty, ""), new Line(Role.Empty, ""), new Line(Role.Empty, ""), new Line(Role.SignName, "Họ và tên") });
                w.Cell(t2.Cell(1, 2), new List<Line> { new Line(Role.SignTitle, "CHỦ TỌA"), new Line(Role.Empty, ""), new Line(Role.Empty, ""), new Line(Role.Empty, ""), new Line(Role.SignName, Words(a.Name, "Họ và tên")) });
                w.Blank();
                foreach (var l in to) w.Para(l.Role, l.Text);
            }
            else
            {
                var t2 = w.Table(1, total * 0.48, total * 0.52);
                w.Cell(t2.Cell(1, 1), to); w.Cell(t2.Cell(1, 2), sign);
            }
            w.Finish();

            var fixedTo = new Settings { ProfileId = pf.Id, Nd30 = st.Nd30, Dang = st.Dang };
            var snap = Engine.Check(doc, fixedTo, true);
            for (int pass = 0; pass < 8 && snap.Issues.Any(i => i.AutoFix); pass++)
            {
                new WordFixer(doc, snap.Snapshot, pf).Apply(Engine.Stage(snap.Issues.Where(i => i.AutoFix).ToList()));
                snap = Engine.Check(doc, fixedTo, true);
            }
            // Văn bản mới một trang: vẫn đặt sẵn số trang cho các trang sau.
            new WordFixer(doc, snap.Snapshot, pf).Apply(new[] { new Issue { Section = 0, Fix = new Fix { Kind = FixKind.PageNumber } } });
        }

        private static string Number(TemplateData d)
        {
            var pf = d.Profile;
            var code = Words(d.Agency.Code, "…");
            var t = pf.DocTypes.FirstOrDefault(x => x.Name == d.Type);
            if (pf.IsParty) return "Số      -" + (t == null ? "CV" : t.Code) + "/" + code;
            return d.Type == Letter ? "Số:      /" + code + (d.Agency.Unit.Length > 0 ? "-" + d.Agency.Unit : "") : "Số:      /" + t.Code + "-" + code;
        }

        private static IEnumerable<Line> Content(TemplateData d)
        {
            var body = new Func<string, Line>(t => new Line(Role.Body, t));
            string end = d.Profile.IsParty ? "." : "./.";
            string head = Issuer(d.Agency);
            switch (d.Type)
            {
                case "Quyết định":
                case "Nghị quyết":
                    string dash = d.Profile.IsParty ? "- " : "";
                    bool nq = d.Type == "Nghị quyết";
                    // Hành chính: thẩm quyền ban hành đứng trước căn cứ (Phụ lục III, Mẫu 1.2).
                    if (!d.Profile.IsParty) yield return new Line(Role.Authority, head);
                    yield return new Line(Role.LegalBasis, dash + "Căn cứ …;");
                    yield return new Line(Role.LegalBasis, dash + "Căn cứ …;");
                    yield return new Line(Role.LegalBasis, dash + "Theo đề nghị của … tại Tờ trình số …/TTr-… ngày … tháng … năm ….");
                    if (d.Profile.IsParty) yield return new Line(Role.Authority, head);
                    yield return new Line(Role.Decide, nq ? "QUYẾT NGHỊ:" : "QUYẾT ĐỊNH:");
                    yield return new Line(Role.Article, "Điều 1. [Nội dung chính của " + d.Type.ToLower(Vn.Culture) + "].");
                    yield return new Line(Role.Article, "Điều 2. [Trách nhiệm tổ chức thực hiện].");
                    yield return new Line(Role.Article, "Điều 3. [Hiệu lực thi hành và đối tượng chịu trách nhiệm thi hành]" + end);
                    break;
                case "Báo cáo":
                    yield return body("[Căn cứ, mục đích báo cáo].");
                    yield return new Line(Role.RomanHeading, "I. KẾT QUẢ THỰC HIỆN");
                    yield return new Line(Role.Clause, "1. [Kết quả đạt được].");
                    yield return new Line(Role.Clause, "2. [Tồn tại, hạn chế và nguyên nhân].");
                    yield return new Line(Role.RomanHeading, "II. PHƯƠNG HƯỚNG, NHIỆM VỤ");
                    yield return body("[Nhiệm vụ trọng tâm thời gian tới].");
                    yield return new Line(Role.RomanHeading, "III. KIẾN NGHỊ, ĐỀ XUẤT");
                    yield return body("[Nội dung kiến nghị]" + end);
                    break;
                case "Kế hoạch":
                    yield return body("[Căn cứ ban hành kế hoạch].");
                    yield return new Line(Role.RomanHeading, "I. MỤC ĐÍCH, YÊU CẦU");
                    yield return new Line(Role.Clause, "1. [Mục đích].");
                    yield return new Line(Role.Clause, "2. [Yêu cầu].");
                    yield return new Line(Role.RomanHeading, "II. NỘI DUNG");
                    yield return new Line(Role.Clause, "1. [Nội dung, thời gian, địa điểm].");
                    yield return new Line(Role.RomanHeading, "III. TỔ CHỨC THỰC HIỆN");
                    yield return body("[Phân công nhiệm vụ]" + end);
                    break;
                case Minutes:
                    yield return body("Thời gian bắt đầu: …");
                    yield return body("Địa điểm: …");
                    yield return body("Thành phần tham dự: …");
                    yield return body("Chủ trì (chủ tọa): …");
                    yield return body("Thư ký (người ghi biên bản): …");
                    yield return body("Nội dung (theo diễn biến cuộc họp): …");
                    yield return body("Cuộc họp kết thúc vào … giờ …, ngày … tháng … năm …" + end);
                    break;
                case Invite:
                    yield return body("[Cơ quan mời] trân trọng kính mời: …");
                    yield return body("Tới dự: …");
                    yield return body("Chủ trì: …");
                    yield return body("Thời gian: …");
                    yield return body("Địa điểm: …" + end);
                    break;
                default:
                    yield return body("[Lý do, căn cứ].");
                    yield return body("[Nội dung chính].");
                    yield return body("[Đề nghị, kết luận]" + end);
                    break;
            }
        }

        /// <summary>"KT. GIÁM ĐỐC" ở "SỞ NỘI VỤ" thành "GIÁM ĐỐC SỞ NỘI VỤ"; ký thay mặt chính cơ quan thì chỉ ghi tên cơ quan.</summary>
        private static string Issuer(AgencyInfo a)
        {
            var agency = Vn.Upper(Words(a.Agency, ""));
            var who = Vn.Upper(Words(a.Authority, Words(a.Title, "")));
            who = System.Text.RegularExpressions.Regex.Replace(who, @"^(TUQ|TM|KT|TL|Q|T/M|K/T|T/L)[\.\s]\s*", "");
            if (who.Length == 0) return agency;
            return agency.Contains(who) || who.Contains(agency) ? agency : who + " " + agency;
        }

        private static string Month()
        {
            int m = DateTime.Today.Month;
            return m < 3 ? "0" + m : m.ToString();
        }

        private static string Words(string s, string fallback) { return string.IsNullOrWhiteSpace(s) ? fallback : s.Replace("\r", "").Replace("\n", " ").Trim(); }

        private static IEnumerable<string> Split(string s)
        {
            return (s ?? "").Split('\n').Select(x => x.Trim()).Where(x => x.Length > 0);
        }

        private static string StripLead(string s)
        {
            foreach (var p in new[] { "V/v ", "Về việc ", "về việc " }) if (s.StartsWith(p, StringComparison.Ordinal)) return s.Substring(p.Length);
            return s;
        }

        private static bool StartsAction(string s)
        {
            return new[] { "Về ", "Ban hành", "Phê duyệt" }.Any(p => s.StartsWith(p, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>Ghi lần lượt từng đoạn vào cuối văn bản.</summary>
        private sealed class Writer
        {
            private readonly Word.Document _doc;
            private readonly Profile _pf;
            private readonly Choice _c;

            public Writer(Word.Document doc, Profile pf, Choice c) { _doc = doc; _pf = pf; _c = c; }

            private Word.Range Last { get { return _doc.Paragraphs[_doc.Paragraphs.Count].Range; } }

            public void Para(Role role, string text)
            {
                var r = Last;
                r.InsertBefore(text);
                r.InsertParagraphAfter();
                Style(_doc.Paragraphs[_doc.Paragraphs.Count - 1].Range, role);
                Last.ParagraphFormat.Reset(); Last.Font.Reset();
            }

            public void Blank() { Last.InsertParagraphAfter(); }

            /// <summary>Gạch đầu dòng của các nơi nhận thẳng hàng với nhau, nằm dưới dấu hai chấm.</summary>
            public void KinhGui(string label, List<string> to)
            {
                if (to.Count == 1)
                {
                    Para(Role.KinhGui, label + " " + to[0]);
                    var one = _doc.Paragraphs[_doc.Paragraphs.Count - 1];
                    one.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                }
                else
                {
                    Para(Role.KinhGui, label);
                    float left = (float)Units.Cm(3), item = left + (float)WordFixer.TextWidth(label, (float)_c.BodySize, false);
                    _doc.Paragraphs[_doc.Paragraphs.Count - 1].LeftIndent = left;
                    for (int i = 0; i < to.Count; i++)
                    {
                        Para(Role.KinhGuiItem, "- " + to[i] + (i == to.Count - 1 && !_pf.IsParty ? "." : ";"));
                        _doc.Paragraphs[_doc.Paragraphs.Count - 1].LeftIndent = item;
                    }
                }
                _doc.Paragraphs[_doc.Paragraphs.Count - 1].SpaceAfter = 12;
            }

            public Word.Table Table(int rows, double left, double right)
            {
                var t = _doc.Tables.Add(Last, rows, 2);
                t.Borders.Enable = 0;
                t.AllowAutoFit = false;
                t.LeftPadding = 0; t.RightPadding = 0;
                t.Rows.LeftIndent = 0;
                t.Columns[1].Width = (float)left;
                t.Columns[2].Width = (float)right;
                t.Rows.AllowBreakAcrossPages = 0;
                return t;
            }

            public void Cell(Word.Cell cell, List<Line> lines)
            {
                if (lines.Count == 0) return;
                cell.Range.Text = string.Join("\r", lines.Select(l => l.Text));
                for (int i = 0; i < lines.Count; i++) Style(cell.Range.Paragraphs[i + 1].Range, lines[i].Role);
            }

            private void Style(Word.Range r, Role role)
            {
                var s = _pf[role];
                if (s == null) return;
                double size = s.Max;
                if (!string.IsNullOrEmpty(s.Follow))
                {
                    var p = s.Follow.Split('+');
                    size = (p[0] == "header" ? _c.HeaderSize : _c.BodySize) + int.Parse(p[1]);
                }
                r.Font.Size = (float)Math.Max(s.Min, Math.Min(s.Max, size));
                r.Font.Bold = s.Bold == true ? 1 : 0;
                r.Font.Italic = s.Italic == true ? 1 : 0;
                r.Font.Underline = s.Underline == true ? Word.WdUnderline.wdUnderlineSingle : Word.WdUnderline.wdUnderlineNone;
                if (s.Center) r.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                else if (Roles.IsIndented(role)) r.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                if (role == Role.Decide || role == Role.Authority) { r.ParagraphFormat.SpaceBefore = 6; r.ParagraphFormat.SpaceAfter = 6; }
            }

            /// <summary>Word luôn cần một đoạn sau bảng cuối; thu nhỏ để không tràn sang trang mới.</summary>
            public void Finish()
            {
                var r = Last;
                if (r.Text != "\r") return;
                r.Font.Size = 2;
                r.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                r.ParagraphFormat.LineSpacing = 2;
            }
        }
    }
}
