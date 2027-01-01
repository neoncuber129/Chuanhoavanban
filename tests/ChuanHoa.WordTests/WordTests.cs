using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using ChuanHoa.AddIn;
using ChuanHoa.Core;
using Xunit;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.WordTests
{
    /// <summary>Một tiến trình Word riêng, ẩn, dùng chung cho cả lớp test.</summary>
    public sealed class WordHost : IDisposable
    {
        public readonly Word.Application App = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };

        public void Dispose()
        {
            App.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
            Marshal.FinalReleaseComObject(App);
        }
    }

    /// <summary>Chạy trên Word thật; cần máy đã cài Word.</summary>
    public abstract class WordTestBase : IClassFixture<WordHost>, IDisposable
    {
        protected readonly Word.Application _app;
        protected Word.Document _doc;
        /// <summary>Đặt biến môi trường CHVB_OUT để giữ lại tệp PDF kết quả mà xem bằng mắt.</summary>
        private static readonly string Out = Environment.GetEnvironmentVariable("CHVB_OUT");

        protected WordTestBase(WordHost h) { _app = h.App; }

        public void Dispose() { if (_doc != null) _doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }

        // ---------------------------------------------------------------- Dựng văn bản sai

        private protected void Header(string[] left, string[] right)
        {
            _doc = _app.Documents.Add();
            var n = _doc.Styles[Word.WdBuiltinStyle.wdStyleNormal];
            n.Font.Name = "Arial"; n.Font.Size = 11;
            _doc.PageSetup.LeftMargin = 50;
            var t = _doc.Tables.Add(_doc.Range(0, 0), 1, 2);
            t.Cell(1, 1).Range.Text = string.Join("\r", left);
            t.Cell(1, 2).Range.Text = string.Join("\r", right);
        }

        private protected Word.Range Add(string text)
        {
            var r = _doc.Paragraphs[_doc.Paragraphs.Count].Range;
            r.InsertBefore(text);
            r.InsertParagraphAfter();
            return _doc.Paragraphs[_doc.Paragraphs.Count - 1].Range;
        }

        private protected void Sign(string[] left, string[] right)
        {
            var t = _doc.Tables.Add(_doc.Paragraphs[_doc.Paragraphs.Count].Range, 1, 2);
            t.Cell(1, 1).Range.Text = string.Join("\r", left);
            t.Cell(1, 2).Range.Text = string.Join("\r", right);
        }

        private protected void MessyDecision()
        {
            Header(new[] { "ubnd tỉnh Lâm Đồng", "SỞ NỘI VỤ", "Số 5 / QĐ-SNV" },
                new[] { "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập – Tự do – Hạnh phúc", "Lâm Đồng ngày 5 tháng 1 năm 2027" });
            Add("");
            Add("QUYẾT ĐỊNH").Font.Size = 18;
            Add("Về việc thành lập Tổ công tác chuyển đổi số").Font.Italic = 1;
            Add("GIÁM ĐỐC SỞ NỘI VỤ");
            Add("Căn cứ Luật Tổ chức chính quyền địa phương,");
            Add("\tCăn cứ Quyết định số 12/QĐ-UBND ngày 05 tháng 01 năm 2026 của Ủy ban nhân dân tỉnh;");
            Add("Theo đề nghị của Chánh Văn phòng Sở;");
            Add("QUYẾT ĐỊNH:");
            Add("Điều 1: Thành lập  Tổ công tác chuyển đổi số của Sở Nội vụ ,gồm các ông, bà có tên sau.").ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceDouble;
            Add("");
            Add("1. Tổ trưởng chịu trách nhiệm trước Giám đốc Sở về hoạt động của Tổ.").Font.Color = Word.WdColor.wdColorRed;
            Add("a. Phân công nhiệm vụ cho các thành viên;");
            var mixed = Add("Nội dung có phần in đậm cần giữ nguyên sau khi chuẩn hoá.");
            _doc.Range(mixed.Start + 9, mixed.Start + 20).Font.Bold = 1;
            Add("Điều 2. Quyết định này có hiệu lực kể từ ngày ký./.");
            for (int i = 0; i < 45; i++) Add("Đoạn nội dung dài để văn bản có nhiều trang, kiểm tra việc đánh số trang ở giữa lề trên của văn bản.");
            Add("");
            Sign(new[] { "Nơi nhận", "- Như Điều 2", "- Lưu VT, TCCB" }, new[] { "KT GIÁM ĐỐC", "PHÓ GIÁM ĐỐC", "", "", "", "NGUYỄN VĂN A" });
            _doc.Sections[1].Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers.Add(Word.WdPageNumberAlignment.wdAlignPageNumberRight);
        }

        private protected static string Dump(IEnumerable<Issue> l) { return string.Join("\n", l); }

        private protected FixResult Fix(Settings st = null) { return Engine.FixAll(_doc, st ?? new Settings(), i => true, "test"); }

        private protected string State()
        {
            var sb = new StringBuilder();
            var s = WordReader.Read(_doc).Model;
            foreach (var p in s.Paragraphs)
                sb.AppendLine(string.Join("|", p.Text, p.Font, p.Size, p.Bold, p.Italic, p.Underline, p.Align, p.FirstLine, p.Left, p.Before, p.After, p.LineRule, p.LineSpacing, p.HasLine, p.BlackText));
            foreach (var x in s.Sections) sb.AppendLine(string.Join("|", x.Left, x.Right, x.Top, x.Bottom, x.PageNumberInHeader, x.PageNumberInFooter, x.PageNumberOnFirstPage));
            return sb.ToString();
        }

        private protected void Save(string name)
        {
            if (string.IsNullOrEmpty(Out)) return;
            Directory.CreateDirectory(Out);
            _doc.ExportAsFixedFormat(Path.Combine(Out, name + ".pdf"), Word.WdExportFormat.wdExportFormatPDF);
        }

    }

    public class QuyetDinhTests : WordTestBase
    {
        public QuyetDinhTests(WordHost h) : base(h) { }

        [Fact]
        public void Quyet_dinh_sai_duoc_chuan_hoa()
        {
            MessyDecision();
            Save("qd-truoc");
            var before = State();
            var r = Fix();
            Save("qd-sau");
            Assert.DoesNotContain(r.After.Issues, i => i.AutoFix);
            Assert.True(r.After.Issues.All(i => i.Severity == Severity.Hint), Dump(r.After.Issues));

            var m = r.After.Snapshot.Model;
            var text = string.Join("\n", m.Paragraphs.Select(p => p.Text));
            foreach (var s in new[] { "UBND TỈNH LÂM ĐỒNG", "Số: 5/QĐ-SNV", "Lâm Đồng, ngày 5 tháng 1 năm 2027", "Độc lập - Tự do - Hạnh phúc", "Căn cứ Luật Tổ chức chính quyền địa phương,",
                "Chánh Văn phòng Sở;", "Điều 1. Thành lập Tổ công tác chuyển đổi số của Sở Nội vụ, gồm", "a. Phân công", "- Lưu VT, TCCB", "KT. GIÁM ĐỐC", "NGUYỄN VĂN A" })
                Assert.Contains(s, text); // câu chữ của người soạn chỉ được nhắc, không tự đổi
            Assert.Equal(Tri.Mixed, m.Paragraphs.Single(p => p.Text.StartsWith("Nội dung có phần")).Bold);
            Assert.DoesNotContain(m.Paragraphs, p => p.Role == Role.National && p.UnitWidth * 13 > p.CellWidth);
            var sec = m.Sections[0];
            Assert.True(sec.PageNumberInHeader && !sec.PageNumberInFooter && !sec.PageNumberOnFirstPage && sec.PageNumberCentered);
            Assert.True(m.PageCount > 1);

            // Chạy lại không đổi gì.
            var once = State();
            Assert.Equal(0, Fix().Fixed);
            Assert.Equal(once, State());

            // Một lần hoàn tác trả về nguyên trạng.
            Assert.True(_doc.Undo(1));
            Assert.Equal(before, State());
        }

    }

    /// <summary>Những chỗ add-in phải tự thích ứng theo văn bản.</summary>
    public abstract class LinhDongBase : WordTestBase
    {
        protected LinhDongBase(WordHost h) : base(h) { }

        protected void Start(string[] agency)
        {
            Header(agency, new[] { "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", "Độc lập - Tự do - Hạnh phúc", "Lâm Đồng, ngày 15 tháng 01 năm 2027" });
            Add("");
            Add("KẾ HOẠCH");
            Add("Triển khai chuyển đổi số năm 2027");
            Add("");
        }

        protected Word.Paragraph At(string starts) { return _doc.Paragraphs.Cast<Word.Paragraph>().First(p => p.Range.Text.StartsWith(starts)); }

        protected static int Page(Word.Range r) { return (int)r.get_Information(Word.WdInformation.wdActiveEndPageNumber); }

        protected static void Near(double want, double got) { Assert.True(Math.Abs(want - got) < 0.2, want + " khác " + got); }

        protected void Stable()
        {
            var once = State();
            Assert.Equal(0, Fix().Fixed);
            Assert.Equal(once, State());
        }
    }

    public class LinhDongNoiDungTests : LinhDongBase
    {
        public LinhDongNoiDungTests(WordHost h) : base(h) { }

        [Fact]
        public void De_muc_va_danh_sach_theo_thoi_quen_van_ban()
        {
            Start(new[] { "UBND TỈNH LÂM ĐỒNG", "TRUNG TÂM PHÁT TRIỂN HẠ TẦNG KỸ THUẬT", "VÀ DỊCH VỤ ĐÔ THỊ", "Số: 15/KH-TTHT" });
            for (int k = 1; k <= 3; k++)
            {
                Add(new[] { "I", "II", "III" }[k - 1] + ". Nội dung phần thứ " + k).Font.Bold = 1;
                for (int j = 0; j < 3; j++)
                {
                    var r = Add("- Việc số " + k + "." + j + " được giao cho các phòng chuyên môn phối hợp thực hiện và báo cáo kết quả trước ngày cuối cùng của mỗi tháng;");
                    r.ParagraphFormat.LeftIndent = (float)Units.Cm(k == 3 && j == 2 ? 2.3 : 1.5);
                    r.ParagraphFormat.FirstLineIndent = (float)Units.Cm(-0.5);
                }
                Add("Đoạn văn thường của phần này chưa được thụt đầu dòng.");
            }
            Add("");
            Sign(new[] { "Nơi nhận:", "- Như trên;", "- Lưu: VT." }, new[] { "GIÁM ĐỐC", "", "", "", "Nguyễn Văn A" });
            Save("ld-demuc-truoc");
            var r1 = Fix();
            Save("ld-demuc-sau");
            Assert.True(r1.After.Issues.All(i => i.Severity == Severity.Hint && !i.AutoFix), Dump(r1.After.Issues));
            Assert.Equal("II. Nội dung phần thứ 2\r", At("II.").Range.Text);
            foreach (var t in new[] { "- Việc số 1.0", "- Việc số 3.2" }) // dòng lệch được kéo về cùng kiểu
            {
                Near(Units.Cm(1.5), At(t).LeftIndent);
                Near(Units.Cm(-0.5), At(t).FirstLineIndent);
            }
            Near(Units.Cm(1.27), At("Đoạn văn").FirstLineIndent);
            Assert.Equal(Role.Agency, r1.After.Snapshot.Model.Paragraphs.Single(p => p.Text.StartsWith("VÀ DỊCH")).Role);
            Stable();

            // Bấm sửa gợi ý: cả nhóm về chuẩn.
            var c = Engine.Check(_doc, new Settings());
            Assert.True(Engine.FixOne(_doc, c, c.Issues.Single(i => i.Fix?.Kind == FixKind.FirstLine)));
            Assert.All(_doc.Paragraphs.Cast<Word.Paragraph>().Where(p => p.Range.Text.StartsWith("- Việc")), p => Near(Units.Cm(1.27), p.FirstLineIndent));
        }

        [Fact]
        public void Nhieu_nguoi_ky_ba_cot()
        {
            Start(new[] { "SỞ NỘI VỤ", "Số: 15/KH-SNV" });
            Add("Nội dung của kế hoạch được các bên thống nhất.");
            Add(""); Add("");
            var t = _doc.Tables.Add(_doc.Paragraphs[_doc.Paragraphs.Count].Range, 1, 3);
            t.Cell(1, 1).Range.Text = "NGƯỜI LẬP BIỂU\r\r\r\rLê Thị C";
            t.Cell(1, 2).Range.Text = "KẾ TOÁN TRƯỞNG\r\r\r\rTrần Văn B";
            t.Cell(1, 3).Range.Text = "GIÁM ĐỐC\rỦy viên Hội đồng\r\r\rNguyễn Văn A";
            var r = Fix();
            Save("ld-bacot");
            var ps = r.After.Snapshot.Model.Paragraphs;
            Assert.True(r.After.Issues.All(i => i.Severity == Severity.Hint || i.Message.Contains("\"Nơi nhận\"")), Dump(r.After.Issues));
            Assert.Equal(3, ps.Count(p => p.Role == Role.SignName && p.Bold == Tri.Yes && p.Align == Align.Center));
            Assert.Equal(3, ps.Count(p => p.Role == Role.SignTitle && p.Bold == Tri.Yes));
            Assert.Equal(1, ps.Count(p => p.IsBlank && !p.InTable && p.Index > ps.First(x => x.Text.StartsWith("Nội dung")).Index && p.Index < ps.First(x => x.Role == Role.SignTitle).Index));
            Stable();
        }
    }

    public class LinhDongTrangTests : LinhDongBase
    {
        public LinhDongTrangTests(WordHost h) : base(h) { }

        /// <summary>Bỏ dòng cuối (thông tin trang): văn bản sang trang 2 thì được thêm số trang là đúng.</summary>
        private static string Paragraphs(string state) { return state.Substring(0, state.TrimEnd().LastIndexOf('\n')); }

        /// <summary>Thêm dần nội dung cho tới khi chữ ký chớm sang trang 2, rồi để add-in xử lý.</summary>
        [Theory]
        [InlineData(1.5, true)]
        [InlineData(1, false)]
        public void Chu_ky_khong_dung_le(double line, bool canFit)
        {
            Start(new[] { "UBND TỈNH LÂM ĐỒNG", "SỞ NỘI VỤ", "Số: 15/KH-SNV" });
            Add("Nội dung mở đầu của kế hoạch.");
            Add("");
            Sign(new[] { "Nơi nhận:", "- Như trên;", "- Lưu: VT." }, new[] { "GIÁM ĐỐC", "", "", "", "Nguyễn Văn A" });
            Engine.FixAll(_doc, new Settings(), i => true, "chuẩn bị", false);
            var first = At("Nội dung mở đầu");
            first.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
            first.LineSpacing = (float)(12 * line);
            first.SpaceAfter = 6;
            int n = line > 1 ? 10 : 16;
            At("Nội dung mở đầu").Range.InsertBefore(string.Concat(Enumerable.Range(1, n).Select(k => "Dòng nội dung ngắn số " + k + ".\r")));
            Assert.Equal(1, Page(_doc.Tables[2].Range));
            while (Page(_doc.Tables[2].Range) < 2 && n < 60)
            {
                At("Nội dung mở đầu").Range.InsertBefore("Dòng nội dung ngắn số " + ++n + ".\r");
                _doc.Repaginate();
            }
            Assert.Equal(2, Page(_doc.Tables[2].Range));
            // Thêm vài dòng nữa để co các dòng trống cũng không đủ chỗ.
            if (!canFit) At("Nội dung mở đầu").Range.InsertBefore("Dòng nội dung thêm.\rDòng nội dung thêm.\r");
            Save("ld-chuky-truoc-" + line);
            var before = State();
            var r = Fix();
            Save("ld-chuky-sau-" + line);
            Assert.True(r.After.Issues.All(i => i.Severity == Severity.Hint), Dump(r.After.Issues));
            var start = _doc.Range(_doc.Tables[2].Range.Start, _doc.Tables[2].Range.Start);
            Assert.Equal(canFit ? 1 : 2, Page(_doc.Tables[2].Range));
            Assert.Equal(Page(_doc.Tables[2].Range), Page(start));
            if (!canFit)
            {
                // Không kéo về được thì hai dòng nội dung đi cùng, giãn dòng giữ như cũ.
                int onLast = _doc.Paragraphs.Cast<Word.Paragraph>().Count(p => p.Range.Text.Contains("ội dung") && Page(p.Range) == 2);
                Assert.True(onLast >= 2, "Số dòng đi cùng: " + onLast);
                Assert.Equal(Paragraphs(before), Paragraphs(State()));
            }
            Stable();
        }
    }

    public class DangVaBangMaTests : WordTestBase
    {
        public DangVaBangMaTests(WordHost h) : base(h) { }

        [Fact]
        public void Van_ban_Dang_sai_duoc_chuan_hoa()
        {
            Header(new[] { "ĐẢNG BỘ TỈNH LÂM ĐỒNG", "ĐẢNG UỶ ĐẶC KHU PHÚ QUÝ", "Số: 5-BC/ĐU" }, new[] { "ĐẢNG CỘNG SẢN VIỆT NAM", "Phú Quý, ngày 3 tháng 2 năm 2027" });
            Add("BÁO CÁO").ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            Add("kết quả công tác xây dựng Đảng quý I").ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            Add("");
            Add("Thực hiện chương trình công tác năm, Đảng uỷ báo cáo kết quả như sau:");
            Add("I- Kết quả đạt được");
            Add("1. Công tác chính trị tư tưởng được quan tâm thực hiện.");
            Sign(new[] { "Nơi nhận:", "- Ban Thường vụ Tỉnh uỷ", "- Lưu Văn phòng Đảng uỷ" }, new[] { "TM. BAN THƯỜNG VỤ", "PHÓ BÍ THƯ", "", "", "Trần Thị B" });
            var r = Fix();
            Save("dang-sau");
            Assert.Equal("dang", r.After.Profile.Id);
            Assert.True(r.After.Issues.All(i => i.Severity == Severity.Hint), Dump(r.After.Issues));
            var ps = r.After.Snapshot.Model.Paragraphs;
            Assert.Contains(ps, p => p.Text == "*");
            Assert.Contains(ps, p => p.Text == "-----");
            Assert.Contains(ps, p => p.Text == "Số 5-BC/ĐU");
            Assert.Contains(ps, p => p.Text == "T/M BAN THƯỜNG VỤ");
            Assert.Equal(0, Fix().Fixed);
        }

        [Fact]
        public void Phong_TCVN3_duoc_chuyen_va_giu_kieu_chu()
        {
            _doc = _app.Documents.Add();
            var r = Add("Céng hßa x· héi chñ nghÜa ViÖt Nam vµ nh÷ng ng­êi d©n");
            r.Font.Name = ".VnTime";
            _doc.Range(r.Start, r.Start + 7).Font.Bold = 1;
            var f = Fix();
            var p = f.After.Snapshot.Model.Paragraphs[0];
            Assert.Equal("Cộng hòa xã hội chủ nghĩa Việt Nam và những người dân", p.Text);
            Assert.Equal("Times New Roman", p.Font);
            Assert.Equal(1, Math.Abs(_doc.Range(0, 4).Font.Bold));
            Assert.Equal(0, _doc.Range(12, 20).Font.Bold);
        }

    }

    public class AnToanTests : WordTestBase
    {
        public AnToanTests(WordHost h) : base(h) { }

        [Fact]
        public void Bang_so_lieu_va_doan_co_truong_khong_bi_dong_vao()
        {
            MessyDecision();
            var at = _doc.Paragraphs.Cast<Word.Paragraph>().First(p => p.Range.Text.StartsWith("Điều 2")).Range;
            at.InsertParagraphBefore();
            var t = _doc.Tables.Add(at.Paragraphs[1].Range, 2, 2);
            t.Range.Font.Size = 9;
            t.Cell(1, 1).Range.Text = "1. Tên  cột";
            t.Cell(1, 1).Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphRight;
            var fp = Add("Ngày  lập: ");
            _doc.Fields.Add(_doc.Range(fp.End - 1, fp.End - 1), Word.WdFieldType.wdFieldDate);
            Fix();
            var c = _doc.Tables[2].Cell(1, 1).Range;
            Assert.Equal("1. Tên  cột\r\a", c.Text);
            Assert.Equal(9, c.Font.Size);
            Assert.Equal("Times New Roman", c.Font.Name);
            Assert.Equal(Word.WdParagraphAlignment.wdAlignParagraphRight, c.ParagraphFormat.Alignment);
            Assert.Contains(_doc.Fields.Cast<Word.Field>(), f => f.Type == Word.WdFieldType.wdFieldDate);
        }

        [Fact]
        public void Net_ve_co_san_khong_bi_ke_them()
        {
            MessyDecision();
            var t = _doc.Tables[1];
            _doc.Shapes.AddLine(320, 90, 450, 90, t.Cell(1, 2).Range.Paragraphs[2].Range);
            _doc.Shapes.AddLine(100, 90, 160, 90, t.Cell(1, 1).Range.Paragraphs[2].Range);
            var c = Engine.Check(_doc, new Settings());
            Assert.Single(c.Issues, i => i.Fix?.Kind == FixKind.InsertRule); // chỉ còn thiếu dưới trích yếu
        }

        [Fact]
        public void Van_ban_bi_khoa_thi_tu_choi()
        {
            _doc = _app.Documents.Add();
            Assert.Null(Engine.WhyReadOnly(_doc));
            _doc.Protect(Word.WdProtectionType.wdAllowOnlyReading);
            Assert.NotNull(Engine.WhyReadOnly(_doc));
            _doc.Unprotect();
        }

    }

    public class MauHanhChinhTests : MauTests
    {
        public MauHanhChinhTests(WordHost h) : base(h) { }
        public static IEnumerable<object[]> Types() { return TemplateBuilder.Types(Profile.Nd30).Select(t => new object[] { t }); }
        [Theory, MemberData(nameof(Types))]
        public void Mau_tu_qua_duoc_kiem_tra(string type) { Check("nd30", type); }
    }

    public class MauDangTests : MauTests
    {
        public MauDangTests(WordHost h) : base(h) { }
        public static IEnumerable<object[]> Types() { return TemplateBuilder.Types(Profile.Dang).Select(t => new object[] { t }); }
        [Theory, MemberData(nameof(Types))]
        public void Mau_tu_qua_duoc_kiem_tra(string type) { Check("dang", type); }
    }

    public abstract class MauTests : WordTestBase
    {
        protected MauTests(WordHost h) : base(h) { }

        protected void Check(string id, string type)
        {
            var party = id == "dang";
            var a = party
                ? new AgencyInfo { Parent = "ĐẢNG BỘ TỈNH LÂM ĐỒNG", Agency = "ĐẢNG UỶ ĐẶC KHU PHÚ QUÝ", Code = "ĐU", Place = "Phú Quý", Authority = "T/M BAN THƯỜNG VỤ", Title = "PHÓ BÍ THƯ", Name = "Trần Thị B", Recipients = "Ban Thường vụ Tỉnh uỷ" }
                : new AgencyInfo { Parent = "UBND TỈNH LÂM ĐỒNG", Agency = "SỞ NỘI VỤ", Code = "SNV", Unit = "VP", Place = "Lâm Đồng", Authority = "KT. GIÁM ĐỐC", Title = "PHÓ GIÁM ĐỐC", Name = "Nguyễn Văn A", Recipients = "Giám đốc Sở" };
            var st = new Settings();
            _doc = TemplateBuilder.Create(_app, new TemplateData
            {
                Profile = Profile.ById(id), Type = type, Agency = a, Abstract = "thực hiện nhiệm vụ chuyển đổi số năm 2027",
                To = type == "Công văn" ? new List<string> { "Sở Tài chính", "Sở Xây dựng" } : new List<string> { "Sở Tài chính" }
            }, st);
            Save(id + "-" + Vn.Fold(type).Replace(" ", "").ToLowerInvariant());
            var c = Engine.Check(_doc, st);
            Assert.Equal(id, c.Profile.Id);
            Assert.True(c.Issues.All(i => i.Severity == Severity.Hint), Dump(c.Issues) + "\n" + string.Join("\n", c.Snapshot.Model.Paragraphs.Select(p => p.Table + "/" + p.Row + "/" + p.Column + " " + p.Role + " " + p.Text)));
            Assert.Equal(1, c.Snapshot.Model.PageCount);
            // Đường kẻ phải là viền đoạn nằm ngay dưới dòng chữ, không phải viền của ô.
            var ps = c.Snapshot.Model.Paragraphs;
            Assert.True(type == "Công văn" || ps.Any(p => p.Role == Role.Abstract));
            if (type == "Quyết định") Assert.Contains(ps, p => p.Role == Role.Authority && p.Text == (party ? "BAN THƯỜNG VỤ ĐẢNG UỶ ĐẶC KHU PHÚ QUÝ" : "GIÁM ĐỐC SỞ NỘI VỤ"));
            var above = ps.First(p => p.Role == (party ? Role.PartyTitle : Role.Motto));
            Assert.Equal(Role.Separator, ps[above.Index + 1].Role);
            Assert.Equal(Word.WdLineStyle.wdLineStyleNone, _doc.Tables[1].Cell(1, 2).Borders[Word.WdBorderType.wdBorderTop].LineStyle);
        }
    }
}
