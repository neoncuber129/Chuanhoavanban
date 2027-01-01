using System;
using System.Collections.Generic;

namespace ChuanHoa.Core.Tests
{
    /// <summary>Dựng mô hình văn bản đúng chuẩn để từng test làm sai một chỗ.</summary>
    internal sealed class Docs
    {
        public readonly DocumentModel M = new DocumentModel();
        private readonly bool _party;
        private int _table = -1;

        private Docs(bool party)
        {
            _party = party;
            M.Sections.Add(new SectionInfo { PageNumberInHeader = true, PageNumberCentered = true, PageNumberSize = 14 });
        }

        private ParagraphInfo P(string t, double size, string style = "", Align a = Align.Center, int col = 0)
        {
            var p = new ParagraphInfo
            {
                Index = M.Paragraphs.Count, Text = t, Size = size, Align = a, Table = _table, Column = col, Row = _table < 0 ? 0 : 1,
                Bold = style.Contains("b") ? Tri.Yes : Tri.No, Italic = style.Contains("i") ? Tri.Yes : Tri.No,
                Underline = style.Contains("u") ? Tri.Yes : Tri.No, HasLine = style.Contains("_")
            };
            M.Paragraphs.Add(p);
            return p;
        }

        public ParagraphInfo Body(string t, string style = "")
        {
            var p = P(t, 14, style, Align.Justify);
            p.FirstLine = Units.Cm(_party ? 1 : 1.27);
            p.After = 6;
            if (_party) { p.LineRule = LineRule.Exactly; p.LineSpacing = 18; }
            p.PrefixBold = Tri.Yes;
            return p;
        }

        public ParagraphInfo this[string starts]
        {
            get
            {
                var p = M.Paragraphs.Find(x => x.Text.StartsWith(starts, StringComparison.Ordinal));
                if (p == null) throw new Exception("Không có đoạn: " + starts);
                return p;
            }
        }

        public List<Issue> Check() { return Checker.Check(M, _party ? Profile.Dang : Profile.Nd30); }

        public static Docs Decision()
        {
            var d = new Docs(false);
            d._table = 0;
            d.P("UBND TỈNH LÂM ĐỒNG", 13, "", Align.Center, 1);
            d.P("SỞ NỘI VỤ", 13, "b_", Align.Center, 1);
            d.P("Số: 05/QĐ-SNV", 13, "", Align.Center, 1);
            d.P("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 13, "b", Align.Center, 2);
            d.P("Độc lập - Tự do - Hạnh phúc", 14, "b_", Align.Center, 2);
            d.P("Lâm Đồng, ngày 05 tháng 01 năm 2027", 14, "i", Align.Center, 2);
            d._table = -1;
            d.P("", 14);
            d.P("QUYẾT ĐỊNH", 14, "b");
            d.P("Về việc thành lập Tổ công tác chuyển đổi số", 14, "b_");
            d.P("", 14);
            d.P("GIÁM ĐỐC SỞ NỘI VỤ", 14, "b");
            d.Body("Căn cứ Luật Tổ chức chính quyền địa phương;", "i");
            d.Body("Căn cứ Quyết định số 12/QĐ-UBND ngày 05 tháng 01 năm 2026 của Ủy ban nhân dân tỉnh;", "i");
            d.Body("Theo đề nghị của Chánh Văn phòng Sở.", "i");
            d.P("QUYẾT ĐỊNH:", 14, "b");
            d.Body("Điều 1. Thành lập Tổ công tác chuyển đổi số của Sở Nội vụ gồm các ông, bà có tên sau.");
            d.Body("1. Tổ trưởng chịu trách nhiệm trước Giám đốc Sở về hoạt động của Tổ.");
            d.Body("a) Phân công nhiệm vụ cho các thành viên;");
            d.Body("Điều 2. Quyết định này có hiệu lực kể từ ngày ký./.");
            d.P("", 14);
            d._table = 1;
            d.P("Nơi nhận:", 12, "bi", Align.Left, 1);
            d.P("- Như Điều 2;", 11, "", Align.Left, 1);
            d.P("- Lưu: VT, TCCB.", 11, "", Align.Left, 1);
            d.P("KT. GIÁM ĐỐC", 14, "b", Align.Center, 2);
            d.P("PHÓ GIÁM ĐỐC", 14, "b", Align.Center, 2);
            d.P("", 14, "", Align.Center, 2);
            d.P("", 14, "", Align.Center, 2);
            d.P("Nguyễn Văn A", 14, "b", Align.Center, 2);
            return d;
        }

        public static Docs PartyReport()
        {
            var d = new Docs(true);
            d._table = 0;
            d.P("ĐẢNG BỘ TỈNH LÂM ĐỒNG", 14, "", Align.Center, 1);
            d.P("ĐẢNG UỶ ĐẶC KHU PHÚ QUÝ", 14, "b", Align.Center, 1);
            d.P("*", 14, "", Align.Center, 1);
            d.P("Số 05-BC/ĐU", 14, "", Align.Center, 1);
            d.P("ĐẢNG CỘNG SẢN VIỆT NAM", 15, "b_", Align.Center, 2);
            d.P("Phú Quý, ngày 03 tháng 02 năm 2027", 14, "i", Align.Center, 2);
            d._table = -1;
            d.P("BÁO CÁO", 15, "b");
            d.P("kết quả công tác xây dựng Đảng quý I", 14, "b");
            d.P("-----", 14);
            d.Body("Thực hiện chương trình công tác năm, Đảng uỷ báo cáo kết quả như sau:");
            d.Body("I- Kết quả đạt được", "b");
            d.Body("1. Công tác chính trị tư tưởng được quan tâm thực hiện.");
            d._table = 1;
            d.P("Nơi nhận:", 14, "u", Align.Left, 1);
            d.P("- Ban Thường vụ Tỉnh uỷ;", 12, "", Align.Left, 1);
            d.P("- Lưu Văn phòng Đảng uỷ.", 12, "", Align.Left, 1);
            d.P("T/M BAN THƯỜNG VỤ", 14, "b", Align.Center, 2);
            d.P("PHÓ BÍ THƯ", 14, "", Align.Center, 2);
            d.P("", 14, "", Align.Center, 2);
            d.P("Trần Thị B", 14, "b", Align.Center, 2);
            return d;
        }
    }
}
