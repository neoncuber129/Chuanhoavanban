using System.Collections.Generic;

namespace ChuanHoa.Core
{
    public enum Severity
    {
        /// <summary>Trái quy định.</summary>
        Error,
        /// <summary>Chưa đồng bộ hoặc nên sửa.</summary>
        Warning,
        /// <summary>Gợi ý, người dùng tự quyết.</summary>
        Hint
    }

    public enum FixKind
    {
        None,
        // Cấp đoạn
        Font, Size, Bold, Italic, Underline, PrefixBold, PrefixItalic, BlackText,
        Align, FirstLine, LeftIndent, RightIndent, SpaceBefore, SpaceAfter, LineSpacing,
        ReplaceText, UpperCase, ConvertLegacy,
        /// <summary>Chỉnh bề rộng cột của bảng phần đầu/chữ ký. Value: bề rộng tối thiểu của cột phải.</summary>
        FitTable,
        InsertRule, InsertMark, DeleteParagraph,
        // Cấp trang
        PaperSize, Margins, HeaderDistance, PageNumber
    }

    public sealed class Fix
    {
        public FixKind Kind;
        public double Value;
        public string Text;
        /// <summary>ReplaceText: vị trí và độ dài trong đoạn. PrefixBold, PrefixItalic: độ dài phần đầu đoạn cần đổi.</summary>
        public int Start, Length;
        /// <summary>ReplaceText: chuỗi phải đang có ở vị trí đó, dùng để đối chiếu trước khi sửa.</summary>
        public string Expect;
        public LineRule LineRule;
        /// <summary>FirstLine: độ lùi của cả đoạn. FitTable: bề rộng cột trái cần để không xuống dòng.</summary>
        public double Left;
    }

    public sealed class Issue
    {
        public Severity Severity;
        /// <summary>Chỉ số đoạn, hoặc -1 nếu là lỗi cấp trang.</summary>
        public int Paragraph = -1;
        public int Section = -1;
        public Role Role;
        public string Message;
        /// <summary>Lỗi gõ/chính tả, không phải lỗi thể thức.</summary>
        public bool Typing;
        /// <summary>Điều khoản làm căn cứ.</summary>
        public string Reference;
        public Fix Fix;
        /// <summary>Các đoạn khác cùng kiểu, sửa chung với đoạn này.</summary>
        public List<int> Also;
        /// <summary>Được phép sửa hàng loạt. false: chỉ sửa khi người dùng bấm vào từng lỗi.</summary>
        public bool Auto = true;

        public bool CanFix { get { return Fix != null && Fix.Kind != FixKind.None; } }
        public bool AutoFix { get { return CanFix && Auto; } }

        public override string ToString()
        {
            return Severity + " ¶" + Paragraph + " [" + Role + "] " + Message;
        }
    }
}
