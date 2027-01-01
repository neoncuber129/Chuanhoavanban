using System.Collections.Generic;

namespace ChuanHoa.Core
{
    public enum Tri { No = 0, Yes = 1, Mixed = -1 }

    public enum Align { Left = 0, Center = 1, Right = 2, Justify = 3, Other = 9 }

    public enum LineRule { Single = 0, OneAndHalf = 1, Double = 2, AtLeast = 3, Exactly = 4, Multiple = 5 }

    /// <summary>Ảnh chụp một đoạn văn. Mọi độ dài tính bằng point.</summary>
    public sealed class ParagraphInfo
    {
        public int Index;
        /// <summary>Nội dung, không gồm dấu kết đoạn hay dấu kết ô.</summary>
        public string Text = "";
        /// <summary>Phần đánh số tự động của Word, ví dụ "1." hoặc "-".</summary>
        public string ListText = "";

        /// <summary>-1 nếu không nằm trong bảng.</summary>
        public int Table = -1;
        public int Row, Column;
        /// <summary>Bề rộng dành cho chữ trong ô và bề rộng cả bảng; 0 nếu không đo.</summary>
        public double CellWidth, TableWidth;
        /// <summary>Bề rộng dòng chữ nếu viết bằng chữ đậm cỡ 1pt, để suy ra bề rộng ở cỡ bất kỳ.</summary>
        public double UnitWidth;

        /// <summary>null khi trong đoạn có nhiều phông.</summary>
        public string Font = "Times New Roman";
        /// <summary>null khi trong đoạn có nhiều cỡ chữ.</summary>
        public double? Size = 14;
        public Tri Bold, Italic, Underline;
        /// <summary>Riêng đoạn "Điều n.": phần "Điều n." có đậm không.</summary>
        public Tri PrefixBold;
        public bool BlackText = true;

        public Align Align;
        public double FirstLine, Left, Right, Before, After;
        public LineRule LineRule;
        public double LineSpacing = 12;

        /// <summary>Có viền trên/dưới, hoặc có nét vẽ neo vào đoạn.</summary>
        public bool HasLine;
        /// <summary>Có hình, công thức, trường, chú thích: không sửa chữ trong đoạn.</summary>
        public bool HasObject;
        /// <summary>Có chữ dùng phông TCVN3/VNI. Text khi đó là nội dung đã giải mã.</summary>
        public bool LegacyFont;
        public bool PageBreakBefore;

        public Role Role;

        public bool InTable { get { return Table >= 0; } }
        public bool IsBlank { get { return Text.Trim(' ', '\t', '\u00A0', '\v').Length == 0 && ListText.Length == 0; } }
        public string Trimmed { get { return Text.Trim(' ', '\t', '\u00A0', '\v'); } }
    }

    public sealed class SectionInfo
    {
        public int Index;
        public double PageWidth = Units.Mm(210), PageHeight = Units.Mm(297);
        public double Top = Units.Mm(20), Bottom = Units.Mm(20), Left = Units.Mm(30), Right = Units.Mm(15);
        public double HeaderDistance = Units.Mm(10);
        public bool Landscape;
        public bool MirrorMargins;

        /// <summary>Số trang ở giữa lề trên.</summary>
        public bool PageNumberInHeader;
        public bool PageNumberCentered;
        public double? PageNumberSize;
        public bool PageNumberInFooter;
        public bool PageNumberOnFirstPage;
        /// <summary>Chân/đầu trang chẵn lẻ khác nhau, hoặc số trang nằm trong khung vẽ: chỉ báo, không tự sửa.</summary>
        public bool ComplexHeader;
    }

    public sealed class DocumentModel
    {
        public readonly List<ParagraphInfo> Paragraphs = new List<ParagraphInfo>();
        public readonly List<SectionInfo> Sections = new List<SectionInfo>();
        public int PageCount = 1;
        /// <summary>Chỉ số đoạn mà mỗi nét vẽ tự do neo vào. Người soạn hay kéo nét vẽ tới chỗ cần, nên điểm neo chỉ là gần đúng.</summary>
        public readonly List<int> LineAnchors = new List<int>();

        public bool Has(Role r)
        {
            return Paragraphs.Exists(p => p.Role == r);
        }

        public ParagraphInfo First(Role r)
        {
            return Paragraphs.Find(p => p.Role == r);
        }
    }

    public static class Units
    {
        public static double Mm(double mm) { return mm * 72.0 / 25.4; }
        public static double Cm(double cm) { return cm * 720.0 / 25.4; }
        public static double ToMm(double pt) { return pt * 25.4 / 72.0; }
        public static double ToCm(double pt) { return pt * 2.54 / 72.0; }
    }
}
