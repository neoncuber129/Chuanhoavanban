namespace ChuanHoa.Core
{
    /// <summary>Thành phần thể thức mà một đoạn văn bản đảm nhiệm.</summary>
    public enum Role
    {
        /// <summary>Không nhận diện chắc chắn: chỉ kiểm tra phông và màu chữ, không tự sửa bố cục.</summary>
        Unknown,
        Empty,
        /// <summary>Đoạn nằm trong bảng số liệu.</summary>
        DataTable,
        /// <summary>Đoạn rỗng có viền, dòng "-----" hoặc dấu "*" làm vạch ngăn cách.</summary>
        Separator,

        National, Motto, PartyTitle,
        ParentAgency, Agency, Number, PlaceDate,
        DocType, Abstract, LetterAbstract,

        KinhGui, KinhGuiItem,
        Authority, LegalBasis, Decide,
        Body, Part, PartTitle, Section, SectionTitle, RomanHeading,
        Article, Clause, Point,

        SignAuthority, SignTitle, SignName,
        RecipientLabel, RecipientItem,

        Appendix, AppendixTitle, AppendixNote,
        Urgency
    }

    public static class Roles
    {
        /// <summary>Các đoạn thuộc phần nội dung: áp dụng giãn dòng, cách đoạn.</summary>
        public static bool IsContent(Role r)
        {
            switch (r)
            {
                case Role.LegalBasis:
                case Role.Body:
                case Role.Part:
                case Role.PartTitle:
                case Role.Section:
                case Role.SectionTitle:
                case Role.RomanHeading:
                case Role.Article:
                case Role.Clause:
                case Role.Point:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>Các đoạn phải thụt đầu dòng và canh đều hai lề.</summary>
        public static bool IsIndented(Role r)
        {
            return r == Role.LegalBasis || r == Role.Body || r == Role.RomanHeading ||
                   r == Role.Article || r == Role.Clause || r == Role.Point;
        }
    }
}
