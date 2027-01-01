namespace ChuanHoa.Core
{
    /// <summary>Lựa chọn của người dùng trong khoảng quy định cho phép. null: dùng mặc định của bộ quy định.</summary>
    public sealed class CheckOptions
    {
        public double? HeaderSize;
        public double? BodySize;
        public double? FirstLineCm;
        /// <summary>Hành chính: bội số dòng đơn (1 đến 1,5). Đảng: số point (18 đến 22).</summary>
        public double? LineSpacing;
        public double? SpaceAfter;
        /// <summary>Kèm gợi ý viết hoa và lỗi gõ.</summary>
        public bool Typing = true;
        /// <summary>Theo đúng chuẩn, không giữ cách trình bày riêng. Dùng khi tạo văn bản mới từ mẫu.</summary>
        public bool Strict;
    }
}
