using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace ChuanHoa.Core
{
    [DataContract]
    public sealed class RangeSpec
    {
        [DataMember(Name = "min")] public double Min;
        [DataMember(Name = "max")] public double Max;
        [DataMember(Name = "default")] public double Default;

        public bool Contains(double v, double tolerance = 0.05)
        {
            return v >= Min - tolerance && v <= Max + tolerance;
        }
    }

    [DataContract]
    public sealed class PageSpec
    {
        [DataMember(Name = "widthMm")] public double Width;
        [DataMember(Name = "heightMm")] public double Height;
        [DataMember(Name = "topMm")] public RangeSpec Top;
        [DataMember(Name = "bottomMm")] public RangeSpec Bottom;
        [DataMember(Name = "leftMm")] public RangeSpec Left;
        [DataMember(Name = "rightMm")] public RangeSpec Right;
        /// <summary>Khoảng cách từ số trang tới mép giấy; null nếu không quy định.</summary>
        [DataMember(Name = "headerDistanceMm")] public double? HeaderDistance;
        [DataMember(Name = "pageNumberSize")] public RangeSpec PageNumberSize;
        [DataMember(Name = "marginRef")] public string MarginRef;
        [DataMember(Name = "pageNumberRef")] public string PageNumberRef;
    }

    [DataContract]
    public sealed class BodySpec
    {
        [DataMember(Name = "size")] public RangeSpec Size;
        /// <summary>Các mức thụt đầu dòng chấp nhận được, mức đầu là mặc định.</summary>
        [DataMember(Name = "firstLineCm")] public double[] FirstLine;
        [DataMember(Name = "firstLineToleranceCm")] public double FirstLineTolerance;
        [DataMember(Name = "minSpacingPt")] public double MinSpacing;
        /// <summary>"lines": tính theo bội số dòng đơn; "exactly": tính bằng point.</summary>
        [DataMember(Name = "lineMode")] public string LineMode;
        [DataMember(Name = "line")] public RangeSpec Line;
        [DataMember(Name = "ref")] public string Ref;
    }

    [DataContract]
    public sealed class RoleSpec
    {
        [DataMember(Name = "role")] public string RoleName;
        [DataMember(Name = "name")] public string Name;
        [DataMember(Name = "min")] public double Min;
        [DataMember(Name = "max")] public double Max;
        /// <summary>
        /// Cỡ chữ phải đi theo cỡ nền: "body+0", "header+1"... Bỏ trống thì mọi giá trị trong [min, max] đều được.
        /// </summary>
        [DataMember(Name = "follow")] public string Follow;
        [DataMember(Name = "upper")] public bool Upper;
        /// <summary>null: không quy định, không kiểm tra.</summary>
        [DataMember(Name = "bold")] public bool? Bold;
        [DataMember(Name = "italic")] public bool? Italic;
        [DataMember(Name = "underline")] public bool? Underline;
        [DataMember(Name = "center")] public bool Center;
        /// <summary>Đường kẻ bên dưới, tính theo tỉ lệ độ dài dòng chữ; 0 là không có.</summary>
        [DataMember(Name = "ruleFraction")] public double RuleFraction;
        /// <summary>Dấu ngăn cách bên dưới: "*" hoặc "-----".</summary>
        [DataMember(Name = "mark")] public string Mark;
        [DataMember(Name = "ref")] public string Ref;
        /// <summary>
        /// Thuộc tính được giữ theo cách trình bày thống nhất của văn bản: "bold", "upper", "align", "size", "indent".
        /// </summary>
        [DataMember(Name = "flex")] public string[] Flex;

        public bool IsFlexible(string attr) { return Flex != null && Array.IndexOf(Flex, attr) >= 0; }

        public Role Role { get { return (Role)Enum.Parse(typeof(Role), RoleName); } }
    }

    [DataContract]
    public sealed class DocTypeSpec
    {
        [DataMember(Name = "name")] public string Name;
        [DataMember(Name = "code")] public string Code;
    }

    /// <summary>Một bộ quy định thể thức, nạp từ tệp JSON.</summary>
    [DataContract]
    public sealed class Profile
    {
        [DataMember(Name = "id")] public string Id;
        [DataMember(Name = "name")] public string Name;
        [DataMember(Name = "source")] public string Source;
        [DataMember(Name = "page")] public PageSpec Page;
        [DataMember(Name = "headerSize")] public RangeSpec HeaderSize;
        [DataMember(Name = "body")] public BodySpec Body;
        [DataMember(Name = "roles")] public List<RoleSpec> RoleList;
        [DataMember(Name = "docTypes")] public List<DocTypeSpec> DocTypes;
        [DataMember(Name = "signPrefixes")] public List<string> SignPrefixes;
        [DataMember(Name = "appendixRoman")] public bool AppendixRoman;

        private Dictionary<Role, RoleSpec> _map;

        public bool IsParty { get { return Id == "dang"; } }

        public RoleSpec this[Role r]
        {
            get
            {
                RoleSpec s;
                return _map.TryGetValue(r, out s) ? s : null;
            }
        }

        private static readonly Lazy<Profile> _nd30 = new Lazy<Profile>(() => LoadEmbedded("nd30.json"));
        private static readonly Lazy<Profile> _dang = new Lazy<Profile>(() => LoadEmbedded("dang-hd05.json"));

        public static Profile Nd30 { get { return _nd30.Value; } }
        public static Profile Dang { get { return _dang.Value; } }

        public static Profile ById(string id)
        {
            return id == "dang" ? Dang : Nd30;
        }

        private static Profile LoadEmbedded(string name)
        {
            using (var s = typeof(Profile).Assembly.GetManifestResourceStream(name))
                return Load(s);
        }

        public static Profile Load(Stream s)
        {
            string json;
            using (var r = new StreamReader(s, Encoding.UTF8)) json = r.ReadToEnd();
            var ser = new DataContractJsonSerializer(typeof(Profile));
            using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                var p = (Profile)ser.ReadObject(ms);
                p._map = new Dictionary<Role, RoleSpec>();
                foreach (var spec in p.RoleList) p._map.Add(spec.Role, spec);
                return p;
            }
        }
    }
}
