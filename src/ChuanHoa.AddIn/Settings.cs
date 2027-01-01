using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using ChuanHoa.Core;

namespace ChuanHoa.AddIn
{
    [DataContract]
    public sealed class Choice
    {
        [DataMember] public double HeaderSize;
        [DataMember] public double BodySize;
        [DataMember] public double FirstLineCm;
        [DataMember] public double LineSpacing;
        [DataMember] public double SpaceAfter;

        public static Choice Default(Profile p)
        {
            return new Choice { HeaderSize = p.HeaderSize.Default, BodySize = p.Body.Size.Default, FirstLineCm = p.Body.FirstLine[0], LineSpacing = p.Body.Line.Default, SpaceAfter = p.Body.MinSpacing };
        }
    }

    /// <summary>Thông tin cơ quan được nhớ giữa các lần tạo văn bản.</summary>
    [DataContract]
    public sealed class AgencyInfo
    {
        [DataMember] public string Parent = "", Agency = "", Code = "", Unit = "", Place = "", Authority = "", Title = "", Name = "", Recipients = "";
    }

    [DataContract]
    public sealed class Settings
    {
        /// <summary>"auto", "nd30" hoặc "dang".</summary>
        [DataMember] public string ProfileId = "auto";
        [DataMember] public Choice Nd30;
        [DataMember] public Choice Dang;
        [DataMember] public AgencyInfo AgencyNd30;
        [DataMember] public AgencyInfo AgencyDang;

        public Settings() { Fill(new StreamingContext()); }

        // DataContract không gọi hàm dựng khi nạp lại.
        [OnDeserialized]
        private void Fill(StreamingContext c)
        {
            if (string.IsNullOrEmpty(ProfileId)) ProfileId = "auto";
            Nd30 = Nd30 ?? Choice.Default(Profile.Nd30);
            Dang = Dang ?? Choice.Default(Profile.Dang);
            AgencyNd30 = AgencyNd30 ?? new AgencyInfo();
            AgencyDang = AgencyDang ?? new AgencyInfo();
        }

        public Profile FixedProfile { get { return ProfileId == "auto" ? null : Profile.ById(ProfileId); } }
        public Choice ChoiceFor(Profile p) { return p.IsParty ? Dang : Nd30; }
        public AgencyInfo AgencyFor(Profile p) { return p.IsParty ? AgencyDang : AgencyNd30; }

        public CheckOptions OptionsFor(Profile p)
        {
            var c = ChoiceFor(p);
            return new CheckOptions { HeaderSize = c.HeaderSize, BodySize = c.BodySize, FirstLineCm = c.FirstLineCm, LineSpacing = c.LineSpacing, SpaceAfter = c.SpaceAfter };
        }

        private static string FilePath
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ChuanHoaVanBan", "settings.json"); }
        }

        public static Settings Load()
        {
            try
            {
                if (File.Exists(FilePath))
                    using (var s = File.OpenRead(FilePath))
                        return (Settings)new DataContractJsonSerializer(typeof(Settings)).ReadObject(s);
            }
            catch (Exception e) { Log.Write(e); }
            return new Settings();
        }

        public void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                using (var s = File.Create(FilePath)) new DataContractJsonSerializer(typeof(Settings)).WriteObject(s, this);
            }
            catch (Exception e) { Log.Write(e); }
        }
    }
}
