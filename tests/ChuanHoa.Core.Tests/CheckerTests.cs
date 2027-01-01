using System;
using System.Linq;
using Xunit;

namespace ChuanHoa.Core.Tests
{
    public class CheckerTests
    {
        private static string Dump(System.Collections.Generic.IEnumerable<Issue> l) { return string.Join("\n", l); }

        [Fact]
        public void Van_ban_dung_chuan_khong_co_loi()
        {
            var a = Docs.Decision().Check();
            Assert.True(a.Count == 0, Dump(a));
            var b = Docs.PartyReport().Check();
            Assert.True(b.Count == 0, Dump(b));
        }

        [Fact]
        public void Nhan_dien_quyet_dinh()
        {
            var d = Docs.Decision();
            d.Check();
            Assert.Equal(Role.ParentAgency, d["UBND"].Role);
            Assert.Equal(Role.Agency, d["SỞ NỘI"].Role);
            Assert.Equal(Role.Number, d["Số:"].Role);
            Assert.Equal(Role.PlaceDate, d["Lâm Đồng"].Role);
            Assert.Equal(Role.DocType, d["QUYẾT ĐỊNH"].Role);
            Assert.Equal(Role.Abstract, d["Về việc"].Role);
            Assert.Equal(Role.Authority, d["GIÁM ĐỐC SỞ"].Role);
            Assert.Equal(3, d.M.Paragraphs.Count(p => p.Role == Role.LegalBasis));
            Assert.Equal(Role.Decide, d["QUYẾT ĐỊNH:"].Role);
            Assert.Equal(Role.Article, d["Điều 1"].Role);
            Assert.Equal(Role.Clause, d["1. Tổ"].Role);
            Assert.Equal(Role.Point, d["a)"].Role);
            Assert.Equal(Role.RecipientItem, d["- Lưu"].Role);
            Assert.Equal(Role.SignAuthority, d["KT."].Role);
            Assert.Equal(Role.SignTitle, d["PHÓ"].Role);
            Assert.Equal(Role.SignName, d["Nguyễn"].Role);
        }

        [Fact]
        public void Tu_nhan_bo_quy_dinh()
        {
            Assert.Equal("nd30", Classifier.Detect(Docs.Decision().M).Id);
            Assert.Equal("dang", Classifier.Detect(Docs.PartyReport().M).Id);
        }

        [Fact]
        public void Ten_co_quan_nhieu_dong()
        {
            var d = Docs.Decision();
            d["UBND"].Text = "ỦY BAN NHÂN DÂN";
            d["SỞ NỘI"].Text = "TỈNH LÂM ĐỒNG";
            d.Check();
            Assert.Equal(Role.Agency, d["ỦY BAN"].Role);
            Assert.Equal(Role.Agency, d["TỈNH"].Role);
        }

        // Mỗi dòng: đoạn bị làm sai, nội dung mới, chuỗi phải có trong kết quả sau khi sửa.
        [Theory]
        [InlineData("Số:", "Số 5/QĐ-SNV", "Số: 05/QĐ-SNV")]
        [InlineData("Số:", "Số:5 / QĐ - SNV", "Số: 05/QĐ-SNV")]
        [InlineData("Lâm Đồng", "Lâm Đồng ngày 5 tháng 1 năm 2027", "Lâm Đồng, ngày 05 tháng 01 năm 2027")]
        [InlineData("Lâm Đồng", "Lâm Đồng, ngày 12 tháng 11 năm 2027", "Lâm Đồng, ngày 12 tháng 11 năm 2027")]
        [InlineData("Độc lập", "Độc lập – Tự do – Hạnh phúc", "Độc lập - Tự do - Hạnh phúc")]
        [InlineData("Căn cứ Luật", "Căn cứ Luật Tổ chức chính quyền địa phương,", "Căn cứ Luật Tổ chức chính quyền địa phương;")]
        [InlineData("Theo đề nghị", "Theo đề nghị của Chánh Văn phòng Sở;", "Theo đề nghị của Chánh Văn phòng Sở.")]
        [InlineData("- Như", "- Như Điều 2", "- Như Điều 2;")]
        [InlineData("- Lưu", "- Lưu VT, TCCB", "- Lưu: VT, TCCB.")]
        [InlineData("Nơi nhận", "Nơi nhận", "Nơi nhận:")]
        [InlineData("KT.", "KT GIÁM ĐỐC", "KT. GIÁM ĐỐC")]
        [InlineData("KT.", "K/T GIÁM ĐỐC", "KT. GIÁM ĐỐC")]
        [InlineData("Nguyễn", "NGUYỄN VĂN A", "Nguyễn Văn A")]
        [InlineData("Điều 2", "Điều 2: Quyết định này có hiệu lực kể từ ngày ký./.", "Điều 2. Quyết định này có hiệu lực kể từ ngày ký./.")]
        [InlineData("a)", "a. Phân công nhiệm vụ;", "a) Phân công nhiệm vụ;")]
        [InlineData("1. Tổ", "1) Tổ trưởng chịu trách nhiệm.", "1. Tổ trưởng chịu trách nhiệm.")]
        [InlineData("1. Tổ", "\t1. Tổ trưởng  chịu trách nhiệm .", "1. Tổ trưởng chịu trách nhiệm.")]
        public void Sua_cau_chu_hanh_chinh(string key, string bad, string good) { Wording(Docs.Decision(), key, bad, good); }

        [Theory]
        [InlineData("Số ", "Số: 5-BC/ĐU", "Số 05-BC/ĐU")]
        [InlineData("T/M", "TM. BAN THƯỜNG VỤ", "T/M BAN THƯỜNG VỤ")]
        [InlineData("- Lưu", "- Lưu Văn phòng Đảng uỷ", "- Lưu Văn phòng Đảng uỷ.")]
        public void Sua_cau_chu_dang(string key, string bad, string good) { Wording(Docs.PartyReport(), key, bad, good); }

        private static void Wording(Docs d, string key, string bad, string good)
        {
            var p = d[key];
            p.Text = bad;
            for (int pass = 0; pass < 4; pass++)
            {
                var edits = d.Check().Where(i => i.Paragraph == p.Index && i.CanFix && (i.AutoFix || !i.Typing) && i.Fix.Kind == FixKind.ReplaceText).ToList();
                int limit = int.MaxValue;
                foreach (var e in edits.OrderByDescending(i => i.Fix.Start))
                {
                    if (e.Fix.Start + e.Fix.Length > limit) continue;
                    Assert.Equal(e.Fix.Expect, p.Text.Substring(e.Fix.Start, e.Fix.Length));
                    p.Text = p.Text.Substring(0, e.Fix.Start) + e.Fix.Text + p.Text.Substring(e.Fix.Start + e.Fix.Length);
                    limit = e.Fix.Start;
                }
            }
            Assert.Equal(good, p.Text);
            Assert.DoesNotContain(d.Check(), i => i.Paragraph == p.Index && i.AutoFix);
        }

        /// <summary>Câu chữ thuộc quyền người soạn: có nhắc, có cách sửa, nhưng không tự sửa.</summary>
        [Theory]
        [InlineData("- Như", "- Như Điều 2")]
        [InlineData("- Lưu", "- Lưu VT, TCCB.")]
        [InlineData("Căn cứ Luật", "Căn cứ Luật Tổ chức chính quyền địa phương,")]
        [InlineData("Số:", "Số: 5/QĐ-SNV")]
        [InlineData("Lâm Đồng", "Lâm Đồng, ngày 5 tháng 1 năm 2027")]
        [InlineData("Nguyễn", "NGUYỄN VĂN A")]
        [InlineData("a)", "a. Phân công nhiệm vụ;")]
        public void Cau_chu_linh_dong_chi_nhac(string key, string bad)
        {
            var d = Docs.Decision();
            var p = d[key];
            p.Text = bad;
            var l = d.Check().Where(i => i.Paragraph == p.Index).ToList();
            Assert.NotEmpty(l);
            Assert.All(l, i => Assert.True(i.CanFix && !i.AutoFix && i.Severity == Severity.Hint, i.ToString()));
        }

        private static Docs Headings(params Action<ParagraphInfo>[] style)
        {
            var d = Docs.Decision();
            int at = d["Điều 2"].Index;
            for (int k = 0; k < style.Length; k++)
            {
                var h = d.Body("II. Kết quả thực hiện " + k, "b");
                d.M.Paragraphs.Remove(h); h.Table = -1;
                style[k](h);
                d.M.Paragraphs.Insert(at + k, h);
            }
            for (int k = 0; k < d.M.Paragraphs.Count; k++) d.M.Paragraphs[k].Index = k;
            return d;
        }

        [Fact]
        public void De_muc_thong_nhat_thi_giu()
        {
            Action<ParagraphInfo> own = p => { };
            var i = Assert.Single(Headings(own, own, own).Check());
            Assert.True(i.Severity == Severity.Hint && !i.Auto && i.Also.Count == 2 && i.Fix.Kind == FixKind.UpperCase && i.Message.StartsWith("3 "), i.ToString());
            Action<ParagraphInfo> mid = p => { p.Align = Align.Center; p.FirstLine = 0; p.Text = p.Text.ToUpper(); };
            Assert.Equal(FixKind.Align, Assert.Single(Headings(mid, mid).Check()).Fix.Kind);
        }

        [Fact]
        public void De_muc_lon_xon_hoac_chua_dinh_dang_thi_sua()
        {
            Action<ParagraphInfo> own = p => { }, upper = p => p.Text = p.Text.ToUpper(), raw = p => p.Bold = Tri.No;
            Assert.Contains(Headings(own, upper).Check(), i => i.AutoFix && i.Fix.Kind == FixKind.UpperCase);
            Assert.Contains(Headings(own).Check(), i => i.AutoFix && i.Fix.Kind == FixKind.UpperCase);
            var l = Headings(raw, raw, raw).Check();
            Assert.Equal(3, l.Count(i => i.AutoFix && i.Fix.Kind == FixKind.Bold));
            Assert.Equal(3, l.Count(i => i.AutoFix && i.Fix.Kind == FixKind.UpperCase));
        }

        private static Docs Dashes(params double[] leftCm)
        {
            var d = Docs.Decision();
            int at = d["Điều 2"].Index;
            for (int k = 0; k < leftCm.Length; k++)
            {
                var h = d.Body("- Nội dung công việc số " + k + ";");
                d.M.Paragraphs.Remove(h); h.Table = -1;
                h.Left = Units.Cm(leftCm[k]); h.FirstLine = Units.Cm(-0.5); h.Align = Align.Left;
                d.M.Paragraphs.Insert(at + k, h);
            }
            for (int k = 0; k < d.M.Paragraphs.Count; k++) d.M.Paragraphs[k].Index = k;
            return d;
        }

        [Fact]
        public void Danh_sach_thut_thong_nhat_thi_giu_lech_thi_dong_bo()
        {
            var i = Assert.Single(Dashes(1.5, 1.5, 1.5).Check());
            Assert.True(!i.Auto && i.Also.Count == 2, i.ToString());

            var one = Dashes(1.5, 1.5, 1.5, 1.5, 2.2).Check().Single(x => x.AutoFix);
            Assert.Equal(FixKind.FirstLine, one.Fix.Kind);
            Assert.Equal(Units.Cm(1.5), one.Fix.Left, 2);

            Assert.Equal(3, Dashes(1, 1.8, 2.4).Check().Count(x => x.AutoFix && x.Fix.Kind == FixKind.FirstLine && x.Fix.Left == 0));
            Assert.Equal(3, Dashes(6, 6, 6).Check().Count(x => x.AutoFix && x.Fix.Kind == FixKind.FirstLine)); // quá xa lề thì không giữ
        }

        [Fact]
        public void Co_quan_theo_chu_dam_cua_nguoi_soan()
        {
            var d = Docs.Decision();
            d["UBND"].Text = "BAN CHỈ HUY PHÒNG THỦ DÂN SỰ";
            d["SỞ NỘI"].Text = "CHI NHÁNH KHU VỰC I";
            d.Check();
            Assert.Equal(Role.ParentAgency, d["BAN CHỈ"].Role);
            Assert.Equal(Role.Agency, d["CHI NHÁNH"].Role);
        }

        [Fact]
        public void Bang_ky_ba_cot_va_chuc_vu_ghi_kem()
        {
            var d = Docs.Decision();
            var ps = d.M.Paragraphs;
            ps.RemoveAll(p => p.Table == 1);
            string[][] cols = { new[] { "NGƯỜI LẬP BIỂU", "(Ký, họ tên)", "", "", "Lê Thị C" }, new[] { "KẾ TOÁN TRƯỞNG", "", "", "", "Trần Văn B" }, new[] { "GIÁM ĐỐC", "Phó Chủ tịch Hội đồng", "", "", "Nguyễn Văn A" } };
            for (int c = 0; c < 3; c++)
                foreach (var t in cols[c]) ps.Add(new ParagraphInfo { Text = t, Table = 5, Row = 1, Column = c + 1, Bold = Tri.Yes, Align = Align.Center });
            for (int k = 0; k < ps.Count; k++) ps[k].Index = k;
            d.Check();
            Assert.Equal(3, ps.Count(p => p.Role == Role.SignName));
            Assert.Equal(3, ps.Count(p => p.Role == Role.SignTitle));
            Assert.Equal(Role.Unknown, d["(Ký"].Role);
            Assert.Equal(Role.Unknown, d["Phó Chủ"].Role);
        }

        [Fact]
        public void Khoang_trong_trong_bang()
        {
            var d = Docs.Decision();
            d["PHÓ"].After = 10;
            Assert.Empty(d.Check());
            d["PHÓ"].After = 20;
            Assert.False(Assert.Single(d.Check()).Auto);
            foreach (var k in new[] { "KT.", "PHÓ", "Nguyễn" }) d[k].After = 8; // khoảng cách mặc định của Word
            Assert.Equal(3, d.Check().Count(i => i.AutoFix && i.Fix.Kind == FixKind.SpaceAfter));
        }

        [Fact]
        public void Ten_co_quan_dai_duoc_nhuong_be_rong()
        {
            Action<Docs> wide = d =>
            {
                foreach (var p in d.M.Paragraphs.Where(x => x.Table == 0)) { p.TableWidth = 467; p.CellWidth = p.Column == 1 ? 150 : 317; }
                d["SỞ NỘI"].UnitWidth = 12.5; d["CỘNG"].UnitWidth = 21;
            };
            Has(wide, FixKind.FitTable);
            var ok = Docs.Decision(); wide(ok); ok["CỘNG"].UnitWidth = 24; // cột phải không còn dư
            Assert.DoesNotContain(ok.Check(), i => i.Fix?.Kind == FixKind.FitTable);
        }

        [Fact]
        public void Dinh_dang_sai_duoc_bao_va_co_cach_sua()
        {
            Has(d => d["Độc lập"].HasLine = false, FixKind.InsertRule);
            Has(d => d["SỞ NỘI"].Bold = Tri.No, FixKind.Bold);
            Has(d => d["1. Tổ"].FirstLine = 0, FixKind.FirstLine);
            Has(d => d["1. Tổ"].Align = Align.Left, FixKind.Align);
            Has(d => d["1. Tổ"].After = 0, FixKind.SpaceAfter);
            Has(d => d["1. Tổ"].LineRule = LineRule.Double, FixKind.LineSpacing);
            Has(d => d["1. Tổ"].Font = "Arial", FixKind.Font);
            Has(d => d["Điều 1"].PrefixBold = Tri.No, FixKind.PrefixBold);
            Has(d => d.M.Sections[0].Left = Units.Mm(25), FixKind.Margins);
            Has(d => d.M.Sections[0].PageWidth = Units.Mm(216), FixKind.PaperSize);
            Has(d => d.M.Sections[0].PageNumberOnFirstPage = true, FixKind.PageNumber);
            Has(d => d["CỘNG"].Size = 16, FixKind.Size);
        }

        private static void Has(Action<Docs> spoil, FixKind kind)
        {
            var d = Docs.Decision();
            spoil(d);
            var l = d.Check();
            Assert.True(l.Any(i => i.Fix != null && i.Fix.Kind == kind && i.AutoFix), kind + " thiếu trong:\n" + Dump(l));
        }

        [Fact]
        public void Gia_tri_trong_khoang_cho_phep_duoc_giu()
        {
            var d = Docs.Decision();
            foreach (var p in d.M.Paragraphs.Where(x => !x.InTable))
            {
                p.Size = 13;
                if (p.FirstLine > 0) p.FirstLine = Units.Cm(1);
                p.LineRule = LineRule.OneAndHalf;
            }
            foreach (var k in new[] { "KT.", "PHÓ", "Nguyễn" }) d[k].Size = 13;
            d.M.Sections[0].Top = Units.Mm(25); d.M.Sections[0].Left = Units.Mm(35);
            var l = d.Check();
            Assert.True(l.Count == 0, Dump(l));
        }

        [Fact]
        public void Co_chu_lech_nhau_phai_dong_bo()
        {
            var d = Docs.Decision();
            d["CỘNG"].Size = 12;
            var i = d.Check().Single(x => x.Paragraph == d["Độc lập"].Index);
            Assert.Equal(13, i.Fix.Value);
        }

        [Fact]
        public void Dong_trong_giua_noi_dung()
        {
            var d = Docs.Decision();
            int at = d["Điều 2"].Index;
            d.M.Paragraphs.Insert(at, new ParagraphInfo { Text = "" });
            for (int k = 0; k < d.M.Paragraphs.Count; k++) d.M.Paragraphs[k].Index = k;
            var l = d.Check();
            Assert.Single(l, i => i.Fix?.Kind == FixKind.DeleteParagraph);
            Assert.Equal(at, l.Single().Paragraph);

            // Trước khối chữ ký: giữ dòng đầu, bỏ dòng thừa.
            d = Docs.Decision();
            at = d["Nơi nhận"].Index;
            d.M.Paragraphs.Insert(at, new ParagraphInfo { Text = "" });
            for (int k = 0; k < d.M.Paragraphs.Count; k++) d.M.Paragraphs[k].Index = k;
            Assert.Equal(at, Assert.Single(d.Check()).Paragraph);
        }

        [Fact]
        public void Bang_so_lieu_chi_kiem_tra_phong()
        {
            var d = Docs.Decision();
            d.M.Paragraphs.Add(new ParagraphInfo { Index = d.M.Paragraphs.Count, Text = "1. ten  cot", Table = 9, Row = 1, Column = 1, Size = 9, Bold = Tri.Yes });
            Assert.Empty(d.Check());
        }

        [Fact]
        public void Van_ban_quy_pham_bi_canh_bao()
        {
            var d = Docs.Decision();
            d["QUYẾT ĐỊNH"].Text = "THÔNG TƯ";
            Assert.Contains(d.Check(), i => i.Message.Contains("quy phạm pháp luật"));
        }

        [Fact]
        public void Quoc_hieu_bi_xuong_dong_vi_cot_hep()
        {
            Has(d => { var p = d["CỘNG"]; p.UnitWidth = 21; p.CellWidth = 220; p.TableWidth = 450; }, FixKind.FitTable);
            Has(d => { foreach (var p in d.M.Paragraphs.Where(x => x.InTable)) { p.CellWidth = 300; p.TableWidth = 600; } }, FixKind.FitTable);
        }

        [Fact]
        public void Bien_ban_co_hai_nguoi_ky()
        {
            var d = Docs.Decision();
            var ps = d.M.Paragraphs;
            ps.RemoveAll(p => p.Table == 1);
            string[][] cols = { new[] { "THƯ KÝ", "", "", "Họ và tên" }, new[] { "CHỦ TỌA", "", "", "Nguyễn Văn A" } };
            for (int c = 0; c < 2; c++)
                foreach (var t in cols[c]) ps.Add(new ParagraphInfo { Text = t, Table = 5, Row = 1, Column = c + 1, Bold = Tri.Yes, Align = Align.Center });
            ps.Add(new ParagraphInfo { Text = "Nơi nhận:" });
            ps.Insert(ps.Count - 1, new ParagraphInfo { Table = 5, Row = 99, Column = 99 }); // dấu kết hàng của Word
            d["Về việc"].Text = "thực hiện nhiệm vụ chuyển đổi số";
            for (int k = 0; k < ps.Count; k++) ps[k].Index = k;
            d.Check();
            Assert.Equal(Role.Abstract, d["thực hiện"].Role);
            Assert.Equal(2, ps.Count(p => p.Role == Role.SignName));
            Assert.Equal(Role.RecipientLabel, ps.Last().Role);
        }

        [Fact]
        public void Cong_van()
        {
            var d = Docs.Decision();
            var ps = d.M.Paragraphs;
            int from = d["QUYẾT ĐỊNH"].Index, to = d["QUYẾT ĐỊNH:"].Index;
            ps.RemoveRange(from, to - from + 1);
            var vv = new ParagraphInfo { Text = "V/v báo cáo số liệu", Table = 0, Row = 1, Column = 1, Size = 13, Align = Align.Center };
            ps.Insert(3, vv);
            int b = ps.FindIndex(p => p.Text.StartsWith("Điều 1"));
            ps.Insert(b, new ParagraphInfo { Text = "- Sở Tài chính", Size = 14, Align = Align.Left });
            ps.Insert(b, new ParagraphInfo { Text = "- Sở Xây dựng", Size = 14, Align = Align.Left });
            ps.Insert(b, new ParagraphInfo { Text = "Kính gửi", Size = 14, Align = Align.Left });
            for (int k = 0; k < ps.Count; k++) ps[k].Index = k;
            var l = d.Check();
            Assert.Equal(Role.LetterAbstract, vv.Role);
            Assert.Contains(l, i => i.Fix?.Kind == FixKind.SpaceBefore && i.Paragraph == vv.Index);
            Assert.Contains(l, i => i.Fix?.Text == "Kính gửi:");
            Assert.Equal(new[] { ";", "." }, l.Where(i => i.Role == Role.KinhGuiItem).Select(i => i.Fix.Text));
        }
    }

    public class TextTests
    {
        [Theory]
        [InlineData("Thừa  khoảng   trắng .", "Thừa khoảng trắng.")]
        [InlineData("một ,hai;ba", "một, hai; ba")]
        [InlineData("( trong ngoặc )", "(trong ngoặc)")]
        [InlineData("Kết thúc.Bắt đầu", "Kết thúc. Bắt đầu")]
        [InlineData("TP.HCM có 1.234,5 tỷ lúc 08:30", "TP.HCM có 1.234,5 tỷ lúc 08:30")]
        [InlineData("Số: ..... ngày ... tháng ...", "Số: ..... ngày ... tháng ...")]
        [InlineData("xem https://a.gov.vn/x,y", "xem https://a.gov.vn/x,y")]
        [InlineData("Nghị định số 30/2020/NĐ-CP./.", "Nghị định số 30/2020/NĐ-CP./.")]
        public void Loi_go(string bad, string good) { Assert.Equal(good, TextFixer.ApplyAll(bad)); }

        [Fact]
        public void Unicode_to_hop()
        {
            string d = "Đảng ủy xã".Normalize(System.Text.NormalizationForm.FormD);
            Assert.Equal("Đảng ủy xã", TextFixer.ApplyAll(d).Normalize(System.Text.NormalizationForm.FormC));
            Assert.Equal("Đảng ủy xã", TextFixer.ApplyAll(d));
        }

        [Theory]
        [InlineData("cơ quan nhà nước", "cơ quan Nhà nước")]
        [InlineData("Ủy ban nhân dân tỉnh", "Ủy ban nhân dân tỉnh")]
        [InlineData("theo điều 5 chương II", "theo Điều 5 Chương II")]
        [InlineData("tại Khoản 2 Điều 5", "tại khoản 2 Điều 5")]
        public void Goi_y_viet_hoa(string t, string good)
        {
            Assert.Equal(good, TextFixer.ApplyAll(t, true));
            Assert.Equal(t, TextFixer.ApplyAll(t));
        }

        [Theory]
        [InlineData("Céng hßa x· héi chñ nghÜa ViÖt Nam", ".VnTime", "Cộng hòa xã hội chủ nghĩa Việt Nam")]
        [InlineData("§éc lËp - Tù do - H¹nh phóc", ".VnTime", "Độc lập - Tự do - Hạnh phúc")]
        [InlineData("quyÕt ®Þnh", ".VnTimeH", "QUYẾT ĐỊNH")]
        [InlineData("Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam", "VNI-Times", "Cộng hòa xã hội chủ nghĩa Việt Nam")]
        [InlineData("Ñoäc laäp - Töï do - Haïnh phuùc", "VNI-Times", "Độc lập - Tự do - Hạnh phúc")]
        [InlineData("QUYEÁT ÑÒNH cuûa ngöôøi kyù", "VNI-Times", "QUYẾT ĐỊNH của người ký")]
        public void Chuyen_ma_cu(string old, string font, string good) { Assert.Equal(good, LegacyEncoding.Convert(old, font)); }
    }
}
