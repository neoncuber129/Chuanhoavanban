using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using ChuanHoa.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn
{
    /// <summary>Thực hiện các cách sửa trên văn bản Word.</summary>
    internal sealed class WordFixer
    {
        private readonly Word.Document _doc;
        private readonly Snapshot _snap;
        private readonly Profile _pf;

        public WordFixer(Word.Document doc, Snapshot snap, Profile pf)
        {
            _doc = doc; _snap = snap; _pf = pf;
        }

        private static bool IsStructural(FixKind k)
        {
            return k == FixKind.InsertRule || k == FixKind.InsertMark || k == FixKind.DeleteParagraph;
        }

        /// <returns>Số chỗ đã sửa.</returns>
        public int Apply(IEnumerable<Issue> issues)
        {
            var list = issues.Where(i => i.CanFix).ToList();
            int done = 0;
            foreach (var i in list.Where(i => i.Paragraph < 0).OrderBy(i => i.Fix.Kind)) done += Try(() => FixSection(i));

            foreach (var g in list.Where(i => i.Paragraph >= 0 && !IsStructural(i.Fix.Kind)).GroupBy(i => i.Paragraph))
            {
                // Sửa chữ từ cuối lên đầu để vị trí phía trước không bị xê dịch.
                int limit = int.MaxValue;
                foreach (var i in g.Where(x => x.Fix.Kind == FixKind.ReplaceText).OrderByDescending(x => x.Fix.Start).ThenByDescending(x => x.Fix.Length))
                {
                    if (i.Fix.Start + i.Fix.Length > limit) continue;
                    done += Try(() => ReplaceText(i));
                    limit = i.Fix.Start;
                }
                foreach (var i in g.Where(x => x.Fix.Kind != FixKind.ReplaceText)) done += Try(() => FixParagraph(i));
            }

            foreach (var i in list.Where(i => i.Paragraph >= 0 && IsStructural(i.Fix.Kind)).OrderByDescending(i => i.Paragraph))
                done += Try(() => FixStructure(i));
            return done;
        }

        private static int Try(Func<bool> fix)
        {
            // Một chỗ không sửa được (vùng khoá, ô gộp...) không được làm hỏng cả lượt; lỗi đó vẫn còn trong kết quả kiểm tra lại.
            try { return fix() ? 1 : 0; }
            catch (System.Runtime.InteropServices.COMException e) { Log.Write(e); return 0; }
        }

        private Word.Range Para(int i) { return _snap.Ranges[i].Paragraphs[1].Range; }

        private bool ReplaceText(Issue i)
        {
            int at = Para(i.Paragraph).Start + i.Fix.Start;
            var r = _doc.Range(at, at + i.Fix.Length);
            if (i.Fix.Length > 0 && r.Text != i.Fix.Expect) return false;
            if (i.Fix.Length == 0) r.InsertBefore(i.Fix.Text);
            else if (i.Fix.Text.Length == 0) r.Delete();
            else r.Text = i.Fix.Text;
            return true;
        }

        private bool FixParagraph(Issue i)
        {
            var r = Para(i.Paragraph);
            var f = i.Fix;
            var pf = r.ParagraphFormat;
            switch (f.Kind)
            {
                case FixKind.Font: SetFont(r, f.Text); break;
                case FixKind.ConvertLegacy: ConvertLegacy(r); break;
                case FixKind.Size: r.Font.Size = (float)f.Value; break;
                case FixKind.Bold: r.Font.Bold = (int)f.Value; break;
                case FixKind.Italic: r.Font.Italic = (int)f.Value; break;
                case FixKind.Underline: r.Font.Underline = f.Value > 0 ? Word.WdUnderline.wdUnderlineSingle : Word.WdUnderline.wdUnderlineNone; break;
                case FixKind.PrefixBold: _doc.Range(r.Start, Math.Min(r.End - 1, r.Start + f.Length)).Font.Bold = 1; break;
                case FixKind.PrefixItalic: _doc.Range(r.Start, Math.Min(r.End - 1, r.Start + f.Length)).Font.Italic = 1; break;
                case FixKind.BlackText: r.Font.Color = Word.WdColor.wdColorAutomatic; break;
                case FixKind.UpperCase: r.Case = Word.WdCharacterCase.wdUpperCase; break;
                case FixKind.Align: pf.Alignment = (Word.WdParagraphAlignment)(int)f.Value; break;
                case FixKind.FirstLine:
                    // Độ lùi tính theo "ký tự" được ưu tiên hơn point, phải xoá trước.
                    pf.CharacterUnitLeftIndent = 0; pf.CharacterUnitFirstLineIndent = 0;
                    pf.LeftIndent = (float)f.Left; pf.FirstLineIndent = (float)f.Value;
                    break;
                case FixKind.LeftIndent:
                    pf.CharacterUnitLeftIndent = 0; pf.CharacterUnitFirstLineIndent = 0; pf.CharacterUnitRightIndent = 0;
                    pf.LeftIndent = 0; pf.FirstLineIndent = 0; pf.RightIndent = 0;
                    break;
                case FixKind.RightIndent: pf.CharacterUnitRightIndent = 0; pf.RightIndent = 0; break;
                case FixKind.SpaceBefore: pf.SpaceBeforeAuto = 0; pf.SpaceBefore = (float)f.Value; break;
                case FixKind.SpaceAfter:
                    pf.SpaceAfterAuto = 0; pf.SpaceAfter = (float)f.Value;
                    var st = (Word.Style)r.Paragraphs[1].get_Style();
                    if (st.NoSpaceBetweenParagraphsOfSameStyle) st.NoSpaceBetweenParagraphsOfSameStyle = false;
                    break;
                case FixKind.LineSpacing:
                    if (f.LineRule == LineRule.Exactly)
                    {
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                        pf.LineSpacing = (float)f.Value;
                    }
                    else if (Math.Abs(f.Value - 12) < 0.01) pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                    else if (Math.Abs(f.Value - 18) < 0.01) pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpace1pt5;
                    else
                    {
                        pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                        pf.LineSpacing = (float)f.Value;
                    }
                    break;
                case FixKind.FitTable: FitTable(r, f.Value, f.Left); break;
                default: return false;
            }
            return true;
        }

        private void FitTable(Word.Range r, double needRight, double needLeft)
        {
            var t = r.Tables[1];
            var ps = r.Sections[1].PageSetup;
            double area = ps.PageWidth - ps.LeftMargin - ps.RightMargin - ps.Gutter;
            double left = t.Cell(1, 1).Width, right = t.Cell(1, 2).Width, pad = t.Cell(1, 2).LeftPadding + t.Cell(1, 2).RightPadding;
            double k = area / (left + right);
            right *= k;
            // Cột trái cần thêm chỗ: nhường phần cột phải không dùng tới.
            if (needLeft > 0) right = Math.Min(right, area - needLeft - t.Cell(1, 1).LeftPadding - t.Cell(1, 1).RightPadding);
            right = Math.Min(area * 0.72, Math.Max(right, needRight + pad));
            t.AllowAutoFit = false;
            t.Rows.LeftIndent = 0;
            foreach (Word.Cell c in t.Range.Cells) c.Width = (float)(c.ColumnIndex == 1 ? area - right : right);
        }

        private void SetFont(Word.Range r, string name)
        {
            if (!string.IsNullOrEmpty(r.Font.Name)) { Apply(r.Font, name); return; }
            foreach (var s in WordReader.Segments(_doc, r.Start, r.End))
                if (!WordReader.IsSymbolFont(s.Font)) Apply(_doc.Range(s.Start, s.End).Font, name);
        }

        private static void Apply(Word.Font f, string name)
        {
            f.Name = name; f.NameAscii = name; f.NameOther = name;
        }

        private void ConvertLegacy(Word.Range para)
        {
            int start = para.Start, end = para.End - 1;
            var segs = WordReader.Segments(_doc, start, end);
            for (int k = segs.Count - 1; k >= 0; k--)
            {
                var s = segs[k];
                if (!LegacyEncoding.IsLegacy(s.Font)) continue;
                // Từng khúc có thể còn khác nhau về đậm, nghiêng, cỡ chữ: thay từng ký tự bị đổi để giữ nguyên định dạng.
                // Một ký tự Word luôn ứng với một vị trí vì các đoạn có trường đã được xử lý riêng bên dưới.
                var r = _doc.Range(s.Start, s.End);
                var want = LegacyEncoding.Convert(s.Text, s.Font);
                bool plain = s.Text.Length == s.End - s.Start && s.Text.All(c => c >= ' ' || c == '\t' || c == '\u001F' || c == '\v');
                if (!plain) continue;
                bool uniform = r.Font.Bold != 9999999 && r.Font.Italic != 9999999 && (int)r.Font.Underline != 9999999 && r.Font.Size != 9999999;
                if (uniform)
                {
                    if (want != s.Text) r.Text = want;
                    Apply(_doc.Range(s.Start, s.Start + want.Length).Font, "Times New Roman");
                }
                else ConvertWords(s);
            }
            // Dấu kết đoạn cũng mang phông cũ.
            var p = _doc.Range(start, start).Paragraphs[1].Range;
            Apply(_doc.Range(p.End - 1, p.End).Font, "Times New Roman");
        }

        /// <summary>Khúc có nhiều kiểu chữ: chuyển từng từ, từ cuối lên đầu.</summary>
        private void ConvertWords(WordReader.Segment s)
        {
            int i = s.Text.Length;
            while (i > 0)
            {
                int j = i;
                bool space = s.Text[j - 1] == ' ';
                while (j > 0 && (s.Text[j - 1] == ' ') == space) j--;
                var old = s.Text.Substring(j, i - j);
                var neu = LegacyEncoding.Convert(old, s.Font);
                var r = _doc.Range(s.Start + j, s.Start + i);
                if (neu != old) r.Text = neu;
                Apply(_doc.Range(s.Start + j, s.Start + j + neu.Length).Font, "Times New Roman");
                i = j;
            }
        }

        // ---------------------------------------------------------------- Vạch kẻ, dấu ngăn, dòng trống

        private bool FixStructure(Issue i)
        {
            var r = Para(i.Paragraph);
            if (i.Fix.Kind == FixKind.DeleteParagraph)
            {
                r.Delete();
                return true;
            }

            var info = _snap.Model.Paragraphs[i.Paragraph];
            double avail = AvailableWidth(r);
            var text = r.Text.TrimEnd('\r', '\a');
            double width = Math.Min(avail, TextWidth(text, r.Font.Size, r.Font.Bold != 0));
            var next = InsertAfter(r);
            var pf = next.ParagraphFormat;
            pf.CharacterUnitLeftIndent = 0; pf.CharacterUnitFirstLineIndent = 0; pf.CharacterUnitRightIndent = 0;
            pf.LeftIndent = 0; pf.RightIndent = 0; pf.FirstLineIndent = 0;
            pf.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            pf.SpaceBeforeAuto = 0; pf.SpaceAfterAuto = 0; pf.SpaceBefore = 0; pf.SpaceAfter = 0;
            next.Font.Underline = Word.WdUnderline.wdUnderlineNone;
            next.Font.Italic = 0;
            next.Font.Bold = 0;
            if (i.Fix.Kind == FixKind.InsertMark)
            {
                next.InsertBefore(i.Fix.Text);
                next.Font.Size = 14;
                next.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                if (!info.InTable) next.ParagraphFormat.SpaceAfter = 6;
                return true;
            }

            // Đường kẻ là viền trên của một đoạn rỗng rất thấp: không trôi khi thêm bớt chữ như nét vẽ.
            next.Font.Size = 2;
            pf.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
            pf.LineSpacing = 4;
            pf.SpaceBefore = 2;
            pf.SpaceAfter = info.InTable ? 3 : 8;
            float side = (float)Math.Max(0, (avail - width * i.Fix.Value) / 2);
            pf.LeftIndent = side;
            pf.RightIndent = side;
            var b = pf.Borders[Word.WdBorderType.wdBorderTop];
            b.LineStyle = Word.WdLineStyle.wdLineStyleSingle;
            b.LineWidth = Word.WdLineWidth.wdLineWidth075pt;
            b.Color = Word.WdColor.wdColorAutomatic;
            return true;
        }

        private Word.Range InsertAfter(Word.Range para)
        {
            // Chèn dấu đoạn ngay trước dấu kết đoạn/kết ô: dùng được cả ở đoạn cuối của ô.
            int at = para.End - 1;
            _doc.Range(at, at).InsertAfter("\r");
            return _doc.Range(at + 1, at + 1).Paragraphs[1].Range;
        }

        private static double AvailableWidth(Word.Range r)
        {
            if ((bool)r.get_Information(Word.WdInformation.wdWithInTable))
            {
                var c = r.Cells[1];
                return c.Width - c.LeftPadding - c.RightPadding;
            }
            var ps = r.Sections[1].PageSetup;
            return ps.PageWidth - ps.LeftMargin - ps.RightMargin - ps.Gutter;
        }

        internal static double TextWidth(string text, float size, bool bold)
        {
            using (var bmp = new Bitmap(1, 1))
            using (var g = Graphics.FromImage(bmp))
            using (var font = new Font("Times New Roman", 100, bold ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Pixel))
            using (var fmt = new StringFormat(StringFormat.GenericTypographic))
            {
                fmt.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces | StringFormatFlags.NoWrap;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAlias;
                return g.MeasureString(text, font, int.MaxValue, fmt).Width * size / 100.0;
            }
        }

        // ---------------------------------------------------------------- Trang

        private bool FixSection(Issue i)
        {
            if (i.Section < 0) return false;
            var sec = _doc.Sections[i.Section + 1];
            var ps = sec.PageSetup;
            var pg = _pf.Page;
            switch (i.Fix.Kind)
            {
                case FixKind.PaperSize:
                    bool land = ps.Orientation == Word.WdOrientation.wdOrientLandscape;
                    ps.PageWidth = (float)Units.Mm(land ? pg.Height : pg.Width);
                    ps.PageHeight = (float)Units.Mm(land ? pg.Width : pg.Height);
                    return true;
                case FixKind.Margins:
                    double left = ps.LeftMargin + ps.Gutter;
                    if (!pg.Top.Contains(Units.ToMm(ps.TopMargin), 0.3)) ps.TopMargin = (float)Units.Mm(pg.Top.Default);
                    if (!pg.Bottom.Contains(Units.ToMm(ps.BottomMargin), 0.3)) ps.BottomMargin = (float)Units.Mm(pg.Bottom.Default);
                    if (!pg.Left.Contains(Units.ToMm(left), 0.3)) { ps.Gutter = 0; ps.LeftMargin = (float)Units.Mm(pg.Left.Default); }
                    if (!pg.Right.Contains(Units.ToMm(ps.RightMargin), 0.3)) ps.RightMargin = (float)Units.Mm(pg.Right.Default);
                    return true;
                case FixKind.HeaderDistance:
                    ps.HeaderDistance = (float)Units.Mm(pg.HeaderDistance.Value);
                    return true;
                case FixKind.PageNumber:
                    FixPageNumber(sec);
                    return true;
                default: return false;
            }
        }

        private void FixPageNumber(Word.Section sec)
        {
            sec.PageSetup.DifferentFirstPageHeaderFooter = -1;
            // Số trang nằm gọn trong lề trên, không sát dòng chữ đầu trang.
            if (sec.PageSetup.HeaderDistance > Units.Mm(10)) sec.PageSetup.HeaderDistance = (float)Units.Mm(10);
            foreach (Word.HeaderFooter hf in sec.Footers) RemoveNumber(hf.Range);
            RemoveNumber(sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range);

            var head = sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
            var old = WordReader.PageFields(head.Range);
            Word.Range r;
            if (old.Count > 0 && old[0].Result.Frames.Count == 0) r = old[0].Result.Paragraphs[1].Range;
            else
            {
                foreach (var f in old) f.Result.Frames[1].Delete();
                foreach (var f in WordReader.PageFields(head.Range)) f.Delete();
                if (head.Range.Text.Trim('\r', ' ', '\t').Length > 0) head.Range.InsertParagraphBefore();
                r = head.Range.Paragraphs[1].Range;
                var at = r.Duplicate;
                at.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                _doc.Fields.Add(at, Word.WdFieldType.wdFieldPage);
                r = head.Range.Paragraphs[1].Range;
            }
            r.ParagraphFormat.CharacterUnitFirstLineIndent = 0;
            r.ParagraphFormat.LeftIndent = 0;
            r.ParagraphFormat.FirstLineIndent = 0;
            r.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
            Apply(r.Font, "Times New Roman");
            r.Font.Size = (float)_pf.Page.PageNumberSize.Default;
            r.Font.Bold = 0; r.Font.Italic = 0; r.Font.Underline = Word.WdUnderline.wdUnderlineNone;
            r.Font.Color = Word.WdColor.wdColorAutomatic;
        }

        /// <summary>Bỏ số trang; xoá cả dòng nếu ngoài số trang chỉ còn chữ "Trang", gạch, dấu chấm.</summary>
        private static void RemoveNumber(Word.Range story)
        {
            foreach (var f in WordReader.PageFields(story))
            {
                var para = f.Result.Paragraphs[1].Range;
                var rest = new string((para.Text ?? "").Where(char.IsLetter).ToArray());
                bool only = rest.Length == 0 || rest.Equals("Trang", StringComparison.OrdinalIgnoreCase) || rest.Equals("Page", StringComparison.OrdinalIgnoreCase);
                if (f.Result.Frames.Count > 0) f.Result.Frames[1].Delete();
                f.Delete();
                if (only && para.Text != null && para.Text.Length > 1)
                {
                    para.MoveEnd(Word.WdUnits.wdCharacter, -1);
                    if (para.End > para.Start) para.Delete();
                }
            }
        }
    }
}
