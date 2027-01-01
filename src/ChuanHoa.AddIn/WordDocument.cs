using System;
using System.Collections.Generic;
using System.Linq;
using ChuanHoa.Core;
using Word = Microsoft.Office.Interop.Word;
using Office = Microsoft.Office.Core;

namespace ChuanHoa.AddIn
{
    /// <summary>Ảnh chụp văn bản kèm các Range của Word; Range tự dịch chuyển theo khi nội dung thay đổi.</summary>
    internal sealed class Snapshot
    {
        public DocumentModel Model;
        public List<Word.Range> Ranges;
    }

    /// <summary>Đọc văn bản Word thành <see cref="DocumentModel"/>.</summary>
    internal static class WordReader
    {
        private const int Undefined = 9999999;
        private const string Tnr = "Times New Roman";
        private static readonly string[] SymbolFonts = { "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Cambria Math", "MS Gothic", "Segoe UI Symbol" };

        private sealed class CellRange { public int Start, End, Table, Row, Column; public double Width, TableWidth; }

        public static Snapshot Read(Word.Document doc)
        {
            var m = new DocumentModel();
            var ranges = new List<Word.Range>();
            var tables = new List<int[]>();
            var cells = new List<CellRange>();
            int ti = 0;
            foreach (Word.Table t in doc.Tables)
            {
                var r = t.Range;
                tables.Add(new[] { r.Start, r.End });
                // Bảng trình bày (phần đầu, chữ ký) luôn nhỏ; bảng số liệu lớn không cần biết hàng, cột.
                if (r.Cells.Count <= 30)
                {
                    var own = new List<CellRange>();
                    foreach (Word.Cell c in r.Cells)
                        own.Add(new CellRange { Start = c.Range.Start, End = c.Range.End, Table = ti, Row = c.RowIndex, Column = c.ColumnIndex, TableWidth = c.Width, Width = c.Width - c.LeftPadding - c.RightPadding });
                    double total = own.GroupBy(c => c.Row).Max(g => g.Sum(c => c.TableWidth));
                    // Chỉ bảng hai cột mới chỉnh được bề rộng một cách chắc chắn.
                    bool two = own.Max(c => c.Column) == 2;
                    foreach (var c in own) c.TableWidth = two && total < 5000 ? total : 0;
                    cells.AddRange(own);
                }
                ti++;
            }

            bool math = doc.OMaths.Count > 0;
            var contextual = new Dictionary<string, bool>();
            string prevStyle = null;
            int tk = 0, ck = 0;
            foreach (Word.Paragraph wp in doc.Paragraphs)
            {
                var r = wp.Range;
                int start = r.Start, end = r.End;
                var p = new ParagraphInfo { Index = m.Paragraphs.Count };
                m.Paragraphs.Add(p);
                ranges.Add(r);

                while (tk < tables.Count && tables[tk][1] <= start) tk++;
                if (tk < tables.Count && start >= tables[tk][0])
                {
                    p.Table = tk; p.Row = 99; p.Column = 99;
                    while (ck < cells.Count && cells[ck].End <= start) ck++;
                    if (ck < cells.Count && start >= cells[ck].Start) { p.Row = cells[ck].Row; p.Column = cells[ck].Column; p.CellWidth = cells[ck].Width; p.TableWidth = cells[ck].TableWidth; }
                }

                var raw = r.Text ?? "";
                int marks = raw.EndsWith("\r\a") ? 2 : raw.EndsWith("\r") || raw.EndsWith("\a") || raw.EndsWith("\f") ? 1 : 0;
                var text = raw.Substring(0, raw.Length - marks);
                // Độ dài lệch nghĩa là có trường, chữ ẩn hoặc chữ đã xoá chờ duyệt: vị trí ký tự không còn khớp.
                p.HasObject = end - start != text.Length + (marks > 0 ? 1 : 0) || text.Any(c => c < ' ' && c != '\t' && c != '\v' && c != '\u001F' && c != '\u001E');
                if (raw.EndsWith("\f") || text.Contains("\f")) p.PageBreakBefore = true;
                p.Text = text;

                string style = StyleName(wp, contextual);
                ReadParagraphFormat(wp, p);
                if (contextual.ContainsKey(style) && contextual[style])
                {
                    p.After = 0;
                    if (style == prevStyle) p.Before = 0;
                }
                prevStyle = style;

                var list = r.ListFormat;
                if (list.ListType != Word.WdListType.wdListNoNumbering) p.ListText = NormalizeBullet(list.ListString);

                if (p.IsBlank)
                {
                    if (p.Index < 80) p.HasLine = HasBorder(wp);
                    continue;
                }
                if (p.Index < 80) p.HasLine = HasBorder(wp);
                if (math && !p.HasObject) p.HasObject = r.OMaths.Count > 0;
                ReadFont(doc, p, start, start + text.Length);
                if (p.TableWidth > 0 && p.Index < 80) p.UnitWidth = WordFixer.TextWidth(p.Trimmed, 1, true);
            }

            ReadShapes(doc, m, ranges);
            ReadSections(doc, m);
            m.PageCount = doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
            return new Snapshot { Model = m, Ranges = ranges };
        }

        private static string NormalizeBullet(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            // Ký hiệu đầu dòng bằng phông Symbol nằm ở vùng riêng U+F0xx.
            return s.Length == 1 && (s[0] >= '\uF000' || !char.IsLetterOrDigit(s[0])) ? (s[0] == '-' || s[0] == '–' ? "-" : "•") : s;
        }

        private static string StyleName(Word.Paragraph wp, Dictionary<string, bool> contextual)
        {
            try
            {
                var st = (Word.Style)wp.get_Style();
                var n = st.NameLocal;
                if (!contextual.ContainsKey(n)) contextual[n] = st.NoSpaceBetweenParagraphsOfSameStyle;
                return n;
            }
            catch (Exception) { return ""; }
        }

        private static void ReadParagraphFormat(Word.Paragraph wp, ParagraphInfo p)
        {
            switch (wp.Alignment)
            {
                case Word.WdParagraphAlignment.wdAlignParagraphLeft: p.Align = Align.Left; break;
                case Word.WdParagraphAlignment.wdAlignParagraphCenter: p.Align = Align.Center; break;
                case Word.WdParagraphAlignment.wdAlignParagraphRight: p.Align = Align.Right; break;
                case Word.WdParagraphAlignment.wdAlignParagraphJustify: p.Align = Align.Justify; break;
                default: p.Align = Align.Other; break;
            }
            p.FirstLine = wp.FirstLineIndent;
            p.Left = wp.LeftIndent;
            p.Right = wp.RightIndent;
            p.Before = wp.SpaceBeforeAuto != 0 ? 14 : wp.SpaceBefore;
            p.After = wp.SpaceAfterAuto != 0 ? 14 : wp.SpaceAfter;
            p.LineRule = (LineRule)(int)wp.LineSpacingRule;
            p.LineSpacing = wp.LineSpacing;
        }

        private static Tri ToTri(int v) { return v == Undefined ? Tri.Mixed : v == 0 ? Tri.No : Tri.Yes; }

        private static void ReadFont(Word.Document doc, ParagraphInfo p, int start, int end)
        {
            var r = doc.Range(start, end);
            var f = r.Font;
            p.Size = f.Size == Undefined ? (double?)null : f.Size;
            p.Bold = ToTri(f.Bold);
            p.Italic = ToTri(f.Italic);
            p.Underline = ToTri((int)f.Underline);
            int color = (int)f.Color;
            p.BlackText = color == 0 || color == (int)Word.WdColor.wdColorAutomatic;

            var name = f.Name;
            if (string.IsNullOrEmpty(name))
            {
                var segs = Segments(doc, start, end);
                p.LegacyFont = segs.Any(s => LegacyEncoding.IsLegacy(s.Font));
                var real = segs.Select(s => s.Font).Where(n => !SymbolFonts.Contains(n)).Distinct().ToList();
                p.Font = real.Count == 0 ? Tnr : real.Count == 1 ? real[0] : null;
                if (p.LegacyFont && !p.HasObject) p.Text = string.Concat(segs.Select(s => LegacyEncoding.Convert(s.Text, s.Font)));
            }
            else
            {
                p.Font = SymbolFonts.Contains(name) ? Tnr : name;
                p.LegacyFont = LegacyEncoding.IsLegacy(name);
                if (p.LegacyFont) p.Text = LegacyEncoding.Convert(p.Text, name);
            }

            if (p.Text.TrimStart().StartsWith("Điều", StringComparison.OrdinalIgnoreCase))
            {
                int dot = p.Text.IndexOfAny(new[] { '.', ':' });
                if (dot > 0 && dot < 14) p.PrefixBold = ToTri(doc.Range(start, start + dot).Font.Bold);
            }
        }

        internal struct Segment { public int Start, End; public string Font, Text; }

        /// <summary>Chia đoạn thành các khúc cùng phông bằng cách chia đôi dần.</summary>
        internal static List<Segment> Segments(Word.Document doc, int start, int end)
        {
            var result = new List<Segment>();
            Split(doc, start, end, result);
            return result;
        }

        private static void Split(Word.Document doc, int start, int end, List<Segment> result)
        {
            if (end <= start) return;
            var r = doc.Range(start, end);
            var n = r.Font.Name;
            if (string.IsNullOrEmpty(n) && end - start > 1)
            {
                int mid = (start + end) / 2;
                Split(doc, start, mid, result);
                Split(doc, mid, end, result);
                return;
            }
            n = n ?? "";
            if (result.Count > 0 && result[result.Count - 1].Font == n && result[result.Count - 1].End == start)
            {
                var last = result[result.Count - 1];
                last.End = end; last.Text += r.Text;
                result[result.Count - 1] = last;
            }
            else result.Add(new Segment { Start = start, End = end, Font = n, Text = r.Text ?? "" });
        }

        internal static bool IsSymbolFont(string n) { return SymbolFonts.Contains(n); }

        private static bool HasBorder(Word.Paragraph wp)
        {
            var b = wp.Format.Borders; // wp.Borders ở đoạn cuối ô trả về viền của ô
            return b[Word.WdBorderType.wdBorderBottom].LineStyle != Word.WdLineStyle.wdLineStyleNone
                || b[Word.WdBorderType.wdBorderTop].LineStyle != Word.WdLineStyle.wdLineStyleNone;
        }

        private static void ReadShapes(Word.Document doc, DocumentModel m, List<Word.Range> ranges)
        {
            if (doc.Shapes.Count == 0) return;
            var starts = ranges.Select(r => r.Start).ToList();
            foreach (Word.Shape s in doc.Shapes)
            {
                int at;
                bool line;
                try
                {
                    at = s.Anchor.Start;
                    line = s.Type == Office.MsoShapeType.msoLine || s.Connector == Office.MsoTriState.msoTrue || s.Height < 2;
                }
                catch (Exception) { continue; }
                int i = starts.BinarySearch(at);
                if (i < 0) i = ~i - 1;
                if (i < 0 || i >= m.Paragraphs.Count) continue;
                if (line) m.LineAnchors.Add(i);
                // Xoá đoạn sẽ xoá luôn hình neo vào đó.
                m.Paragraphs[i].HasObject |= m.Paragraphs[i].IsBlank;
            }
        }

        // ---------------------------------------------------------------- Trang

        private static void ReadSections(Word.Document doc, DocumentModel m)
        {
            foreach (Word.Section sec in doc.Sections)
            {
                var ps = sec.PageSetup;
                var s = new SectionInfo
                {
                    Index = m.Sections.Count,
                    PageWidth = ps.PageWidth, PageHeight = ps.PageHeight,
                    Top = Math.Abs(ps.TopMargin), Bottom = Math.Abs(ps.BottomMargin), Left = ps.LeftMargin + ps.Gutter, Right = ps.RightMargin,
                    HeaderDistance = ps.HeaderDistance,
                    Landscape = ps.Orientation == Word.WdOrientation.wdOrientLandscape,
                    MirrorMargins = ps.MirrorMargins != 0
                };
                m.Sections.Add(s);
                if (s.Index > 0) continue;

                bool firstDiffers = ps.DifferentFirstPageHeaderFooter != 0;
                var head = PageFields(sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                var foot = PageFields(sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Range);
                s.PageNumberInHeader = head.Count > 0;
                s.PageNumberInFooter = foot.Count > 0;
                if (head.Count > 0)
                {
                    var r = head[0].Result;
                    s.PageNumberSize = r.Font.Size;
                    s.PageNumberCentered = IsCentered(r);
                }
                s.PageNumberOnFirstPage = (head.Count > 0 || foot.Count > 0) && (!firstDiffers
                    || PageFields(sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range).Count > 0
                    || PageFields(sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage].Range).Count > 0);
                bool inShape = false;
                foreach (Word.Shape sh in sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].Shapes)
                {
                    try { if (sh.TextFrame.HasText != 0 && PageFields(sh.TextFrame.TextRange).Count > 0) inShape = true; }
                    catch (Exception) { }
                }
                if (inShape) s.PageNumberInHeader = s.PageNumberCentered = true;
                s.ComplexHeader = ps.OddAndEvenPagesHeaderFooter != 0 || inShape;
            }
        }

        internal static List<Word.Field> PageFields(Word.Range r)
        {
            return r.Fields.Cast<Word.Field>().Where(f => f.Type == Word.WdFieldType.wdFieldPage).ToList();
        }

        private static bool IsCentered(Word.Range r)
        {
            if (r.Frames.Count > 0)
                return Math.Abs(r.Frames[1].HorizontalPosition - (float)Word.WdFramePosition.wdFrameCenter) < 1;
            var p = r.Paragraphs[1];
            return p.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter && Math.Abs(p.FirstLineIndent) < 1;
        }
    }
}
