using System;
using System.Collections.Generic;
using System.Linq;
using ChuanHoa.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn
{
    /// <summary>
    /// Dàn trang cho khối chữ ký: không bị ngắt đôi, không đứng một mình ở trang cuối.
    /// Chỉ co giãn trong khoảng quy định cho phép; không bớt được trang nào thì trả lại như cũ.
    /// </summary>
    internal sealed class PageFitter
    {
        /// <summary>Số dòng nội dung tối thiểu đi cùng chữ ký, và số dòng mà dưới mức đó thì nên kéo về trang trước.</summary>
        private const int MinLines = 2, FewLines = 3;
        /// <summary>Văn bản dài hơn thì không nén cả văn bản chỉ để bớt một trang.</summary>
        private const int MaxPages = 15;

        private readonly Word.Document _doc;
        private readonly Snapshot _snap;
        private readonly Profile _pf;

        public PageFitter(Word.Document doc, Snapshot snap, Profile pf) { _doc = doc; _snap = snap; _pf = pf; }

        private sealed class Saved { public Word.ParagraphFormat Format; public Word.WdLineSpacing Rule; public float Line, Before, After; }

        /// <returns>true nếu có thay đổi.</returns>
        public bool Apply()
        {
            var ps = _snap.Model.Paragraphs;
            bool changed = false;
            int from = 0;
            foreach (var g in ps.Where(p => p.InTable).GroupBy(p => p.Table).ToList())
            {
                if (!g.Any(p => p.Role == Role.SignTitle || p.Role == Role.SignAuthority || p.Role == Role.RecipientLabel)) continue;
                int first = g.First().Index, start = from;
                from = g.Last().Index + 1;
                // Nơi nhận quá dài: giữ nguyên khối sẽ để lại khoảng trắng lớn ở trang trước.
                if (g.Count() > 60 || g.GroupBy(p => p.Column).Max(c => c.Count()) > 30) continue;
                try { changed |= Fit(ps, start, first, g.Last().Index); }
                catch (System.Runtime.InteropServices.COMException e) { Log.Write(e); }
            }
            return changed;
        }

        private bool Fit(List<ParagraphInfo> ps, int start, int first, int last)
        {
            bool changed = KeepTogether(ps, start, first);
            var content = Enumerable.Range(start, first - start).Where(i => !ps[i].InTable && Roles.IsContent(ps[i].Role)).ToList();
            if (content.Count == 0) return changed;

            _doc.Repaginate();
            int page = Page(last);
            if (page < 2 || page > MaxPages || Page(start) == page) return changed;
            var tail = _snap.Ranges[content[content.Count - 1]];
            var end = _doc.Range(tail.End - 1, tail.End - 1);
            int lines = Page(end) < page ? 0 : (int)end.get_Information(Word.WdInformation.wdFirstCharacterLineNumber);
            if (lines >= FewLines) return changed;

            // Dòng trống ngoài bảng cũng co được, và là chỗ nên co trước tiên.
            var blanks = Enumerable.Range(start, first - start).Where(i => !ps[i].InTable && ps[i].Role == Role.Empty);
            var saved = content.Concat(blanks).Select(i => Save(_snap.Ranges[i].ParagraphFormat)).ToList();
            var levels = Levels();
            // Mức chặt nhất mà vẫn không bớt được trang thì không cần thử các mức khác.
            Squeeze(saved, levels[levels.Length - 1]);
            if (Page(last) >= page) { Restore(saved); return changed; }
            foreach (var level in levels.Take(levels.Length - 1))
            {
                Restore(saved);
                Squeeze(saved, level);
                if (Page(last) < page) return true;
            }
            Squeeze(saved, levels[levels.Length - 1]);
            return true;
        }

        /// <summary>Các mức giãn dòng thử lần lượt từ rộng tới hẹp; mức đầu chỉ thu khoảng cách đoạn.</summary>
        private double[] Levels()
        {
            var b = _pf.Body.Line;
            return IsExact ? new[] { double.MaxValue, 20, b.Min } : new[] { double.MaxValue, 1.3 * 12, 1.15 * 12, b.Min * 12 };
        }

        private bool IsExact { get { return _pf.Body.LineMode == "exactly"; } }

        private static Saved Save(Word.ParagraphFormat f)
        {
            return new Saved { Format = f, Rule = f.LineSpacingRule, Line = f.LineSpacing, Before = f.SpaceBefore, After = f.SpaceAfter };
        }

        private static void Restore(List<Saved> all)
        {
            foreach (var s in all)
            {
                if (s.Format.SpaceBefore != s.Before) s.Format.SpaceBefore = s.Before;
                if (s.Format.SpaceAfter != s.After) s.Format.SpaceAfter = s.After;
                if (s.Format.LineSpacingRule == s.Rule && s.Format.LineSpacing == s.Line) continue;
                s.Format.LineSpacingRule = s.Rule;
                if (s.Rule == Word.WdLineSpacing.wdLineSpaceMultiple || s.Rule == Word.WdLineSpacing.wdLineSpaceExactly || s.Rule == Word.WdLineSpacing.wdLineSpaceAtLeast)
                    s.Format.LineSpacing = s.Line;
            }
        }

        private void Squeeze(List<Saved> all, double line)
        {
            float gap = (float)_pf.Body.MinSpacing;
            foreach (var s in all)
            {
                if (s.Before > gap) s.Format.SpaceBefore = gap;
                if (s.After > gap) s.Format.SpaceAfter = gap;
                if (s.Line <= line + 0.01) continue;
                if (IsExact) { s.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly; s.Format.LineSpacing = (float)line; }
                else if (Math.Abs(line - 12) < 0.01) s.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                else { s.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple; s.Format.LineSpacing = (float)line; }
            }
            _doc.Repaginate();
        }

        /// <summary>Bảng chữ ký không ngắt giữa hai trang và dính với ít nhất hai dòng nội dung cuối.</summary>
        private bool KeepTogether(List<ParagraphInfo> ps, int start, int first)
        {
            bool changed = false;
            var t = _snap.Ranges[first].Tables[1];
            if (t.Rows.AllowBreakAcrossPages != 0) { t.Rows.AllowBreakAcrossPages = 0; changed = true; }
            int rows = t.Rows.Count;
            if (rows > 1)
                foreach (Word.Cell c in t.Range.Cells)
                    if (c.RowIndex < rows) changed |= Keep(c.Range.ParagraphFormat);

            int lines = 0;
            for (int i = first - 1; i >= start && lines < MinLines; i--)
            {
                if (ps[i].InTable || ps[i].PageBreakBefore) break;
                var r = _snap.Ranges[i];
                changed |= Keep(r.ParagraphFormat);
                if (ps[i].IsBlank) continue;
                // Đoạn từ hai dòng trở lên: Word tự giữ hai dòng cuối nhờ Widow/Orphan control.
                if (r.ParagraphFormat.WidowControl == 0) { r.ParagraphFormat.WidowControl = -1; changed = true; }
                lines += r.ComputeStatistics(Word.WdStatistic.wdStatisticLines);
            }
            return changed;
        }

        private static bool Keep(Word.ParagraphFormat f)
        {
            if (f.KeepWithNext == -1) return false;
            f.KeepWithNext = -1;
            return true;
        }

        private int Page(int i)
        {
            var r = _snap.Ranges[i];
            return Page(_doc.Range(r.Start, r.Start));
        }

        private static int Page(Word.Range r) { return (int)r.get_Information(Word.WdInformation.wdActiveEndPageNumber); }
    }
}
