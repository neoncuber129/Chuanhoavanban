using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ChuanHoa.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn
{
    internal static class Log
    {
        public static readonly string Folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ChuanHoaVanBan");

        /// <summary>Chỉ ghi lỗi kỹ thuật, không ghi nội dung văn bản.</summary>
        public static void Write(Exception e)
        {
            try
            {
                Directory.CreateDirectory(Folder);
                var f = Path.Combine(Folder, "loi.log");
                if (File.Exists(f) && new FileInfo(f).Length > 500000) File.Delete(f);
                File.AppendAllText(f, DateTime.Now.ToString("s") + " " + e + Environment.NewLine);
            }
            catch (Exception) { }
        }
    }

    internal sealed class CheckResult
    {
        public Profile Profile;
        public Snapshot Snapshot;
        public List<Issue> Issues;
    }

    internal sealed class FixResult
    {
        public int Fixed;
        public List<string> Summary = new List<string>();
        public CheckResult After;
    }

    /// <summary>Điều phối: đọc, kiểm tra, sửa. Không phụ thuộc giao diện.</summary>
    internal static class Engine
    {

        public static CheckResult Check(Word.Document doc, Settings st, bool strict = false)
        {
            var snap = WordReader.Read(doc);
            var pf = st.FixedProfile ?? Classifier.Detect(snap.Model) ?? Profile.Nd30;
            var opt = st.OptionsFor(pf);
            opt.Strict = strict;
            return new CheckResult { Profile = pf, Snapshot = snap, Issues = Checker.Check(snap.Model, pf, opt) };
        }

        /// <summary>Lý do không được sửa văn bản; null nếu sửa được.</summary>
        public static string WhyReadOnly(Word.Document doc)
        {
            if (doc.ProtectionType != Word.WdProtectionType.wdNoProtection) return "Văn bản đang được bảo vệ (Restrict Editing).";
            if (doc.Signatures.Count > 0) return "Văn bản đã ký số. Sửa sẽ làm mất hiệu lực chữ ký.";
            if (doc.Final) return "Văn bản đã được đánh dấu là bản cuối (Mark as Final).";
            if (doc.ReadOnly) return "Văn bản đang mở ở chế độ chỉ đọc. Hãy lưu thành tệp khác rồi thử lại.";
            return null;
        }

        /// <param name="filter">Chọn nhóm lỗi cần sửa; chỉ những lỗi được phép tự sửa mới tới đây.</param>
        /// <param name="layout">Dàn lại trang để khối chữ ký không đứng lẻ.</param>
        public static FixResult FixAll(Word.Document doc, Settings st, Func<Issue, bool> filter, string undoName, bool layout = true)
        {
            var result = new FixResult();
            InOneUndo(doc, undoName, () =>
            {
                // Sửa chữ có thể làm lộ ra lỗi khác (ví dụ bỏ Tab đầu dòng rồi mới thấy sai độ lùi), nên lặp tới khi ổn định.
                for (int pass = 0; pass < 9; pass++)
                {
                    var c = Check(doc, st);
                    var todo = c.Issues.Where(i => i.AutoFix && filter(i)).ToList();
                    todo = Stage(todo);
                    result.After = c;
                    if (todo.Count == 0) break;
                    Summarize(todo, result.Summary);
                    int n = new WordFixer(doc, c.Snapshot, c.Profile).Apply(todo);
                    result.Fixed += n;
                    if (n == 0) break;
                    result.After = null;
                }
                if (result.After == null) result.After = Check(doc, st);
                if (!layout || !new PageFitter(doc, result.After.Snapshot, result.After.Profile).Apply()) return;
                result.Fixed++;
                result.Summary.Add("Dàn trang: giữ khối chữ ký liền với nội dung");
                result.After = Check(doc, st);
            });
            return result;
        }

        /// <summary>
        /// Chữ phải đúng bảng mã thì mới nhận diện được thành phần; lề và bề rộng cột phải xong thì mới tính được độ dài đường kẻ.
        /// </summary>
        internal static List<Issue> Stage(List<Issue> todo)
        {
            foreach (var pick in new Func<Issue, bool>[] { i => i.Fix.Kind == FixKind.ConvertLegacy, i => i.Paragraph < 0, i => i.Fix.Kind == FixKind.FitTable })
            {
                var part = todo.Where(pick).ToList();
                if (part.Count > 0) return part;
            }
            return todo;
        }

        public static bool FixOne(Word.Document doc, CheckResult c, Issue issue)
        {
            int n = 0;
            InOneUndo(doc, "Sửa lỗi thể thức", () => n = new WordFixer(doc, c.Snapshot, c.Profile).Apply(
                new[] { issue }.Concat((issue.Also ?? new List<int>()).Select(p => new Issue { Paragraph = p, Role = issue.Role, Fix = issue.Fix }))));
            return n > 0;
        }

        public static void InOneUndo(Word.Document doc, string name, Action action)
        {
            var app = doc.Application;
            var undo = app.UndoRecord;
            bool screen = app.ScreenUpdating, track = doc.TrackRevisions;
            undo.StartCustomRecord(name);
            app.ScreenUpdating = false;
            try
            {
                if (track) doc.TrackRevisions = false;
                action();
            }
            finally
            {
                if (track) doc.TrackRevisions = true;
                app.ScreenUpdating = screen;
                undo.EndCustomRecord();
            }
        }

        private static void Summarize(List<Issue> issues, List<string> lines)
        {
            foreach (var g in issues.GroupBy(i => Describe(i.Fix.Kind, i.Typing)))
            {
                string head = g.Key + ": ";
                int at = lines.FindIndex(l => l.StartsWith(head, StringComparison.Ordinal));
                int n = g.Count() + (at >= 0 ? int.Parse(lines[at].Substring(head.Length).Split(' ')[0]) : 0);
                var line = head + n + " chỗ";
                if (at >= 0) lines[at] = line; else lines.Add(line);
            }
        }

        private static string Describe(FixKind k, bool typing)
        {
            switch (k)
            {
                case FixKind.PaperSize:
                case FixKind.Margins: return "Khổ giấy, lề trang";
                case FixKind.PageNumber:
                case FixKind.HeaderDistance: return "Số trang";
                case FixKind.Font:
                case FixKind.BlackText: return "Phông và màu chữ";
                case FixKind.ConvertLegacy: return "Chuyển bảng mã cũ sang Unicode";
                case FixKind.Size: return "Cỡ chữ";
                case FixKind.Bold:
                case FixKind.Italic:
                case FixKind.Underline:
                case FixKind.PrefixBold:
                case FixKind.PrefixItalic:
                case FixKind.UpperCase: return "Kiểu chữ";
                case FixKind.FitTable:
                case FixKind.Align:
                case FixKind.FirstLine:
                case FixKind.LeftIndent:
                case FixKind.RightIndent: return "Canh lề, thụt dòng";
                case FixKind.SpaceBefore:
                case FixKind.SpaceAfter:
                case FixKind.LineSpacing:
                case FixKind.DeleteParagraph: return "Giãn dòng, cách đoạn";
                case FixKind.InsertRule:
                case FixKind.InsertMark: return "Đường kẻ, dấu ngăn cách";
                default: return typing ? "Lỗi gõ" : "Câu chữ, dấu câu của thể thức";
            }
        }
    }
}
