using System;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Core
{
    // Quy tắc về câu chữ, dấu câu của từng thành phần.
    public sealed partial class Checker
    {
        private const RegexOptions IC = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        private static readonly char[] Spaces = { ' ', '\t', '\u00A0' };

        private void CheckWording(int index, ParagraphInfo p, RoleSpec s)
        {
            // Khoảng trắng, tab ở đầu dòng: thụt dòng bằng tay, làm sai độ lùi và lệch tâm.
            int lead = p.Text.Length - p.Text.TrimStart(Spaces).Length;
            if (lead > 0)
            {
                Replace(p, 0, lead, "", Severity.Warning, "Không dùng khoảng trắng hoặc phím Tab để căn đầu dòng.", s.Ref);
                return; // các vị trí phía sau sẽ được xét lại ở lượt kiểm tra kế tiếp
            }

            switch (p.Role)
            {
                case Role.Motto: Motto(p, s); break;
                case Role.Number: Number(p, s); break;
                case Role.PlaceDate: PlaceDate(p, s); break;
                case Role.LetterAbstract: LetterAbstract(index, p, s); break;
                case Role.Abstract:
                    if (Vn.IsUpper(p.Trimmed) && p.Trimmed.Length > 12)
                        Add(Severity.Error, p, "Trích yếu phải là chữ in thường, đang viết in hoa toàn bộ. Cần gõ lại để giữ đúng tên riêng.", s.Ref, null);
                    break;
                case Role.LegalBasis: LegalBasis(index, p, s); break;
                case Role.KinhGui: KinhGui(index, p, s); break;
                case Role.KinhGuiItem: ListItem(index, p, s, Role.KinhGuiItem, true); break;
                case Role.RecipientLabel:
                    Regex1(p, s, @"^Nơi\s+(nhận|gửi)\s*:?\s*$", "Nơi nhận:", "Phải ghi \"Nơi nhận:\" có dấu hai chấm.");
                    break;
                case Role.RecipientItem: ListItem(index, p, s, Role.RecipientItem, false); break;
                case Role.SignAuthority: SignAuthority(p, s); break;
                case Role.SignName: SignName(p, s); break;
                case Role.Article: Article(p, s); break;
                case Role.Clause: Clause(p, s); break;
                case Role.Point: Point(p, s); break;
                case Role.Part:
                case Role.Section: Heading(p, s); break;
                case Role.Appendix: Appendix(p, s); break;
            }
        }

        /// <summary>Thay cả nhóm khớp đầu tiên nếu nội dung khác chuẩn.</summary>
        private void Regex1(ParagraphInfo p, RoleSpec s, string rx, string want, string msg)
        {
            var m = Regex.Match(p.Text, rx, IC);
            if (m.Success && m.Value != want) Replace(p, m.Index, m.Length, want, Severity.Error, msg, s.Ref);
        }

        private void Motto(ParagraphInfo p, RoleSpec s)
        {
            const string want = "Độc lập - Tự do - Hạnh phúc";
            if (p.Text != want) Replace(p, 0, p.Text.Length, want, Severity.Error, "Tiêu ngữ phải ghi đúng \"" + want + "\", gạch nối ngắn và có cách chữ.", s.Ref);
        }

        private void Number(ParagraphInfo p, RoleSpec s)
        {
            string label = _pf.IsParty ? "Số " : "Số: ";
            var m = Regex.Match(p.Text, @"^Số[\s\u00A0]*:?[\s\u00A0]*", IC);
            if (!m.Success) return;
            var rest = p.Text.Substring(m.Length);
            bool blank = rest.Length == 0 || rest[0] == '/' || rest[0] == '-' || rest[0] == '.' || rest[0] == '…';
            bool ok = blank ? m.Value.Contains(":") != _pf.IsParty && m.Value.StartsWith("Số") : m.Value == label;
            if (!ok)
                Replace(p, 0, m.Length, label, Severity.Error, _pf.IsParty ? "Sau từ \"Số\" không có dấu hai chấm." : "Phải ghi \"Số:\" có dấu hai chấm, cách một khoảng trắng.", s.Ref);

            var d = Regex.Match(rest, @"^(\d+)(\s*[/\-–]\s*)");
            if (d.Success && d.Groups[1].Length == 1)
                Soft(Replace(p, m.Length, 1, "0" + d.Groups[1].Value, Severity.Error, "Số văn bản nhỏ hơn 10 phải thêm số 0 phía trước.", s.Ref));

            // Hành chính: 15/QĐ-BNV. Đảng: 127-QĐ/TW.
            string first = _pf.IsParty ? "-" : "/";
            if (d.Success && d.Groups[2].Value != first)
            {
                if (d.Groups[2].Value.Trim() == first)
                    Replace(p, m.Length + d.Groups[2].Index, d.Groups[2].Length, first, Severity.Error, "Trong số, ký hiệu không được có khoảng trắng.", s.Ref);
                else
                    Add(Severity.Error, p, _pf.IsParty ? "Ký hiệu phải theo dạng \"Số 05-QĐ/TU\"." : "Ký hiệu phải theo dạng \"Số: 05/QĐ-UBND\".", s.Ref, null);
            }
            foreach (Match g in Regex.Matches(rest, @"(?<=\p{L})(\s+[\-–/]\s*|\s*[\-–/]\s+|–)(?=\p{L})"))
                Replace(p, m.Length + g.Index, g.Length, g.Value.Contains("/") ? "/" : "-", Severity.Error, "Giữa các nhóm chữ viết tắt dùng dấu nối liền, không cách chữ.", s.Ref);
        }

        private void PlaceDate(ParagraphInfo p, RoleSpec s)
        {
            var t = p.Text;
            var d = Regex.Match(t, @"(?<c>\s*,?\s*)\bngày\s+(?<d>\d+)?", IC);
            if (!d.Success) return;
            if (d.Index > 0 && d.Groups["c"].Value != ", ")
                Replace(p, d.Index, d.Groups["c"].Length, ", ", Severity.Error, "Sau địa danh phải có dấu phẩy và một khoảng trắng.", s.Ref);
            else if (d.Index == 0)
                Add(Severity.Warning, p, "Thiếu địa danh trước ngày, tháng, năm.", s.Ref, null);
            if (d.Groups["d"].Length == 1)
                Soft(Replace(p, d.Groups["d"].Index, 1, "0" + d.Groups["d"].Value, Severity.Error, "Ngày nhỏ hơn 10 phải thêm số 0 phía trước.", s.Ref));
            var m = Regex.Match(t, @"\btháng\s+(?<m>[12])(?!\d)", IC);
            if (m.Success)
                Soft(Replace(p, m.Groups["m"].Index, 1, "0" + m.Groups["m"].Value, Severity.Error, "Tháng 1, tháng 2 phải thêm số 0 phía trước.", s.Ref));
            if (t.Trim().EndsWith("."))
                Replace(p, t.TrimEnd().Length - 1, 1, "", Severity.Warning, "Không đặt dấu chấm sau năm.", s.Ref);
        }

        private void LetterAbstract(int index, ParagraphInfo p, RoleSpec s)
        {
            if (index > 0 && _doc.Paragraphs[index - 1].Role == Role.LetterAbstract) return;
            if (_pf.IsParty)
                Regex1(p, s, @"^(V\s*/\s*v|về việc)\s*:?\s*", "về việc ", "Trích yếu công văn của Đảng bắt đầu bằng \"về việc\", chữ thường.");
            else
            {
                Regex1(p, s, @"^(V\s*/\s*v|về việc)\s*:?\s*", "V/v ", "Trích yếu công văn phải bắt đầu bằng \"V/v\".");
                var prev = index > 0 ? _doc.Paragraphs[index - 1] : null;
                if (prev != null && prev.Role == Role.Number && prev.After + p.Before < 5.9)
                    Add(Severity.Error, p, "Trích yếu công văn phải cách số, ký hiệu 6pt.", s.Ref, F(FixKind.SpaceBefore, 6));
            }
        }

        private void LegalBasis(int index, ParagraphInfo p, RoleSpec s)
        {
            if (_pf.IsParty && p.ListText.Length == 0 && !Regex.IsMatch(p.Text, @"^- \S"))
                Regex1(p, s, @"^[-–—]?\s*(?=\S)", "- ", "Trước mỗi căn cứ phải có dấu gạch ngang (-).");
            bool last = !SameRoleFollows(index);
            EndWith(p, last ? "." : ";", last ? "Căn cứ cuối cùng phải kết thúc bằng dấu chấm (.)." : "Cuối mỗi căn cứ phải có dấu chấm phẩy (;).", s);
        }

        private bool SameRoleFollows(int index)
        {
            var ps = _doc.Paragraphs;
            for (int k = index + 1; k < ps.Count; k++)
                if (ps[k].Role != Role.Empty) return ps[k].Role == ps[index].Role && SameCell(ps[k], ps[index]);
            return false;
        }

        private void EndWith(ParagraphInfo p, string mark, string msg, RoleSpec s)
        {
            var body = p.Text.TrimEnd(Spaces);
            var core = body.TrimEnd('.', ';', ',', ' ');
            // Dòng để trống dạng "- ………;" trong mẫu: không đụng vào dấu chấm của phần để trống.
            if (core.Length == 0 || body.EndsWith("...") || body.EndsWith("…")) return;
            if (body.Substring(core.Length) == mark && p.Text.Length == body.Length) return;
            if (body.Length - core.Length > 2) return;
            Soft(Replace(p, core.Length, p.Text.Length - core.Length, mark, Severity.Error, msg, s.Ref));
        }

        private void KinhGui(int index, ParagraphInfo p, RoleSpec s)
        {
            var m = Regex.Match(p.Text, @"^Kính\s+(gửi|trình)\s*:?[ \u00A0\t]*", IC);
            if (!m.Success) return;
            bool alone = m.Length == p.Text.Length;
            string want = (m.Groups[1].Value.ToLowerInvariant() == "gửi" ? "Kính gửi:" : "Kính trình:") + (alone ? "" : " ");
            if (m.Value.TrimEnd() != want.TrimEnd())
                Replace(p, 0, m.Length, want, Severity.Error, "Sau từ \"Kính gửi\" phải có dấu hai chấm (:).", s.Ref);
            if (_pf.IsParty && p.Italic == Tri.No)
                Add(Severity.Error, p, "Từ \"" + want.Trim().TrimEnd(':') + "\" phải là chữ nghiêng.", s.Ref, new Fix { Kind = FixKind.PrefixItalic, Length = want.Trim().Length });
            var after = index + 1 < _doc.Paragraphs.Count ? _doc.Paragraphs[index + 1] : null;
            bool list = after != null && after.Role == Role.KinhGuiItem;
            if (!alone && !list && p.Align != Align.Center)
                Add(Severity.Warning, p, "Dòng \"Kính gửi\" chỉ có một nơi nhận nên đặt ở giữa trang.", s.Ref, F(FixKind.Align, (int)Align.Center));
        }

        private void ListItem(int index, ParagraphInfo p, RoleSpec s, Role role, bool kinhGui)
        {
            if (p.ListText.Length == 0 && !Regex.IsMatch(p.Text, @"^- ?\S"))
            {
                var m = Regex.Match(p.Text, @"^[–—+•·]\s*");
                if (m.Success) Replace(p, 0, m.Length, "- ", Severity.Error, "Đầu dòng phải dùng gạch đầu dòng (-).", s.Ref);
                // Dòng nối tiếp của mục phía trên (xuống dòng bằng Enter): không có cơ sở để tự thêm gạch.
                else if (!p.Text.StartsWith("-"))
                    Add(Severity.Hint, p, "Mỗi nơi nhận nên ở một dòng riêng, bắt đầu bằng dấu gạch (-).", s.Ref, F(FixKind.ReplaceText, 0, "- "), false).Fix.Expect = "";
            }
            bool last = !SameRoleFollows(index);
            // Ký hiệu người soạn thảo và số bản phát hành nằm dưới dòng "Lưu".
            if (!kinhGui && !Regex.IsMatch(p.Text, @"^[-–—]|^Lưu", IC) && last) return;
            bool end = last || (!kinhGui && Regex.IsMatch(p.Text, @"^[-–—]?\s*Lưu\b", IC));
            // Phần Kính gửi của văn bản Đảng: mỗi nơi nhận đều kết thúc bằng dấu chấm phẩy.
            if (kinhGui && _pf.IsParty)
            {
                if (!last) EndWith(p, ";", "Cuối mỗi nơi nhận phải có dấu chấm phẩy (;).", s);
                return;
            }
            EndWith(p, end ? "." : ";", end ? "Dòng cuối cùng phải kết thúc bằng dấu chấm (.)." : "Cuối mỗi nơi nhận phải có dấu chấm phẩy (;).", s);
            if (!kinhGui && !_pf.IsParty)
            {
                var m = Regex.Match(p.Text, @"^-?\s*(Lưu\s*:?\s*)(?=VT\b)");
                if (m.Success && m.Groups[1].Value != "Lưu: ")
                    Soft(Replace(p, m.Groups[1].Index, m.Groups[1].Length, "Lưu: ", Severity.Error, "Phải ghi \"Lưu: VT\" có dấu hai chấm.", s.Ref));
            }
        }

        private void SignAuthority(ParagraphInfo p, RoleSpec s)
        {
            var m = Classifier.SignPrefix.Match(p.Text);
            if (!m.Success) return;
            var key = new string(m.Value.Where(char.IsLetter).ToArray()).ToUpperInvariant();
            string want = _pf.SignPrefixes.FirstOrDefault(x => new string(x.Where(char.IsLetter).ToArray()) == key);
            if (want == null)
            {
                Add(Severity.Warning, p, "Thể thức này không có ký hiệu quyền hạn \"" + m.Value.Trim() + "\".", s.Ref, null);
                return;
            }
            if (m.Value != want + " ")
                Replace(p, 0, m.Length, want + " ", Severity.Error, "Quyền hạn ký phải ghi \"" + want + "\", cách một khoảng trắng.", s.Ref);
        }

        private void SignName(ParagraphInfo p, RoleSpec s)
        {
            if (Vn.IsUpper(p.Trimmed))
                Soft(Replace(p, 0, p.Text.Length, Vn.TitleCase(p.Trimmed), Severity.Error, "Họ tên người ký phải là chữ in thường.", s.Ref));
            else if (Regex.IsMatch(p.Text, @"^(GS|PGS|TS|ThS|Ths|BS|KS|CN|LS|Tiến sĩ|Thạc sĩ|Bác sĩ|Kỹ sư|Giáo sư|NGƯT|NGND)\b"))
                Add(Severity.Hint, p, "Không ghi học hàm, học vị trước họ tên người ký, trừ đơn vị giáo dục, y tế, khoa học, lực lượng vũ trang có quy định riêng.", s.Ref, null);
        }

        private void Article(ParagraphInfo p, RoleSpec s)
        {
            var m = Regex.Match(p.Text, @"^Điều\s+(\d+[a-zđ]?)\s*[\.:]\s*", IC);
            if (!m.Success) return;
            bool alone = m.Length == p.Text.Length;
            string want = "Điều " + m.Groups[1].Value + "." + (alone ? "" : " ");
            if (m.Value != want) Replace(p, 0, m.Length, want, Severity.Error, "Phải ghi \"Điều " + m.Groups[1].Value + ".\", sau số thứ tự có dấu chấm.", s.Ref);

            // Điều có tiêu đề: cả dòng đậm. Điều chỉ có nội dung: đậm phần "Điều n.".
            if (IsTitle(p.Text, m.Length))
            {
                if (p.Bold != Tri.Yes) Add(Severity.Error, p, "Số thứ tự và tiêu đề của điều phải là chữ đậm.", s.Ref, F(FixKind.Bold, 1));
            }
            else if (p.PrefixBold != Tri.Yes)
                Add(Severity.Error, p, "Từ \"Điều\" và số thứ tự phải là chữ đậm.", s.Ref, new Fix { Kind = FixKind.PrefixBold, Length = want.TrimEnd().Length });
        }

        /// <summary>Ngắn và không có dấu kết câu: là tiêu đề chứ không phải nội dung.</summary>
        private static bool IsTitle(string t, int from)
        {
            var r = t.Substring(from).Trim();
            return r.Length > 0 && r.Length < 120 && !".;:,?!".Contains(r[r.Length - 1].ToString());
        }

        private void Clause(ParagraphInfo p, RoleSpec s)
        {
            var m = Regex.Match(p.Text, @"^(\d{1,2})\s*\)\s*");
            if (m.Success) Soft(Replace(p, 0, m.Length, m.Groups[1].Value + ". ", Severity.Error, "Sau số thứ tự của khoản phải là dấu chấm (.).", s.Ref));
            int from = p.Text.IndexOf(' ');
            if (p.Bold == Tri.No && from > 0 && from < 7 && IsTitle(p.Text, from) && p.Text.Length < 80)
                Add(Severity.Hint, p, "Nếu đây là tiêu đề của khoản thì phải là chữ đậm.", s.Ref, F(FixKind.Bold, 1), false);
            if (p.Bold == Tri.Yes && p.Text.Length > 150)
                Add(Severity.Hint, p, "Khoản không có tiêu đề phải là chữ đứng, không đậm.", s.Ref, F(FixKind.Bold, 0), false);
        }

        private void Point(ParagraphInfo p, RoleSpec s)
        {
            var m = Regex.Match(p.Text, @"^([a-zđ])\s*([\)\.])\s*");
            if (m.Success && m.Value != m.Groups[1].Value + ") ")
                Soft(Replace(p, 0, m.Length, m.Groups[1].Value + ") ", Severity.Error, "Sau chữ cái của điểm phải là dấu đóng ngoặc đơn, ví dụ \"a)\".", s.Ref));
            if (p.Bold == Tri.Yes && p.Text.Length > 120)
                Add(Severity.Hint, p, "Điểm phải là chữ đứng, không đậm.", s.Ref, F(FixKind.Bold, 0), false);
        }

        private void Heading(ParagraphInfo p, RoleSpec s)
        {
            if (Classifier.HasInlineTitle(p))
                Add(Severity.Error, p, "Tiêu đề phải xuống dòng, đặt ngay dưới \"" + p.Trimmed.Split(' ')[0] + "\" và số thứ tự.", s.Ref, null);
            var word = Regex.Match(p.Text, @"^(Phần|Chương|Mục|Tiểu mục)\b", IC);
            if (word.Success)
            {
                var want = char.ToUpper(word.Value[0], Vn.Culture) + word.Value.Substring(1).ToLower(Vn.Culture);
                if (word.Value != want) Replace(p, 0, word.Length, want, Severity.Error, "\"" + want + "\" phải là chữ in thường.", s.Ref);
            }
            if (p.Role == Role.Part && !_pf.IsParty && Regex.IsMatch(p.Text, @"^\p{L}+\s+\d", IC))
                Add(Severity.Error, p, "Số thứ tự của phần, chương phải là chữ số La Mã.", s.Ref, null);
            if (p.Role == Role.Section && Regex.IsMatch(p.Text, @"^(Mục|Tiểu mục)\s+[IVX]", IC))
                Add(Severity.Error, p, "Số thứ tự của mục phải là chữ số Ả Rập.", s.Ref, null);
        }

        private void Appendix(ParagraphInfo p, RoleSpec s)
        {
            var w = Regex.Match(p.Text, @"^Phụ\s+lục", IC);
            if (w.Success && w.Value != "Phụ lục") Replace(p, 0, w.Length, "Phụ lục", Severity.Error, "Từ \"Phụ lục\" phải là chữ in thường.", s.Ref);
            var n = Regex.Match(p.Trimmed, @"\s([IVX]+|\d+)\W*$", IC);
            if (!n.Success) return;
            bool digits = char.IsDigit(n.Groups[1].Value[0]);
            if (digits == _pf.AppendixRoman)
                Add(Severity.Error, p, "Số thứ tự phụ lục phải là chữ số " + (_pf.AppendixRoman ? "La Mã." : "Ả Rập."), s.Ref, null);
        }
    }
}
