using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using ChuanHoa.Core;

namespace ChuanHoa.AddIn.UI
{
    /// <summary>Chỉ cho chọn các giá trị nằm trong khoảng quy định.</summary>
    internal sealed class SettingsForm : Form
    {
        private readonly List<Action> _apply = new List<Action>();

        public SettingsForm(Settings st)
        {
            Text = "Cài đặt chuẩn hoá văn bản";
            Font = new Font("Segoe UI", 9f);
            AutoScaleMode = AutoScaleMode.Dpi; AutoScaleDimensions = new SizeF(96, 96);
            FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = MinimizeBox = false; ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(440, 330);

            var tabs = new TabControl { Dock = DockStyle.Fill };
            tabs.TabPages.Add(Page(Profile.Nd30, st.Nd30, "dòng"));
            tabs.TabPages.Add(Page(Profile.Dang, st.Dang, "pt"));

            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Padding = new Padding(6) };
            var cancel = new Button { Text = "Huỷ", DialogResult = DialogResult.Cancel, AutoSize = true };
            var ok = new Button { Text = "Lưu", DialogResult = DialogResult.OK, AutoSize = true };
            ok.Click += (s, e) => _apply.ForEach(a => a());
            bar.Controls.Add(cancel); bar.Controls.Add(ok);
            Controls.Add(tabs); Controls.Add(bar);
            AcceptButton = ok; CancelButton = cancel;
        }

        private TabPage Page(Profile p, Choice c, string unit)
        {
            var page = new TabPage(p.Name) { Padding = new Padding(10), UseVisualStyleBackColor = true };
            var g = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoScroll = true };
            g.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 65)); g.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35));
            Row(g, p.IsParty ? "Cỡ chữ tên cơ quan" : "Cỡ chữ Quốc hiệu, tên cơ quan", Steps(p.HeaderSize, 1), c.HeaderSize, "", v => c.HeaderSize = v);
            Row(g, "Cỡ chữ nội dung", Steps(p.Body.Size, 1), c.BodySize, "", v => c.BodySize = v);
            Row(g, "Thụt đầu dòng", p.Body.FirstLine, c.FirstLineCm, " cm", v => c.FirstLineCm = v);
            Row(g, "Khoảng cách dòng", Steps(p.Body.Line, p.IsParty ? 1 : 0.1), c.LineSpacing, " " + unit, v => c.LineSpacing = v);
            Row(g, "Khoảng cách giữa các đoạn", new double[] { 6, 8, 10, 12 }, c.SpaceAfter, " pt", v => c.SpaceAfter = v);
            var note = new Label { AutoSize = true, MaximumSize = new Size(390, 0), Margin = new Padding(3, 12, 3, 3), ForeColor = SystemColors.GrayText,
                Text = "Các giá trị này dùng khi văn bản đang sai quy định. Giá trị đã nằm trong khoảng cho phép được giữ nguyên." };
            g.Controls.Add(note); g.SetColumnSpan(note, 2);
            page.Controls.Add(g);
            return page;
        }

        private static double[] Steps(RangeSpec r, double step)
        {
            return Enumerable.Range(0, (int)Math.Round((r.Max - r.Min) / step) + 1).Select(i => Math.Round(r.Min + i * step, 2)).ToArray();
        }

        private void Row(TableLayoutPanel g, string label, double[] values, double current, string unit, Action<double> set)
        {
            var box = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 120, AccessibleName = label, Enabled = values.Length > 1 };
            foreach (var v in values) box.Items.Add(v.ToString("0.##", Vn.Culture) + unit);
            box.SelectedIndex = Math.Max(0, Array.FindIndex(values, v => Math.Abs(v - current) < 0.001));
            g.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(3, 7, 3, 7) });
            g.Controls.Add(box);
            _apply.Add(() => set(values[box.SelectedIndex]));
        }
    }
}
