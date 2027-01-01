using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ChuanHoa.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn.UI
{
    /// <summary>Khung bên phải: danh sách lỗi, bấm để nhảy tới, sửa từng lỗi hoặc tất cả.</summary>
    [ComVisible(true), Guid(Ids.Pane), ProgId(Ids.PaneProgId), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class IssuePane : UserControl
    {
        private readonly Label _head = new Label();
        private readonly CheckBox _hints = new CheckBox();
        private readonly ListView _list = new ListView();
        private readonly Label _detail = new Label();
        private readonly Button _run = new Button(), _one = new Button(), _all = new Button();

        private Connect _host;
        private Word.Application _app;
        private Settings _settings;
        private CheckResult _result;
        private Word.Document _doc;

        public IssuePane()
        {
            Font = new Font("Segoe UI", 9f);
            BackColor = SystemColors.Window;
            ForeColor = SystemColors.WindowText; // Word nền tối truyền màu chữ trắng xuống khung
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96, 96);

            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(8) };
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 110));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            _head.AutoSize = true;
            _head.Dock = DockStyle.Fill;
            _head.Text = "Bấm \"Kiểm tra\" để bắt đầu.";
            _head.Margin = new Padding(0, 0, 0, 6);

            _hints.Text = "Hiện cả gợi ý";
            _hints.Checked = true;
            _hints.AutoSize = true;
            _hints.CheckedChanged += (s, e) => Fill();

            _list.Dock = DockStyle.Fill;
            _list.View = View.Details;
            _list.FullRowSelect = true;
            _list.HideSelection = false;
            _list.MultiSelect = false;
            _list.HeaderStyle = ColumnHeaderStyle.None;
            _list.ShowItemToolTips = true;
            _list.Columns.Add("", 300);
            _list.Resize += (s, e) => _list.Columns[0].Width = Math.Max(80, _list.ClientSize.Width - 4);
            _list.SelectedIndexChanged += (s, e) => OnSelect();
            _list.DoubleClick += (s, e) => FixSelected();
            _list.AccessibleName = "Danh sách lỗi";

            _detail.Dock = DockStyle.Fill;
            _detail.Padding = new Padding(0, 6, 0, 0);

            var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = new Padding(0) };
            Setup(bar, _one, "Sửa lỗi này", FixSelected);
            Setup(bar, _all, "Sửa tất cả", FixEverything);
            Setup(bar, _run, "Kiểm tra lại", Run);
            _one.Enabled = _all.Enabled = false;

            root.Controls.Add(_head, 0, 0);
            root.Controls.Add(_hints, 0, 1);
            root.Controls.Add(_list, 0, 2);
            root.Controls.Add(_detail, 0, 3);
            root.Controls.Add(bar, 0, 4);
            Controls.Add(root);
        }

        private void Setup(Control bar, Button b, string text, Action action)
        {
            b.Text = text;
            b.AutoSize = true;
            b.UseVisualStyleBackColor = true;
            b.Click += (s, e) => { if (_host != null) _host.Guard(action); };
            bar.Controls.Add(b);
        }

        internal void Init(Connect host, Word.Application app, Settings settings)
        {
            _host = host; _app = app; _settings = settings;
        }

        internal void Run()
        {
            using (new WaitCursor())
            {
                _doc = _app.ActiveDocument;
                Show(Engine.Check(_doc, _settings));
            }
        }

        internal void Display(CheckResult r)
        {
            _doc = _app.ActiveDocument;
            Show(r);
        }

        private void Show(CheckResult r)
        {
            _result = r;
            int err = r.Issues.Count(i => i.Severity != Severity.Hint), hint = r.Issues.Count - err;
            _head.Text = r.Profile.Name + "\n" + (err == 0 ? "Không có lỗi thể thức." : err + " lỗi cần sửa.") + (hint > 0 ? " " + hint + " gợi ý." : "");
            _all.Enabled = r.Issues.Any(i => i.AutoFix);
            Fill();
        }

        private void Fill()
        {
            if (_result == null) return;
            _list.BeginUpdate();
            _list.Items.Clear();
            _list.Groups.Clear();
            var groups = new Dictionary<Severity, ListViewGroup>
            {
                { Severity.Error, new ListViewGroup("Sai quy định") },
                { Severity.Warning, new ListViewGroup("Nên sửa") },
                { Severity.Hint, new ListViewGroup("Gợi ý") }
            };
            foreach (var g in groups.Values) _list.Groups.Add(g);
            foreach (var i in _result.Issues)
            {
                if (i.Severity == Severity.Hint && !_hints.Checked) continue;
                _list.Items.Add(new ListViewItem(i.Message, groups[i.Severity]) { Tag = i, ToolTipText = i.Message });
            }
            _list.EndUpdate();
            OnSelect();
        }

        private Issue Selected { get { return _list.SelectedItems.Count == 0 ? null : (Issue)_list.SelectedItems[0].Tag; } }

        private void OnSelect()
        {
            var i = Selected;
            _one.Enabled = i != null && i.CanFix;
            if (i == null) { _detail.Text = ""; return; }
            _detail.Text = i.Message + (i.Reference == null ? "" : "\n\nCăn cứ: " + i.Reference) + (i.CanFix ? "" : "\n\nLỗi này cần sửa tay.");
            if (i.Paragraph < 0) return;
            try
            {
                // Chọn đúng chỗ sai nếu biết vị trí, không thì cả đoạn.
                var r = _result.Snapshot.Ranges[i.Paragraph].Duplicate;
                if (i.Fix != null && i.Fix.Kind == FixKind.ReplaceText && i.Fix.Length > 0)
                    r = _doc.Range(r.Start + i.Fix.Start, r.Start + i.Fix.Start + i.Fix.Length);
                r.Select();
                _app.ActiveWindow.ScrollIntoView(r, true);
            }
            catch (COMException) { _detail.Text += "\n\nVăn bản đã thay đổi, hãy bấm \"Kiểm tra lại\"."; }
        }

        private void FixSelected()
        {
            var i = Selected;
            if (i == null || !i.CanFix || !_host.CanEdit(_doc)) return;
            int at = _list.SelectedIndices[0];
            bool ok;
            using (new WaitCursor()) ok = Engine.FixOne(_doc, _result, i);
            Show(Engine.Check(_doc, _settings));
            if (!ok) _detail.Text = "Không sửa được: nội dung ở đây đã thay đổi so với lúc kiểm tra. Danh sách vừa được làm mới.";
            else if (_list.Items.Count > 0) _list.Items[Math.Min(at, _list.Items.Count - 1)].Selected = true;
        }

        private void FixEverything()
        {
            if (!_host.CanEdit(_doc)) return;
            FixResult r;
            using (new WaitCursor()) r = Engine.FixAll(_doc, _settings, i => true, "Sửa tất cả lỗi thể thức");
            Show(r.After);
            _detail.Text = "Đã sửa " + r.Fixed + " chỗ. Bấm Ctrl+Z một lần để hoàn tác.";
        }
    }
}
