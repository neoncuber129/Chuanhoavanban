using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using ChuanHoa.Core;

namespace ChuanHoa.AddIn.UI
{
    internal sealed class TemplateForm : Form
    {
        private readonly Settings _st;
        private readonly ComboBox _profile = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly ComboBox _type = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly TextBox _parent = new TextBox(), _agency = new TextBox(), _code = new TextBox(), _unit = new TextBox(), _place = new TextBox(),
            _abstract = Multi(2), _to = Multi(3), _authority = new TextBox(), _title = new TextBox(), _name = new TextBox(), _recipients = Multi(3);
        private readonly TableLayoutPanel _grid = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoScroll = true, Padding = new Padding(10) };
        private readonly ToolTip _tip = new ToolTip();
        private Profile _current;

        public TemplateData Data { get; private set; }

        private static TextBox Multi(int lines)
        {
            return new TextBox { Multiline = true, Height = 18 * lines + 6, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true };
        }

        public TemplateForm(Settings st)
        {
            _st = st;
            Text = "Tạo văn bản từ mẫu";
            Font = new Font("Segoe UI", 9f);
            AutoScaleMode = AutoScaleMode.Dpi; AutoScaleDimensions = new SizeF(96, 96);
            FormBorderStyle = FormBorderStyle.Sizable; MaximizeBox = MinimizeBox = false; ShowInTaskbar = false; ShowIcon = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(560, 620); MinimumSize = new Size(460, 420);
            _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 170)); _grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));

            Row("Bộ quy định", _profile, null);
            Row("Loại văn bản", _type, null);
            Row("Cơ quan cấp trên", _parent, "Để trống nếu không có. Ví dụ: UBND TỈNH LÂM ĐỒNG");
            Row("Cơ quan ban hành", _agency, "Ví dụ: SỞ NỘI VỤ");
            Row("Viết tắt cơ quan", _code, "Dùng trong số, ký hiệu. Ví dụ: SNV");
            Row("Viết tắt đơn vị soạn", _unit, "Dùng ở ký hiệu công văn và dòng Lưu. Ví dụ: VP");
            Row("Địa danh", _place, "Ví dụ: Lâm Đồng");
            Row("Trích yếu", _abstract, "Nội dung ngắn gọn của văn bản");
            Row("Kính gửi", _to, "Mỗi nơi nhận một dòng");
            Row("Quyền hạn ký", _authority, "Ví dụ: KT. GIÁM ĐỐC (hành chính), T/M BAN THƯỜNG VỤ (Đảng). Để trống nếu thủ trưởng ký trực tiếp.");
            Row("Chức vụ người ký", _title, "Ví dụ: PHÓ GIÁM ĐỐC");
            Row("Họ tên người ký", _name, null);
            Row("Nơi nhận khác", _recipients, "Mỗi nơi một dòng. Dòng \"Như trên\" và \"Lưu\" được thêm tự động.");

            var bar = new FlowLayoutPanel { Dock = DockStyle.Bottom, FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Padding = new Padding(6) };
            var cancel = new Button { Text = "Huỷ", DialogResult = DialogResult.Cancel, AutoSize = true };
            var ok = new Button { Text = "Tạo văn bản", AutoSize = true };
            ok.Click += (s, e) => Accept();
            bar.Controls.Add(cancel); bar.Controls.Add(ok);
            Controls.Add(_grid); Controls.Add(bar);
            CancelButton = cancel;

            _profile.Items.AddRange(new object[] { Profile.Nd30.Name, Profile.Dang.Name });
            _profile.SelectedIndexChanged += (s, e) => SwitchProfile();
            _type.SelectedIndexChanged += (s, e) => _to.Enabled = TemplateBuilder.HasKinhGui(_current, TypeName);
            _profile.SelectedIndex = st.ProfileId == "dang" ? 1 : 0;
        }

        private string TypeName { get { return (string)_type.SelectedItem; } }

        private void Row(string label, Control c, string tip)
        {
            c.Dock = DockStyle.Fill; c.AccessibleName = label;
            _grid.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Top, Margin = new Padding(3, 6, 3, 3) });
            _grid.Controls.Add(c);
            if (tip != null) _tip.SetToolTip(c, tip);
        }

        private void SwitchProfile()
        {
            if (_current != null) Remember();
            _current = _profile.SelectedIndex == 1 ? Profile.Dang : Profile.Nd30;
            var old = TypeName;
            _type.Items.Clear();
            _type.Items.AddRange(TemplateBuilder.Types(_current).Cast<object>().ToArray());
            int i = old == null ? 0 : _type.Items.IndexOf(old);
            _type.SelectedIndex = Math.Max(0, i);
            var a = _st.AgencyFor(_current);
            _parent.Text = a.Parent; _agency.Text = a.Agency; _code.Text = a.Code; _unit.Text = a.Unit; _place.Text = a.Place;
            _authority.Text = a.Authority; _title.Text = a.Title; _name.Text = a.Name; _recipients.Text = a.Recipients;
        }

        private void Remember()
        {
            var a = _st.AgencyFor(_current);
            a.Parent = _parent.Text.Trim(); a.Agency = _agency.Text.Trim(); a.Code = _code.Text.Trim(); a.Unit = _unit.Text.Trim(); a.Place = _place.Text.Trim();
            a.Authority = _authority.Text.Trim(); a.Title = _title.Text.Trim(); a.Name = _name.Text.Trim(); a.Recipients = _recipients.Text.Trim();
        }

        private void Accept()
        {
            if (_agency.Text.Trim().Length == 0)
            {
                MessageBox.Show(this, "Hãy nhập cơ quan ban hành.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
                _agency.Focus();
                return;
            }
            Remember();
            Data = new TemplateData { Profile = _current, Type = TypeName, Agency = _st.AgencyFor(_current), Abstract = _abstract.Text.Trim(), To = Lines(_to) };
            DialogResult = DialogResult.OK;
        }

        private static List<string> Lines(TextBox t)
        {
            return t.Lines.Select(l => l.Trim().TrimStart('-', ' ').TrimEnd(';', '.', ' ')).Where(l => l.Length > 0).ToList();
        }
    }
}
