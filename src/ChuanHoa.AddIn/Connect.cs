using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ChuanHoa.Core;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn
{
    /// <summary>Giao diện add-in COM của Office (khai báo lại để không phải kèm Extensibility.dll).</summary>
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode, [MarshalAs(UnmanagedType.IDispatch)] object addInInst, [MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        [DispId(2)] void OnDisconnection(int removeMode, [MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        [DispId(4)] void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray)] ref Array custom);
    }

    /// <summary>Điểm vào của add-in. Các hàm On… và Get… được Word gọi theo tên ghi trong Ribbon.xml.</summary>
    [ComVisible(true), Guid(Ids.Connect), ProgId(Ids.ConnectProgId), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        private const string Title = "Chuẩn hoá văn bản";
        private Word.Application _app;
        private Office.IRibbonUI _ribbon;
        private Office.ICTPFactory _factory;
        private Settings _settings;
        private readonly Dictionary<int, Office.CustomTaskPane> _panes = new Dictionary<int, Office.CustomTaskPane>();

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            _app = (Word.Application)application;
            _settings = Settings.Load();
        }

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            _panes.Clear();
            _factory = null; _ribbon = null; _app = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string ribbonId)
        {
            using (var s = typeof(Connect).Assembly.GetManifestResourceStream("Ribbon.xml"))
            using (var r = new StreamReader(s)) return r.ReadToEnd();
        }

        public void CTPFactoryAvailable(Office.ICTPFactory factory) { _factory = factory; }

        // ---------------------------------------------------------------- Ribbon

        public void OnRibbonLoad(Office.IRibbonUI ribbon) { _ribbon = ribbon; }
        public string GetProfile(Office.IRibbonControl c) { return _settings.ProfileId; }

        public void OnProfile(Office.IRibbonControl c, string id, int index)
        {
            Guard(() => { _settings.ProfileId = id; _settings.Save(); });
        }

        public void OnCheck(Office.IRibbonControl c) { Guard(() => { if (HasDocument()) ShowPane().Run(); }); }

        public void OnFix(Office.IRibbonControl c)
        {
            FixWith(i => !i.Typing, "Chuẩn hoá thể thức");
        }

        public void OnTyping(Office.IRibbonControl c)
        {
            FixWith(i => i.Typing || i.Fix.Kind == FixKind.ConvertLegacy, "Sửa lỗi gõ", false);
        }

        public void OnTemplate(Office.IRibbonControl c)
        {
            Guard(() =>
            {
                using (var f = new UI.TemplateForm(_settings))
                {
                    if (f.ShowDialog(Owner()) != DialogResult.OK) return;
                    _settings.Save();
                    using (new WaitCursor()) TemplateBuilder.Create(_app, f.Data, _settings);
                }
            });
        }

        public void OnSettings(Office.IRibbonControl c)
        {
            Guard(() =>
            {
                using (var f = new UI.SettingsForm(_settings))
                    if (f.ShowDialog(Owner()) == DialogResult.OK) _settings.Save();
            });
        }

        public void OnAbout(Office.IRibbonControl c)
        {
            Guard(() => MessageBox.Show(Owner(),
                "Chuẩn hoá văn bản, phiên bản " + System.Diagnostics.FileVersionInfo.GetVersionInfo(typeof(Connect).Assembly.Location).ProductVersion.Split('+')[0] +
                "\n\nCăn cứ:\n- " + Profile.Nd30.Source + "\n- " + Profile.Dang.Source +
                "\n\nMọi xử lý thực hiện trên máy này, không gửi nội dung văn bản ra ngoài.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information));
        }

        // ---------------------------------------------------------------- Hỗ trợ

        private void FixWith(Func<Issue, bool> filter, string name, bool layout = true)
        {
            Guard(() =>
            {
                if (!HasDocument()) return;
                var doc = _app.ActiveDocument;
                if (!CanEdit(doc)) return;
                FixResult r;
                using (new WaitCursor()) r = Engine.FixAll(doc, _settings, filter, name, layout);
                var pane = ShowPane();
                pane.Display(r.After);
                _app.ScreenRefresh(); // để thấy kết quả ngay phía sau hộp thông báo
                int left = r.After.Issues.Count(i => i.Severity != Severity.Hint);
                string msg = r.Fixed == 0 ? "Không có chỗ nào cần sửa." : "Đã sửa theo " + r.After.Profile.Name + ":\n- " + string.Join("\n- ", r.Summary) + "\n\nBấm Ctrl+Z một lần để hoàn tác.";
                if (left > 0) msg += "\n\nCòn " + left + " chỗ cần bạn xem, liệt kê ở khung bên phải.";
                MessageBox.Show(Owner(), msg, Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            });
        }

        internal bool CanEdit(Word.Document doc)
        {
            var why = Engine.WhyReadOnly(doc);
            if (why != null)
            {
                MessageBox.Show(Owner(), why, Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
            return !doc.TrackRevisions || MessageBox.Show(Owner(),
                "Văn bản đang bật Track Changes. Các chỗ sửa lần này sẽ không được ghi vào danh sách thay đổi.\n\nTiếp tục?",
                Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
        }

        private bool HasDocument()
        {
            if (_app.Documents.Count > 0) return true;
            MessageBox.Show(Owner(), "Hãy mở một văn bản trước.", Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }

        private UI.IssuePane ShowPane()
        {
            var win = _app.ActiveWindow;
            int key = win.Hwnd;
            Office.CustomTaskPane pane;
            if (_panes.TryGetValue(key, out pane))
            {
                // Cửa sổ cũ đã đóng, Windows có thể cấp lại đúng số hiệu đó.
                try { pane.Visible = true; return (UI.IssuePane)pane.ContentControl; }
                catch (Exception) { _panes.Remove(key); }
            }
            pane = _factory.CreateCTP(Ids.PaneProgId, "Kiểm tra thể thức", win);
            pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
            pane.Width = 360;
            var ctl = (UI.IssuePane)pane.ContentControl;
            ctl.Init(this, _app, _settings);
            pane.Visible = true;
            _panes[key] = pane;
            return ctl;
        }

        internal IWin32Window Owner()
        {
            try { return new Handle(_app.ActiveWindow.Hwnd); }
            catch (Exception) { return null; }
        }

        internal void Guard(Action a)
        {
            try { a(); }
            catch (Exception e)
            {
                Log.Write(e);
                MessageBox.Show(Owner(), "Có lỗi khi xử lý: " + e.Message + "\n\nChi tiết kỹ thuật: " + Log.Folder, Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private sealed class Handle : IWin32Window
        {
            private readonly IntPtr _h;
            public Handle(int h) { _h = new IntPtr(h); }
            IntPtr IWin32Window.Handle { get { return _h; } }
        }
    }

    internal static class Ids
    {
        public const string Connect = "6E0B6B0A-6C0E-4B7C-9C55-2C1C6B5B8F31";
        public const string ConnectProgId = "ChuanHoaVanBan.Connect";
        public const string Pane = "A2B4B9E2-0B0D-4C38-8E0F-7E0B7C3B2A44";
        public const string PaneProgId = "ChuanHoaVanBan.IssuePane";
    }

    internal sealed class WaitCursor : IDisposable
    {
        private readonly Cursor _old = Cursor.Current;
        public WaitCursor() { Cursor.Current = Cursors.WaitCursor; }
        public void Dispose() { Cursor.Current = _old; }
    }
}
