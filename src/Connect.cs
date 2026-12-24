using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml.Linq;

namespace FontDock
{
    [ComVisible(true), Guid("80FD12DC-293A-468B-BC34-6DDD82176BA3"), ProgId("FontDock.Connect")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonCallbacks))]
    public sealed partial class Connect : IDTExtensibility2, IRibbonExtensibility, IRibbonCallbacks
    {
        private const string ProductName = "FontDock 字体坞";
        private static readonly XNamespace Ribbon = "http://schemas.microsoft.com/office/2006/01/customui";
        private object application;
        private string host;

        public void OnConnection(object app, int mode, object instance, ref Array custom)
        {
            if (app != null)
            {
                IntPtr pointer = Marshal.GetIUnknownForObject(app);
                try { application = Marshal.GetUniqueObjectForIUnknown(pointer); }
                finally { Marshal.Release(pointer); }
            }
            using (var process = Process.GetCurrentProcess()) host = process.ProcessName.ToUpperInvariant();
        }

        public void OnDisconnection(int mode, ref Array custom) { ReleaseApplication(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { ReleaseApplication(); }

        private void ReleaseApplication()
        {
            StopNotifications();
            object owned = application;
            application = null;
            if (owned != null) Marshal.ReleaseComObject(owned);
        }

        public string GetCustomUI(string ribbonId)
        {
            // Some hosts ask for XML before the application connection is available.
            if (ribbonId != "Microsoft.Word.Document" && ribbonId != "Microsoft.Excel.Workbook"
                && ribbonId != "Microsoft.PowerPoint.Presentation") return null;
            var menu = new XElement(Ribbon + "menu", new XAttribute("id", "FontDockMenu"),
                new XElement(Ribbon + "dynamicMenu", new XAttribute("id", "FontDockFavorites"),
                    new XAttribute("label", "全部收藏"), new XAttribute("getContent", "GetFavorites"),
                    new XAttribute("invalidateContentOnDrop", "true")),
                Button("FontDockCurrent", "收藏当前字体…", "SaveCurrent"),
                new XElement(Ribbon + "menuSeparator", new XAttribute("id", "FontDockSeparator")),
                new XElement(Ribbon + "button", new XAttribute("id", "FontDockPreferences"),
                    new XAttribute("label", "首选字体…"), new XAttribute("onAction", "ManagePreferences")),
                new XElement(Ribbon + "button", new XAttribute("id", "FontDockManage"),
                    new XAttribute("label", "管理收藏…"), new XAttribute("onAction", "ManageFavorites")),
                new XElement(Ribbon + "menu", new XAttribute("id", "FontDockBackup"), new XAttribute("label", "备份与恢复"),
                    Button("FontDockExport", "导出收藏和首选项…", "ExportSettings"),
                    Button("FontDockImport", "导入备份…", "ImportSettings"),
                    Button("FontDockRestore", "恢复本地备份…", "RestoreSettings")),
                Button("FontDockGitHub", "GitHub 项目主页", "OpenGitHub"));
            var primary = new XElement(Ribbon + "button", new XAttribute("id", "FontDockApplyPreferred"),
                new XAttribute("label", "收藏"), new XAttribute("imageMso", "FontDialog"),
                new XAttribute("screentip", "应用首选字体"),
                new XAttribute("getSupertip", "GetPreferredTip"),
                new XAttribute("onAction", "ApplyPreferred"));
            var group = new XElement(Ribbon + "group", new XAttribute("id", "FontDockGroup"),
                new XAttribute("label", "FontDock"), new XAttribute("insertAfterMso", "GroupFont"),
                new XElement(Ribbon + "splitButton", new XAttribute("id", "FontDockSplit"),
                    new XAttribute("size", "large"), primary, menu));
            return new XElement(Ribbon + "customUI", new XAttribute("onLoad", "RibbonLoaded"), new XElement(Ribbon + "ribbon",
                new XElement(Ribbon + "tabs", new XElement(Ribbon + "tab", new XAttribute("idMso", "TabHome"), group))))
                .ToString(SaveOptions.DisableFormatting);
        }

        public string GetFavorites(IRibbonControl control)
        {
            var menu = new XElement(Ribbon + "menu", new XAttribute("itemSize", "large"));
            try
            {
                var favorites = FavoriteStore.Read();
                imageFonts = favorites.ToDictionary(item => item.Id);
                imageCatalog = new FontCatalog();
                foreach (Favorite favorite in favorites)
                {
                    menu.Add(new XElement(Ribbon + "button", new XAttribute("id", "FontDock_" + favorite.Id),
                        new XAttribute("label", favorite.Caption.Replace("&", "&&")), new XAttribute("tag", favorite.Id),
                        new XAttribute("getImage", "GetFavoriteImage"),
                        new XAttribute("onAction", "ApplyFavorite"),
                        new XAttribute("screentip", "中文 · " + Display(favorite.Chinese) + "    英文 · " + Display(favorite.English))));
                }
                if (favorites.Count == 0) AddMessage(menu, "尚无字体收藏");
            }
            catch (Exception error)
            {
                Trace.TraceError("FontDock: {0}", error);
                AddMessage(menu, "无法读取收藏");
            }
            return menu.ToString(SaveOptions.DisableFormatting);
        }

        public void ApplyPreferred(IRibbonControl control)
        {
            Run(delegate
            {
                if (!EnsureConfig(true)) return;
                var fonts = FavoriteStore.ReadPreferences();
                Apply(fonts.Chinese, fonts.English);
            });
        }

        public void ManagePreferences(IRibbonControl control)
        {
            Run(delegate
            {
                if (!EnsureConfig(true)) return;
                using (var form = new PreferencesForm())
                    if (form.ShowDialog(Owner()) == DialogResult.OK) RefreshTip();
            });
        }

        public void ApplyFavorite(IRibbonControl control)
        {
            Run(delegate
            {
                string id = control.Tag;
                Favorite favorite = FavoriteStore.Read().FirstOrDefault(item => item.Id == id);
                if (favorite == null) throw new FontDockException("该收藏已被删除，请重新打开字体收藏菜单。");
                Apply(favorite.Chinese, favorite.English);
            });
        }

        public void ManageFavorites(IRibbonControl control)
        {
            Run(delegate
            {
                if (!EnsureConfig(false)) return;
                Favorite selected;
                using (var form = new FavoritesForm())
                {
                    if (form.ShowDialog(Owner()) != DialogResult.OK) return;
                    selected = form.SelectedFavorite;
                }
                Apply(selected.Chinese, selected.English);
            });
        }

        private void Apply(string chinese, string english)
        {
            if (application == null) throw new FontDockException("Office 加载项尚未连接。");
            var catalog = new FontCatalog();
            var resolved = new Favorite { Chinese = catalog.Resolve(chinese), English = catalog.Resolve(english) };
            if (resolved.Chinese.Length == 0 && resolved.English.Length == 0)
                throw new FontDockException("请为至少一种语言设置首选字体。");
            string message = host == "EXCEL" ? OfficeFonts.ApplyExcel(application, resolved, ConfirmFallback)
                : OfficeFonts.Apply(host, application, resolved);
            if (message != null) MessageBox.Show(Owner(), message, ProductName,
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static string Display(string font) { return font.Length == 0 ? "沿用当前字体" : font; }

        private static void AddMessage(XElement menu, string message)
        {
            menu.Add(new XElement(Ribbon + "button", new XAttribute("id", "FontDockStatus"),
                new XAttribute("label", message), new XAttribute("enabled", "false")));
        }

        private IWin32Window Owner()
        {
            return new WindowHandle(GetActiveWindow());
        }

        private void Run(Action action)
        {
            try { action(); }
            catch (FontDockException error)
            {
                MessageBox.Show(Owner(), error.Message, ProductName, MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception error)
            {
                Trace.TraceError("FontDock: {0}", error);
                string message = error is IOException || error is UnauthorizedAccessException
                    ? "无法访问 FontDock 的本地配置。"
                    : string.Format(CultureInfo.InvariantCulture,
                        "Office 无法完成操作。请检查选区及编辑权限（0x{0:X8}）。", error.HResult);
                MessageBox.Show(Owner(), message, ProductName, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetActiveWindow();

        private sealed class WindowHandle : IWin32Window
        {
            public WindowHandle(IntPtr handle) { Handle = handle; }
            public IntPtr Handle { get; private set; }
        }
    }
}
