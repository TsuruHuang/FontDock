using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Text;
using System.IO;
using System.Windows.Forms;
using System.Xml.Linq;

namespace FontDock
{
    public sealed partial class Connect
    {
        private object ribbonUI;
        private Timer watch;
        private DateTime lastWrite;
        private Dictionary<string, Favorite> imageFonts;
        private FontCatalog imageCatalog;

        private static XElement Button(string id, string label, string action)
        {
            return new XElement(Ribbon + "button", new XAttribute("id", id),
                new XAttribute("label", label), new XAttribute("onAction", action));
        }

        public void RibbonLoaded(object ribbon)
        {
            StopNotifications();
            ribbonUI = ribbon;
            try
            {
                lastWrite = File.GetLastWriteTimeUtc(FavoriteStore.PreferenceFile);
                watch = new Timer { Interval = 2000 };
                watch.Tick += delegate
                {
                    try
                    {
                        if (lastWrite != File.GetLastWriteTimeUtc(FavoriteStore.PreferenceFile)) RefreshTip();
                    }
                    catch (Exception err) { Trace.TraceError("FontDock: {0}", err); }
                };
                watch.Start();
                FavoriteStore.SeedBackups();
            }
            catch (Exception error) { Trace.TraceError("FontDock: {0}", error); }
        }

        private void StopNotifications()
        {
            if (watch != null) { watch.Stop(); watch.Dispose(); watch = null; }
            ribbonUI = null;
            imageFonts = null;
            imageCatalog = null;
        }

        private void RefreshTip()
        {
            try
            {
                if (ribbonUI != null) ((dynamic)ribbonUI).Invalidate();
                lastWrite = File.GetLastWriteTimeUtc(FavoriteStore.PreferenceFile);
            }
            catch (Exception error) { Trace.TraceError("FontDock: {0}", error); }
        }

        public string GetPreferredTip(IRibbonControl control)
        {
            try
            {
                var pair = FavoriteStore.ReadPreferences();
                return "中文 · " + Display(pair.Chinese) + "\n英文 · " + Display(pair.English)
                    + "\n\n点击图标同时应用。下拉可选择收藏、管理字体或备份。";
            }
            catch (Exception) { return "无法读取配置，点击「首选字体…」进行恢复。"; }
        }

        public object GetFavoriteImage(IRibbonControl control)
        {
            try
            {
                Favorite item;
                if (imageFonts != null && imageFonts.TryGetValue(control.Tag, out item))
                    return Picture.Render(item, imageCatalog);
            }
            catch (Exception error) { Trace.TraceError("FontDock: {0}", error); }
            return null;
        }

        // RibbonX labels use Office's font. Supply a local 32 px glyph sample next to each label.
        private sealed class Picture : AxHost
        {
            private Picture() : base("") { }
            internal static object Render(Favorite item, FontCatalog catalog)
            {
                using (var bitmap = new Bitmap(32, 32))
                using (var g = Graphics.FromImage(bitmap))
                using (var align = new StringFormat { Alignment = StringAlignment.Center,
                    LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap })
                {
                    g.Clear(Color.FromArgb(242, 246, 252));
                    g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                    bool both = item.Chinese != "" && item.English != "";
                    if (item.Chinese != "") Draw(g, align, catalog, item.Chinese, "永", 0, both ? 16 : 32);
                    if (item.English != "") Draw(g, align, catalog, item.English, "Ag", both ? 16 : 0, both ? 16 : 32);
                    return GetIPictureDispFromPicture(bitmap);
                }
            }
            private static void Draw(Graphics g, StringFormat align, FontCatalog catalog, string name, string text, int top, int height)
            {
                try
                {
                    using (var font = new Font(catalog.Resolve(name), height == 16 ? 13 : text == "永" ? 23 : 19, GraphicsUnit.Pixel))
                        g.DrawString(text, font, Brushes.MidnightBlue, new RectangleF(0, top, 32, height), align);
                }
                catch (Exception)
                {
                    g.DrawString("?", SystemFonts.MessageBoxFont, Brushes.Firebrick, new RectangleF(0, top, 32, height), align);
                }
            }
        }

        private bool? ConfirmFallback(string text)
        {
            DialogResult answer = MessageBox.Show(Owner(), text, ProductName, MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer == DialogResult.Cancel) return null;
            return answer == DialogResult.Yes;
        }

        private bool Confirm(string question)
        {
            return MessageBox.Show(Owner(), question, ProductName, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2) == DialogResult.Yes;
        }

        private bool EnsureConfig(bool pref)
        {
            try
            {
                if (pref) FavoriteStore.ReadPreferences(); else FavoriteStore.Read();
                return true;
            }
            catch (FontDockException)
            {
                bool available = FavoriteStore.CanRestore(pref);
                string noun = pref ? "首选字体" : "收藏列表";
                if (!Confirm(noun + "配置损坏。保留损坏的原件，并" + (available ? "恢复上次备份" : "恢复默认设置") + "？")) return false;
                FavoriteStore.Recover(pref, available, true);
                RefreshTip();
                return true;
            }
        }

        public void SaveCurrent(IRibbonControl control)
        {
            Run(delegate
            {
                if (!EnsureConfig(false)) return;
                var capture = OfficeFonts.Capture(host, application);
                using (var form = new FavoritesForm(capture))
                    if (form.ShowDialog(Owner()) == DialogResult.OK)
                        Apply(form.SelectedFavorite.Chinese, form.SelectedFavorite.English);
            });
        }

        public void ExportSettings(IRibbonControl control)
        {
            Run(delegate
            {
                if (!EnsureConfig(false) || !EnsureConfig(true)) return;
                using (var dialog = new SaveFileDialog { Title = "导出收藏和首选项", FileName = "FontDock.json",
                    Filter = "FontDock 备份 (*.json)|*.json", DefaultExt = "json", RestoreDirectory = true })
                    if (dialog.ShowDialog(Owner()) == DialogResult.OK) FavoriteStore.Export(dialog.FileName);
            });
        }

        public void ImportSettings(IRibbonControl control)
        {
            Run(delegate
            {
                using (var dialog = new OpenFileDialog { Title = "选择 FontDock 备份", CheckFileExists = true,
                    Filter = "FontDock 备份 (*.json)|*.json", RestoreDirectory = true })
                {
                    if (dialog.ShowDialog(Owner()) != DialogResult.OK) return;
                    var data = FavoriteStore.LoadBackup(dialog.FileName);
                    if (!Confirm("将以备份中的 " + data.Favorites.Count + " 项收藏及以下首选项替换当前配置。\n\n中文 · "
                        + Display(data.Preferences.Chinese) + "\n英文 · " + Display(data.Preferences.English) + "\n\n继续导入？")) return;
                    if (!EnsureConfig(false) || !EnsureConfig(true)) return;
                    FavoriteStore.Import(data);
                    RefreshTip();
                }
            });
        }

        public void OpenGitHub(IRibbonControl control)
        {
            Run(delegate
            {
                Process.Start(new ProcessStartInfo("https://github.com/TsuruHuang/FontDock") { UseShellExecute = true });
            });
        }

        public void RestoreSettings(IRibbonControl control)
        {
            Run(delegate
            {
                var answer = MessageBox.Show(Owner(), "要恢复哪一项的上次备份？\n\n是：收藏列表\n否：首选字体\n取消：保持原样",
                    ProductName, MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button3);
                if (answer == DialogResult.Cancel) return;
                bool pref = answer == DialogResult.No;
                bool available = FavoriteStore.CanRestore(pref);
                if (!Confirm((available ? "使用本地备份替换" : "暂无可用备份，重置为默认的") + (pref ? "首选字体？" : "收藏列表？"))) return;
                FavoriteStore.Recover(pref, available, false);
                RefreshTip();
            });
        }
    }
}
