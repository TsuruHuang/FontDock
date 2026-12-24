using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

namespace FontDock.Setup
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length == 0)
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (var window = new SetupWindow(DefaultDirectory())) Application.Run(window);
                return 0;
            }

            if (args[0] != "--quiet" || args.Length > 2)
            {
                Console.Error.WriteLine("Usage: FontDock-Setup.exe --quiet [install_directory]");
                return 2;
            }
            try
            {
                Console.WriteLine(Install(args.Length == 2 ? args[1] : DefaultDirectory()));
                return 0;
            }
            catch (Exception error)
            {
                Console.Error.WriteLine(error.Message);
                return 1;
            }
        }

        private static string DefaultDirectory()
        {
            string data = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            string legacy = Path.Combine(data, "FontDock", "App");
            string existing = Registry.GetValue(
                @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall\FontDock",
                "InstallLocation", null) as string;
            if (!string.IsNullOrEmpty(existing) && !string.Equals(existing, legacy, StringComparison.OrdinalIgnoreCase))
                return existing;
            if (Directory.Exists(@"D:\Tools")) return @"D:\Tools\FontDock";
            return existing ?? Path.Combine(data, "Programs", "FontDock");
        }

        public static string Install(string requestedDirectory)
        {
            if (!Regex.IsMatch(requestedDirectory, @"^[A-Za-z]:\\") || requestedDirectory.Contains("\""))
                throw new ArgumentException("请选择本地磁盘上的安装文件夹。");
            string target = Path.GetFullPath(requestedDirectory).TrimEnd('\\');
            string staging = Path.Combine(Path.GetTempPath(), "FontDockSetup-" + Guid.NewGuid().ToString("N"));
            string binaryFolder = Path.Combine(staging, "dist");
            string binary = Path.Combine(binaryFolder, "FontDock.dll");
            string install = Path.Combine(staging, "Install.ps1");
            string uninstall = Path.Combine(staging, "Uninstall.ps1");
            try
            {
                Directory.CreateDirectory(binaryFolder);
                Extract("FontDock.Setup.Payload.dll", binary);
                Extract("FontDock.Setup.Install.ps1", install);
                Extract("FontDock.Setup.Uninstall.ps1", uninstall);

                var powershell = new ProcessStartInfo
                {
                    FileName = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                    Arguments = "-NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File \"" + install
                        + "\" -InstallDirectory \"" + target + "\"",
                    WorkingDirectory = staging,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8
                };
                using (var process = Process.Start(powershell))
                {
                    Task<string> output = process.StandardOutput.ReadToEndAsync();
                    Task<string> errors = process.StandardError.ReadToEndAsync();
                    process.WaitForExit();
                    Task.WaitAll(output, errors);
                    if (process.ExitCode != 0)
                        throw new InvalidOperationException(errors.Result.Trim().Length > 0
                            ? errors.Result.Trim() : "安装失败（退出代码 " + process.ExitCode + "）。");
                    return output.Result.Trim();
                }
            }
            finally
            {
                File.Delete(binary);
                File.Delete(install);
                File.Delete(uninstall);
                if (Directory.Exists(binaryFolder)) Directory.Delete(binaryFolder);
                if (Directory.Exists(staging)) Directory.Delete(staging);
            }
        }

        private static void Extract(string resource, string destination)
        {
            using (Stream source = Assembly.GetExecutingAssembly().GetManifestResourceStream(resource))
            using (var file = new FileStream(destination, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                source.CopyTo(file);
        }
    }

    internal sealed class SetupWindow : Form
    {
        private readonly TextBox path = new TextBox();
        private readonly Button browse = new Button { Text = "浏览…", AutoSize = true };
        private readonly Button install = new Button { Text = "安装", AutoSize = true };
        private readonly Button close = new Button { Text = "关闭", AutoSize = true, DialogResult = DialogResult.Cancel };
        private readonly Label status = new Label { AutoSize = true, Dock = DockStyle.Fill };
        private bool installing;

        public SetupWindow(string defaultDirectory)
        {
            var version = Assembly.GetExecutingAssembly().GetName().Version;
            Text = "FontDock 字体坞 " + version.ToString(3) + " 安装";
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            ShowIcon = false;
            MaximizeBox = false;
            MinimizeBox = false;
            Font = SystemFonts.MessageBoxFont;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = CurrentAutoScaleDimensions;
            ClientSize = new Size(580, 178);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 4,
                Padding = new Padding(16) };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);

            var label = new Label { Text = "安装文件夹", AutoSize = true };
            layout.Controls.Add(label, 0, 0);
            layout.SetColumnSpan(label, 2);
            path.Text = defaultDirectory;
            path.Dock = DockStyle.Fill;
            path.AccessibleName = "安装文件夹";
            layout.Controls.Add(path, 0, 1);
            layout.Controls.Add(browse, 1, 1);
            browse.Click += Browse;

            status.Padding = new Padding(0, 6, 0, 0);
            status.Text = "为当前 Windows 用户安装到 Word、Excel 和 PowerPoint。";
            layout.Controls.Add(status, 0, 2);
            layout.SetColumnSpan(status, 2);
            var footer = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.RightToLeft };
            footer.Controls.AddRange(new Control[] { close, install });
            layout.Controls.Add(footer, 0, 3);
            layout.SetColumnSpan(footer, 2);
            CancelButton = close;
            AcceptButton = install;
            close.Click += delegate { Close(); };
            install.Click += Install;
        }

        private void Browse(object sender, EventArgs e)
        {
            using (var dialog = new FolderBrowserDialog { Description = "选择 FontDock 的安装文件夹" })
            {
                if (Directory.Exists(path.Text)) dialog.SelectedPath = path.Text;
                if (dialog.ShowDialog(this) == DialogResult.OK) path.Text = dialog.SelectedPath;
            }
        }

        private async void Install(object sender, EventArgs e)
        {
            installing = true;
            install.Enabled = browse.Enabled = path.Enabled = close.Enabled = false;
            status.Text = "正在安装…";
            string target = path.Text.Trim();
            try
            {
                await Task.Run(() => Program.Install(target));
                status.Text = "安装完成。启动 Office 后，在「开始」中使用「收藏」。";
            }
            catch (Exception error)
            {
                status.Text = "安装未完成。";
                MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                install.Enabled = browse.Enabled = path.Enabled = true;
            }
            finally
            {
                installing = false;
                close.Enabled = true;
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (installing) e.Cancel = true;
            base.OnFormClosing(e);
        }
    }
}
