using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace ReleaseNoteToolSetup
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm());
        }
    }

    internal sealed class SetupForm : Form
    {
        private const string PayloadResourceName = "ReleaseNoteTool.Setup.payload.zip";
        private const string AppExeName = "ReleaseNoteTool.exe";
        private const string UninstallKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ReleaseNoteTool";

        private readonly TextBox _txtDir = new TextBox();
        private readonly Button _btnBrowse = new Button();
        private readonly CheckBox _chkDesktop = new CheckBox();
        private readonly CheckBox _chkLaunch = new CheckBox();
        private readonly ProgressBar _progress = new ProgressBar();
        private readonly Label _lblStatus = new Label();
        private readonly Button _btnInstall = new Button();
        private readonly Button _btnExit = new Button();

        public SetupForm()
        {
            Text = "ReleaseNote 工具 安装程序 v" + BuildInfo.Version;
            Font = new Font("Microsoft YaHei UI", 9F);
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(640, 420);
            MinimumSize = new Size(560, 380);

            BuildUi();
        }

        private void BuildUi()
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 8;
            root.Padding = new Padding(18, 16, 18, 14);
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(root);

            Label header = new Label();
            header.Text = "ReleaseNote 工具 v" + BuildInfo.Version;
            header.AutoSize = true;
            header.Font = new Font(Font.FontFamily, 15F, FontStyle.Bold);
            header.ForeColor = Color.FromArgb(0, 70, 130);
            header.Margin = new Padding(0, 0, 0, 4);
            root.Controls.Add(header, 0, 0);

            Label subtitle = new Label();
            subtitle.Text = "GoogleSheet 下载 → Release Notes Excel 解析 → 预览 → 上传 iOS App Store Connect";
            subtitle.AutoSize = true;
            subtitle.ForeColor = Color.DimGray;
            subtitle.Margin = new Padding(0, 0, 0, 14);
            root.Controls.Add(subtitle, 0, 1);

            Label pathLabel = new Label();
            pathLabel.Text = "安装位置：";
            pathLabel.AutoSize = true;
            pathLabel.Margin = new Padding(0, 4, 0, 4);
            root.Controls.Add(pathLabel, 0, 2);

            TableLayoutPanel pathRow = new TableLayoutPanel();
            pathRow.Dock = DockStyle.Fill;
            pathRow.AutoSize = true;
            pathRow.ColumnCount = 2;
            pathRow.RowCount = 1;
            pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            pathRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            pathRow.Margin = new Padding(0, 0, 0, 10);
            root.Controls.Add(pathRow, 0, 3);

            _txtDir.Dock = DockStyle.Fill;
            _txtDir.Text = GetDefaultInstallDir();
            _txtDir.Margin = new Padding(0, 3, 8, 3);
            pathRow.Controls.Add(_txtDir, 0, 0);

            _btnBrowse.Text = "浏览...";
            _btnBrowse.AutoSize = true;
            _btnBrowse.Margin = new Padding(0, 1, 0, 1);
            _btnBrowse.Click += BtnBrowse_Click;
            pathRow.Controls.Add(_btnBrowse, 1, 0);

            FlowLayoutPanel options = new FlowLayoutPanel();
            options.Dock = DockStyle.Fill;
            options.AutoSize = true;
            options.FlowDirection = FlowDirection.TopDown;
            options.WrapContents = false;
            options.Margin = new Padding(0, 0, 0, 8);
            root.Controls.Add(options, 0, 4);

            _chkDesktop.Text = "创建桌面快捷方式";
            _chkDesktop.AutoSize = true;
            _chkDesktop.Checked = true;
            _chkDesktop.Margin = new Padding(0, 2, 0, 4);
            options.Controls.Add(_chkDesktop);

            _chkLaunch.Text = "安装完成后启动 ReleaseNote 工具";
            _chkLaunch.AutoSize = true;
            _chkLaunch.Checked = true;
            _chkLaunch.Margin = new Padding(0, 2, 0, 2);
            options.Controls.Add(_chkLaunch);

            Label info = new Label();
            info.Text = "安装到当前用户目录，无需管理员权限。\r\n" +
                        "开始菜单将创建“ReleaseNote 工具”快捷方式，并在“应用和功能”中注册卸载入口。\r\n" +
                        "账号、GoogleSheet、iOS 文案等配置保存在 %APPDATA%\\ReleaseNoteTool，卸载时不会删除该目录。";
            info.AutoSize = true;
            info.MaximumSize = new Size(590, 0);
            info.ForeColor = Color.DimGray;
            info.Margin = new Padding(0, 4, 0, 10);
            root.Controls.Add(info, 0, 5);

            _progress.Dock = DockStyle.Fill;
            _progress.Height = 18;
            _progress.Minimum = 0;
            _progress.Maximum = 100;
            _progress.Style = ProgressBarStyle.Continuous;
            _progress.Margin = new Padding(0, 0, 0, 6);
            root.Controls.Add(_progress, 0, 6);

            _lblStatus.Text = "准备就绪";
            _lblStatus.AutoSize = true;
            _lblStatus.ForeColor = Color.DimGray;
            _lblStatus.Margin = new Padding(0, 0, 0, 10);
            root.Controls.Add(_lblStatus, 0, 6);
            // 状态标签放到进度条下方单独一行：重新整理为 9 行布局
            root.RowCount = 9;
            root.RowStyles.Clear();
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.SetRow(_progress, 6);
            root.SetRow(_lblStatus, 7);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Fill;
            buttons.AutoSize = true;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.WrapContents = false;
            buttons.Margin = new Padding(0, 4, 0, 0);
            root.Controls.Add(buttons, 0, 8);

            _btnInstall.Text = "开始安装";
            _btnInstall.Size = new Size(100, 32);
            _btnInstall.Margin = new Padding(8, 0, 0, 0);
            _btnInstall.Click += BtnInstall_Click;
            buttons.Controls.Add(_btnInstall);

            _btnExit.Text = "退出";
            _btnExit.Size = new Size(86, 32);
            _btnExit.DialogResult = DialogResult.Cancel;
            _btnExit.Click += BtnExit_Click;
            buttons.Controls.Add(_btnExit);

            AcceptButton = _btnInstall;
            CancelButton = _btnExit;
        }

        private static string GetDefaultInstallDir()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "Programs",
                "ReleaseNoteTool");
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择 ReleaseNote 工具安装目录";
                dlg.ShowNewFolderButton = true;
                string current = _txtDir.Text.Trim();
                if (current.Length > 0 && Directory.Exists(current))
                    dlg.SelectedPath = current;
                if (dlg.ShowDialog(this) == DialogResult.OK)
                    _txtDir.Text = dlg.SelectedPath;
            }
        }

        private void BtnExit_Click(object sender, EventArgs e)
        {
            Close();
        }

        private void BtnInstall_Click(object sender, EventArgs e)
        {
            string dir = _txtDir.Text.Trim();
            if (dir.Length == 0)
            {
                ShowError("请填写安装目录。");
                return;
            }
            try
            {
                dir = Path.GetFullPath(dir);
            }
            catch (Exception ex)
            {
                ShowError("安装目录无效: " + ex.Message);
                return;
            }
            string root = Path.GetPathRoot(dir);
            if (!string.IsNullOrEmpty(root) &&
                string.Equals(dir.TrimEnd('\\'), root.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase))
            {
                ShowError("请不要直接安装到磁盘根目录，请选择子目录。");
                return;
            }

            SetBusy(true);
            SetStatus("正在安装...");
            Application.DoEvents();
            try
            {
                string exePath = Install(dir);
                SetStatus("安装完成");
                _progress.Value = 100;
                Application.DoEvents();
                if (_chkLaunch.Checked)
                    Launch(exePath, dir);
                MessageBox.Show(this,
                    "安装完成！\r\n\r\n安装目录: " + dir +
                    "\r\n\r\n已创建开始菜单快捷方式" + (_chkDesktop.Checked ? "和桌面快捷方式" : "") +
                    "，可在 Windows“应用和功能”中卸载。",
                    "安装完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Close();
            }
            catch (Exception ex)
            {
                SetBusy(false);
                SetStatus("安装失败", true);
                ShowError("安装失败:\r\n" + ex.Message);
            }
        }

        private void SetBusy(bool busy)
        {
            _txtDir.Enabled = !busy;
            _btnBrowse.Enabled = !busy;
            _chkDesktop.Enabled = !busy;
            _chkLaunch.Enabled = !busy;
            _btnInstall.Enabled = !busy;
            _btnExit.Enabled = !busy;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
        }

        private void SetStatus(string text, bool error = false)
        {
            _lblStatus.Text = text;
            _lblStatus.ForeColor = error ? Color.Firebrick : Color.DimGray;
        }

        private void ShowError(string message)
        {
            MessageBox.Show(this, message, "ReleaseNote 工具 安装程序", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        private string Install(string dir)
        {
            string dirFull = Path.GetFullPath(dir).TrimEnd('\\');
            string dirPrefix = dirFull + Path.DirectorySeparatorChar;
            string exePath = Path.Combine(dirFull, AppExeName);

            if (File.Exists(exePath) && !CanWriteExclusive(exePath))
                throw new IOException("检测到 ReleaseNoteTool 正在运行，请先关闭正在运行的程序后再安装。");

            Directory.CreateDirectory(dirFull);

            string tempZip = Path.Combine(Path.GetTempPath(), "ReleaseNoteTool-Setup-" + Guid.NewGuid().ToString("N") + ".zip");
            try
            {
                SetStatus("正在读取安装包...");
                Application.DoEvents();
                using (Stream res = Assembly.GetExecutingAssembly().GetManifestResourceStream(PayloadResourceName))
                {
                    if (res == null)
                        throw new InvalidOperationException("安装包损坏：缺少程序文件资源。");
                    using (FileStream fs = File.Create(tempZip))
                    {
                        res.CopyTo(fs);
                    }
                }

                SetStatus("正在释放程序文件...");
                Application.DoEvents();
                long total = 0;
                using (ZipArchive archive = ZipFile.OpenRead(tempZip))
                {
                    foreach (ZipArchiveEntry entry in archive.Entries)
                        total += entry.Length;

                    long done = 0;
                    foreach (ZipArchiveEntry entry in archive.Entries)
                    {
                        string rel = entry.FullName.Replace('/', Path.DirectorySeparatorChar);
                        if (rel.Length == 0) continue;
                        string dest = Path.GetFullPath(Path.Combine(dirFull, rel));
                        if (!dest.StartsWith(dirPrefix, StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(dest, dirFull, StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("安装包包含非法路径: " + entry.FullName);
                        if (string.IsNullOrEmpty(entry.Name))
                        {
                            Directory.CreateDirectory(dest);
                            continue;
                        }
                        Directory.CreateDirectory(Path.GetDirectoryName(dest));
                        try
                        {
                            entry.ExtractToFile(dest, true);
                        }
                        catch (Exception ex)
                        {
                            if (ex is IOException || ex is UnauthorizedAccessException)
                                throw new IOException("无法写入 " + dest +
                                    "，请确认 ReleaseNoteTool 未在运行，且当前用户对安装目录有写入权限。", ex);
                            throw;
                        }
                        done += entry.Length;
                        if (total > 0)
                            _progress.Value = (int)Math.Min(100, done * 100 / total);
                        if ((done & 0xFFFFF) < entry.Length)
                        {
                            SetStatus("正在释放: " + entry.Name);
                            Application.DoEvents();
                        }
                    }
                }
            }
            finally
            {
                try { File.Delete(tempZip); } catch { }
            }

            if (!File.Exists(exePath))
                throw new InvalidOperationException("安装包中没有找到 " + AppExeName);

            SetStatus("正在创建快捷方式...");
            Application.DoEvents();

            string startMenuDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Programs), "ReleaseNoteTool");
            Directory.CreateDirectory(startMenuDir);
            string startLnk = Path.Combine(startMenuDir, "ReleaseNote 工具.lnk");
            CreateShortcut(startLnk, exePath, dirFull, "ReleaseNote 工具");

            string desktopLnk = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), "ReleaseNote 工具.lnk");
            if (_chkDesktop.Checked)
                CreateShortcut(desktopLnk, exePath, dirFull, "ReleaseNote 工具");

            SetStatus("正在写入卸载信息...");
            Application.DoEvents();
            string uninstallScript = Path.Combine(dirFull, "uninstall.ps1");
            File.WriteAllText(uninstallScript, BuildUninstallScript(dirFull, startMenuDir, startLnk, desktopLnk), new UTF8Encoding(true));

            string powershell = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.System),
                @"WindowsPowerShell\v1.0\powershell.exe");
            string uninstallCommand = "\"" + powershell + "\" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + uninstallScript + "\"";
            long sizeKb = DirectorySize(dirFull) / 1024;
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(UninstallKeyPath))
            {
                key.SetValue("DisplayName", "ReleaseNote 工具");
                key.SetValue("DisplayVersion", BuildInfo.Version);
                key.SetValue("Publisher", "ReleaseNoteTool");
                key.SetValue("InstallLocation", dirFull);
                key.SetValue("DisplayIcon", exePath + ",0");
                key.SetValue("UninstallString", uninstallCommand);
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                key.SetValue("EstimatedSize", (int)Math.Max(1, Math.Min(int.MaxValue, sizeKb)), RegistryValueKind.DWord);
            }

            return exePath;
        }

        private static bool CanWriteExclusive(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                }
                return true;
            }
            catch (IOException)
            {
                return false;
            }
            catch (UnauthorizedAccessException)
            {
                return true;
            }
            catch (Exception)
            {
                return true;
            }
        }

        private static long DirectorySize(string dir)
        {
            long total = 0;
            try
            {
                string[] files = Directory.GetFiles(dir, "*", SearchOption.AllDirectories);
                for (int i = 0; i < files.Length; i++)
                {
                    try { total += new FileInfo(files[i]).Length; } catch { }
                }
            }
            catch { }
            return total;
        }

        private static void CreateShortcut(string lnkPath, string targetPath, string workingDir, string description)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null)
                throw new InvalidOperationException("无法创建快捷方式：WScript.Shell 不可用。");
            dynamic shell = Activator.CreateInstance(shellType);
            dynamic shortcut = shell.CreateShortcut(lnkPath);
            shortcut.TargetPath = targetPath;
            shortcut.WorkingDirectory = workingDir;
            shortcut.Description = description;
            shortcut.IconLocation = targetPath + ",0";
            shortcut.Save();
        }

        private static string Q(string s)
        {
            return (s ?? "").Replace("'", "''");
        }

        private static string BuildUninstallScript(string installDir, string startMenuDir, string startLnk, string desktopLnk)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("$ErrorActionPreference = 'SilentlyContinue'");
            sb.AppendLine("Add-Type -AssemblyName System.Windows.Forms");
            sb.AppendLine("$installDir = '" + Q(installDir) + "'");
            sb.AppendLine("$startMenuDir = '" + Q(startMenuDir) + "'");
            sb.AppendLine("$startLnk = '" + Q(startLnk) + "'");
            sb.AppendLine("$desktopLnk = '" + Q(desktopLnk) + "'");
            sb.AppendLine("$self = $PSCommandPath");
            sb.AppendLine("$tmp = Join-Path $env:TEMP 'ReleaseNoteTool-uninstall.ps1'");
            sb.AppendLine("if ($self -ne $tmp) {");
            sb.AppendLine("  $answer = [System.Windows.Forms.MessageBox]::Show(\"确定要卸载 ReleaseNote 工具吗？`n`n安装目录: $installDir\", '卸载 ReleaseNote 工具', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)");
            sb.AppendLine("  if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { exit 0 }");
            sb.AppendLine("  Copy-Item -LiteralPath $self -Destination $tmp -Force");
            sb.AppendLine("  Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-WindowStyle','Hidden','-File', $tmp) -WindowStyle Hidden");
            sb.AppendLine("  exit 0");
            sb.AppendLine("}");
            sb.AppendLine("Start-Sleep -Milliseconds 500");
            sb.AppendLine("Get-Process -Name 'ReleaseNoteTool' -ErrorAction SilentlyContinue | ForEach-Object { try { if ($_.Path -and $_.Path.StartsWith($installDir, [System.StringComparison]::OrdinalIgnoreCase)) { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue } } catch {} }");
            sb.AppendLine("Start-Sleep -Milliseconds 500");
            sb.AppendLine("Remove-Item -LiteralPath $desktopLnk -Force -ErrorAction SilentlyContinue");
            sb.AppendLine("Remove-Item -LiteralPath $startLnk -Force -ErrorAction SilentlyContinue");
            sb.AppendLine("if ((Test-Path -LiteralPath $startMenuDir) -and -not (Get-ChildItem -LiteralPath $startMenuDir -Force)) { Remove-Item -LiteralPath $startMenuDir -Force -ErrorAction SilentlyContinue }");
            sb.AppendLine("Remove-Item -Path 'HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\ReleaseNoteTool' -Recurse -Force -ErrorAction SilentlyContinue");
            sb.AppendLine("for ($i = 0; $i -lt 20; $i++) { try { Remove-Item -LiteralPath $installDir -Recurse -Force -ErrorAction Stop; break } catch { Start-Sleep -Milliseconds 250 } }");
            sb.AppendLine("Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue");
            sb.AppendLine("[System.Windows.Forms.MessageBox]::Show('ReleaseNote 工具已卸载。', '卸载完成', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information)");
            return sb.ToString();
        }

        private static void Launch(string exePath, string workingDir)
        {
            ProcessStartInfo psi = new ProcessStartInfo(exePath);
            psi.WorkingDirectory = workingDir;
            psi.UseShellExecute = true;
            Process.Start(psi);
        }
    }
}