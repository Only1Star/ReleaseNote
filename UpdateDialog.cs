using System.Diagnostics;

namespace ReleaseNoteTool;

/// <summary>
/// 发现新版本时的提示弹窗。可通过右上角关闭按钮、Esc 或“稍后”关闭。
/// 返回 DialogResult.OK 表示立即更新；SkipThisVersion 为 true 表示跳过此版本。
/// </summary>
public class UpdateDialog : Form
{
    public bool SkipThisVersion { get; private set; }

    public UpdateDialog(UpdateInfo info)
    {
        Text = "发现新版本";
        Font = new Font("Microsoft YaHei UI", 9F);
        AutoScaleMode = AutoScaleMode.Dpi;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.CenterParent;
        ClientSize = new Size(640, 440);
        MinimumSize = new Size(520, 360);
        ControlBox = true;

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Padding = new Padding(16),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(root);

        var header = new Label
        {
            Text = $"发现新版本 v{info.VersionText}（当前版本 v{UpdateService.CurrentVersionText}）",
            AutoSize = true,
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(0, 70, 130),
            Margin = new Padding(0, 0, 0, 10),
        };
        root.Controls.Add(header, 0, 0);

        var notesTitle = new Label
        {
            Text = "更新说明：",
            AutoSize = true,
            Margin = new Padding(0, 0, 0, 4),
        };
        root.Controls.Add(notesTitle, 0, 1);

        var txtNotes = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            MaxLength = 0,
            ScrollBars = ScrollBars.Vertical,
            WordWrap = true,
            TabStop = false,
            BackColor = SystemColors.Window,
            Text = string.IsNullOrWhiteSpace(info.Notes) ? "（无更新说明）" : ToCrLf(info.Notes),
            Margin = new Padding(0, 0, 0, 8),
        };
        root.Controls.Add(txtNotes, 0, 2);

        var bottom = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 8, 0, 0),
        };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        root.Controls.Add(bottom, 0, 3);

        var linkTarget = !string.IsNullOrWhiteSpace(info.RepositoryUrl)
            ? info.RepositoryUrl
            : (string.IsNullOrWhiteSpace(info.ReleasePageUrl) ? info.Url : info.ReleasePageUrl);
        var link = new LinkLabel
        {
            Text = !string.IsNullOrWhiteSpace(info.RepositoryUrl)
                ? "Git 地址: " + linkTarget
                : (IsHttpUrl(linkTarget)
                    ? (string.IsNullOrWhiteSpace(info.ReleasePageUrl) ? "下载地址: " + linkTarget : "Release 页面: " + linkTarget)
                    : "更新包: " + linkTarget),
            AutoSize = false,
            Dock = DockStyle.Fill,
            AutoEllipsis = true,
            TabStop = false,
            TextAlign = ContentAlignment.MiddleLeft,
            Margin = new Padding(0, 0, 8, 0),
        };
        link.LinkClicked += (_, _) => OpenDownloadLocation(linkTarget);
        bottom.Controls.Add(link, 0, 0);

        var buttons = new FlowLayoutPanel
        {
            AutoSize = true,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            Margin = new Padding(0),
        };
        bottom.Controls.Add(buttons, 1, 0);

        var btnSkip = new Button { Text = "跳过此版本", AutoSize = true };
        btnSkip.Click += (_, _) =>
        {
            SkipThisVersion = true;
            DialogResult = DialogResult.Retry;
            Close();
        };
        buttons.Controls.Add(btnSkip);

        var btnLater = new Button { Text = "稍后", AutoSize = true };
        btnLater.Click += (_, _) =>
        {
            DialogResult = DialogResult.Cancel;
            Close();
        };
        buttons.Controls.Add(btnLater);

        var btnUpdate = new Button { Text = "立即更新", AutoSize = true };
        btnUpdate.Click += (_, _) =>
        {
            DialogResult = DialogResult.OK;
            Close();
        };
        buttons.Controls.Add(btnUpdate);

        CancelButton = btnLater;
        // 不设置 AcceptButton，避免按 Enter 误触“立即更新”
        Shown += (_, _) =>
        {
            txtNotes.Select(0, 0);
            btnLater.Focus();
        };
    }

    private static bool IsHttpUrl(string s)
        => s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
           s.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

    private void OpenDownloadLocation(string url)
    {
        try
        {
            if (IsHttpUrl(url))
            {
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
            }
            else if (File.Exists(url))
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{url}\"") { UseShellExecute = true });
            }
        }
        catch { /* 忽略打开失败 */ }
    }

    private static string ToCrLf(string? text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        return text.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "\r\n");
    }
}