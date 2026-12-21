using System.Text.Json;

namespace ReleaseNoteTool;

public class PlanRow
{
    public string Locale { get; set; } = "";
    public string Language { get; set; } = "";
    public string Status { get; set; } = "";
    public string PromotionalText { get; set; } = "";
    public string Description { get; set; } = "";
    public string WhatsNew { get; set; } = "";
    public string? LocalizationId { get; set; }
    public bool Valid { get; set; }
}

public class MainForm : Form
{
    private readonly string _settingsPath = AppPaths.SettingsPath;
    private readonly string _defaultDataPath = AppPaths.DefaultXlsxPath;
    private bool _settingsLoadFailed;

    // 顶部
    private readonly TextBox _txtVersion = new();
    private readonly Button _btnDownload = new();
    private readonly Button _btnLocalFile = new();
    private readonly Button _btnCheckUpdate = new();
    private readonly Label _lblStatus = new();
    private readonly ProgressBar _progress = new();

    // 配置页签
    private readonly TextBox _txtSheetId = new();
    private readonly TextBox _txtGoogleEmail = new();
    private readonly TextBox _txtGooglePrivateKey = new();
    private readonly TextBox _txtGoogleClientId = new();
    private readonly TextBox _txtGoogleClientSecret = new();
    private readonly TextBox _txtGoogleRefreshToken = new();
    private readonly Button _btnImportGoogleJson = new();
    private readonly Label _lblGoogleAuthStatus = new();
    private readonly Button _btnImportIosConfig = new();
    private readonly Button _btnSaveSettings = new();
    private readonly Label _lblIosConfigStatus = new();
    private readonly Label _lblSettingsPath = new();

    // 软件更新页签内容
    private readonly CheckBox _chkAutoUpdate = new();
    private readonly TextBox _txtUpdateUrl = new();
    private readonly Button _btnConfigCheckUpdate = new();
    private readonly Label _lblCurrentVersion = new();
    private readonly Label _lblUpdateStatus = new();

    // 标签页
    private readonly TabControl _tabs = new();
    private readonly TextBox _txtPreview = new();
    private readonly Button _btnCopyPreview = new();

    private readonly DataGridView _dgvLocales = new();
    
    private readonly TextBox _txtIssuerId = new();
    private readonly TextBox _txtKeyId = new();
    private readonly TextBox _txtKeyPath = new();
    private readonly Button _btnBrowseKey = new();
    private readonly TextBox _txtAppId = new();
    private readonly TextBox _txtBundleId = new();
    private readonly TextBox _txtVersionId = new();
    private readonly TextBox _txtScriptVersionId = new();
    private readonly Button _btnGetVersionData = new();
    private bool _syncingVersionId;
    private readonly CheckBox _chkUpdateAll = new();
    private readonly Button _btnQuery = new();
    private readonly Button _btnUpload = new();
    private readonly Label _lblUploadInfo = new();

    private readonly Button _btnToggleHelp = new();
    private readonly Label _lblHelp = new();
    private readonly TextBox _txtVersionData = new();
    private readonly Button _btnGenerateScript = new();
    private readonly TextBox _txtScript = new();
    private readonly Button _btnCopyScript = new();

    private readonly TextBox _txtLog = new();

    // 状态
    private IosConfig _iosConfig = new();
    private ParsedReleaseNotes? _notes;
    private Dictionary<string, string> _localeNotes = new();
    private AppStoreVersionInfo? _currentVersion;
    private List<PlanRow> _plan = new();
    private readonly Dictionary<string, LocaleTexts> _edits = new();
    private string _skippedUpdateVersion = "";
    private bool _busy;
    private bool _autoUpdateChecked;

    public MainForm()
    {
        Text = $"ReleaseNote 工具 v{UpdateService.CurrentVersionText}  (GoogleSheet → 解析 Excel → 上传 App Store)";
        Width = 1200;
        Height = 820;
        MinimumSize = new Size(980, 680);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Microsoft YaHei UI", 9F);
        AutoScaleMode = AutoScaleMode.Dpi;

        BuildUi();
        _txtVersionId.TextChanged += (_, _) => SyncVersionId(_txtVersionId, _txtScriptVersionId);
        LoadSettingsToUi();
        FormClosing += (_, _) =>
        {
            // 若 settings.json 读取/解密失败（例如从其他用户或电脑复制而来），关闭时不要用空界面覆盖原文件
            if (!_settingsLoadFailed) SaveSettingsFromUi();
        };
    }

    // ===================== UI 构建 =====================

    private void BuildUi()
    {
        var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(8) };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(root);

        // --- 顶部：版本号与操作 ---
        var top = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4, RowCount = 3 };
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        top.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        root.Controls.Add(top, 0, 0);

        // 行 0：版本号 + 操作
        top.Controls.Add(new Label { Text = "版本号", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 8, 8, 4) }, 0, 0);
        _txtVersion.Dock = DockStyle.Fill;
        _txtVersion.PlaceholderText = "例如 1.27";
        _txtVersion.TextChanged += (_, _) => { if (!_busy) _lblUploadInfo.Text = ""; };
        top.Controls.Add(_txtVersion, 1, 0);

        var actionPanel = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false, Margin = new Padding(0) };
        _btnDownload.Text = "下载 GoogleSheet 并解析";
        _btnDownload.AutoSize = true;
        _btnDownload.Click += BtnDownload_Click;
        _btnLocalFile.Text = "解析本地 Excel...";
        _btnLocalFile.AutoSize = true;
        _btnLocalFile.Click += BtnLocalFile_Click;
        _btnCheckUpdate.Text = "检查更新";
        _btnCheckUpdate.AutoSize = true;
        _btnCheckUpdate.Click += BtnCheckUpdate_Click;
        actionPanel.Controls.Add(_btnDownload);
        actionPanel.Controls.Add(_btnLocalFile);
        actionPanel.Controls.Add(_btnCheckUpdate);
        top.Controls.Add(actionPanel, 2, 0);
        top.SetColumnSpan(actionPanel, 2);

        // 行 1：状态
        top.Controls.Add(new Label { Text = "状态", AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 4, 8, 4) }, 0, 1);
        _lblStatus.AutoSize = true;
        _lblStatus.Anchor = AnchorStyles.Left;
        _lblStatus.Text = "就绪";
        top.Controls.Add(_lblStatus, 1, 1);
        top.SetColumnSpan(_lblStatus, 3);

        // 行 2：进度条
        _progress.Dock = DockStyle.Fill;
        _progress.Height = 6;
        _progress.Style = ProgressBarStyle.Marquee;
        _progress.MarqueeAnimationSpeed = 0;
        _progress.Visible = false;
        top.Controls.Add(_progress, 1, 2);
        top.SetColumnSpan(_progress, 3);

        // --- 标签页 ---
        _tabs.Dock = DockStyle.Fill;
        _tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
        _tabs.SizeMode = TabSizeMode.Normal;
        _tabs.Padding = new Point(12, 4);
        _tabs.DrawItem += Tabs_DrawItem;
        _tabs.SelectedIndexChanged += (_, _) => _tabs.Invalidate();
        root.Controls.Add(_tabs, 0, 1);

        BuildConfigTab();
        BuildPreviewTab();
        BuildIosPreviewTab();
        BuildUploadTab();
        BuildScriptTab();
        BuildLogTab();

        // 底部说明
        var footer = new Label
        {
            AutoSize = false,
            Dock = DockStyle.Fill,
            Height = 40,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.DimGray,
            Text = $"账号、GoogleSheet、iOS 文案等配置请在“配置”页签输入，自动保存到 {AppPaths.SettingsPath}。" +
                   "iOS 上传使用 App Store Connect API Key（Issuer ID / Key ID / .p8），无需 API Key 时可用“生成浏览器脚本”备用方案。",
            Margin = new Padding(0, 6, 0, 0),
        };
        root.Controls.Add(footer, 0, 2);
    }

    private void Tabs_DrawItem(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0 || e.Index >= _tabs.TabPages.Count) return;
        var tab = _tabs.TabPages[e.Index];
        var rect = e.Bounds;
        bool selected = _tabs.SelectedIndex == e.Index;

        // 选中页签浅蓝色高亮，未选中为浅灰色
        var backColor = selected ? Color.FromArgb(204, 228, 247) : Color.FromArgb(240, 240, 240);
        var foreColor = selected ? Color.FromArgb(0, 70, 130) : Color.FromArgb(40, 40, 40);
        var borderColor = selected ? Color.FromArgb(100, 160, 210) : Color.FromArgb(190, 190, 190);

        using (var backBrush = new SolidBrush(backColor))
            e.Graphics.FillRectangle(backBrush, rect);
        using (var borderPen = new Pen(borderColor))
            e.Graphics.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width - 1, rect.Height - 1);

        TextRenderer.DrawText(e.Graphics, tab.Text, tab.Font, rect, foreColor,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    }

    private void BuildConfigTab()
    {
        var page = new TabPage("配置") { Padding = new Padding(10), AutoScroll = true };
        var layout = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        page.Controls.Add(layout);
        int row = 0;
        int NextRow()
        {
            layout.RowCount = row + 1;
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            return row++;
        }
        void AddFullRow(Control c, int marginTop = 0)
        {
            c.Margin = new Padding(0, marginTop, 0, 4);
            layout.Controls.Add(c, 0, NextRow());
            layout.SetColumnSpan(c, 3);
        }
        void AddSection(string text)
        {
            var lbl = new Label
            {
                Text = text,
                AutoSize = true,
                Font = new Font(Font, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 70, 130),
                Margin = new Padding(0, 10, 0, 4),
            };
            AddFullRow(lbl);
        }
        void AddField(string label, Control input, Control? button = null)
        {
            int r = NextRow();
            layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 8, 10, 6) }, 0, r);
            input.Dock = DockStyle.Fill;
            input.Margin = new Padding(0, 4, 8, 4);
            layout.Controls.Add(input, 1, r);
            if (button != null)
            {
                button.AutoSize = true;
                button.Margin = new Padding(0, 3, 0, 3);
                layout.Controls.Add(button, 2, r);
            }
        }

        AddSection("GoogleSheet / Google 账号凭据（用于下载 GoogleSheet）");
        _txtSheetId.PlaceholderText = "GoogleSheet ID，或直接粘贴 https://docs.google.com/spreadsheets/d/.../edit 链接";
        AddField("GoogleSheet ID / 链接", _txtSheetId);

        var googleImportBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        _btnImportGoogleJson.Text = "从 Google 凭据 JSON 导入...";
        _btnImportGoogleJson.AutoSize = true;
        _btnImportGoogleJson.Click += BtnImportGoogleJson_Click;
        _lblGoogleAuthStatus.AutoSize = true;
        _lblGoogleAuthStatus.Margin = new Padding(10, 7, 0, 0);
        googleImportBar.Controls.Add(_btnImportGoogleJson);
        googleImportBar.Controls.Add(_lblGoogleAuthStatus);
        AddFullRow(googleImportBar);

        AddFullRow(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(1100, 0),
            ForeColor = Color.DimGray,
            Text = "导入支持两种 JSON：服务账号 (service_account：client_email + private_key) 或 OAuth 用户凭据 (authorized_user：client_id + client_secret + refresh_token)。" +
                   "导入其中一种会自动清空另一种字段；两种都手动填写且完整时优先使用 OAuth 用户凭据。",
        });

        AddFullRow(new Label
        {
            AutoSize = true,
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(0, 70, 130),
            Margin = new Padding(0, 8, 0, 2),
            Text = "方式一：服务账号 (service_account)",
        });
        _txtGoogleEmail.PlaceholderText = "xxx@xxx.iam.gserviceaccount.com";
        AddField("服务账号邮箱 (client_email)", _txtGoogleEmail);

        _txtGooglePrivateKey.Multiline = true;
        _txtGooglePrivateKey.MaxLength = 0;
        _txtGooglePrivateKey.ScrollBars = ScrollBars.Both;
        _txtGooglePrivateKey.WordWrap = false;
        _txtGooglePrivateKey.Height = 150;
        _txtGooglePrivateKey.AcceptsReturn = true;
        _txtGooglePrivateKey.Font = new Font("Consolas", 9F);
        _txtGooglePrivateKey.PlaceholderText = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----";
        AddField("服务账号私钥 (private_key)", _txtGooglePrivateKey);

        AddFullRow(new Label
        {
            AutoSize = true,
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(0, 70, 130),
            Margin = new Padding(0, 10, 0, 2),
            Text = "方式二：OAuth 用户凭据 (authorized_user，与方式二选一)",
        });
        _txtGoogleClientId.PlaceholderText = "xxxxx.apps.googleusercontent.com";
        _txtGoogleClientSecret.PlaceholderText = "GOCSPX-...";
        _txtGoogleRefreshToken.PlaceholderText = "1//...";
        AddField("OAuth client_id", _txtGoogleClientId);
        AddField("OAuth client_secret", _txtGoogleClientSecret);
        AddField("OAuth refresh_token", _txtGoogleRefreshToken);

        EventHandler googleCredTextChanged = (_, _) => UpdateGoogleAuthUiStatus();
        _txtGoogleEmail.TextChanged += googleCredTextChanged;
        _txtGooglePrivateKey.TextChanged += googleCredTextChanged;
        _txtGoogleClientId.TextChanged += googleCredTextChanged;
        _txtGoogleClientSecret.TextChanged += googleCredTextChanged;
        _txtGoogleRefreshToken.TextChanged += googleCredTextChanged;

        AddFullRow(new Label
        {
            AutoSize = true,
            ForeColor = Color.DimGray,
            Text = $"固定地址（无需填写）：token_uri = {GoogleFixed.TokenUri}（服务账号 JWT 与 authorized_user refresh_token 均使用此固定地址）；Drive 导出 API = {GoogleFixed.DriveExportApiBase}/{{fileId}}/export",
        }, 2);

        AddSection("iOS 文案配置（Promotional Text / Description / 语言映射）");
        var iosBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        _btnImportIosConfig.Text = "导入 ReleaseNoteConfig.json...";
        _btnImportIosConfig.AutoSize = true;
        _btnImportIosConfig.Click += BtnImportIosConfig_Click;
        _lblIosConfigStatus.AutoSize = true;
        _lblIosConfigStatus.Margin = new Padding(10, 7, 0, 0);
        iosBar.Controls.Add(_btnImportIosConfig);
        iosBar.Controls.Add(_lblIosConfigStatus);
        AddFullRow(iosBar);

        AddFullRow(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(1100, 0),
            ForeColor = Color.DimGray,
            Text = "从 wmtools 导出的 ReleaseNoteConfig.json 导入 iosConfig（localNamesIpt / titlesIpt / descriptionsIpt / help）。" +
                   "未导入时仍可下载并解析 GoogleSheet，但“查询版本信息 / 上传 iOS / 生成浏览器脚本”需要这些文案配置。",
        });

        AddSection("软件更新");
        _chkAutoUpdate.Text = "启动时自动检查更新（发现新版本时弹出提示，弹窗可关闭）";
        _chkAutoUpdate.AutoSize = true;
        _chkAutoUpdate.Checked = true;
        AddFullRow(_chkAutoUpdate);

        _txtUpdateUrl.PlaceholderText = "更新清单 JSON 地址，例如 https://example.com/ReleaseNoteTool-update.json 或 \\\\server\\share\\update.json";
        _btnConfigCheckUpdate.Text = "检查更新";
        _btnConfigCheckUpdate.AutoSize = true;
        _btnConfigCheckUpdate.Click += BtnCheckUpdate_Click;
        AddField("更新清单 URL / 路径", _txtUpdateUrl, _btnConfigCheckUpdate);

        _lblCurrentVersion.AutoSize = true;
        _lblCurrentVersion.ForeColor = Color.DimGray;
        _lblCurrentVersion.Text = $"当前版本：v{UpdateService.CurrentVersionText}";
        AddFullRow(_lblCurrentVersion);

        _lblUpdateStatus.AutoSize = true;
        _lblUpdateStatus.ForeColor = Color.DimGray;
        _lblUpdateStatus.Text = "尚未检查更新";
        AddFullRow(_lblUpdateStatus);

        AddFullRow(new Label
        {
            AutoSize = true,
            MaximumSize = new Size(1100, 0),
            ForeColor = Color.DimGray,
            Text = "更新清单 JSON 格式：{\"version\":\"1.0.1\",\"url\":\"ReleaseNoteTool-1.0.1.zip\",\"notes\":\"更新说明\",\"sha256\":\"可选\"}。" +
                   "url 可为 zip（包含 ReleaseNoteTool.exe 及同目录 dll 等文件）或单个 exe；相对路径相对于清单地址解析，支持 http/https、本地路径和 UNC 共享路径。" +
                   "点击“检查更新”或顶部“检查更新”可主动检查；发现新版本后可选择立即更新、稍后或跳过此版本。",
        }, 2);

        AddSection("保存");
        _btnSaveSettings.Text = "保存配置";
        _btnSaveSettings.AutoSize = true;
        _btnSaveSettings.Click += (_, _) =>
        {
            SaveSettingsFromUi();
            _lblStatus.Text = "配置已保存";
            Log($"[配置] 已保存到 {_settingsPath}");
            MessageBox.Show(this, "配置已保存。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
        };
        AddFullRow(_btnSaveSettings);

        _lblSettingsPath.AutoSize = true;
        _lblSettingsPath.ForeColor = Color.DimGray;
        _lblSettingsPath.Text = $"配置保存位置：{_settingsPath}（Google 凭据字段经 Windows DPAPI 加密，仅当前 Windows 用户可解密；App Store Connect API 设置在“上传 iOS”页签填写，同样保存到此文件）";
        AddFullRow(_lblSettingsPath);

        _tabs.TabPages.Add(page);
    }

    private static string GetJsonString(JsonElement obj, string name)
    {
        if (obj.ValueKind != JsonValueKind.Object) return "";
        foreach (var prop in obj.EnumerateObject())
        {
            if (string.Equals(prop.Name, name, StringComparison.OrdinalIgnoreCase))
                return prop.Value.ValueKind == JsonValueKind.String ? prop.Value.GetString() ?? "" : "";
        }
        return "";
    }

    private bool OAuthFieldsComplete()
        => !string.IsNullOrWhiteSpace(_txtGoogleClientId.Text)
           && !string.IsNullOrWhiteSpace(_txtGoogleClientSecret.Text)
           && !string.IsNullOrWhiteSpace(_txtGoogleRefreshToken.Text);

    private bool ServiceAccountFieldsComplete()
        => !string.IsNullOrWhiteSpace(_txtGoogleEmail.Text)
           && !string.IsNullOrWhiteSpace(_txtGooglePrivateKey.Text);

    private void UpdateGoogleAuthUiStatus()
    {
        if (_lblGoogleAuthStatus.IsDisposed) return;
        bool oauth = OAuthFieldsComplete();
        bool service = ServiceAccountFieldsComplete();
        bool oauthAny = !string.IsNullOrWhiteSpace(_txtGoogleClientId.Text)
                        || !string.IsNullOrWhiteSpace(_txtGoogleClientSecret.Text)
                        || !string.IsNullOrWhiteSpace(_txtGoogleRefreshToken.Text);
        bool serviceAny = !string.IsNullOrWhiteSpace(_txtGoogleEmail.Text)
                          || !string.IsNullOrWhiteSpace(_txtGooglePrivateKey.Text);
        if (oauth)
        {
            _lblGoogleAuthStatus.Text = service
                ? "当前凭据：OAuth 用户凭据 (authorized_user)（优先，已忽略服务账号字段）"
                : "当前凭据：OAuth 用户凭据 (authorized_user)";
            _lblGoogleAuthStatus.ForeColor = Color.Green;
        }
        else if (service)
        {
            _lblGoogleAuthStatus.Text = "当前凭据：服务账号 (service_account)";
            _lblGoogleAuthStatus.ForeColor = Color.Green;
        }
        else if (oauthAny || serviceAny)
        {
            _lblGoogleAuthStatus.Text = "Google 凭据未填写完整";
            _lblGoogleAuthStatus.ForeColor = Color.Firebrick;
        }
        else
        {
            _lblGoogleAuthStatus.Text = "尚未填写 Google 凭据";
            _lblGoogleAuthStatus.ForeColor = Color.Firebrick;
        }
    }

    private void BtnImportGoogleJson_Click(object? sender, EventArgs e)
    {
        using var dlg = new OpenFileDialog { Filter = "Google 凭据 JSON (*.json)|*.json|所有文件 (*.*)|*.*" };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            using var doc = JsonDocument.Parse(File.ReadAllText(dlg.FileName));
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object)
                throw new InvalidOperationException("JSON 根节点应为对象");

            var type = GetJsonString(root, "type");
            var clientId = GetJsonString(root, "client_id");
            var clientSecret = GetJsonString(root, "client_secret");
            var refreshToken = GetJsonString(root, "refresh_token");
            var email = GetJsonString(root, "client_email");
            var key = GetJsonString(root, "private_key");

            bool looksOAuth = string.Equals(type, "authorized_user", StringComparison.OrdinalIgnoreCase)
                              || (!string.IsNullOrWhiteSpace(refreshToken)
                                  && string.IsNullOrWhiteSpace(key)
                                  && string.IsNullOrWhiteSpace(email));

            if (looksOAuth)
            {
                if (string.IsNullOrWhiteSpace(clientId) || string.IsNullOrWhiteSpace(clientSecret) || string.IsNullOrWhiteSpace(refreshToken))
                    throw new InvalidOperationException("authorized_user JSON 缺少 client_id、client_secret 或 refresh_token");
                _txtGoogleClientId.Text = clientId;
                _txtGoogleClientSecret.Text = clientSecret;
                _txtGoogleRefreshToken.Text = refreshToken;
                _txtGoogleEmail.Text = "";
                _txtGooglePrivateKey.Text = "";
                UpdateGoogleAuthUiStatus();
                Log($"[配置] 已从 {dlg.FileName} 导入 Google OAuth 用户凭据 (authorized_user)（token_uri 使用固定地址 {GoogleFixed.TokenUri}）");
                _lblStatus.Text = "已导入 Google OAuth 用户凭据";
                return;
            }

            if (!string.IsNullOrWhiteSpace(email) && !string.IsNullOrWhiteSpace(key))
            {
                _txtGoogleEmail.Text = email;
                _txtGooglePrivateKey.Text = key;
                _txtGoogleClientId.Text = "";
                _txtGoogleClientSecret.Text = "";
                _txtGoogleRefreshToken.Text = "";
                UpdateGoogleAuthUiStatus();
                Log($"[配置] 已从 {dlg.FileName} 导入 Google 服务账号: {email}（token_uri 使用固定地址 {GoogleFixed.TokenUri}）");
                _lblStatus.Text = "已导入 Google 服务账号";
                return;
            }

            if (!string.IsNullOrWhiteSpace(clientId) || !string.IsNullOrWhiteSpace(clientSecret))
                throw new InvalidOperationException("该 JSON 包含 client_id/client_secret 但缺少 refresh_token；请使用 authorized_user 格式（包含 client_id、client_secret、refresh_token）");
            throw new InvalidOperationException("不是有效的 Google 凭据 JSON（支持 service_account 的 client_email + private_key，或 authorized_user 的 client_id + client_secret + refresh_token）");
        }
        catch (Exception ex)
        {
            Warn("导入 Google 凭据 JSON 失败: " + ex.Message);
        }
    }

    private void BtnImportIosConfig_Click(object? sender, EventArgs e)
    {
        using var dlg = new OpenFileDialog { Filter = "ReleaseNoteConfig JSON (*.json)|*.json|所有文件 (*.*)|*.*" };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            var json = File.ReadAllText(dlg.FileName);
            if (!TryImportConfigJson(json, out var error))
                throw new InvalidOperationException(error ?? "导入失败");
            UpdateIosConfigUiStatus();
            Log($"[配置] 已从 {dlg.FileName} 导入 iOS 文案配置");
            _lblStatus.Text = "已导入 iOS 文案配置";
        }
        catch (Exception ex)
        {
            Warn("导入 ReleaseNoteConfig.json 失败: " + ex.Message);
        }
    }

    private bool TryImportConfigJson(string json, out string? error)
    {
        error = null;
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            JsonElement iosEl;
            if (root.TryGetProperty("iosConfig", out var ic) && ic.ValueKind == JsonValueKind.Object)
            {
                iosEl = ic;
            }
            else if (root.TryGetProperty("titlesIpt", out _) || root.TryGetProperty("descriptionsIpt", out _) || root.TryGetProperty("localNamesIpt", out _))
            {
                iosEl = root;
            }
            else
            {
                error = "JSON 中未找到 iosConfig / titlesIpt / descriptionsIpt / localNamesIpt";
                return false;
            }

            var opts = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
            var parsed = JsonSerializer.Deserialize<IosConfig>(iosEl.GetRawText(), opts) ?? new IosConfig();
            if (parsed.LocalNamesIpt.Count == 0 && parsed.TitlesIpt.Count == 0 && parsed.DescriptionsIpt.Count == 0)
            {
                error = "iosConfig 为空";
                return false;
            }
            _iosConfig = parsed;

            // 兼容旧版 ReleaseNoteConfig.json：Google 字段为空时顺便带入
            if (string.IsNullOrWhiteSpace(_txtSheetId.Text) && root.TryGetProperty("releaseNoteId", out var rid) && rid.ValueKind == JsonValueKind.String)
                _txtSheetId.Text = rid.GetString() ?? "";
            if (root.TryGetProperty("auth", out var auth) && auth.ValueKind == JsonValueKind.Object)
            {
                var authType = GetJsonString(auth, "type");
                var refreshToken = GetJsonString(auth, "refresh_token");
                var key = GetJsonString(auth, "private_key");
                bool authIsOAuth = string.Equals(authType, "authorized_user", StringComparison.OrdinalIgnoreCase)
                                   || (!string.IsNullOrWhiteSpace(refreshToken) && string.IsNullOrWhiteSpace(key));
                if (authIsOAuth)
                {
                    var cid = GetJsonString(auth, "client_id");
                    var csec = GetJsonString(auth, "client_secret");
                    if (string.IsNullOrWhiteSpace(_txtGoogleClientId.Text) && cid.Length > 0) _txtGoogleClientId.Text = cid;
                    if (string.IsNullOrWhiteSpace(_txtGoogleClientSecret.Text) && csec.Length > 0) _txtGoogleClientSecret.Text = csec;
                    if (string.IsNullOrWhiteSpace(_txtGoogleRefreshToken.Text) && refreshToken.Length > 0) _txtGoogleRefreshToken.Text = refreshToken;
                }
                else
                {
                    var ce = GetJsonString(auth, "client_email");
                    if (string.IsNullOrWhiteSpace(_txtGoogleEmail.Text) && ce.Length > 0)
                        _txtGoogleEmail.Text = ce;
                    if (string.IsNullOrWhiteSpace(_txtGooglePrivateKey.Text) && key.Length > 0)
                        _txtGooglePrivateKey.Text = key;
                }
            }
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }

    private static bool IsIosConfigEmpty(IosConfig cfg)
        => cfg.LocalNamesIpt.Count == 0 && cfg.TitlesIpt.Count == 0 && cfg.DescriptionsIpt.Count == 0;

    private void UpdateIosConfigUiStatus()
    {
        if (IsIosConfigEmpty(_iosConfig))
        {
            _lblIosConfigStatus.Text = "尚未导入 iOS 文案配置";
            _lblIosConfigStatus.ForeColor = Color.Firebrick;
            _lblHelp.Text = "点击“使用说明”查看网页版操作步骤。";
        }
        else
        {
            _lblIosConfigStatus.Text = $"已加载：语言映射 {_iosConfig.LocalNamesIpt.Count}，Promotional 标题 {_iosConfig.TitlesIpt.Count}，Description {_iosConfig.DescriptionsIpt.Count}";
            _lblIosConfigStatus.ForeColor = Color.Green;
            var help = _iosConfig.Help ?? "";
            _lblHelp.Text = help.Replace("<br>", "\r\n").Replace("<br/>", "\r\n").Replace("<br />", "\r\n");
        }
    }

    private ReleaseNoteConfig? BuildRuntimeConfig(out string? error, bool requireGoogle = true, bool requireIosConfig = false)
    {
        error = null;
        var sheetId = SheetIdHelper.Extract(_txtSheetId.Text);
        var email = _txtGoogleEmail.Text.Trim();
        var key = _txtGooglePrivateKey.Text.Trim();
        var clientId = _txtGoogleClientId.Text.Trim();
        var clientSecret = _txtGoogleClientSecret.Text.Trim();
        var refreshToken = _txtGoogleRefreshToken.Text.Trim();
        bool useOAuth = clientId.Length > 0 && clientSecret.Length > 0 && refreshToken.Length > 0;
        bool useServiceAccount = !useOAuth && email.Length > 0 && key.Length > 0;
        bool anyOAuth = clientId.Length > 0 || clientSecret.Length > 0 || refreshToken.Length > 0;
        bool anyServiceAccount = email.Length > 0 || key.Length > 0;
        if (requireGoogle)
        {
            if (sheetId.Length == 0) { error = "请在“配置”页签填写 GoogleSheet ID 或链接"; return null; }
            if (!useOAuth && !useServiceAccount)
            {
                if (anyOAuth && !anyServiceAccount)
                    error = "Google OAuth 用户凭据不完整，请填写 client_id、client_secret、refresh_token（或点击“从 Google 凭据 JSON 导入...”）";
                else if (anyServiceAccount && !anyOAuth)
                    error = "Google 服务账号凭据不完整，请填写 client_email、private_key（或点击“从 Google 凭据 JSON 导入...”）";
                else
                    error = "请在“配置”页签填写 Google 服务账号 (client_email / private_key) 或 OAuth 用户凭据 (client_id / client_secret / refresh_token)，或点击“从 Google 凭据 JSON 导入...”";
                return null;
            }
        }
        if (requireIosConfig && _iosConfig.LocalNamesIpt.Count == 0)
        {
            error = "请先在“配置”页签导入 iOS 文案配置（ReleaseNoteConfig.json）";
            return null;
        }
        GoogleServiceAccount auth;
        if (useOAuth)
        {
            auth = new GoogleServiceAccount
            {
                Type = "authorized_user",
                ClientId = clientId,
                ClientSecret = clientSecret,
                RefreshToken = refreshToken,
                TokenUri = GoogleFixed.TokenUri,
            };
        }
        else
        {
            auth = new GoogleServiceAccount
            {
                Type = "service_account",
                ClientEmail = email,
                PrivateKey = key,
                TokenUri = GoogleFixed.TokenUri,
            };
        }
        return new ReleaseNoteConfig
        {
            ReleaseNoteId = sheetId,
            Auth = auth,
            IosConfig = _iosConfig,
        };
    }

    private void BuildPreviewTab()
    {
        var page = new TabPage("预览文本 (Android/通用)") { Padding = new Padding(8) };
        var panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        page.Controls.Add(panel);

        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        _btnCopyPreview.Text = "复制内容";
        _btnCopyPreview.AutoSize = true;
        _btnCopyPreview.Click += (_, _) => CopyText(_txtPreview.Text, "预览文本已复制");
        bar.Controls.Add(_btnCopyPreview);
        bar.Controls.Add(new Label
        {
            Text = "格式与 wmtools ParseReleaseNote 一致：<语言标签>\\n正文\\n</语言标签>",
            AutoSize = true,
            ForeColor = Color.DimGray,
            Margin = new Padding(10, 7, 0, 0),
        });
        panel.Controls.Add(bar, 0, 0);

        _txtPreview.Multiline = true;
        _txtPreview.ReadOnly = true;
        _txtPreview.MaxLength = 0;
        _txtPreview.ScrollBars = ScrollBars.Both;
        _txtPreview.WordWrap = true;
        _txtPreview.Dock = DockStyle.Fill;
        _txtPreview.Font = new Font("Microsoft YaHei UI", 10F);
        _txtPreview.BackColor = SystemColors.Window;
        panel.Controls.Add(_txtPreview, 0, 1);
        _tabs.TabPages.Add(page);
    }

    private void BuildIosPreviewTab()
    {
        var page = new TabPage("iOS 本地化预览") { Padding = new Padding(8) };
        var pageLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        pageLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        pageLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        pageLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        page.Controls.Add(pageLayout);

        var hint = new Label
        {
            AutoSize = true,
            ForeColor = Color.DarkBlue,
            Text = "双击单元格或按 F2 编辑 Promotional Text / Description / What's New（多行编辑时 Ctrl+Enter 插入换行；修改后上传和生成脚本都会使用修改后的内容）",
            Margin = new Padding(0, 0, 0, 6),
        };
        pageLayout.Controls.Add(hint, 0, 0);

        ConfigureGrid(_dgvLocales);
        _dgvLocales.ReadOnly = false;
        _dgvLocales.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
        _dgvLocales.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
        _dgvLocales.AllowUserToResizeRows = true;
        _dgvLocales.Columns.Add(new DataGridViewTextBoxColumn { Name = "colLocale", HeaderText = "Locale", Width = 80, ReadOnly = true });
        _dgvLocales.Columns.Add(new DataGridViewTextBoxColumn { Name = "colLang", HeaderText = "映射语言", Width = 85, ReadOnly = true });
        _dgvLocales.Columns.Add(new DataGridViewTextBoxColumn { Name = "colStatus", HeaderText = "状态", Width = 150, ReadOnly = true });
        _dgvLocales.Columns.Add(new DataGridViewTextBoxColumn { Name = "colPromo", HeaderText = "Promotional Text (可编辑)", Width = 220 });
        _dgvLocales.Columns.Add(new DataGridViewTextBoxColumn { Name = "colDesc", HeaderText = "Description (可编辑)", Width = 300 });
        _dgvLocales.Columns.Add(new DataGridViewTextBoxColumn { Name = "colNew", HeaderText = "What's New (可编辑)", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, MinimumWidth = 260 });
        _dgvLocales.Columns[3].DefaultCellStyle.BackColor = Color.FromArgb(255, 255, 240);
        _dgvLocales.Columns[4].DefaultCellStyle.BackColor = Color.FromArgb(255, 255, 240);
        _dgvLocales.Columns[5].DefaultCellStyle.BackColor = Color.FromArgb(255, 255, 240);
        _dgvLocales.CellEndEdit += DgvLocales_CellEndEdit;
        _dgvLocales.DataError += (_, e) => { e.ThrowException = false; };
        pageLayout.Controls.Add(_dgvLocales, 0, 1);
        _tabs.TabPages.Add(page);
    }

    private void DgvLocales_CellEndEdit(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 3 || e.ColumnIndex > 5) return;
        if (_dgvLocales.Rows[e.RowIndex].Tag is not PlanRow row) return;
        var value = NormalizeLf(_dgvLocales.Rows[e.RowIndex].Cells[e.ColumnIndex].Value?.ToString() ?? "");
        switch (e.ColumnIndex)
        {
            case 3: row.PromotionalText = value; break;
            case 4: row.Description = value; break;
            case 5: row.WhatsNew = value; break;
            default: return;
        }
        _edits[row.Locale] = new LocaleTexts
        {
            PromotionalText = row.PromotionalText,
            Description = row.Description,
            WhatsNew = row.WhatsNew,
        };
        Log($"[编辑] 已修改 {row.Locale} 的 {_dgvLocales.Columns[e.ColumnIndex].HeaderText.Replace(" (可编辑)", "")}");
    }

    private static string NormalizeLf(string? text)
        => (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n');

    private static void ConfigureGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.ReadOnly = true;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AllowUserToResizeRows = false;
        grid.RowHeadersVisible = false;
        grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        grid.MultiSelect = false;
        grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
        grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
        grid.RowTemplate.Height = 30;
        grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
        grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
        grid.BackgroundColor = SystemColors.Window;
    }

    private void BuildUploadTab()
    {
        var page = new TabPage("上传 iOS (App Store Connect API)") { Padding = new Padding(10), AutoScroll = true };
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 9 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        page.Controls.Add(layout);

        AddRow(layout, 0, "Issuer ID", _txtIssuerId, null);
        AddRow(layout, 1, "Key ID", _txtKeyId, null);

        _txtKeyPath.ReadOnly = true;
        _btnBrowseKey.Text = "浏览 .p8...";
        _btnBrowseKey.AutoSize = true;
        _btnBrowseKey.Click += (_, _) =>
        {
            using var dlg = new OpenFileDialog { Filter = "App Store Connect 私钥 (*.p8)|*.p8|所有文件 (*.*)|*.*" };
            if (dlg.ShowDialog(this) == DialogResult.OK) _txtKeyPath.Text = dlg.FileName;
        };
        AddRow(layout, 2, "私钥文件(.p8)", _txtKeyPath, _btnBrowseKey);

        AddRow(layout, 3, "App ID (数字)", _txtAppId, null);
        AddRow(layout, 4, "或 Bundle ID", _txtBundleId, null);
        AddRow(layout, 5, "或 AppStoreVersions ID", _txtVersionId, null);

        var hint = new Label
        {
            AutoSize = true,
            ForeColor = Color.DimGray,
            Text = "填写 App ID 或 Bundle ID 时按顶部版本号自动查询版本；也可直接填 AppStoreVersions ID（与网页版一致）。两者都填时优先使用 AppStoreVersions ID。",
            Margin = new Padding(0, 4, 0, 6),
        };
        layout.Controls.Add(hint, 0, 6);
        layout.SetColumnSpan(hint, 3);

        _chkUpdateAll.Text = "同时更新 Promotional Text 和 Description（与 wmtools 网页版行为一致；取消勾选则只更新 What's New）";
        _chkUpdateAll.Checked = true;
        _chkUpdateAll.AutoSize = true;
        layout.Controls.Add(_chkUpdateAll, 0, 7);
        layout.SetColumnSpan(_chkUpdateAll, 3);

        var buttons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
        _btnQuery.Text = "查询版本信息";
        _btnQuery.AutoSize = true;
        _btnQuery.Click += BtnQuery_Click;
        _btnUpload.Text = "上传 ReleaseNote 到 App Store";
        _btnUpload.AutoSize = true;
        _btnUpload.Click += BtnUpload_Click;
        buttons.Controls.Add(_btnQuery);
        buttons.Controls.Add(_btnUpload);
        layout.Controls.Add(buttons, 0, 8);
        layout.SetColumnSpan(buttons, 3);

        _lblUploadInfo.AutoSize = true;
        _lblUploadInfo.ForeColor = Color.DarkBlue;
        _lblUploadInfo.Margin = new Padding(4, 8, 0, 0);
        buttons.Controls.Add(_lblUploadInfo);

        _tabs.TabPages.Add(page);
    }

    private static void AddRow(TableLayoutPanel layout, int row, string label, Control input, Control? button)
    {
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, 8, 10, 6) }, 0, row);
        input.Dock = DockStyle.Fill;
        input.Margin = new Padding(0, 4, 8, 4);
        layout.Controls.Add(input, 1, row);
        if (button != null)
        {
            button.Margin = new Padding(0, 2, 0, 2);
            layout.Controls.Add(button, 2, row);
        }
    }

    private void BuildScriptTab()
    {
        var page = new TabPage("生成浏览器脚本 (备用)") { Padding = new Padding(8) };
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 6 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 35));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 65));
        page.Controls.Add(layout);

        // AppStoreVersions ID（与“上传 iOS”页签同步）
        var idPanel = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        idPanel.Controls.Add(new Label { Text = "AppStoreVersions ID:", AutoSize = true, Margin = new Padding(0, 8, 6, 0) });
        _txtScriptVersionId.Width = 360;
        _txtScriptVersionId.PlaceholderText = "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx";
        _txtScriptVersionId.Margin = new Padding(0, 4, 8, 4);
        _txtScriptVersionId.TextChanged += (_, _) => SyncVersionId(_txtScriptVersionId, _txtVersionId);
        idPanel.Controls.Add(_txtScriptVersionId);
        _btnGetVersionData.Text = "获取AppStoreVersionsData";
        _btnGetVersionData.AutoSize = true;
        _btnGetVersionData.Click += BtnOpenVersionData_Click;
        idPanel.Controls.Add(_btnGetVersionData);
        layout.Controls.Add(idPanel, 0, 0);

        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        _btnToggleHelp.Text = "使用说明";
        _btnToggleHelp.AutoSize = true;
        _btnToggleHelp.Click += (_, _) => _lblHelp.Visible = !_lblHelp.Visible;
        bar.Controls.Add(_btnToggleHelp);

        _btnGenerateScript.Text = "生成脚本";
        _btnGenerateScript.AutoSize = true;
        _btnGenerateScript.Click += BtnGenerateScript_Click;
        bar.Controls.Add(_btnGenerateScript);

        _btnCopyScript.Text = "复制脚本内容";
        _btnCopyScript.AutoSize = true;
        _btnCopyScript.Click += (_, _) => CopyText(_txtScript.Text, "脚本已复制");
        bar.Controls.Add(_btnCopyScript);
        layout.Controls.Add(bar, 0, 1);

        _lblHelp.AutoSize = true;
        _lblHelp.Visible = false;
        _lblHelp.MaximumSize = new Size(1100, 0);
        _lblHelp.BorderStyle = BorderStyle.FixedSingle;
        _lblHelp.Padding = new Padding(6);
        _lblHelp.BackColor = Color.WhiteSmoke;
        _lblHelp.Text = "点击“使用说明”查看网页版操作步骤。";
        layout.Controls.Add(_lblHelp, 0, 2);

        var dataPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2 };
        dataPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        dataPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        dataPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        dataPanel.Controls.Add(new Label
        {
            Text = "AppStoreVersionsData（填写 AppStoreVersions ID 后点“获取AppStoreVersionsData”，在新打开的页面中复制 JSON 粘贴到这里）：",
            AutoSize = true,
            Margin = new Padding(0, 6, 0, 2),
        }, 0, 0);
        _txtVersionData.Multiline = true;
        _txtVersionData.MaxLength = 0;
        _txtVersionData.ScrollBars = ScrollBars.Both;
        _txtVersionData.WordWrap = false;
        _txtVersionData.Dock = DockStyle.Fill;
        _txtVersionData.Font = new Font("Consolas", 9F);
        _txtVersionData.PlaceholderText = "{\"data\":{\"attributes\":{\"versionString\":\"1.27.0\"},...},\"included\":[...]}";
        dataPanel.Controls.Add(_txtVersionData, 0, 1);
        layout.Controls.Add(dataPanel, 0, 3);

        layout.Controls.Add(new Label { Text = "生成的控制台脚本（粘贴到 App Store Connect 网页开发者工具 Console 中运行）：", AutoSize = true, Margin = new Padding(0, 6, 0, 2) }, 0, 4);
        _txtScript.Multiline = true;
        _txtScript.ReadOnly = true;
        _txtScript.MaxLength = 0;
        _txtScript.ScrollBars = ScrollBars.Both;
        _txtScript.WordWrap = false;
        _txtScript.Dock = DockStyle.Fill;
        _txtScript.Font = new Font("Consolas", 9F);
        _txtScript.BackColor = SystemColors.Window;
        layout.Controls.Add(_txtScript, 0, 5);

        _tabs.TabPages.Add(page);
    }

    private void SyncVersionId(TextBox source, TextBox target)
    {
        if (_syncingVersionId) return;
        if (target.Text == source.Text) return;
        _syncingVersionId = true;
        try { target.Text = source.Text; }
        finally { _syncingVersionId = false; }
    }

    private void BtnOpenVersionData_Click(object? sender, EventArgs e)
    {
        var id = _txtScriptVersionId.Text.Trim();
        if (id.Length == 0)
        {
            Warn("请先填写 AppStoreVersions ID");
            return;
        }
        var url = $"https://appstoreconnect.apple.com/iris/v1/appStoreVersions/{Uri.EscapeDataString(id)}?include=appStoreVersionLocalizations&limit[appStoreVersionLocalizations]=100";
        try
        {
            var psi = new System.Diagnostics.ProcessStartInfo(url) { UseShellExecute = true };
            System.Diagnostics.Process.Start(psi);
            Log("[脚本] 已在浏览器打开 AppStoreVersions 数据地址: " + url);
        }
        catch (Exception ex)
        {
            Warn("打开浏览器失败: " + ex.Message + "\r\n" + url);
        }
    }

    private void BuildLogTab()
    {
        var page = new TabPage("日志") { Padding = new Padding(8) };
        _txtLog.Multiline = true;
        _txtLog.ReadOnly = true;
        _txtLog.MaxLength = 0;
        _txtLog.ScrollBars = ScrollBars.Both;
        _txtLog.WordWrap = true;
        _txtLog.Dock = DockStyle.Fill;
        _txtLog.Font = new Font("Consolas", 9.5F);
        _txtLog.BackColor = SystemColors.Window;
        page.Controls.Add(_txtLog);
        _tabs.TabPages.Add(page);
    }

    // ===================== 配置与设置 =====================

    private void LoadSettingsToUi()
    {
        try
        {
            if (File.Exists(_settingsPath))
            {
                var s = SettingsStorage.Load(_settingsPath);
                _txtSheetId.Text = s.ReleaseNoteId;
                _txtGoogleEmail.Text = s.GoogleClientEmail;
                _txtGooglePrivateKey.Text = s.GooglePrivateKey;
                _txtGoogleClientId.Text = s.GoogleClientId ?? "";
                _txtGoogleClientSecret.Text = s.GoogleClientSecret ?? "";
                _txtGoogleRefreshToken.Text = s.GoogleRefreshToken ?? "";
                _iosConfig = s.IosConfig ?? new IosConfig();

                _txtIssuerId.Text = s.IssuerId;
                _txtKeyId.Text = s.KeyId;
                _txtKeyPath.Text = s.PrivateKeyPath;
                _txtAppId.Text = s.AppId;
                _txtBundleId.Text = s.BundleId;
                _txtVersionId.Text = s.AppStoreVersionId;
                _txtScriptVersionId.Text = s.AppStoreVersionId;
                _txtVersion.Text = s.LastVersion;

                _chkAutoUpdate.Checked = s.AutoCheckUpdate;
                _txtUpdateUrl.Text = s.UpdateManifestUrl ?? "";
                _skippedUpdateVersion = s.SkippedUpdateVersion ?? "";
            }
        }
        catch (Exception ex)
        {
            _settingsLoadFailed = true;
            Log("读取 settings.json 失败: " + ex.Message);
            Log("原 settings.json 未被修改；请重新填写凭据并点击“保存配置”（或关闭程序后重新打开会再次尝试）。");
        }

        // 旧版本在用户目录遗留的 ReleaseNoteConfig.json：自动导入缺失的配置
        var hasGoogleCredential = OAuthFieldsComplete() || ServiceAccountFieldsComplete();
        var needLegacyImport = string.IsNullOrWhiteSpace(_txtSheetId.Text)
                               || !hasGoogleCredential
                               || IsIosConfigEmpty(_iosConfig);
        if (needLegacyImport && File.Exists(AppPaths.LegacyUserConfigPath))
        {
            try
            {
                if (TryImportConfigJson(File.ReadAllText(AppPaths.LegacyUserConfigPath), out var impErr))
                {
                    Log($"[配置] 已从旧版用户配置自动导入: {AppPaths.LegacyUserConfigPath}");
                    UpdateIosConfigUiStatus();
                    UpdateGoogleAuthUiStatus();
                    SaveSettingsFromUi();
                }
                else if (!string.IsNullOrEmpty(impErr))
                {
                    Log("[配置] 旧版用户配置导入失败: " + impErr);
                }
            }
            catch (Exception ex)
            {
                Log("[配置] 旧版用户配置导入失败: " + ex.Message);
            }
        }
        UpdateIosConfigUiStatus();
        UpdateGoogleAuthUiStatus();
    }

    private void SaveSettingsFromUi()
    {
        try
        {
            var s = new AscSettings
            {
                ReleaseNoteId = _txtSheetId.Text.Trim(),
                GoogleClientEmail = _txtGoogleEmail.Text.Trim(),
                GooglePrivateKey = _txtGooglePrivateKey.Text.Trim(),
                GoogleClientId = _txtGoogleClientId.Text.Trim(),
                GoogleClientSecret = _txtGoogleClientSecret.Text.Trim(),
                GoogleRefreshToken = _txtGoogleRefreshToken.Text.Trim(),
                IosConfig = _iosConfig,

                IssuerId = _txtIssuerId.Text.Trim(),
                KeyId = _txtKeyId.Text.Trim(),
                PrivateKeyPath = _txtKeyPath.Text.Trim(),
                AppId = _txtAppId.Text.Trim(),
                BundleId = _txtBundleId.Text.Trim(),
                AppStoreVersionId = _txtVersionId.Text.Trim(),
                LastVersion = _txtVersion.Text.Trim(),

                AutoCheckUpdate = _chkAutoUpdate.Checked,
                UpdateManifestUrl = _txtUpdateUrl.Text.Trim(),
                SkippedUpdateVersion = _skippedUpdateVersion,
            };
            SettingsStorage.Save(_settingsPath, s);
            _settingsLoadFailed = false;
        }
        catch (Exception ex)
        {
            Log("保存 settings.json 失败: " + ex.Message);
        }
    }

    // ===================== 下载 / 解析 =====================

    private async void BtnDownload_Click(object? sender, EventArgs e)
    {
        var version = _txtVersion.Text.Trim();
        if (version.Length == 0) { Warn("请填写版本号"); return; }
        var cfg = BuildRuntimeConfig(out var err, requireGoogle: true);
        if (cfg == null) { Warn(err ?? "配置不完整"); return; }

        SetBusy(true, "正在下载 GoogleSheet...");
        try
        {
            Log($"[下载] 开始下载 GoogleSheet (fileId={cfg.ReleaseNoteId})，版本 {version}");
            var progress = new Progress<string>(msg => { _lblStatus.Text = msg; Log("[下载] " + msg); });
            await GoogleDriveClient.DownloadXlsxAsync(cfg.Auth, cfg.ReleaseNoteId, _defaultDataPath, m => ((IProgress<string>)progress).Report(m));
            await ParseXlsxAsync(_defaultDataPath, version, cfg);
            SaveSettingsFromUi();
            _lblStatus.Text = $"下载并解析完成：版本 {version}，{_notes!.Languages.Count} 种语言";
        }
        catch (Exception ex)
        {
            Log("[错误] " + ex.Message);
            _lblStatus.Text = "下载或解析失败";
            Warn(ex.Message);
        }
        finally
        {
            SetBusy(false, null);
        }
    }

    private async void BtnLocalFile_Click(object? sender, EventArgs e)
    {
        var version = _txtVersion.Text.Trim();
        if (version.Length == 0) { Warn("请填写版本号"); return; }
        var cfg = BuildRuntimeConfig(out var err, requireGoogle: false);
        if (cfg == null) { Warn(err ?? "配置不完整"); return; }
        using var dlg = new OpenFileDialog { Filter = "Excel 文件 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*" };
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        SetBusy(true, "正在解析本地 Excel...");
        try
        {
            Log($"[解析] 本地文件: {dlg.FileName}，版本 {version}");
            await ParseXlsxAsync(dlg.FileName, version, cfg);
            SaveSettingsFromUi();
            _lblStatus.Text = $"解析完成：版本 {version}，{_notes!.Languages.Count} 种语言";
        }
        catch (Exception ex)
        {
            Log("[错误] " + ex.Message);
            _lblStatus.Text = "解析失败";
            Warn(ex.Message);
        }
        finally
        {
            SetBusy(false, null);
        }
    }

    private async Task ParseXlsxAsync(string path, string version, ReleaseNoteConfig cfg)
    {
        _notes = null;
        _localeNotes = new Dictionary<string, string>();
        _currentVersion = null;

        var parsed = await Task.Run(() =>
        {
            var sheets = XlsxReader.ReadFile(path);
            return ReleaseNoteParser.Parse(sheets, version);
        });

        _notes = parsed;
        _localeNotes = parsed.BuildLocaleNotes();
        _edits.Clear();
        foreach (var w in parsed.Warnings) Log("[警告] " + w);

        _txtPreview.Text = ToCrLf(parsed.BuildGenericPreview());
        ShowParsedLocales(parsed, cfg);

        Log($"[解析] 版本 {version}: 解析到 {parsed.Languages.Count} 种语言: {string.Join(", ", parsed.Languages.Keys)}");
        Log($"[解析] 生成 {_localeNotes.Count} 个 iOS 语言标签: {string.Join(", ", _localeNotes.Keys)}");
        _tabs.SelectedIndex = 1;
    }

    /// <summary>
    /// WinForms 多行 TextBox 只识别 CRLF 换行，单独 LF 会显示成一行。
    /// 显示/复制前统一转换为 CRLF。
    /// </summary>
    private static string ToCrLf(string? text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        return text.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\n", "\r\n");
    }

    private static string OneLine(string s, int max = 120)
    {
        var t = (s ?? "").Replace("\r", " ").Replace("\n", " ");
        return t.Length <= max ? t : t[..max] + "...";
    }

    private void ShowParsedLocales(ParsedReleaseNotes parsed, ReleaseNoteConfig cfg)
    {
        _plan = new List<PlanRow>();
        foreach (var (tag, whatsNew) in _localeNotes)
        {
            var title = IosConfig.DecodeConfigText(cfg.IosConfig.TitlesIpt.GetValueOrDefault(tag));
            var desc = IosConfig.DecodeConfigText(cfg.IosConfig.DescriptionsIpt.GetValueOrDefault(tag));
            var row = new PlanRow
            {
                Locale = tag,
                Language = tag,
                Status = "已解析（待查询 App Store 版本）",
                PromotionalText = title,
                Description = desc,
                WhatsNew = whatsNew,
                Valid = false,
            };
            if (_edits.TryGetValue(tag, out var edited))
            {
                row.PromotionalText = edited.PromotionalText;
                row.Description = edited.Description;
                row.WhatsNew = edited.WhatsNew;
            }
            _plan.Add(row);
        }
        BindPlanGrid();
    }

    private void BindPlanGrid()
    {
        _dgvLocales.SuspendLayout();
        _dgvLocales.Rows.Clear();
        foreach (var r in _plan)
        {
            var idx = _dgvLocales.Rows.Add(
                r.Locale,
                r.Language,
                r.Status,
                ToCrLf(r.PromotionalText),
                ToCrLf(r.Description),
                ToCrLf(r.WhatsNew));
            _dgvLocales.Rows[idx].Tag = r;
            _dgvLocales.Rows[idx].Cells[2].Style.ForeColor = r.Valid ? Color.DarkGreen : (r.Status.Contains("失败") || r.Status.Contains("缺少") || r.Status.Contains("未配置") ? Color.Firebrick : Color.DimGray);
        }
        _dgvLocales.ResumeLayout();
        if (_dgvLocales.Rows.Count > 0)
        {
            _dgvLocales.Rows[0].Selected = true;
        }
    }

    // ===================== App Store Connect =====================

    private AscSettings ReadSettingsFromUi() => new()
    {
        IssuerId = _txtIssuerId.Text.Trim(),
        KeyId = _txtKeyId.Text.Trim(),
        PrivateKeyPath = _txtKeyPath.Text.Trim(),
        AppId = _txtAppId.Text.Trim(),
        BundleId = _txtBundleId.Text.Trim(),
        AppStoreVersionId = _txtVersionId.Text.Trim(),
        LastVersion = _txtVersion.Text.Trim(),
    };

    private List<PlanRow> BuildPlan(AppStoreVersionInfo version, ParsedReleaseNotes notes, ReleaseNoteConfig cfg)
    {
        var list = new List<PlanRow>();
        foreach (var loc in version.Localizations.OrderBy(l => l.Locale, StringComparer.Ordinal))
        {
            var row = new PlanRow
            {
                LocalizationId = loc.Id,
                Locale = loc.Locale,
            };
            if (!cfg.IosConfig.LocalNamesIpt.TryGetValue(loc.Locale, out var language))
            {
                row.Status = "未配置语言映射(localNamesIpt)";
                row.Valid = false;
            }
            else if (!_localeNotes.TryGetValue(language, out var whatsNew))
            {
                row.Language = language;
                row.Status = $"缺少 ReleaseNote ({language})";
                row.Valid = false;
            }
            else
            {
                row.Language = language;
                row.PromotionalText = IosConfig.DecodeConfigText(cfg.IosConfig.TitlesIpt.GetValueOrDefault(language));
                row.Description = IosConfig.DecodeConfigText(cfg.IosConfig.DescriptionsIpt.GetValueOrDefault(language));
                row.WhatsNew = whatsNew;
                if (_edits.TryGetValue(loc.Locale, out var edited))
                {
                    row.PromotionalText = edited.PromotionalText;
                    row.Description = edited.Description;
                    row.WhatsNew = edited.WhatsNew;
                }
                row.Valid = true;
                var missing = new List<string>();
                if (row.PromotionalText.Length == 0) missing.Add("PromotionalText");
                if (row.Description.Length == 0) missing.Add("Description");
                row.Status = missing.Count == 0 ? "可上传" : $"可上传(缺少{string.Join("/", missing)})";
            }
            list.Add(row);
        }
        return list;
    }

    private async Task<AppStoreVersionInfo> FetchVersionAsync(AppStoreConnectClient client, string version, CancellationToken ct = default)
    {
        var settings = ReadSettingsFromUi();
        AppStoreVersionInfo info;
        if (!string.IsNullOrWhiteSpace(settings.AppStoreVersionId))
        {
            info = await client.GetVersionByIdAsync(settings.AppStoreVersionId.Trim(), ct);
            if (!string.Equals(info.VersionString, version, StringComparison.Ordinal) &&
                !string.Equals(AppStoreConnectClient.NormalizeVersionForCompare(info.VersionString), version, StringComparison.Ordinal))
            {
                throw new InvalidOperationException($"版本号不匹配: {AppStoreConnectClient.NormalizeVersionForCompare(info.VersionString)} (App Store 为 {info.VersionString}) != {version}");
            }
        }
        else
        {
            info = await client.FindVersionAsync(version, ct);
        }
        return info;
    }

    private void ApplyVersionToUi(AppStoreVersionInfo info, ReleaseNoteConfig cfg)
    {
        _currentVersion = info;
        _plan = BuildPlan(info, _notes!, cfg);
        BindPlanGrid();
        var valid = _plan.Count(r => r.Valid);
        var skipped = _plan.Count - valid;
        _lblUploadInfo.Text = $"版本 {info.VersionString} [{info.State}]，本地化 {_plan.Count} 个：可上传 {valid}，跳过 {skipped}";
    }

    private void CommitGridEdits()
    {
        try { _dgvLocales.EndEdit(); } catch { /* 忽略无效输入 */ }
    }

    private async void BtnQuery_Click(object? sender, EventArgs e)
    {
        CommitGridEdits();
        var version = _txtVersion.Text.Trim();
        if (version.Length == 0) { Warn("请填写版本号"); return; }
        if (_notes == null) { Warn("请先下载并解析 ReleaseNote"); return; }
        var cfg = BuildRuntimeConfig(out var err, requireGoogle: false, requireIosConfig: true);
        if (cfg == null) { Warn(err ?? "配置不完整"); return; }
        try
        {
            var client = new AppStoreConnectClient(ReadSettingsFromUi());
            SetBusy(true, "正在查询 App Store 版本信息...");
            Log($"[查询] 版本 {version}...");
            var info = await FetchVersionAsync(client, version);
            ApplyVersionToUi(info, cfg);
            Log($"[查询] 找到版本 ID={info.Id}, versionString={info.VersionString}, state={info.State}, 本地化 {info.Localizations.Count} 个: {string.Join(", ", info.Localizations.Select(l => $"{l.Locale}={l.Id}"))}");
            foreach (var r in _plan.Where(r => !r.Valid)) Log($"[查询][跳过] {r.Locale} {r.Language}: {r.Status}");
            _lblStatus.Text = _lblUploadInfo.Text;
            _tabs.SelectedIndex = 2;
        }
        catch (Exception ex)
        {
            Log("[查询][错误] " + ex.Message);
            Warn(ex.Message);
        }
        finally
        {
            SetBusy(false, null);
        }
    }

    private async void BtnUpload_Click(object? sender, EventArgs e)
    {
        CommitGridEdits();
        var version = _txtVersion.Text.Trim();
        if (version.Length == 0) { Warn("请填写版本号"); return; }
        if (_notes == null) { Warn("请先下载并解析 ReleaseNote"); return; }
        if (_busy) return;
        var cfg = BuildRuntimeConfig(out var err, requireGoogle: false, requireIosConfig: true);
        if (cfg == null) { Warn(err ?? "配置不完整"); return; }
        SaveSettingsFromUi();

        AppStoreConnectClient client;
        try
        {
            client = new AppStoreConnectClient(ReadSettingsFromUi());
        }
        catch (Exception ex)
        {
            Warn(ex.Message);
            return;
        }

        SetBusy(true, "正在查询 App Store 版本信息...");
        AppStoreVersionInfo info;
        try
        {
            Log($"[上传] 查询版本 {version}...");
            info = await FetchVersionAsync(client, version);
            ApplyVersionToUi(info, cfg);
        }
        catch (Exception ex)
        {
            Log("[上传][错误] " + ex.Message);
            Warn(ex.Message);
            SetBusy(false, null);
            return;
        }
        SetBusy(false, null);

        _tabs.SelectedIndex = 3;

        if (info.Localizations.Count == 0)
        {
            Warn("App Store 版本没有返回本地化信息（included 为空），无法上传。请确认 AppStoreVersions ID / App ID 是否正确，或该版本是否已创建本地化信息。");
            return;
        }

        var validRows = _plan.Where(r => r.Valid).ToList();
        var invalidRows = _plan.Where(r => !r.Valid).ToList();
        if (validRows.Count == 0)
        {
            Warn("没有可上传的本地化语言。\r\n" + string.Join("\r\n", invalidRows.Select(r => $"{r.Locale}: {r.Status}")));
            return;
        }

        var previewList = string.Join("、", validRows.Select(r => r.Locale));
        var msg = $"确定要上传 ReleaseNote 到 App Store 吗？\r\n\r\n" +
                  $"版本: {info.VersionString} [{info.State}]\r\n" +
                  $"Version ID: {info.Id}\r\n" +
                  $"将更新 {validRows.Count} 个本地化: {previewList}\r\n" +
                  $"更新内容: {(_chkUpdateAll.Checked ? "Promotional Text + Description + What's New" : "仅 What's New")}";
        if (invalidRows.Count > 0)
        {
            msg += $"\r\n\r\n以下 {invalidRows.Count} 个本地化将被跳过:\r\n" +
                   string.Join("\r\n", invalidRows.Select(r => $"  {r.Locale} ({r.Language}): {r.Status}"));
        }
        msg += "\r\n\r\n请确认版本处于可编辑状态。是否继续？";
        if (MessageBox.Show(this, msg, "确认上传", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;

        SetBusy(true, "正在上传 ReleaseNote...");
        int success = 0, failed = 0;
        try
        {
            var updateAll = _chkUpdateAll.Checked;
            foreach (var row in validRows)
            {
                row.Status = "上传中...";
                UpdateRowStatus(row);
                if (string.IsNullOrWhiteSpace(row.WhatsNew))
                {
                    row.Status = "失败: What's New 为空";
                    failed++;
                    Log($"[上传][失败] {row.Locale}({row.Language}): What's New 为空，已跳过");
                    UpdateRowStatus(row);
                    continue;
                }
                try
                {
                    await client.UpdateLocalizationAsync(new LocalizationPatch
                    {
                        LocalizationId = row.LocalizationId!,
                        Locale = row.Locale,
                        Language = row.Language,
                        PromotionalText = updateAll ? row.PromotionalText : null,
                        Description = updateAll ? row.Description : null,
                        WhatsNew = row.WhatsNew,
                    });
                    row.Status = "上传成功";
                    success++;
                    Log($"[上传][成功] {row.Locale}({row.Language}) id={row.LocalizationId}");
                }
                catch (Exception ex)
                {
                    row.Status = "失败: " + OneLine(ex.Message.Split('\n')[0], 60);
                    failed++;
                    Log($"[上传][失败] {row.Locale}({row.Language}) id={row.LocalizationId}\r\n{ex.Message}");
                }
                _lblStatus.Text = $"上传中... 成功 {success}，失败 {failed}，剩余 {validRows.Count - success - failed}";
                UpdateRowStatus(row);
            }
        }
        finally
        {
            SetBusy(false, null);
        }

        _lblStatus.Text = $"上传完成：成功 {success}，失败 {failed}，跳过 {invalidRows.Count}";
        _lblUploadInfo.Text = _lblStatus.Text;
        Log($"[上传] 完成：成功 {success}，失败 {failed}，跳过 {invalidRows.Count}");
        MessageBox.Show(this, $"上传完成。\r\n成功: {success}\r\n失败: {failed}\r\n跳过: {invalidRows.Count}\r\n\r\n详细信息见“日志”页签和“iOS 本地化预览”页签。",
            "上传结果", MessageBoxButtons.OK, failed > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
    }

    private void UpdateRowStatus(PlanRow row)
    {
        foreach (DataGridViewRow gr in _dgvLocales.Rows)
        {
            if (ReferenceEquals(gr.Tag, row))
            {
                gr.Cells[2].Value = row.Status;
                gr.Cells[2].Style.ForeColor = row.Status == "上传成功" ? Color.DarkGreen
                    : row.Status.StartsWith("失败") ? Color.Firebrick
                    : Color.DarkOrange;
                break;
            }
        }
    }

    // ===================== 浏览器脚本 =====================

    private void BtnGenerateScript_Click(object? sender, EventArgs e)
    {
        CommitGridEdits();
        var version = _txtVersion.Text.Trim();
        if (version.Length == 0) { Warn("请填写版本号"); return; }
        if (_notes == null) { Warn("请先下载并解析 ReleaseNote"); return; }
        var cfg = BuildRuntimeConfig(out var err, requireGoogle: false, requireIosConfig: true);
        if (cfg == null) { Warn(err ?? "配置不完整"); return; }

        var dataJson = _txtVersionData.Text.Trim();
        if (dataJson.Length == 0) { Warn("请粘贴 AppStoreVersionsData 的 JSON 内容"); return; }

        var result = ScriptGenerator.Generate(dataJson, version, _notes, cfg.IosConfig, _edits);
        if (result.Errors.Count > 0)
        {
            _txtScript.Text = "生成失败:\r\n" + ToCrLf(string.Join("\r\n", result.Errors));
            Log("[脚本] 生成失败: " + string.Join("; ", result.Errors));
            Warn(string.Join("\r\n", result.Errors));
            return;
        }
        _txtScript.Text = ToCrLf(result.Script);
        Log($"[脚本] 已生成版本 {result.ReleaseVersion} ReleaseNote 脚本 ({result.Script.Length} 字符)");
        _lblStatus.Text = $"版本 {result.ReleaseVersion} ReleaseNote 代码生成！";
    }

    // ===================== 自动更新 =====================

    protected override void OnShown(EventArgs e)
    {
        base.OnShown(e);
        if (_chkAutoUpdate.Checked)
            _ = AutoCheckUpdateAsync();
    }

    private void SetUpdateStatus(string text)
    {
        if (_lblUpdateStatus.IsDisposed) return;
        if (_lblUpdateStatus.InvokeRequired)
        {
            try { _lblUpdateStatus.BeginInvoke(() => _lblUpdateStatus.Text = text); } catch { /* 忽略 */ }
            return;
        }
        _lblUpdateStatus.Text = text;
    }

    private async Task AutoCheckUpdateAsync()
    {
        if (_autoUpdateChecked) return;
        _autoUpdateChecked = true;
        var url = _txtUpdateUrl.Text.Trim();
        if (url.Length == 0)
        {
            Log("[更新] 未填写更新清单 URL / 路径，跳过启动时自动检查更新");
            return;
        }
        try
        {
            Log($"[更新] 启动时自动检查更新: {url}");
            var info = await UpdateService.CheckForUpdateAsync(url);
            if (info == null)
            {
                var latest = $"当前已是最新版本 v{UpdateService.CurrentVersionText}";
                Log("[更新] " + latest);
                SetUpdateStatus(latest);
                return;
            }
            if (!string.IsNullOrWhiteSpace(_skippedUpdateVersion) &&
                string.Equals(_skippedUpdateVersion.Trim(), info.VersionText, StringComparison.OrdinalIgnoreCase))
            {
                Log($"[更新] 发现新版本 v{info.VersionText}，但已选择跳过此版本");
                SetUpdateStatus($"发现新版本 v{info.VersionText}（已跳过）");
                return;
            }
            Log($"[更新] 发现新版本 v{info.VersionText}（当前 v{UpdateService.CurrentVersionText}）: {info.Url}");
            SetUpdateStatus($"发现新版本 v{info.VersionText}");
            if (_busy || IsDisposed || !Visible) return;
            await ShowUpdateDialogAsync(info);
        }
        catch (Exception ex)
        {
            Log("[更新] 自动检查更新失败: " + ex.Message);
            SetUpdateStatus("自动检查更新失败: " + OneLine(ex.Message, 80));
        }
    }

    private async void BtnCheckUpdate_Click(object? sender, EventArgs e)
    {
        if (_busy) return;
        SaveSettingsFromUi();
        var url = _txtUpdateUrl.Text.Trim();
        if (url.Length == 0)
        {
            Warn("请先在“配置”页签的“软件更新”中填写更新清单 URL / 路径，再检查更新。");
            _tabs.SelectedIndex = 0;
            _txtUpdateUrl.Focus();
            return;
        }

        SetBusy(true, "正在检查更新...");
        Log($"[更新] 手动检查更新: {url}");
        UpdateInfo? info;
        try
        {
            info = await UpdateService.CheckForUpdateAsync(url);
        }
        catch (Exception ex)
        {
            SetBusy(false, null);
            Log("[更新] 检查更新失败: " + ex.Message);
            SetUpdateStatus("检查更新失败: " + OneLine(ex.Message, 80));
            _lblStatus.Text = "检查更新失败";
            Warn("检查更新失败:\r\n" + ex.Message);
            return;
        }
        SetBusy(false, null);

        if (info == null)
        {
            var msg = $"当前已是最新版本 v{UpdateService.CurrentVersionText}。";
            Log("[更新] " + msg);
            SetUpdateStatus(msg);
            _lblStatus.Text = msg;
            MessageBox.Show(this, msg, "检查更新", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        Log($"[更新] 发现新版本 v{info.VersionText}（当前 v{UpdateService.CurrentVersionText}）: {info.Url}");
        SetUpdateStatus($"发现新版本 v{info.VersionText}");
        _lblStatus.Text = $"发现新版本 v{info.VersionText}";
        await ShowUpdateDialogAsync(info);
    }

    private async Task ShowUpdateDialogAsync(UpdateInfo info)
    {
        using var dlg = new UpdateDialog(info);
        var result = dlg.ShowDialog(this);
        if (dlg.SkipThisVersion)
        {
            _skippedUpdateVersion = info.VersionText;
            SaveSettingsFromUi();
            Log($"[更新] 已跳过版本 v{info.VersionText}（后续自动检查不再提示，主动检查仍可更新）");
            SetUpdateStatus($"已跳过版本 v{info.VersionText}");
            return;
        }
        if (result != DialogResult.OK)
        {
            Log("[更新] 已关闭更新提示");
            SetUpdateStatus($"发现新版本 v{info.VersionText}（未更新）");
            return;
        }
        await DownloadAndInstallUpdateAsync(info);
    }

    private async Task DownloadAndInstallUpdateAsync(UpdateInfo info)
    {
        if (_busy) return;
        SaveSettingsFromUi();
        SetBusy(true, $"正在下载更新 v{info.VersionText}...");
        Log($"[更新] 开始下载更新包: {info.Url}");
        try
        {
            Action<string> progress = msg =>
            {
                if (IsDisposed) return;
                void Apply()
                {
                    _lblStatus.Text = msg;
                    Log("[更新] " + msg);
                }
                if (InvokeRequired)
                {
                    try { BeginInvoke(new Action(Apply)); } catch { /* 忽略 */ }
                }
                else
                {
                    Apply();
                }
            };
            var prepared = await UpdateService.DownloadAndPrepareAsync(info, progress);
            SetBusy(false, null);
            UpdateService.StartInstall(prepared, msg => Log("[更新] " + msg));
            SaveSettingsFromUi();
            _lblStatus.Text = $"更新 v{info.VersionText} 已启动，程序即将重启...";
            SetUpdateStatus($"正在安装 v{info.VersionText}，程序将自动重启");
            Log($"[更新] 更新程序已启动，程序关闭后将自动更新到 v{info.VersionText} 并重启（日志: {UpdateService.LastUpdateLogPath}）");
            MessageBox.Show(this,
                $"更新包 v{info.VersionText} 已下载完成。\r\n\r\n程序将关闭，自动覆盖安装并重新启动。\r\n若新版本未自动启动，请手动运行程序；安装日志位于：\r\n{UpdateService.LastUpdateLogPath}",
                "开始更新", MessageBoxButtons.OK, MessageBoxIcon.Information);
            Close();
        }
        catch (Exception ex)
        {
            SetBusy(false, null);
            Log("[更新] 下载或启动更新失败: " + ex.Message);
            SetUpdateStatus("更新失败: " + OneLine(ex.Message, 80));
            if (MessageBox.Show(this,
                    "更新失败:\r\n" + ex.Message + "\r\n\r\n是否用浏览器/资源管理器打开更新包地址手动下载？",
                    "更新失败", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes)
            {
                OpenLocation(info.Url);
            }
        }
    }

    private void OpenLocation(string location)
    {
        try
        {
            if (location.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                location.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(location) { UseShellExecute = true });
            }
            else if (File.Exists(location))
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"/select,\"{location}\"") { UseShellExecute = true });
            }
            else if (Directory.Exists(location))
            {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("explorer.exe", $"\"{location}\"") { UseShellExecute = true });
            }
            else
            {
                Warn("无法打开地址: " + location);
            }
        }
        catch (Exception ex)
        {
            Warn("打开地址失败: " + ex.Message + "\r\n" + location);
        }
    }

    // ===================== 通用 =====================

    private void SetBusy(bool busy, string? status)
    {
        _busy = busy;
        _progress.Visible = busy;
        _progress.MarqueeAnimationSpeed = busy ? 30 : 0;
        _btnDownload.Enabled = !busy;
        _btnLocalFile.Enabled = !busy;
        _btnCheckUpdate.Enabled = !busy;
        _btnConfigCheckUpdate.Enabled = !busy;
        _btnQuery.Enabled = !busy;
        _btnUpload.Enabled = !busy;
        _btnGenerateScript.Enabled = !busy;
        if (status != null) _lblStatus.Text = status;
        Application.DoEvents();
    }

    private void Log(string message)
    {
        var line = ToCrLf($"[{DateTime.Now:HH:mm:ss}] {message}") + "\r\n";
        if (_txtLog.TextLength > 200_000) _txtLog.Clear();
        _txtLog.AppendText(line);
    }

    private void Warn(string message)
    {
        MessageBox.Show(this, message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
    }

    private void CopyText(string text, string okMessage)
    {
        if (string.IsNullOrEmpty(text)) { Warn("没有可复制的内容"); return; }
        try
        {
            Clipboard.SetText(text);
            _lblStatus.Text = okMessage;
        }
        catch (Exception ex)
        {
            Warn("复制失败: " + ex.Message);
        }
    }
}